#!/usr/bin/env python3
"""国内民商事与和解协议合同审查本地Word修订与核对引擎（原生OOXML Track Changes + 批注 + 独立Verify对账）。"""

import argparse
import copy
import ctypes
import datetime
import getpass
import hashlib
import io
import itertools
import json
import os
import posixpath
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.oxml.xmlchemy import BaseOxmlElement
from docx.table import Table
from docx.text.paragraph import Paragraph
from lxml import etree

WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT_TYPE_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
COMMENTS_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
COMMENTS_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
NS_W = {"w": WORD_NS}


def xpath_w(elem, expr):
    """兼容 python-docx BaseOxmlElement 与原生 lxml Element 的 w: 命名空间 XPath 查询。"""
    if isinstance(elem, BaseOxmlElement):
        return elem.xpath(expr)
    return elem.xpath(expr, namespaces=NS_W)


def _build_sanitized_docx_bytes(source_path):
    """剔除未在 [Content_Types].xml 声明的孤立包项（如 WPS 生成的 docProps/thumbnail.）并返回内存流。"""
    with zipfile.ZipFile(str(source_path), "r") as zin:
        names = set(zin.namelist())
        if "[Content_Types].xml" not in names:
            return None
        ct_root = etree.fromstring(zin.read("[Content_Types].xml"))
        default_exts = {
            (e.get("Extension") or "").lower()
            for e in ct_root.findall(f"{{{CONTENT_TYPE_NS}}}Default")
        }
        override_parts = {
            ("/" + (e.get("PartName") or "").lstrip("/")).lower()
            for e in ct_root.findall(f"{{{CONTENT_TYPE_NS}}}Override")
        }
        orphan_parts = set()
        for name in names:
            if name.endswith("/") or name == "[Content_Types].xml" or name.endswith(".rels"):
                continue
            partname = ("/" + name.lstrip("/")).lower()
            if partname in override_parts:
                continue
            base = name.rsplit("/", 1)[-1]
            ext = base.rsplit(".", 1)[-1].lower() if "." in base else ""
            if ext and ext in default_exts:
                continue
            orphan_parts.add(name)
        if not orphan_parts:
            return None

        orphan_lower = {p.lstrip("/").lower() for p in orphan_parts}
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                if info.filename in orphan_parts:
                    continue
                data = zin.read(info.filename)
                if info.filename.endswith(".rels"):
                    try:
                        rels_dir = posixpath.dirname(posixpath.dirname(info.filename))
                        rels_root = etree.fromstring(data)
                        changed = False
                        for rel in list(rels_root):
                            if (rel.get("TargetMode") or "").lower() == "external":
                                continue
                            raw_target = rel.get("Target") or ""
                            if raw_target.startswith("/"):
                                resolved = raw_target.lstrip("/")
                            else:
                                resolved = posixpath.normpath(
                                    posixpath.join(rels_dir, raw_target) if rels_dir else raw_target
                                ).lstrip("/")
                            if resolved.lower() in orphan_lower:
                                rels_root.remove(rel)
                                changed = True
                        if changed:
                            data = etree.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone=True)
                    except Exception:
                        pass
                zout.writestr(info, data)
        buf.seek(0)
        return buf


def _open_docx(source_path):
    """兼容打开 .docx：若遇到缺失 Content_Types 的孤立包项（如 WPS 缩略图），自动净化后再读取。"""
    try:
        return Document(str(source_path))
    except KeyError as exc:
        if "no content type for partname" not in str(exc):
            raise
        sanitized = _build_sanitized_docx_bytes(source_path)
        if sanitized is None:
            raise
        return Document(sanitized)


DEFAULT_FALLBACK_AUTHOR = "修改建议"
GENERIC_AUTHOR_NAMES = {
    "antigravity",
    "administrator",
    "admin",
    "root",
    "user",
    "default",
    "guest",
    "system",
    "test",
    "bot",
    "ai",
    "assistant",
    "codex",
    "hermes",
    "gemini",
    "claude",
    "cursor",
    "gpt",
    "chatgpt",
    "openai",
    "anthropic",
    "deepseek",
    "qwen",
    "kimi",
    "doubao",
    "copilot",
    "trae",
    "windsurf",
    "llm",
    "agent",
    "owner",
    "pc",
    "desktop",
    "审查结果",
    "律师助手",
    "ai助手",
    "智能体",
}
AI_AUTHOR_SUBSTRINGS = ("gemini", "codex", "hermes", "claude", "antigravity", "chatgpt", "openai", "deepseek", "copilot", "ai助手", "智能体")

INPUT_FAILED_EXIT = 5

ID_PATTERN = re.compile(r"(?:公民身份号码|身份证(?:号码|号)?)[：: \t]*([0-9Xx]+)(?![0-9A-Za-z])")
USCC_PATTERN = re.compile(r"(?:统一社会信用代码|社会信用代码)[：: \t]*([0-9A-Za-z]+)(?![0-9A-Za-z])")
MOBILE_PATTERN = re.compile(r"(?:手机号码|手机号|联系电话|联系方式)[：: \t]*([0-9][0-9 \t\u3000-]{4,30})")
BANK_CARD_PATTERN = re.compile(r"(?:银行账号|银行卡号|收款账号|账号)[：: \t]*([0-9][0-9 \t\u3000-]{10,45})")
DATE_PATTERN = re.compile(r"(?<!\d)(\d{4})[年\-/\.](\d{1,2})[月\-/\.](\d{1,2})日?(?!\d)")
PLACEHOLDER_PATTERN = re.compile(
    r"\$\{[^{}]+}|\{\{[^{}]+}}|\[(?:姓名|日期|金额|地址|待填写|TODO)\]|(?:待填写|待补充|待补|此处填写)|【\s*】"
)
BLANK_LINE_PATTERN = re.compile(r"_{4,}")
SIGN_LINE_HINT = re.compile(
    r"(?:甲方|乙方|丙方|丁方|法定代表人|委托代理人|授权代表|签字|签章|盖章|签署|日期|年\s*_+?\s*月|日\s*$)"
)
MONEY_PAIR_PATTERN = re.compile(
    r"(?:人民币|RMB|￥|¥)?\s*([0-9][0-9,]*(?:\.[0-9]{1,4})?)\s*(万?)\s*元\s*[（(]\s*(?:大写[：:\s]*)?(?:人民币)?\s*([零〇壹贰叁肆伍陆柒捌玖拾佰仟万亿元圆角分整正]+)\s*[）)]"
)

# 手打条款号与交叉引用识别
CN_CLAUSE_HEAD = re.compile(r"^\s*第([一二三四五六七八九十百两〇零\d]{1,6})条(?:\s|[：:、.．]|$)")
NUM_CLAUSE_HEAD = re.compile(r"^\s*(\d{1,2}(?:\.\d{1,2}){0,2})(?:[\s、.．]+|$)")
CLAUSE_REF_PATTERN = re.compile(
    r"(?:本合同|本协议|上述|前款|下述|详见|依照|按照|依据|违反|符合|见)?\s*第([一二三四五六七八九十百两〇零\d]{1,6})条(?:\s*第([一二三四五六七八九十\d]{1,3})款)?|(?:本合同|本协议|详见|见|按|依据)\s*(\d{1,2}\.\d{1,2}(?:\.\d{1,2})?)\s*条"
)

REGION_PREFIXES = {
    "11", "12", "13", "14", "15", "21", "22", "23", "31", "32", "33", "34", "35", "36", "37",
    "41", "42", "43", "44", "45", "46", "50", "51", "52", "53", "54", "61", "62", "63", "64", "65",
    "71", "81", "82",
}
ID_WEIGHTS = (7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2)
ID_CHECK_CODES = "10X98765432"
USCC_CHARS = "0123456789ABCDEFGHJKLMNPQRTUWXY"
USCC_WEIGHTS = (1, 3, 9, 27, 19, 26, 16, 17, 20, 29, 25, 13, 8, 24, 10, 30, 28)

COMMON_CONTRACT_TYPOS = {
    "赔尝": "赔偿",
    "法侓": "法律",
    "撤销权力人": "撤销权利人",
    "帐号": "账号",
    "违约今": "违约金",
    "连带这任": "连带责任",
    "不可抗利": "不可抗力",
}

AI_PHRASES = (
    "形成完整证据链",
    "资金闭环证据",
    "完整证据链",
    "进一步印证",
    "至关重要",
    "彻底落空",
    "逻辑闭环",
    "印证闭环",
    "铁证如山",
    "锁定事实",
    "一揽子",
    "闭环",
    "焊死",
)
AI_PHRASE_PATTERN = re.compile("|".join(re.escape(p) for p in sorted(AI_PHRASES, key=len, reverse=True)))


class RedlineError(Exception):
    def __init__(self, status, message, exit_code=INPUT_FAILED_EXIT):
        super().__init__(message)
        self.status = status
        self.message = message
        self.exit_code = exit_code


def current_iso_time():
    return datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def is_usable_author(value):
    cleaned = str(value or "").strip()
    if not cleaned:
        return False
    lowered = cleaned.lower()
    if lowered in GENERIC_AUTHOR_NAMES:
        return False
    if any(token in lowered for token in AI_AUTHOR_SUBSTRINGS):
        return False
    if lowered.startswith(("desktop-", "win-", "gpt-", "bot-")):
        return False
    return True


def detect_office_user_name():
    """读取本机 WPS / Microsoft Office 配置中的常用作者名（Windows 注册表）。"""
    if os.name != "nt":
        return None
    try:
        import winreg
        reg_paths = (
            (r"Software\Kingsoft\Office\6.0\common\UserInfo", "UserName"),
            (r"Software\Microsoft\Office\Common\UserInfo", "UserName"),
        )
        for sub_key, val_name in reg_paths:
            try:
                with winreg.OpenKey(winreg.HKEY_CURRENT_USER, sub_key) as key:
                    val, _ = winreg.QueryValueEx(key, val_name)
                    if is_usable_author(val):
                        return str(val).strip()
            except OSError:
                continue
    except Exception:
        return None
    return None


def detect_windows_display_name():
    if os.name != "nt":
        return None
    try:
        secur32 = ctypes.windll.secur32
        size = ctypes.c_ulong(0)
        secur32.GetUserNameExW(3, None, ctypes.byref(size))
        if size.value > 0:
            buf = ctypes.create_unicode_buffer(size.value)
            if secur32.GetUserNameExW(3, buf, ctypes.byref(size)) and is_usable_author(buf.value):
                return buf.value.strip()
    except Exception:
        return None
    return None


def detect_git_user_name():
    try:
        proc = subprocess.run(
            ["git", "config", "--global", "user.name"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore",
            timeout=3,
            check=False,
        )
        if proc.returncode == 0 and is_usable_author(proc.stdout):
            return proc.stdout.strip()
    except Exception:
        return None
    return None


def resolve_author(explicit_author=None):
    """多途径动态解析修订与批注作者名（自动拦截AI/模型名），查不到时兜底'修改提示'。"""
    if is_usable_author(explicit_author):
        return str(explicit_author).strip()
    for env_key in ("CONTRACT_REVIEW_AUTHOR", "USER_FULLNAME", "GIT_AUTHOR_NAME", "GIT_COMMITTER_NAME"):
        env_val = os.environ.get(env_key, "").strip()
        if is_usable_author(env_val):
            return env_val
    for detector in (detect_office_user_name, detect_windows_display_name, detect_git_user_name):
        name = detector()
        if is_usable_author(name):
            return name
    try:
        login_user = getpass.getuser()
        if is_usable_author(login_user):
            return login_user.strip()
    except Exception:
        pass
    return DEFAULT_FALLBACK_AUTHOR


def read_json(path):
    try:
        with Path(path).open("r", encoding="utf-8") as f:
            return json.loads(f.read().lstrip("\ufeff"))
    except (OSError, json.JSONDecodeError) as error:
        raise RedlineError("input_failed", f"无法读取JSON文件: {path} ({error})") from error


def write_json(path, data):
    target = Path(path).resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    with target.open("w", encoding="utf-8", newline="\n") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def resolve_output_path(value, protected_paths, allow_overwrite=False):
    output_path = Path(value).resolve()
    output_key = os.path.normcase(str(output_path))
    for protected in protected_paths:
        if output_key == os.path.normcase(str(Path(protected).resolve())):
            raise RedlineError("input_failed", "输出路径不能覆盖原合同或输入文件")
    if output_path.exists() and not allow_overwrite:
        raise RedlineError("input_failed", f"输出文件已存在，请使用新的递增文件名（如追加（修订版1））: {output_path}")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    return output_path


def build_default_revised_output(source_path):
    """生成自然人话默认输出路径：原文件名（修订版）.docx，已存在或续改时顺次为（修订版1）、（修订版2）..."""
    clean_stem = re.sub(r"[（(](?:审查)?修订版\d*[）)]$", "", source_path.stem).strip() or source_path.stem
    candidate = source_path.parent / f"{clean_stem}（修订版）.docx"
    if not candidate.exists():
        return candidate
    idx = 1
    while True:
        candidate = source_path.parent / f"{clean_stem}（修订版{idx}）.docx"
        if not candidate.exists():
            return candidate
        idx += 1


def parse_chinese_int(text):
    text = str(text or "").strip()
    if not text:
        return None
    if text.isdigit():
        return int(text)
    digits = {"零": 0, "〇": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
    units = {"十": 10, "百": 100}
    total = 0
    num = 0
    has_num = False
    for ch in text:
        if ch in digits:
            num = digits[ch]
            has_num = True
        elif ch in units:
            total += (num if has_num else 1) * units[ch]
            num = 0
            has_num = False
        else:
            return None
    return total + num


def parse_chinese_upper_money(text):
    """解析中文大写金额（元为单位），无法解析时返回None。"""
    cleaned = re.sub(r"[整正\s]", "", text)
    if not cleaned:
        return None
    digit_map = {"零": 0, "〇": 0, "壹": 1, "贰": 2, "叁": 3, "肆": 4, "伍": 5, "陆": 6, "柒": 7, "捌": 8, "玖": 9}
    small_units = {"拾": 10, "佰": 100, "仟": 1000}

    yuan_part = cleaned
    frac_part = ""
    if "元" in cleaned:
        yuan_part, frac_part = cleaned.split("元", 1)
    elif "圆" in cleaned:
        yuan_part, frac_part = cleaned.split("圆", 1)

    def parse_integer(seg):
        if not seg:
            return 0
        total = 0
        yi_section = 0
        section = 0
        num = 0
        has_num = False
        for ch in seg:
            if ch in digit_map:
                num = digit_map[ch]
                has_num = True
            elif ch in small_units:
                section += (num if has_num else 1) * small_units[ch]
                num = 0
                has_num = False
            elif ch == "万":
                section += num
                yi_section += (section if (section or has_num) else 1) * 10000
                section = 0
                num = 0
                has_num = False
            elif ch == "亿":
                section += num
                yi_section += section
                total += (yi_section if (yi_section or has_num) else 1) * 100000000
                yi_section = 0
                section = 0
                num = 0
                has_num = False
            else:
                return None
        return total + yi_section + section + num

    int_val = parse_integer(yuan_part)
    if int_val is None:
        return None
    frac_val = 0.0
    if frac_part:
        i = 0
        while i < len(frac_part):
            ch = frac_part[i]
            if ch in digit_map:
                d = digit_map[ch]
                if i + 1 < len(frac_part) and frac_part[i + 1] == "角":
                    frac_val += d * 0.1
                    i += 2
                elif i + 1 < len(frac_part) and frac_part[i + 1] == "分":
                    frac_val += d * 0.01
                    i += 2
                elif d == 0:
                    i += 1
                else:
                    return None
            else:
                return None
    return round(int_val + frac_val, 2)


def validate_id_card(value):
    normalized = value.upper()
    if len(normalized) != 18 or not re.fullmatch(r"[0-9]{17}[0-9X]", normalized):
        return "身份证号格式或长度有误"
    if normalized[:2] not in REGION_PREFIXES:
        return "身份证号地区码有误"
    try:
        birth_date = datetime.datetime.strptime(normalized[6:14], "%Y%m%d").date()
    except ValueError:
        return "身份证号出生日期有误"
    if birth_date > datetime.date.today():
        return "身份证号出生日期晚于当前日期"
    if normalized[14:17] == "000":
        return "身份证号顺序码不能为000"
    total = sum(int(normalized[i]) * ID_WEIGHTS[i] for i in range(17))
    if normalized[-1] != ID_CHECK_CODES[total % 11]:
        return "身份证号校验码错误"
    return None


def validate_uscc(value):
    normalized = value.upper()
    if len(normalized) != 18:
        return "统一社会信用代码长度有误"
    if len(set(normalized)) == 1:
        return "统一社会信用代码不能全部相同"
    if any(ch not in USCC_CHARS for ch in normalized):
        return "统一社会信用代码包含非法字符"
    total = sum(USCC_CHARS.index(normalized[i]) * USCC_WEIGHTS[i] for i in range(17))
    expected = USCC_CHARS[(31 - total % 31) % 31]
    if normalized[-1] != expected:
        return "统一社会信用代码校验码错误"
    return None


def extract_clause_number(text):
    """提取段落开头的手打条款号（如'第一条'->('cn', '1')，'4.2'->('num', '4.2')）。"""
    m_cn = CN_CLAUSE_HEAD.match(text)
    if m_cn:
        num = parse_chinese_int(m_cn.group(1))
        if num is not None:
            return {"kind": "cn", "raw": f"第{m_cn.group(1)}条", "normalized": str(num)}
    m_num = NUM_CLAUSE_HEAD.match(text)
    if m_num:
        val = m_num.group(1)
        # 避免把年份如2026或过大数字误认为条款号
        parts = [int(p) for p in val.split(".")]
        if parts[0] <= 99:
            return {"kind": "num", "raw": val, "normalized": val}
    return None


def analyze_numbering_and_references(node_entries):
    """检查手打条款编号跳号/重号，并核对正文与表格中的条款交叉引用是否断链。"""
    cn_clauses = []
    num_clauses = {}
    all_cn_set = set()
    all_num_set = set()
    references = []

    for item in node_entries:
        node_id = item["node_id"]
        text = item["text"]
        clause = item.get("clauseNo")
        if clause and not item.get("inTable"):
            if clause["kind"] == "cn":
                n_val = int(clause["normalized"])
                cn_clauses.append((node_id, n_val, clause["raw"]))
                all_cn_set.add(n_val)
            else:
                norm = clause["normalized"]
                all_num_set.add(norm)
                parts = norm.split(".")
                parent_key = ".".join(parts[:-1])
                num_clauses.setdefault(parent_key, []).append((node_id, int(parts[-1]), norm))

        for m in CLAUSE_REF_PATTERN.finditer(text):
            if m.group(1):
                ref_num = parse_chinese_int(m.group(1))
                if ref_num is not None:
                    references.append({
                        "node_id": node_id,
                        "kind": "cn",
                        "raw": m.group(0).strip(),
                        "target": str(ref_num),
                    })
            elif m.group(3):
                references.append({
                    "node_id": node_id,
                    "kind": "num",
                    "raw": m.group(0).strip(),
                    "target": m.group(3),
                })

    numbering_issues = []
    seen_cn = {}
    prev_cn = None
    for node_id, n_val, raw in cn_clauses:
        if n_val in seen_cn:
            numbering_issues.append({
                "node_id": node_id,
                "category": "条款重号",
                "original": raw,
                "problem": f"{raw} 与 {seen_cn[n_val]} 重复编号",
            })
        else:
            seen_cn[n_val] = node_id
        if prev_cn is not None and n_val != prev_cn + 1 and n_val != 1 and n_val != prev_cn:
            numbering_issues.append({
                "node_id": node_id,
                "category": "条款跳号",
                "original": raw,
                "problem": f"上一条为第{prev_cn}条，当前跳至{raw}",
            })
        prev_cn = n_val

    for parent_key, seq in num_clauses.items():
        if len(seq) < 2:
            continue
        seen_sub = {}
        prev_sub = None
        for node_id, sub_val, full_norm in seq:
            if sub_val in seen_sub:
                numbering_issues.append({
                    "node_id": node_id,
                    "category": "条款重号",
                    "original": full_norm,
                    "problem": f"编号 {full_norm} 与 {seen_sub[sub_val]} 重复",
                })
            else:
                seen_sub[sub_val] = node_id
            if prev_sub is not None and sub_val != prev_sub + 1 and sub_val != 1 and sub_val != prev_sub:
                numbering_issues.append({
                    "node_id": node_id,
                    "category": "条款跳号",
                    "original": full_norm,
                    "problem": f"同级编号从 {prev_sub} 跳至 {sub_val}（{full_norm}）",
                })
            prev_sub = sub_val

    broken_refs = []
    for ref in references:
        if ref["kind"] == "cn" and all_cn_set and int(ref["target"]) not in all_cn_set:
            broken_refs.append({
                "node_id": ref["node_id"],
                "category": "交叉引用疑似断链",
                "original": ref["raw"],
                "problem": f"引用了第{ref['target']}条，但正文手打条款中未见该条号（若为自动编号请核实）",
            })
        elif ref["kind"] == "num" and all_num_set and ref["target"] not in all_num_set:
            broken_refs.append({
                "node_id": ref["node_id"],
                "category": "交叉引用疑似断链",
                "original": ref["raw"],
                "problem": f"引用了{ref['target']}条，但正文手打条款中未见该编号（若为自动编号请核实）",
            })

    return numbering_issues, references, broken_refs


REPEALED_LAW_PATTERN = re.compile(
    r"《(?:中华人民共和国)?(?:合同法|担保法|物权法|婚姻法|继承法|侵权责任法|收养法|民法通则|民法总则)》"
)


def collect_node_rule_issues(node_id, text):
    issues = []
    if not text.strip():
        return issues

    for match in ID_PATTERN.finditer(text):
        val = match.group(1)
        if match.end(1) < len(text) and text[match.end(1)] == "*":
            continue
        problem = validate_id_card(val)
        if problem:
            issues.append({"node_id": node_id, "category": "主体信息", "original": val, "problem": problem})

    for match in USCC_PATTERN.finditer(text):
        val = match.group(1)
        if match.end(1) < len(text) and text[match.end(1)] == "*":
            continue
        problem = validate_uscc(val)
        if problem:
            issues.append({"node_id": node_id, "category": "主体信息", "original": val, "problem": problem})

    for match in MOBILE_PATTERN.finditer(text):
        raw = match.group(1).rstrip(" \t\u3000-")
        prefix = text[match.start():match.start(1)]
        if ("联系电话" in prefix or "联系方式" in prefix) and re.fullmatch(r"0\d{2,3}[ \t\u3000-]?\d{7,8}", raw):
            continue
        digits = re.sub(r"[ \t\u3000-]", "", raw)
        if not re.fullmatch(r"1[3-9]\d{9}", digits):
            issues.append({"node_id": node_id, "category": "主体信息", "original": raw, "problem": "联系电话格式或位数有误"})

    for match in BANK_CARD_PATTERN.finditer(text):
        raw = match.group(1).rstrip(" \t\u3000-")
        digits = re.sub(r"[ \t\u3000-]", "", raw)
        if not digits.isdigit() or not (10 <= len(digits) <= 25):
            issues.append({"node_id": node_id, "category": "付款账户", "original": raw, "problem": "银行账号格式可能有误"})

    for match in DATE_PATTERN.finditer(text):
        try:
            datetime.date(int(match.group(1)), int(match.group(2)), int(match.group(3)))
        except ValueError:
            issues.append({"node_id": node_id, "category": "日期错误", "original": match.group(0), "problem": "日期不存在"})

    for match in MONEY_PAIR_PATTERN.finditer(text):
        num_str = match.group(1).replace(",", "")
        is_wan = match.group(2) == "万"
        upper_str = match.group(3)
        try:
            num_val = round(float(num_str) * (10000 if is_wan else 1), 2)
        except ValueError:
            continue
        upper_val = parse_chinese_upper_money(upper_str)
        if upper_val is not None and abs(num_val - upper_val) > 0.005:
            issues.append({
                "node_id": node_id,
                "category": "金额不一致",
                "original": match.group(0),
                "problem": f"小写金额({num_val:.2f}元)与大写金额({upper_val:.2f}元)不一致",
            })

    for match in PLACEHOLDER_PATTERN.finditer(text):
        issues.append({"node_id": node_id, "category": "待补占位", "original": match.group(0), "problem": "存在未填写占位符"})

    if not SIGN_LINE_HINT.search(text):
        for match in BLANK_LINE_PATTERN.finditer(text):
            issues.append({"node_id": node_id, "category": "待补空白", "original": match.group(0), "problem": "正文存在未填写下划线空白"})

    for wrong, correct in COMMON_CONTRACT_TYPOS.items():
        if wrong in text:
            issues.append({
                "node_id": node_id,
                "category": "错别字",
                "original": wrong,
                "problem": f"疑似错别字，建议改为“{correct}”",
            })

    for match in AI_PHRASE_PATTERN.finditer(text):
        issues.append({"node_id": node_id, "category": "非规范措辞", "original": match.group(0), "problem": "口语化或AI味措辞，建议改为规范合同表述"})

    for match in REPEALED_LAW_PATTERN.finditer(text):
        issues.append({
            "node_id": node_id,
            "category": "废止法条",
            "original": match.group(0),
            "problem": "该法律已随《民法典》施行而废止，请改引现行《民法典》或相关司法解释",
        })

    for left, right in (("（", "）"), ("《", "》"), ("“", "”"), ("‘", "’")):
        if text.count(left) != text.count(right):
            issues.append({"node_id": node_id, "category": "标点错误", "original": text[:40], "problem": f"{left}{right} 未配对"})

    return issues


def run_text_only(r_elem):
    parts = []
    for child in r_elem:
        if child.tag == qn("w:t"):
            parts.append(child.text or "")
        elif child.tag == qn("w:tab"):
            parts.append("\t")
    return "".join(parts)


def run_has_non_text_children(r_elem):
    for child in r_elem:
        if child.tag not in (qn("w:rPr"), qn("w:t")):
            return True
    return False


def collect_accepted_runs(p_elem):
    """按接受视图收集段落内所有有效w:r（跳过w:del，递归进入w:ins与w:hyperlink）。"""
    units = []

    def walk(elem, in_ins=None, in_hyperlink=None):
        for child in elem:
            tag = child.tag
            if tag == qn("w:r"):
                text = run_text_only(child)
                units.append({
                    "elem": child,
                    "parent": elem,
                    "in_ins": in_ins,
                    "in_hyperlink": in_hyperlink,
                    "text": text,
                    "complex": run_has_non_text_children(child),
                })
            elif tag == qn("w:ins"):
                walk(child, in_ins=child, in_hyperlink=in_hyperlink)
            elif tag == qn("w:hyperlink"):
                walk(child, in_ins=in_ins, in_hyperlink=child)
            elif tag == qn("w:del"):
                continue

    walk(p_elem)
    return units


def get_paragraph_accepted_text(p_elem):
    return "".join(u["text"] for u in collect_accepted_runs(p_elem))


def paragraph_has_track_changes(p_elem):
    return bool(p_elem.xpath(".//w:ins | .//w:del"))


def collect_auto_num_style_ids(doc):
    """收集 styles.xml 中直接或通过 basedOn 继承包含 w:numPr 的段落样式 ID 集合。"""
    styles_elem = getattr(getattr(doc, "styles", None), "element", None)
    if styles_elem is None:
        return set()
    direct_num = set()
    based_on = {}
    for style_elem in xpath_w(styles_elem, "./w:style"):
        if style_elem.get(qn("w:type")) != "paragraph":
            continue
        style_id = style_elem.get(qn("w:styleId"), "")
        if not style_id:
            continue
        ppr = style_elem.find(qn("w:pPr"))
        if ppr is not None and ppr.find(qn("w:numPr")) is not None:
            direct_num.add(style_id)
        bo = style_elem.find(qn("w:basedOn"))
        if bo is not None and bo.get(qn("w:val")):
            based_on[style_id] = bo.get(qn("w:val"))

    resolved = set(direct_num)
    for style_id in list(based_on.keys()):
        cur = style_id
        visited = set()
        while cur and cur not in visited:
            visited.add(cur)
            if cur in direct_num:
                resolved.add(style_id)
                break
            cur = based_on.get(cur)
    return resolved


def paragraph_has_auto_num(p_elem, auto_num_style_ids=None):
    ppr = p_elem.find(qn("w:pPr"))
    if ppr is None:
        return False
    if ppr.find(qn("w:numPr")) is not None:
        return True
    if auto_num_style_ids:
        pstyle = ppr.find(qn("w:pStyle"))
        if pstyle is not None and pstyle.get(qn("w:val"), "") in auto_num_style_ids:
            return True
    return False


def iter_document_nodes(doc):
    """按文档真实阅读顺序遍历正文段落与表格单元格段落（自动对合并单元格去重）。"""
    nodes = []
    body = doc.element.body
    p_counter = 0
    t_counter = 0

    def walk_table(tbl_elem, tbl_prefix):
        table = Table(tbl_elem, doc)
        seen_tc = set()
        for r_idx, row in enumerate(table.rows):
            for c_idx, cell in enumerate(row.cells):
                tc = cell._tc
                if id(tc) in seen_tc:
                    continue
                seen_tc.add(id(tc))
                cp_idx = 0
                nt_idx = 0
                for child in tc:
                    if child.tag == qn("w:p"):
                        node_id = f"{tbl_prefix}.R{r_idx}.C{c_idx}.P{cp_idx}"
                        cp_idx += 1
                        nodes.append((node_id, Paragraph(child, cell), True))
                    elif child.tag == qn("w:tbl"):
                        walk_table(child, f"{tbl_prefix}.R{r_idx}.C{c_idx}.T{nt_idx}")
                        nt_idx += 1

    for child in body:
        if child.tag == qn("w:p"):
            node_id = f"P{p_counter}"
            p_counter += 1
            nodes.append((node_id, Paragraph(child, doc), False))
        elif child.tag == qn("w:tbl"):
            walk_table(child, f"T{t_counter}")
            t_counter += 1

    return nodes


def calculate_doc_sha256(node_entries):
    payload = "\n".join(f"{item['node_id']}\t{item['text']}" for item in node_entries)
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def inspect_docx_metadata(docx_path):
    """读取原件既有批注、既有修订作者与未纳入首版自动写入范围的区域（页眉页脚、脚注、文本框、图片、REF域）。"""
    existing_comments = []
    existing_rev_summary = {}
    coverage = {
        "headerTexts": [],
        "footerTexts": [],
        "footnoteCount": 0,
        "endnoteCount": 0,
        "textboxCount": 0,
        "drawingCount": 0,
        "refFields": [],
    }
    try:
        with zipfile.ZipFile(docx_path, "r") as archive:
            names = set(archive.namelist())
            if "word/comments.xml" in names:
                c_root = etree.fromstring(archive.read("word/comments.xml"))
                for c_elem in c_root.xpath("//w:comment", namespaces=NS_W):
                    c_text = "".join(c_elem.xpath(".//w:t/text()", namespaces=NS_W)).strip()
                    existing_comments.append({
                        "id": c_elem.get(qn("w:id"), ""),
                        "author": c_elem.get(qn("w:author"), ""),
                        "date": c_elem.get(qn("w:date"), ""),
                        "text": c_text[:120],
                    })

            if "word/document.xml" in names:
                d_root = etree.fromstring(archive.read("word/document.xml"))
                for rev_elem in d_root.xpath("//w:ins | //w:del", namespaces=NS_W):
                    rev_author = rev_elem.get(qn("w:author"), "") or "未知作者"
                    existing_rev_summary[rev_author] = existing_rev_summary.get(rev_author, 0) + 1
                coverage["textboxCount"] = len(d_root.xpath("//w:txbxContent", namespaces=NS_W))
                coverage["drawingCount"] = len(d_root.xpath("//w:drawing | //w:pict", namespaces=NS_W))
                for fld in d_root.xpath("//w:fldSimple/@w:instr", namespaces=NS_W):
                    if "REF" in fld.upper():
                        coverage["refFields"].append(str(fld).strip())
                for instr in d_root.xpath("//w:instrText/text()", namespaces=NS_W):
                    if "REF" in str(instr).upper():
                        coverage["refFields"].append(str(instr).strip())

            for name in sorted(names):
                if re.fullmatch(r"word/header\d+\.xml", name):
                    h_root = etree.fromstring(archive.read(name))
                    txt = "".join(h_root.xpath(".//w:t/text()", namespaces=NS_W)).strip()
                    if txt:
                        coverage["headerTexts"].append(txt[:120])
                elif re.fullmatch(r"word/footer\d+\.xml", name):
                    f_root = etree.fromstring(archive.read(name))
                    txt = "".join(f_root.xpath(".//w:t/text()", namespaces=NS_W)).strip()
                    if txt:
                        coverage["footerTexts"].append(txt[:120])

            if "word/footnotes.xml" in names:
                fn_root = etree.fromstring(archive.read("word/footnotes.xml"))
                fn_nodes = [
                    n for n in fn_root.xpath("//w:footnote", namespaces=NS_W)
                    if n.get(qn("w:type")) not in ("separator", "continuationSeparator")
                ]
                coverage["footnoteCount"] = len(fn_nodes)

            if "word/endnotes.xml" in names:
                en_root = etree.fromstring(archive.read("word/endnotes.xml"))
                en_nodes = [
                    n for n in en_root.xpath("//w:endnote", namespaces=NS_W)
                    if n.get(qn("w:type")) not in ("separator", "continuationSeparator")
                ]
                coverage["endnoteCount"] = len(en_nodes)
    except Exception:
        pass

    warnings = []
    if coverage["headerTexts"]:
        warnings.append(f"存在非空页眉({len(coverage['headerTexts'])}处)，自动修订不修改页眉")
    if coverage["footerTexts"]:
        warnings.append(f"存在非空页脚({len(coverage['footerTexts'])}处)，自动修订不修改页脚")
    if coverage["footnoteCount"] or coverage["endnoteCount"]:
        warnings.append(f"存在脚注({coverage['footnoteCount']})/尾注({coverage['endnoteCount']})，自动修订不覆盖该区域")
    if coverage["textboxCount"]:
        warnings.append(f"存在文本框({coverage['textboxCount']}处)，自动修订不覆盖文本框内文字")
    if coverage["drawingCount"]:
        warnings.append(f"存在图片或嵌入式图形({coverage['drawingCount']}处)，图片内文字无法自动修订")
    if coverage["refFields"]:
        warnings.append(f"存在REF交叉引用域({len(coverage['refFields'])}处)，改号后请在WPS/Word中更新域核对")
    coverage["warnings"] = warnings
    return existing_comments, existing_rev_summary, coverage


def create_docx_id_counter(docx_path):
    max_id = 1000
    try:
        with zipfile.ZipFile(docx_path, "r") as archive:
            for entry in ("word/document.xml", "word/comments.xml"):
                if entry not in archive.namelist():
                    continue
                root = etree.fromstring(archive.read(entry))
                for elem in root.xpath("//*[@w:id]", namespaces=NS_W):
                    try:
                        max_id = max(max_id, int(elem.get(qn("w:id"))))
                    except (TypeError, ValueError):
                        continue
    except Exception:
        pass
    return itertools.count(max_id + 1)


def clone_rpr(r_elem):
    if r_elem is None:
        return None
    rpr = r_elem.find(qn("w:rPr"))
    return copy.deepcopy(rpr) if rpr is not None else None


def make_styled_run(text, rpr_template=None, is_del=False):
    r_elem = etree.Element(qn("w:r"))
    if rpr_template is not None:
        r_elem.append(copy.deepcopy(rpr_template))
    text_elem = etree.SubElement(r_elem, qn("w:delText" if is_del else "w:t"))
    text_elem.text = text
    text_elem.set(XML_SPACE, "preserve")
    return r_elem


def make_del_node_from_parts(parts, author, rev_id, now):
    del_elem = etree.Element(qn("w:del"))
    del_elem.set(qn("w:id"), str(rev_id))
    del_elem.set(qn("w:author"), author)
    del_elem.set(qn("w:date"), now)
    for txt, rpr in parts:
        if txt:
            del_elem.append(make_styled_run(txt, rpr_template=rpr, is_del=True))
    return del_elem


def make_ins_node(text, author, rev_id, now, rpr_template=None):
    ins_elem = etree.Element(qn("w:ins"))
    ins_elem.set(qn("w:id"), str(rev_id))
    ins_elem.set(qn("w:author"), author)
    ins_elem.set(qn("w:date"), now)
    ins_elem.append(make_styled_run(text, rpr_template=rpr_template, is_del=False))
    return ins_elem


def make_comment_markers(comment_text, author, comment_records, id_counter, now):
    comment_id = str(next(id_counter))
    c_start = etree.Element(qn("w:commentRangeStart"))
    c_start.set(qn("w:id"), comment_id)
    c_end = etree.Element(qn("w:commentRangeEnd"))
    c_end.set(qn("w:id"), comment_id)
    ref_run = etree.Element(qn("w:r"))
    c_ref = etree.SubElement(ref_run, qn("w:commentReference"))
    c_ref.set(qn("w:id"), comment_id)
    comment_records.append({
        "id": comment_id,
        "author": author,
        "date": now,
        "text": str(comment_text),
    })
    return comment_id, c_start, c_end, ref_run


def attach_paragraph_comment(p_elem, comment_text, author, comment_records, id_counter, now):
    if not comment_text:
        return None
    comment_id, c_start, c_end, ref_run = make_comment_markers(comment_text, author, comment_records, id_counter, now)
    ppr = p_elem.find(qn("w:pPr"))
    if ppr is not None:
        p_elem.insert(list(p_elem).index(ppr) + 1, c_start)
    else:
        p_elem.insert(0, c_start)
    p_elem.append(c_end)
    p_elem.append(ref_run)
    return comment_id


def wrap_element_with_comment(outer_parent, target_elem, comment_text, author, comment_records, id_counter, now):
    """在outer_parent（通常为w:p）直接子级安全包裹目标节点并挂载批注。"""
    if not comment_text or outer_parent is None or target_elem.getparent() is not outer_parent:
        return None
    comment_id, c_start, c_end, ref_run = make_comment_markers(comment_text, author, comment_records, id_counter, now)
    pos = list(outer_parent).index(target_elem)
    outer_parent.insert(pos, c_start)
    outer_parent.insert(pos + 2, c_end)
    outer_parent.insert(pos + 3, ref_run)
    return comment_id


def find_target_span(full_text, search_text, occurrence=None, start=None, end=None):
    """定位段落内字符区间。支持显式start/end校验或search_text+occurrence精准定位；多处重复未消歧时报错。"""
    if start is not None and end is not None:
        if not isinstance(start, int) or not isinstance(end, int) or start < 0 or end <= start or end > len(full_text):
            return None, f"字符范围[{start}, {end})越界（段落长度{len(full_text)}）"
        if search_text and full_text[start:end] != search_text:
            return None, f"字符范围[{start}, {end})实际原文为“{full_text[start:end]}”，与search_text不一致"
        return (start, end), None

    positions = []
    pos = 0
    while True:
        idx = full_text.find(search_text, pos)
        if idx == -1:
            break
        positions.append((idx, idx + len(search_text)))
        pos = idx + len(search_text)
    if not positions:
        return None, "未在该段中找到匹配的search_text"
    if occurrence is None:
        if len(positions) > 1:
            return None, f"该段出现{len(positions)}处相同文本，请扩大search_text上下文、指定occurrence或传入start/end"
        return positions[0], None
    if not isinstance(occurrence, int) or occurrence < 1 or occurrence > len(positions):
        return None, f"occurrence={occurrence}超出范围（共匹配{len(positions)}处）"
    return positions[occurrence - 1], None


def map_span_to_units(units, start, end):
    boundaries = []
    offset = 0
    for idx, unit in enumerate(units):
        length = len(unit["text"])
        boundaries.append((idx, offset, offset + length))
        offset += length

    start_idx = start_off = end_idx = end_off = None
    for idx, u_start, u_end in boundaries:
        if start_idx is None and u_start <= start < u_end:
            start_idx, start_off = idx, start - u_start
        if end_idx is None and u_start < end <= u_end:
            end_idx, end_off = idx, end - u_start
    if start_idx is None or end_idx is None:
        return None
    return start_idx, start_off, end_idx, end_off


def slice_spanned_runs(spanned, start_off, end_off):
    """按[start_off, end_off)切分跨Run序列，逐Run完整保留各自w:rPr。"""
    first_rpr = clone_rpr(spanned[0]["elem"])
    last_rpr = clone_rpr(spanned[-1]["elem"])

    before_parts = []
    target_parts = []
    after_parts = []

    if len(spanned) == 1:
        raw = spanned[0]["text"]
        if start_off > 0:
            before_parts.append((raw[:start_off], first_rpr))
        target_parts.append((raw[start_off:end_off], first_rpr))
        if end_off < len(raw):
            after_parts.append((raw[end_off:], last_rpr))
    else:
        first_raw = spanned[0]["text"]
        if start_off > 0:
            before_parts.append((first_raw[:start_off], first_rpr))
        if start_off < len(first_raw):
            target_parts.append((first_raw[start_off:], first_rpr))
        for mid in spanned[1:-1]:
            if mid["text"]:
                target_parts.append((mid["text"], clone_rpr(mid["elem"])))
        last_raw = spanned[-1]["text"]
        if end_off > 0:
            target_parts.append((last_raw[:end_off], last_rpr))
        if end_off < len(last_raw):
            after_parts.append((last_raw[end_off:], last_rpr))

    return before_parts, target_parts, after_parts


def mark_paragraph_mark_deleted(p_elem, author, id_counter, now):
    """标记段落符本身为删除，使接受修订时不留空行或空编号。"""
    ppr = p_elem.find(qn("w:pPr"))
    if ppr is None:
        ppr = etree.Element(qn("w:pPr"))
        p_elem.insert(0, ppr)
    ppr_rpr = ppr.find(qn("w:rPr"))
    if ppr_rpr is None:
        ppr_rpr = etree.SubElement(ppr, qn("w:rPr"))
    rev_id = str(next(id_counter))
    ppr_del = etree.SubElement(ppr_rpr, qn("w:del"))
    ppr_del.set(qn("w:id"), rev_id)
    ppr_del.set(qn("w:author"), author)
    ppr_del.set(qn("w:date"), now)
    return rev_id


def apply_inline_span_edit(p_elem, start, end, op_type, new_text, comment_text, author, comment_records, id_counter, now):
    """在段落内对[start, end)精准执行replace/delete/comment，逐Run保留原w:rPr并规范锚定批注。
    返回: (ok, err_msg, rev_ids, comment_ids)
    """
    units = collect_accepted_runs(p_elem)
    mapped = map_span_to_units(units, start, end)
    if mapped is None:
        return False, "无法将字符偏移映射到XML文本节点", [], []
    start_idx, start_off, end_idx, end_off = mapped
    spanned = units[start_idx:end_idx + 1]

    if any(u["complex"] for u in spanned):
        return False, "目标片段包含制表符/换行或特殊对象，请缩小search_text避开特殊符号", [], []

    parents = {u["parent"] for u in spanned}
    if len(parents) != 1:
        return False, "目标片段跨越了已有修订或超链接边界，请缩小search_text避开修订边界", [], []

    parent = spanned[0]["parent"]
    in_ins = spanned[0]["in_ins"]
    in_hyperlink = spanned[0]["in_hyperlink"]

    # 校验异作者w:ins外层容器提前通过，避免提前写入孤儿批注
    if in_ins is not None and op_type != "comment":
        if in_ins.get(qn("w:author"), "") != author and in_ins.getparent() is None:
            return False, "异作者修订节点父级异常", [], []

    before_parts, target_parts, after_parts = slice_spanned_runs(spanned, start_off, end_off)
    first_target_rpr = target_parts[0][1] if target_parts else clone_rpr(spanned[0]["elem"])
    rev_ids = []
    comment_ids = []

    # 仅加批注且位于超链接或已有w:ins内：绝不把批注范围标记塞进易被拆分的非w:p容器
    if op_type == "comment" and (in_hyperlink is not None or in_ins is not None):
        wrapper_node = in_ins if in_ins is not None else in_hyperlink
        outer = wrapper_node.getparent()
        if outer is p_elem:
            cid = wrap_element_with_comment(p_elem, wrapper_node, comment_text, author, comment_records, id_counter, now)
            if cid:
                comment_ids.append(cid)
            return True, "", rev_ids, comment_ids
        cid = attach_paragraph_comment(p_elem, comment_text, author, comment_records, id_counter, now)
        if cid:
            comment_ids.append(cid)
        return True, "", rev_ids, comment_ids

    insert_pos = list(parent).index(spanned[0]["elem"])
    for u in spanned:
        parent.remove(u["elem"])

    for txt, rpr in before_parts:
        parent.insert(insert_pos, make_styled_run(txt, rpr_template=rpr))
        insert_pos += 1

    if op_type == "comment":
        # parent 为 w:p 直接子级，逐Run保留原格式并精确包裹目标片段
        c_start = c_end = ref_run = None
        if comment_text:
            cid, c_start, c_end, ref_run = make_comment_markers(comment_text, author, comment_records, id_counter, now)
            comment_ids.append(cid)
        if c_start is not None:
            parent.insert(insert_pos, c_start)
            insert_pos += 1
        for txt, rpr in target_parts:
            parent.insert(insert_pos, make_styled_run(txt, rpr_template=rpr))
            insert_pos += 1
        if c_end is not None:
            parent.insert(insert_pos, c_end)
            insert_pos += 1
            parent.insert(insert_pos, ref_run)
            insert_pos += 1
        for txt, rpr in after_parts:
            parent.insert(insert_pos, make_styled_run(txt, rpr_template=rpr))
            insert_pos += 1
        return True, "", rev_ids, comment_ids

    if in_ins is not None:
        existing_author = in_ins.get(qn("w:author"), "")
        outer_parent = in_ins.getparent()
        if existing_author == author:
            # 同一作者多轮续改：直接更新该w:ins内容；批注挂在w:p直接子级避免嵌套异常
            if op_type == "replace" and new_text:
                parent.insert(insert_pos, make_styled_run(new_text, rpr_template=first_target_rpr))
                insert_pos += 1
            for txt, rpr in after_parts:
                parent.insert(insert_pos, make_styled_run(txt, rpr_template=rpr))
                insert_pos += 1
            if comment_text and outer_parent is not None:
                cid = wrap_element_with_comment(outer_parent, in_ins, comment_text, author, comment_records, id_counter, now)
                if cid:
                    comment_ids.append(cid)
            if len(in_ins) == 0 and outer_parent is not None:
                outer_parent.remove(in_ins)
            return True, "mutated_same_author_ins", rev_ids, comment_ids

        # 异作者w:ins内操作
        if op_type == "delete":
            del_id = str(next(id_counter))
            rev_ids.append(del_id)
            parent.insert(insert_pos, make_del_node_from_parts(target_parts, author, del_id, now))
            insert_pos += 1
            for txt, rpr in after_parts:
                parent.insert(insert_pos, make_styled_run(txt, rpr_template=rpr))
                insert_pos += 1
            if comment_text and outer_parent is not None:
                cid = wrap_element_with_comment(outer_parent, in_ins, comment_text, author, comment_records, id_counter, now)
                if cid:
                    comment_ids.append(cid)
            return True, "", rev_ids, comment_ids

        # 异作者w:ins替换：拆分原w:ins，避免非法w:ins嵌套w:ins
        after_elems = list(parent)[insert_pos:]
        for elem in after_elems:
            parent.remove(elem)
        ins_index = list(outer_parent).index(in_ins) + 1
        c_start = c_end = ref_run = None
        if comment_text:
            cid, c_start, c_end, ref_run = make_comment_markers(comment_text, author, comment_records, id_counter, now)
            comment_ids.append(cid)
        if c_start is not None:
            outer_parent.insert(ins_index, c_start)
            ins_index += 1

        del_wrapper = etree.Element(qn("w:ins"))
        for k, v in in_ins.attrib.items():
            del_wrapper.set(k, v)
        del_wrapper.set(qn("w:id"), str(next(id_counter)))
        del_id = str(next(id_counter))
        rev_ids.append(del_id)
        del_wrapper.append(make_del_node_from_parts(target_parts, author, del_id, now))
        outer_parent.insert(ins_index, del_wrapper)
        ins_index += 1

        if new_text:
            ins_id = str(next(id_counter))
            rev_ids.append(ins_id)
            outer_parent.insert(ins_index, make_ins_node(new_text, author, ins_id, now, rpr_template=first_target_rpr))
            ins_index += 1

        if c_end is not None:
            outer_parent.insert(ins_index, c_end)
            ins_index += 1
            outer_parent.insert(ins_index, ref_run)
            ins_index += 1

        if after_parts or after_elems:
            tail_ins = etree.Element(qn("w:ins"))
            for k, v in in_ins.attrib.items():
                tail_ins.set(k, v)
            tail_ins.set(qn("w:id"), str(next(id_counter)))
            for txt, rpr in after_parts:
                tail_ins.append(make_styled_run(txt, rpr_template=rpr))
            for elem in after_elems:
                tail_ins.append(elem)
            outer_parent.insert(ins_index, tail_ins)

        if len(in_ins) == 0:
            outer_parent.remove(in_ins)
        return True, "", rev_ids, comment_ids

    # 常规路径（parent 为 w:p 或 w:hyperlink）
    can_inline_comment = parent is p_elem
    c_start = c_end = ref_run = None
    if comment_text and can_inline_comment:
        cid, c_start, c_end, ref_run = make_comment_markers(comment_text, author, comment_records, id_counter, now)
        comment_ids.append(cid)
        parent.insert(insert_pos, c_start)
        insert_pos += 1

    del_id = str(next(id_counter))
    rev_ids.append(del_id)
    parent.insert(insert_pos, make_del_node_from_parts(target_parts, author, del_id, now))
    insert_pos += 1

    if op_type == "replace" and new_text:
        ins_id = str(next(id_counter))
        rev_ids.append(ins_id)
        parent.insert(insert_pos, make_ins_node(new_text, author, ins_id, now, rpr_template=first_target_rpr))
        insert_pos += 1

    if c_end is not None:
        parent.insert(insert_pos, c_end)
        insert_pos += 1
        parent.insert(insert_pos, ref_run)
        insert_pos += 1

    for txt, rpr in after_parts:
        parent.insert(insert_pos, make_styled_run(txt, rpr_template=rpr))
        insert_pos += 1

    if comment_text and not can_inline_comment:
        outer = parent.getparent()
        cid = wrap_element_with_comment(outer, parent, comment_text, author, comment_records, id_counter, now)
        if cid:
            comment_ids.append(cid)

    return True, "", rev_ids, comment_ids


def apply_delete_paragraph(p_elem, comment_text, author, comment_records, id_counter, now):
    """整段删除：将段内有效文字标记为w:del，同时标记段落符w:pPr/w:rPr/w:del避免接受修订后残留空行或空编号。"""
    full_text = get_paragraph_accepted_text(p_elem)
    rev_ids = []
    comment_ids = []
    if full_text:
        ok, err, sub_revs, sub_cids = apply_inline_span_edit(
            p_elem, 0, len(full_text), "delete", "", comment_text, author, comment_records, id_counter, now
        )
        if not ok:
            return False, err, [], []
        rev_ids.extend(sub_revs)
        comment_ids.extend(sub_cids)
    elif comment_text:
        cid = attach_paragraph_comment(p_elem, comment_text, author, comment_records, id_counter, now)
        if cid:
            comment_ids.append(cid)

    p_del_id = mark_paragraph_mark_deleted(p_elem, author, id_counter, now)
    rev_ids.append(p_del_id)
    return True, "", rev_ids, comment_ids


def find_representative_rpr(p_elem):
    for r_elem in p_elem.xpath("./w:r | ./w:ins/w:r | ./w:del/w:r"):
        rpr = r_elem.find(qn("w:rPr"))
        if rpr is not None:
            return copy.deepcopy(rpr)
    return None


def create_inserted_paragraph(target_p_elem, text, author, id_counter, now):
    new_p = etree.Element(qn("w:p"))
    source_ppr = target_p_elem.find(qn("w:pPr"))
    if source_ppr is not None:
        ppr = copy.deepcopy(source_ppr)
        for tag in ("w:rPr", "w:ins", "w:del", "w:pPrChange"):
            for elem in ppr.findall(qn(tag)):
                ppr.remove(elem)
        new_p.append(ppr)
    else:
        ppr = etree.SubElement(new_p, qn("w:pPr"))

    # 标记段落符本身为新增，拒绝修订时不残留空行或空编号
    ppr_rpr = etree.SubElement(ppr, qn("w:rPr"))
    ppr_ins_id = str(next(id_counter))
    ppr_ins = etree.SubElement(ppr_rpr, qn("w:ins"))
    ppr_ins.set(qn("w:id"), ppr_ins_id)
    ppr_ins.set(qn("w:author"), author)
    ppr_ins.set(qn("w:date"), now)

    rpr_template = find_representative_rpr(target_p_elem)
    text_ins_id = str(next(id_counter))
    ins_node = make_ins_node(text, author, text_ins_id, now, rpr_template=rpr_template)
    new_p.append(ins_node)
    return new_p, [ppr_ins_id, text_ins_id]


def append_comment_elements(comments_root, comment_records):
    for record in comment_records:
        comment_elem = etree.SubElement(comments_root, qn("w:comment"))
        comment_elem.set(qn("w:id"), record["id"])
        comment_elem.set(qn("w:author"), record["author"])
        comment_elem.set(qn("w:date"), record["date"])
        lines = str(record["text"]).splitlines() or [""]
        for line in lines:
            p = etree.SubElement(comment_elem, qn("w:p"))
            r = etree.SubElement(p, qn("w:r"))
            rpr = etree.SubElement(r, qn("w:rPr"))
            rfonts = etree.SubElement(rpr, qn("w:rFonts"))
            rfonts.set(qn("w:ascii"), "Microsoft YaHei")
            rfonts.set(qn("w:eastAsia"), "Microsoft YaHei")
            rfonts.set(qn("w:hAnsi"), "Microsoft YaHei")
            sz = etree.SubElement(rpr, qn("w:sz"))
            sz.set(qn("w:val"), "18")
            t = etree.SubElement(r, qn("w:t"))
            t.text = line
            t.set(XML_SPACE, "preserve")


def merge_comments_xml(existing_data, comment_records, remove_comment_ids=None, clear_existing=False):
    if existing_data and not clear_existing:
        root = etree.fromstring(existing_data)
    else:
        root = etree.Element(qn("w:comments"), nsmap={"w": WORD_NS})
    if remove_comment_ids and not clear_existing:
        remove_set = {str(cid) for cid in remove_comment_ids}
        for c_elem in list(root.xpath("./w:comment", namespaces=NS_W)):
            if str(c_elem.get(qn("w:id"), "")) in remove_set:
                root.remove(c_elem)
    if comment_records:
        append_comment_elements(root, comment_records)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def ensure_comments_relationship(data):
    root = etree.fromstring(data)
    if any(item.get("Type") == COMMENTS_REL_TYPE for item in root):
        return data
    used_ids = {str(item.get("Id") or "") for item in root}
    rel_id = "rIdContractComments"
    idx = 1
    while rel_id in used_ids:
        idx += 1
        rel_id = f"rIdContractComments{idx}"
    rel = etree.SubElement(root, f"{{{REL_NS}}}Relationship")
    rel.set("Id", rel_id)
    rel.set("Type", COMMENTS_REL_TYPE)
    rel.set("Target", "comments.xml")
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def ensure_comments_content_type(data):
    root = etree.fromstring(data)
    if any(item.get("PartName") == "/word/comments.xml" for item in root):
        return data
    override = etree.SubElement(root, f"{{{CONTENT_TYPE_NS}}}Override")
    override.set("PartName", "/word/comments.xml")
    override.set("ContentType", COMMENTS_CONTENT_TYPE)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def inject_comments_into_docx(docx_path, comment_records, remove_comment_ids=None, clear_existing=False):
    if not comment_records and not remove_comment_ids and not clear_existing:
        return
    temp_path = f"{docx_path}.tmp"
    try:
        with zipfile.ZipFile(docx_path, "r") as src:
            entries = set(src.namelist())
            existing = src.read("word/comments.xml") if "word/comments.xml" in entries else None
            if not comment_records and existing is None:
                return
            merged = merge_comments_xml(
                existing,
                comment_records,
                remove_comment_ids=remove_comment_ids,
                clear_existing=clear_existing,
            )
            with zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as dst:
                for info in src.infolist():
                    data = src.read(info.filename)
                    if info.filename == "word/_rels/document.xml.rels" and comment_records:
                        data = ensure_comments_relationship(data)
                    elif info.filename == "[Content_Types].xml" and comment_records:
                        data = ensure_comments_content_type(data)
                    elif info.filename == "word/comments.xml":
                        data = merged
                    dst.writestr(info, data)
                if "word/comments.xml" not in entries and comment_records:
                    dst.writestr("word/comments.xml", merged)
        os.replace(temp_path, docx_path)
    finally:
        if os.path.exists(temp_path):
            os.remove(temp_path)


_PPR_BEFORE_WIDOW_CONTROL = {
    qn("w:pStyle"), qn("w:keepNext"), qn("w:keepLines"),
    qn("w:pageBreakBefore"), qn("w:framePr"),
}
_PPR_BEFORE_WORD_WRAP = _PPR_BEFORE_WIDOW_CONTROL | {
    qn("w:widowControl"), qn("w:numPr"), qn("w:suppressLineNumbers"),
    qn("w:pBdr"), qn("w:shd"), qn("w:tabs"),
    qn("w:suppressAutoHyphens"), qn("w:kinsoku"),
}


def _set_ppr_flag_zero(ppr, tag, before_tags):
    """按 OOXML w:pPr schema 顺序写入或更新开关属性为 0，避免追加到 rPr/sectPr 后方触发 Word 损坏提示。"""
    elem = ppr.find(qn(tag))
    if elem is None:
        elem = etree.Element(qn(tag))
        insert_idx = 0
        for child in ppr:
            if child.tag in before_tags:
                insert_idx += 1
            else:
                break
        ppr.insert(insert_idx, elem)
    elem.set(qn("w:val"), "0")


def apply_document_layout_options(doc):
    """关闭孤行控制、开启允许西文在单词中间换行、开启为尾部空格添加下划线（保留原合同页边距）。"""
    settings_elem = getattr(getattr(doc, "settings", None), "element", None)
    if settings_elem is not None:
        compat = settings_elem.find(qn("w:compat"))
        if compat is None:
            compat = etree.SubElement(settings_elem, qn("w:compat"))
        if compat.find(qn("w:ulTrailSpace")) is None:
            etree.SubElement(compat, qn("w:ulTrailSpace"))

    body = getattr(getattr(doc, "element", None), "body", None)
    if body is None:
        return
    for p_elem in xpath_w(body, ".//w:p"):
        ppr = p_elem.find(qn("w:pPr"))
        if ppr is None:
            ppr = etree.Element(qn("w:pPr"))
            p_elem.insert(0, ppr)
        _set_ppr_flag_zero(ppr, "w:widowControl", _PPR_BEFORE_WIDOW_CONTROL)
        _set_ppr_flag_zero(ppr, "w:wordWrap", _PPR_BEFORE_WORD_WRAP)


def set_track_revisions_mode(doc, enabled=True):
    """在 word/settings.xml 中开启或关闭 Word/WPS 修订模式开关（w:trackRevisions）。"""
    settings_elem = getattr(getattr(doc, "settings", None), "element", None)
    if settings_elem is None:
        return
    existing = settings_elem.findall(qn("w:trackRevisions"))
    if enabled:
        if not existing:
            settings_elem.insert(0, etree.Element(qn("w:trackRevisions")))
    else:
        for elem in existing:
            settings_elem.remove(elem)


def safe_remove_paragraph(p_elem):
    """移除段落；若位于表格单元格且是单元格最后一个段落，则按OOXML规范清空保留空段。"""
    parent = p_elem.getparent()
    if parent is None:
        return
    if parent.tag == qn("w:tc") and len(parent.findall(qn("w:p"))) <= 1:
        for child in list(p_elem):
            if child.tag != qn("w:pPr"):
                p_elem.remove(child)
        return
    parent.remove(p_elem)


def simulate_revisions_in_element(root_elem, mode="accept", target_rev_ids=None):
    """统一模拟接受或拒绝修订（供apply --accept-existing与verify复用）。target_rev_ids为None时处理全部，否则仅处理指定ID集合。"""
    def matches(elem):
        if target_rev_ids is None:
            return True
        return elem.get(qn("w:id"), "") in target_rev_ids

    if mode == "accept":
        # 1. 先处理段落符删除标记
        for p_del in list(xpath_w(root_elem, ".//w:p/w:pPr/w:rPr/w:del")):
            if not matches(p_del):
                continue
            rpr = p_del.getparent()
            ppr = rpr.getparent() if rpr is not None else None
            p_elem = ppr.getparent() if ppr is not None else None
            if rpr is not None:
                rpr.remove(p_del)
            if p_elem is not None:
                # 先移除段内命中的内容删除
                for d in list(xpath_w(p_elem, ".//w:del")):
                    if matches(d) and d.getparent() is not None:
                        d.getparent().remove(d)
                if not get_paragraph_accepted_text(p_elem).strip():
                    safe_remove_paragraph(p_elem)

        # 2. 移除所有命中的内容w:del
        for del_elem in list(xpath_w(root_elem, ".//w:del")):
            if not matches(del_elem):
                continue
            parent = del_elem.getparent()
            if parent is not None:
                parent.remove(del_elem)

        # 3. 自底向上解包命中的w:ins
        while True:
            ins_list = [e for e in xpath_w(root_elem, ".//w:ins") if matches(e)]
            if not ins_list:
                break
            for ins_elem in reversed(ins_list):
                parent = ins_elem.getparent()
                if parent is None:
                    continue
                if parent.tag == qn("w:rPr") and parent.getparent() is not None and parent.getparent().tag == qn("w:pPr"):
                    parent.remove(ins_elem)
                    continue
                pos = list(parent).index(ins_elem)
                for child in list(ins_elem):
                    ins_elem.remove(child)
                    parent.insert(pos, child)
                    pos += 1
                parent.remove(ins_elem)
    else:
        # Reject（拒绝修订）
        # 1. 段落符为本轮新增的整段直接移除
        for p_ins in list(xpath_w(root_elem, ".//w:p/w:pPr/w:rPr/w:ins")):
            if not matches(p_ins):
                continue
            rpr = p_ins.getparent()
            ppr = rpr.getparent() if rpr is not None else None
            p_elem = ppr.getparent() if ppr is not None else None
            if p_elem is not None:
                safe_remove_paragraph(p_elem)

        # 2. 移除命中的内容w:ins
        for ins_elem in list(xpath_w(root_elem, ".//w:ins")):
            if not matches(ins_elem):
                continue
            parent = ins_elem.getparent()
            if parent is not None:
                parent.remove(ins_elem)

        # 3. 恢复命中的w:del（将w:delText转回w:t并解包）
        while True:
            del_list = [e for e in xpath_w(root_elem, ".//w:del") if matches(e)]
            if not del_list:
                break
            for del_elem in reversed(del_list):
                parent = del_elem.getparent()
                if parent is None:
                    continue
                if parent.tag == qn("w:rPr") and parent.getparent() is not None and parent.getparent().tag == qn("w:pPr"):
                    parent.remove(del_elem)
                    continue
                for dt in xpath_w(del_elem, ".//w:delText"):
                    dt.tag = qn("w:t")
                    dt.set(XML_SPACE, "preserve")
                pos = list(parent).index(del_elem)
                for child in list(del_elem):
                    del_elem.remove(child)
                    parent.insert(pos, child)
                    pos += 1
                parent.remove(del_elem)


def strip_comments_in_element(doc_root, target_comment_ids=None):
    def matches(elem):
        if target_comment_ids is None:
            return True
        return elem.get(qn("w:id"), "") in target_comment_ids

    for tag in ("w:commentRangeStart", "w:commentRangeEnd"):
        for elem in list(xpath_w(doc_root, f".//{tag}")):
            if matches(elem) and elem.getparent() is not None:
                elem.getparent().remove(elem)
    for ref in list(xpath_w(doc_root, ".//w:commentReference")):
        if not matches(ref):
            continue
        run = ref.getparent()
        if run is not None and run.tag == qn("w:r"):
            run_parent = run.getparent()
            if run_parent is not None:
                run_parent.remove(run)


def extract_command(args):
    source_path = Path(args.input).resolve()
    if not source_path.is_file():
        raise RedlineError("input_failed", f"合同文件不存在: {source_path}")
    if source_path.suffix.lower() != ".docx":
        raise RedlineError("input_failed", "仅支持 .docx 格式，请先将 .doc 或 PDF 转为 .docx 后再审查")

    doc = _open_docx(source_path)
    auto_num_styles = collect_auto_num_style_ids(doc)
    raw_nodes = iter_document_nodes(doc)
    node_entries = []
    formatted_lines = []
    rule_issues = []
    has_existing_tc = False
    auto_num_count = 0

    for node_id, para, in_table in raw_nodes:
        accepted_text = get_paragraph_accepted_text(para._p)
        node_tc = paragraph_has_track_changes(para._p)
        has_auto_num = paragraph_has_auto_num(para._p, auto_num_styles)
        clause_no = extract_clause_number(accepted_text)
        if node_tc:
            has_existing_tc = True
        if has_auto_num:
            auto_num_count += 1
        node_entries.append({
            "node_id": node_id,
            "inTable": in_table,
            "hasTrackChanges": node_tc,
            "hasAutoNum": has_auto_num,
            "clauseNo": clause_no,
            "text": accepted_text,
        })
        display_text = accepted_text if accepted_text.strip() else "（空行）"
        tags = []
        if node_tc:
            tags.append("已有修订")
        if has_auto_num:
            tags.append("自动编号")
        tag_str = f"[{'/'.join(tags)}]" if tags else ""
        formatted_lines.append(f"[{node_id}]{tag_str} {display_text}")
        rule_issues.extend(collect_node_rule_issues(node_id, accepted_text))

    numbering_issues, cross_refs, broken_refs = analyze_numbering_and_references(node_entries)
    rule_issues.extend(numbering_issues)
    rule_issues.extend(broken_refs)

    doc_sha256 = calculate_doc_sha256(node_entries)
    resolved_author = resolve_author(args.author)
    existing_comments, existing_rev_summary, coverage = inspect_docx_metadata(str(source_path))

    context = {
        "version": 2,
        "status": "ok",
        "sourcePath": str(source_path),
        "sourceName": source_path.name,
        "docSha256": doc_sha256,
        "resolvedAuthor": resolved_author,
        "hasExistingTrackChanges": has_existing_tc,
        "existingRevisionSummary": existing_rev_summary,
        "existingCommentCount": len(existing_comments),
        "existingComments": existing_comments,
        "autoNumParagraphCount": auto_num_count,
        "coverage": coverage,
        "nodeCount": len(node_entries),
        "tableNodeCount": sum(1 for n in node_entries if n["inTable"]),
        "crossReferences": cross_refs,
        "nodes": node_entries,
        "formattedText": "\n".join(formatted_lines),
        "ruleIssues": rule_issues,
    }
    output_path = resolve_output_path(args.output, [source_path], allow_overwrite=True)
    write_json(output_path, context)
    return {
        "status": "ok",
        "output": str(output_path),
        "docSha256": doc_sha256,
        "resolvedAuthor": resolved_author,
        "nodeCount": len(node_entries),
        "tableNodeCount": context["tableNodeCount"],
        "autoNumParagraphCount": auto_num_count,
        "hasExistingTrackChanges": has_existing_tc,
        "existingCommentCount": len(existing_comments),
        "coverageWarnings": coverage["warnings"],
        "ruleIssueCount": len(rule_issues),
    }


def apply_command(args):
    source_path = Path(args.source).resolve()
    plan_path = Path(args.plan).resolve()
    if not source_path.is_file():
        raise RedlineError("input_failed", f"原合同不存在: {source_path}")
    if source_path.suffix.lower() != ".docx":
        raise RedlineError("input_failed", "原合同必须是 .docx 文件")

    plan = read_json(plan_path)
    if not isinstance(plan, dict):
        raise RedlineError("input_failed", "plan 必须是 JSON 对象")

    context_sha = None
    if args.context:
        ctx = read_json(args.context)
        context_sha = str(ctx.get("docSha256") or "").strip()

    expected_sha = str(plan.get("docSha256") or context_sha or "").strip()
    if not expected_sha:
        raise RedlineError("input_failed", "缺少 docSha256 文档指纹，请在 plan 中写入或通过 --context 传入 extract 结果")

    protected = [source_path, plan_path] + ([args.context] if args.context else [])
    raw_output = args.output if args.output else build_default_revised_output(source_path)
    output_path = resolve_output_path(raw_output, protected, allow_overwrite=args.overwrite)
    if output_path.suffix.lower() != ".docx":
        raise RedlineError("input_failed", "输出文件必须使用 .docx 后缀")

    doc = _open_docx(source_path)
    auto_num_styles = collect_auto_num_style_ids(doc)
    raw_nodes = iter_document_nodes(doc)
    node_map = {node_id: para for node_id, para, _ in raw_nodes}
    current_entries = [
        {
            "node_id": node_id,
            "inTable": in_table,
            "hasAutoNum": paragraph_has_auto_num(para._p, auto_num_styles),
            "clauseNo": extract_clause_number(get_paragraph_accepted_text(para._p)),
            "text": get_paragraph_accepted_text(para._p),
        }
        for node_id, para, in_table in raw_nodes
    ]
    initial_meta_map = {item["node_id"]: item for item in current_entries}
    current_sha = calculate_doc_sha256(current_entries)
    if current_sha != expected_sha:
        raise RedlineError("hash_mismatch", "原合同内容与提取上下文不一致（文件可能已被修改或替换），请重新执行 extract")

    if args.accept_existing:
        simulate_revisions_in_element(doc.element.body, mode="accept", target_rev_ids=None)

    revisions = plan.get("revisions", [])
    if not isinstance(revisions, list):
        raise RedlineError("input_failed", "plan.revisions 必须是数组")

    author = resolve_author(args.author or plan.get("author"))
    write_mode = str(getattr(args, "write_mode", None) or plan.get("write_mode") or "revision_comment").strip()
    if write_mode not in ("revision_comment", "revision_only", "comment_only"):
        raise RedlineError("input_failed", f"不支持的 write_mode: {write_mode}")

    if not revisions:
        shutil.copy2(source_path, output_path)
        report_data = {
            "status": "ok",
            "sourcePath": str(source_path),
            "outputPath": str(output_path),
            "sourceSha256": current_sha,
            "author": author,
            "writeMode": write_mode,
            "acceptExisting": bool(args.accept_existing),
            "clearedExistingComments": False,
            "removedCommentIds": [],
            "hasExistingMarkupMutation": False,
            "total": 0,
            "applied": 0,
            "skipped": 0,
            "failed": 0,
            "appliedItems": [],
            "failedItems": [],
        }
        if args.report:
            write_json(args.report, report_data)
        return {
            "status": report_data["status"],
            "output": str(output_path),
            "report": str(Path(args.report).resolve()) if args.report else "",
            "author": author,
            "writeMode": write_mode,
            "total": 0,
            "applied": 0,
            "skipped": 0,
            "failed": 0,
            "failedItems": [],
        }

    now = current_iso_time()
    id_counter = create_docx_id_counter(str(source_path))
    comment_records = []
    removed_comment_ids = set()
    cleared_existing_comments = False
    has_existing_markup_mutation = False
    skipped_count = 0
    applied_items = []
    failed_items = []

    markup_ops = []
    inline_groups = {}
    delete_para_ops = []
    structural_ops = []

    def format_comment_text(raw_comment):
        return str(raw_comment or "").strip()

    def build_comment_only_text(op_type, comment_text, new_text):
        base = format_comment_text(comment_text)
        nt = str(new_text or "").strip()
        if op_type == "replace":
            suggestion = f"建议修改为：“{nt}”" if nt else ""
        elif op_type in ("insert_after", "insert_before"):
            pos = "段后补充" if op_type == "insert_after" else "段前补充"
            suggestion = f"建议{pos}：“{nt}”" if nt else ""
        elif op_type in ("delete", "delete_paragraph"):
            suggestion = "建议删除该内容。"
        else:
            suggestion = ""
        if base and suggestion:
            return base if nt and nt in base else f"{base}\n{suggestion}"
        return base or suggestion

    for idx, rev in enumerate(revisions):
        if not isinstance(rev, dict):
            failed_items.append({"index": idx, "reason": "修订项不是JSON对象"})
            continue
        op_type = str(rev.get("type") or "").strip()
        node_id = str(rev.get("node_id") or "").strip()
        if op_type in ("delete_comment", "reject_revision", "accept_revision"):
            if node_id.upper() == "ALL":
                markup_ops.append((idx, {**rev, "node_id": "ALL"}))
            elif node_id in node_map:
                markup_ops.append((idx, rev))
            else:
                failed_items.append({"index": idx, "node_id": node_id, "reason": f"未找到段落节点: {node_id}"})
            continue
        if op_type not in ("replace", "delete", "comment", "insert_after", "insert_before", "delete_paragraph"):
            failed_items.append({"index": idx, "node_id": node_id, "reason": f"不支持的修订类型: {op_type}"})
            continue
        if node_id not in node_map:
            failed_items.append({"index": idx, "node_id": node_id, "reason": f"未找到段落节点: {node_id}"})
            continue
        if write_mode == "revision_only" and op_type == "comment":
            skipped_count += 1
            continue
        if write_mode == "comment_only" and op_type != "comment":
            converted = dict(rev)
            converted["type"] = "comment"
            converted["comment"] = build_comment_only_text(
                op_type,
                rev.get("comment") or rev.get("reason") or "",
                rev.get("new_text") or "",
            )
            converted["new_text"] = ""
            # 段落级操作转仅批注时挂整段批注，避免锚点多处命中或与段内局部批注产生区间重叠
            if op_type in ("insert_after", "insert_before", "delete_paragraph"):
                converted["search_text"] = ""
                converted.pop("start", None)
                converted.pop("end", None)
            inline_groups.setdefault(node_id, []).append((idx, converted))
            continue
        if op_type in ("replace", "delete", "comment"):
            inline_groups.setdefault(node_id, []).append((idx, rev))
        elif op_type == "delete_paragraph":
            delete_para_ops.append((idx, rev))
        else:
            structural_ops.append((idx, rev))

    # 0. 先执行已有批注/修订操作（delete_comment / reject_revision / accept_revision）
    for idx, rev in markup_ops:
        op_type = rev["type"]
        node_id = rev["node_id"]
        target_elem = doc.element.body if node_id == "ALL" else node_map[node_id]._p
        comment_text = format_comment_text(rev.get("comment") or rev.get("reason") or "")
        if op_type == "delete_comment":
            hit_cids = {
                str(e.get(qn("w:id"), ""))
                for e in xpath_w(target_elem, ".//w:commentRangeStart | .//w:commentRangeEnd | .//w:commentReference")
                if e.get(qn("w:id"))
            }
            if node_id == "ALL":
                cleared_existing_comments = True
            if hit_cids:
                strip_comments_in_element(doc.element.body, target_comment_ids=hit_cids)
                removed_comment_ids.update(hit_cids)
            applied_items.append({
                "index": idx,
                "review_id": rev.get("review_id") or "",
                "type": op_type,
                "node_id": node_id,
                "clauseNo": "",
                "original": "",
                "new_text": "",
                "comment": comment_text,
                "rev_ids": [],
                "comment_ids": [],
                "removed_comment_ids": sorted(hit_cids),
                "hasAutoNum": False,
            })
        else:
            sim_mode = "reject" if op_type == "reject_revision" else "accept"
            if node_id == "ALL":
                hit_rids = {
                    str(e.get(qn("w:id"), ""))
                    for e in xpath_w(doc.element.body, ".//w:ins | .//w:del")
                    if e.get(qn("w:id"))
                }
                if hit_rids:
                    simulate_revisions_in_element(doc.element.body, mode=sim_mode, target_rev_ids=None)
                    has_existing_markup_mutation = True
            else:
                hit_rids = {
                    str(e.get(qn("w:id"), ""))
                    for e in xpath_w(target_elem, ".//w:ins | .//w:del")
                    if e.get(qn("w:id"))
                }
                if hit_rids:
                    simulate_revisions_in_element(target_elem, mode=sim_mode, target_rev_ids=hit_rids)
                    has_existing_markup_mutation = True
            applied_items.append({
                "index": idx,
                "review_id": rev.get("review_id") or "",
                "type": op_type,
                "node_id": node_id,
                "clauseNo": "",
                "original": "",
                "new_text": "",
                "comment": comment_text,
                "rev_ids": [],
                "comment_ids": [],
                "affected_rev_ids": sorted(hit_rids),
                "hasAutoNum": False,
            })

    # 冲突保护：同一段落不能同时delete_paragraph又做段内编辑
    delete_para_node_ids = {rev["node_id"] for _, rev in delete_para_ops}
    for node_id in list(inline_groups.keys()):
        if node_id in delete_para_node_ids:
            for idx, rev in inline_groups.pop(node_id):
                failed_items.append({
                    "index": idx,
                    "node_id": node_id,
                    "type": rev["type"],
                    "reason": "该段落已安排delete_paragraph整段删除，不可同时执行段内编辑",
                })

    # 1. 段内修改与批注
    for node_id, items in inline_groups.items():
        para = node_map[node_id]
        if para._p.getparent() is None:
            for idx, rev in items:
                failed_items.append({
                    "index": idx,
                    "node_id": node_id,
                    "type": rev["type"],
                    "reason": "该段落已被本轮前置修订操作移除，无法继续编辑",
                })
            continue
        full_text = get_paragraph_accepted_text(para._p)
        meta = initial_meta_map[node_id]
        resolved_spans = []

        for idx, rev in items:
            op_type = rev["type"]
            search_text = str(rev.get("search_text") or "")
            new_text = str(rev.get("new_text") or "")
            comment_text = "" if write_mode == "revision_only" else format_comment_text(rev.get("comment") or rev.get("reason") or "")
            occurrence = rev.get("occurrence")
            start_arg = rev.get("start")
            end_arg = rev.get("end")

            if op_type == "replace" and (not (search_text or (start_arg is not None and end_arg is not None)) or not new_text):
                failed_items.append({"index": idx, "node_id": node_id, "reason": "replace必须提供search_text(或start/end)和new_text"})
                continue
            if op_type == "delete" and not (search_text or (start_arg is not None and end_arg is not None)):
                failed_items.append({"index": idx, "node_id": node_id, "reason": "delete必须提供search_text(或start/end)"})
                continue
            if op_type == "comment" and not comment_text:
                failed_items.append({"index": idx, "node_id": node_id, "reason": "comment必须提供comment或reason"})
                continue

            if op_type == "comment" and not search_text and start_arg is None:
                cid = attach_paragraph_comment(para._p, comment_text, author, comment_records, id_counter, now)
                applied_items.append({
                    "index": idx,
                    "review_id": rev.get("review_id") or "",
                    "type": "comment",
                    "node_id": node_id,
                    "clauseNo": meta["clauseNo"]["raw"] if meta["clauseNo"] else "",
                    "original": full_text,
                    "new_text": "",
                    "comment": comment_text,
                    "rev_ids": [],
                    "comment_ids": [cid] if cid else [],
                    "hasAutoNum": meta["hasAutoNum"],
                })
                continue

            span, err = find_target_span(full_text, search_text, occurrence=occurrence, start=start_arg, end=end_arg)
            if err:
                failed_items.append({
                    "index": idx,
                    "node_id": node_id,
                    "type": op_type,
                    "search_text": search_text,
                    "reason": err,
                    "current_text": full_text,
                })
                continue
            actual_original = full_text[span[0]:span[1]]
            resolved_spans.append((span[0], span[1], idx, rev, op_type, actual_original, new_text, comment_text))

        # 重叠检测
        resolved_spans.sort(key=lambda x: (x[0], x[1], x[2]))
        non_overlapping = []
        last_end = -1
        for item in resolved_spans:
            s_pos, e_pos, idx, rev, op_type, actual_original, _, _ = item
            if s_pos < last_end:
                failed_items.append({
                    "index": idx,
                    "node_id": node_id,
                    "type": op_type,
                    "search_text": actual_original,
                    "reason": "与同段落另一修订区间重叠，请合并为单条修订",
                })
                continue
            non_overlapping.append(item)
            last_end = e_pos

        # 倒序执行段内操作
        for s_pos, e_pos, idx, rev, op_type, actual_original, new_text, comment_text in reversed(non_overlapping):
            # 若delete恰好覆盖整段全部有效内容且该段仅此一条修改，自动按整段删除标记段落符
            is_full_para_delete = (
                op_type == "delete"
                and len(non_overlapping) == 1
                and s_pos == 0
                and e_pos == len(full_text)
                and full_text.strip()
            )
            if is_full_para_delete:
                ok, err, r_ids, c_ids = apply_delete_paragraph(
                    para._p, comment_text, author, comment_records, id_counter, now
                )
            else:
                ok, err, r_ids, c_ids = apply_inline_span_edit(
                    para._p, s_pos, e_pos, op_type, new_text, comment_text, author, comment_records, id_counter, now
                )
            if ok:
                applied_items.append({
                    "index": idx,
                    "review_id": rev.get("review_id") or "",
                    "type": "delete_paragraph" if is_full_para_delete else op_type,
                    "node_id": node_id,
                    "clauseNo": meta["clauseNo"]["raw"] if meta["clauseNo"] else "",
                    "start": s_pos,
                    "end": e_pos,
                    "original": actual_original,
                    "new_text": new_text if op_type == "replace" else "",
                    "comment": comment_text,
                    "rev_ids": r_ids,
                    "comment_ids": c_ids,
                    "hasAutoNum": meta["hasAutoNum"],
                    "mutatedSameAuthorIns": (err == "mutated_same_author_ins"),
                })
            else:
                failed_items.append({
                    "index": idx,
                    "node_id": node_id,
                    "type": op_type,
                    "search_text": actual_original,
                    "reason": err,
                    "current_text": full_text,
                })

    # 2. 显式整段删除
    for idx, rev in delete_para_ops:
        node_id = rev["node_id"]
        para = node_map[node_id]
        if para._p.getparent() is None:
            failed_items.append({
                "index": idx,
                "node_id": node_id,
                "type": "delete_paragraph",
                "reason": "该段落已被本轮前置修订操作移除，无法执行整段删除",
            })
            continue
        meta = initial_meta_map[node_id]
        anchor_text = str(rev.get("search_text") or "")
        if anchor_text and anchor_text not in meta["text"]:
            failed_items.append({
                "index": idx,
                "node_id": node_id,
                "type": "delete_paragraph",
                "reason": "delete_paragraph锚点search_text与原段不匹配",
                "current_text": meta["text"],
            })
            continue
        comment_text = "" if write_mode == "revision_only" else format_comment_text(rev.get("comment") or rev.get("reason") or "")
        ok, err, r_ids, c_ids = apply_delete_paragraph(
            para._p, comment_text, author, comment_records, id_counter, now
        )
        if ok:
            applied_items.append({
                "index": idx,
                "review_id": rev.get("review_id") or "",
                "type": "delete_paragraph",
                "node_id": node_id,
                "clauseNo": meta["clauseNo"]["raw"] if meta["clauseNo"] else "",
                "original": meta["text"],
                "new_text": "",
                "comment": comment_text,
                "rev_ids": r_ids,
                "comment_ids": c_ids,
                "hasAutoNum": meta["hasAutoNum"],
            })
        else:
            failed_items.append({
                "index": idx,
                "node_id": node_id,
                "type": "delete_paragraph",
                "reason": err,
            })

    # 3. 段落级新增（insert_after / insert_before）
    insert_after_cursors = {}
    for idx, rev in structural_ops:
        op_type = rev["type"]
        node_id = rev["node_id"]
        meta = initial_meta_map[node_id]
        new_text = str(rev.get("new_text") or "")
        comment_text = "" if write_mode == "revision_only" else format_comment_text(rev.get("comment") or rev.get("reason") or "")
        anchor_text = str(rev.get("search_text") or "")
        if not new_text.strip():
            failed_items.append({"index": idx, "node_id": node_id, "reason": f"{op_type}必须提供new_text"})
            continue

        target_para = node_map[node_id]
        target_p = target_para._p
        if anchor_text and anchor_text not in meta["text"] and anchor_text not in get_paragraph_accepted_text(target_p):
            failed_items.append({
                "index": idx,
                "node_id": node_id,
                "type": op_type,
                "reason": "锚点search_text与目标段落不匹配",
                "current_text": meta["text"],
            })
            continue

        parent = target_p.getparent()
        if parent is None:
            failed_items.append({"index": idx, "node_id": node_id, "reason": "目标段落父容器异常"})
            continue

        lines = [line.strip() for line in new_text.splitlines() if line.strip()]
        op_rev_ids = []
        op_comment_ids = []

        anchor_elem = insert_after_cursors.get(node_id, target_p) if op_type == "insert_after" else target_p
        insert_pos = list(parent).index(anchor_elem) + (1 if op_type == "insert_after" else 0)
        last_inserted = anchor_elem
        for line_i, line_text in enumerate(lines):
            new_p, line_rev_ids = create_inserted_paragraph(target_p, line_text, author, id_counter, now)
            op_rev_ids.extend(line_rev_ids)
            if line_i == 0 and comment_text:
                cid = attach_paragraph_comment(new_p, comment_text, author, comment_records, id_counter, now)
                if cid:
                    op_comment_ids.append(cid)
            parent.insert(insert_pos, new_p)
            insert_pos += 1
            last_inserted = new_p
        if op_type == "insert_after":
            insert_after_cursors[node_id] = last_inserted

        applied_items.append({
            "index": idx,
            "review_id": rev.get("review_id") or "",
            "type": op_type,
            "node_id": node_id,
            "clauseNo": meta["clauseNo"]["raw"] if meta["clauseNo"] else "",
            "original": "",
            "new_text": "\n".join(lines),
            "comment": comment_text,
            "rev_ids": op_rev_ids,
            "comment_ids": op_comment_ids,
            "hasAutoNum": meta["hasAutoNum"],
        })

    if applied_items:
        apply_document_layout_options(doc)
    set_track_revisions_mode(doc, enabled=True)
    doc.save(str(output_path))
    inject_comments_into_docx(
        str(output_path),
        comment_records,
        remove_comment_ids=removed_comment_ids,
        clear_existing=cleared_existing_comments,
    )

    applied_items.sort(key=lambda x: x["index"])
    report_data = {
        "status": "ok" if not failed_items else "partial",
        "sourcePath": str(source_path),
        "outputPath": str(output_path),
        "sourceSha256": current_sha,
        "author": author,
        "writeMode": write_mode,
        "acceptExisting": bool(args.accept_existing),
        "clearedExistingComments": cleared_existing_comments,
        "removedCommentIds": sorted(removed_comment_ids),
        "hasExistingMarkupMutation": has_existing_markup_mutation,
        "total": len(revisions),
        "applied": len(applied_items),
        "skipped": skipped_count,
        "failed": len(failed_items),
        "appliedItems": applied_items,
        "failedItems": failed_items,
    }
    if args.report:
        write_json(args.report, report_data)

    return {
        "status": report_data["status"],
        "output": str(output_path),
        "report": str(Path(args.report).resolve()) if args.report else "",
        "author": author,
        "writeMode": write_mode,
        "total": report_data["total"],
        "applied": report_data["applied"],
        "skipped": report_data["skipped"],
        "failed": report_data["failed"],
        "failedItems": failed_items,
    }


def verify_command(args):
    """独立复读磁盘上的成品.docx，逐项对账、验证OOXML配对、模拟只接受本轮与只拒绝本轮修订。"""
    source_path = Path(args.source).resolve()
    revised_path = Path(args.revised).resolve()
    report_path = Path(args.report).resolve()
    if not source_path.is_file() or not revised_path.is_file():
        raise RedlineError("input_failed", "原文件或修订成品文件不存在")

    report = read_json(report_path)
    applied_items = report.get("appliedItems", [])
    accept_existing = bool(report.get("acceptExisting", False))
    cleared_existing_comments = bool(report.get("clearedExistingComments", False))
    removed_comment_ids = {str(cid) for cid in (report.get("removedCommentIds") or [])}
    has_existing_markup_mutation = bool(report.get("hasExistingMarkupMutation", False))

    errors = []
    warnings = []

    # 1. 读取原件基线
    src_doc = _open_docx(source_path)
    src_nodes = [
        {"node_id": nid, "text": get_paragraph_accepted_text(p._p)}
        for nid, p, _ in iter_document_nodes(src_doc)
    ]
    src_sha = calculate_doc_sha256(src_nodes)
    src_comments, src_rev_summary, _ = inspect_docx_metadata(str(source_path))
    src_comment_ids = {c["id"] for c in src_comments}

    # 2. 校验成品 OOXML 结构完整性（批注配对、修订ID存在性、无孤儿批注、修订模式开关）
    with zipfile.ZipFile(str(revised_path), "r") as archive:
        names = set(archive.namelist())
        doc_root = etree.fromstring(archive.read("word/document.xml"))
        comments_root = etree.fromstring(archive.read("word/comments.xml")) if "word/comments.xml" in names else None
        settings_root = etree.fromstring(archive.read("word/settings.xml")) if "word/settings.xml" in names else None

    track_revisions_enabled = bool(
        settings_root is not None and settings_root.xpath(".//w:trackRevisions", namespaces=NS_W)
    )

    c_starts = {e.get(qn("w:id"), "") for e in doc_root.xpath(".//w:commentRangeStart", namespaces=NS_W)}
    c_ends = {e.get(qn("w:id"), "") for e in doc_root.xpath(".//w:commentRangeEnd", namespaces=NS_W)}
    c_refs = {e.get(qn("w:id"), "") for e in doc_root.xpath(".//w:commentReference", namespaces=NS_W)}
    c_defs = {}
    if comments_root is not None:
        for c_elem in comments_root.xpath("//w:comment", namespaces=NS_W):
            cid = c_elem.get(qn("w:id"), "")
            c_defs[cid] = "".join(c_elem.xpath(".//w:t/text()", namespaces=NS_W))

    if c_starts != c_ends:
        errors.append(f"commentRangeStart与commentRangeEnd不配对: diff={sorted(c_starts ^ c_ends)}")
    if c_refs - set(c_defs.keys()):
        errors.append(f"正文引用了comments.xml中不存在的批注ID: {sorted(c_refs - set(c_defs.keys()))}")
    if set(c_defs.keys()) - c_refs:
        errors.append(f"comments.xml存在未在正文引用的孤儿批注ID: {sorted(set(c_defs.keys()) - c_refs)}")

    present_rev_ids = {e.get(qn("w:id"), "") for e in doc_root.xpath(".//w:ins | .//w:del", namespaces=NS_W)}

    round_rev_ids = set()
    round_comment_ids = set()
    auto_num_touched = []

    for item in applied_items:
        for rid in item.get("rev_ids", []):
            round_rev_ids.add(str(rid))
            if str(rid) not in present_rev_ids:
                errors.append(f"动作#{item['index']}({item['node_id']})记录的修订ID {rid} 未在成品XML中找到")
        for cid in item.get("comment_ids", []):
            round_comment_ids.add(str(cid))
            if str(cid) not in c_defs:
                errors.append(f"动作#{item['index']}({item['node_id']})记录的批注ID {cid} 未在comments.xml中找到")
            else:
                expected_c = item.get("comment", "").replace("\r", "").replace("\n", "")
                actual_c = c_defs[str(cid)].replace("\r", "").replace("\n", "")
                if expected_c and expected_c != actual_c:
                    errors.append(f"动作#{item['index']}批注内容与计划不一致: cid={cid}")
        if item.get("hasAutoNum") and item.get("type") in ("insert_after", "insert_before", "delete_paragraph"):
            auto_num_touched.append(item["node_id"])

    if auto_num_touched:
        warnings.append(f"涉及自动编号段落的增删({', '.join(sorted(set(auto_num_touched)))})，请在WPS/Word中目视核对自动编号顺延结果")

    # 3. 模拟只拒绝本轮修订 + 移除本轮批注 -> 必须100%还原原件（未开启accept_existing且未主动改动既有修订时）
    has_same_author_inplace = any(item.get("mutatedSameAuthorIns") for item in applied_items)
    reject_restored = None
    if not accept_existing:
        rej_doc = _open_docx(revised_path)
        simulate_revisions_in_element(rej_doc.element.body, mode="reject", target_rev_ids=round_rev_ids)
        strip_comments_in_element(rej_doc.element.body, target_comment_ids=round_comment_ids)
        rej_nodes = [
            {"node_id": nid, "text": get_paragraph_accepted_text(p._p)}
            for nid, p, _ in iter_document_nodes(rej_doc)
        ]
        rej_sha = calculate_doc_sha256(rej_nodes)
        reject_restored = (rej_sha == src_sha)
        if not reject_restored:
            if has_existing_markup_mutation:
                warnings.append("本轮已主动撤销或接受原件既有修订，拒绝本轮新增修订后正文与原件不同属预期行为")
            elif has_same_author_inplace:
                warnings.append("本轮存在同作者对上轮新增修订的原地续改，拒绝本轮ID不会回退上轮原地改写的文本（属多轮续改预期行为）")
            else:
                errors.append("模拟拒绝本轮修订后无法100%还原原件正文或结构（存在误改或残留）")
        missing_old_comments = set() if cleared_existing_comments else (src_comment_ids - set(c_defs.keys()) - removed_comment_ids)
        if missing_old_comments:
            errors.append(f"原件既有批注丢失: {sorted(missing_old_comments)}")

        # 核对既有修订作者总数未被意外删除
        remaining_rev_summary = {}
        for rev_elem in xpath_w(rej_doc.element.body, ".//w:ins | .//w:del"):
            a = rev_elem.get(qn("w:author"), "") or "未知作者"
            remaining_rev_summary[a] = remaining_rev_summary.get(a, 0) + 1
        if not has_existing_markup_mutation:
            for old_author, old_cnt in src_rev_summary.items():
                if remaining_rev_summary.get(old_author, 0) < old_cnt:
                    warnings.append(f"既有修订作者“{old_author}”的修订节点数由{old_cnt}变为{remaining_rev_summary.get(old_author, 0)}（若本轮续改其修订内容属正常现象）")

    # 4. 模拟只接受本轮修订 -> 检查最终文本、条款编号连续性与交叉引用
    acc_doc = _open_docx(revised_path)
    simulate_revisions_in_element(acc_doc.element.body, mode="accept", target_rev_ids=round_rev_ids)
    acc_nodes = []
    acc_text_lines = []
    for nid, p, in_table in iter_document_nodes(acc_doc):
        txt = get_paragraph_accepted_text(p._p)
        acc_nodes.append({
            "node_id": nid,
            "inTable": in_table,
            "clauseNo": extract_clause_number(txt),
            "text": txt,
        })
        if txt.strip():
            acc_text_lines.append(f"[{nid}] {txt}")

    full_accepted_text = "\n".join(n["text"] for n in acc_nodes)
    for item in applied_items:
        op_type = item.get("type")
        if op_type in ("replace", "insert_after", "insert_before"):
            for line in str(item.get("new_text") or "").splitlines():
                line = line.strip()
                if line and line not in full_accepted_text:
                    errors.append(f"接受本轮修订后未找到动作#{item['index']}({item['node_id']})新增文本片段: {line[:30]}")

    numbering_issues, _, broken_refs = analyze_numbering_and_references(acc_nodes)
    for issue in numbering_issues:
        warnings.append(f"修订后{issue['category']}({issue['node_id']}): {issue['problem']}")
    for ref_issue in broken_refs:
        warnings.append(f"修订后{ref_issue['category']}({ref_issue['node_id']}): {ref_issue['problem']}")

    result = {
        "status": "ok" if not errors else "failed",
        "ok": len(errors) == 0,
        "revisedPath": str(revised_path),
        "trackRevisionsEnabled": track_revisions_enabled,
        "checkedActions": len(applied_items),
        "roundRevisionNodes": len(round_rev_ids),
        "roundComments": len(round_comment_ids),
        "rejectRestoredOriginal": reject_restored,
        "errors": errors,
        "warnings": warnings,
    }
    if args.accepted_out:
        out_p = Path(args.accepted_out).resolve()
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text("\n".join(acc_text_lines), encoding="utf-8")
        result["acceptedTextSnapshot"] = str(out_p)
    return result


def whoami_command(args):
    return {
        "status": "ok",
        "resolvedAuthor": resolve_author(args.author),
        "fallbackAuthor": DEFAULT_FALLBACK_AUTHOR,
    }


def build_parser():
    parser = argparse.ArgumentParser(description="国内民商事与和解协议合同审查 Word 原生修订与核对引擎")
    subparsers = parser.add_subparsers(dest="command", required=True)

    p_extract = subparsers.add_parser("extract", help="提取.docx正文与表格坐标、条款编号、覆盖盲区、既有批注与规则预检")
    p_extract.add_argument("--input", required=True, help="待审查合同 .docx 路径")
    p_extract.add_argument("--output", required=True, help="上下文 JSON 输出路径")
    p_extract.add_argument("--author", help="可选：显式指定修订作者名")
    p_extract.set_defaults(handler=extract_command)

    p_apply = subparsers.add_parser("apply", help="将审查修订计划以原生Word修订痕迹与批注写入原合同副本")
    p_apply.add_argument("--source", required=True, help="原合同 .docx 路径")
    p_apply.add_argument("--context", help="extract 生成的上下文 JSON 路径（用于文档指纹校验）")
    p_apply.add_argument("--plan", required=True, help="修订计划 JSON 路径")
    p_apply.add_argument("--output", help="可选：修订版 .docx 输出路径（默认同目录生成 原文件名（修订版）.docx）")
    p_apply.add_argument("--report", help="可选：输出内部逐项对账报告 JSON 路径（供 verify 复核）")
    p_apply.add_argument("--author", help="可选：显式指定修订与批注作者名")
    p_apply.add_argument(
        "--write-mode",
        choices=["revision_comment", "revision_only", "comment_only"],
        help="可选：写入模式（revision_comment=修订并批注，revision_only=仅修订不挂批注，comment_only=仅批注不动原文）",
    )
    p_apply.add_argument("--accept-existing", action="store_true", help="写入前先接受原文档已有修订痕迹")
    p_apply.add_argument("--overwrite", action="store_true", help="允许覆盖已存在的输出文件（绝不覆盖源文件）")
    p_apply.set_defaults(handler=apply_command)

    p_verify = subparsers.add_parser("verify", help="重新打开成品.docx，逐项对账并模拟只接受/只拒绝本轮修订")
    p_verify.add_argument("--source", required=True, help="原合同 .docx 路径")
    p_verify.add_argument("--revised", required=True, help="apply 生成的修订版 .docx 路径")
    p_verify.add_argument("--report", required=True, help="apply 生成的对账报告 JSON 路径")
    p_verify.add_argument("--accepted-out", help="可选：导出只接受本轮修订后的全文快照供AI复查逻辑冲突")
    p_verify.set_defaults(handler=verify_command)

    p_whoami = subparsers.add_parser("whoami", help="查看当前自动解析到的默认修订作者名")
    p_whoami.add_argument("--author", help="可选：显式传入作者名")
    p_whoami.set_defaults(handler=whoami_command)
    return parser


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8")
    parser = build_parser()
    args = parser.parse_args()
    try:
        result = args.handler(args)
        print(json.dumps(result, ensure_ascii=False))
        return 0
    except RedlineError as error:
        print(json.dumps({"status": error.status, "message": error.message}, ensure_ascii=False), file=sys.stderr)
        return error.exit_code
    except Exception as error:
        print(json.dumps({"status": "error", "message": str(error)}, ensure_ascii=False), file=sys.stderr)
        return INPUT_FAILED_EXIT


if __name__ == "__main__":
    sys.exit(main())
