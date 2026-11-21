# 国内民商事与和解协议合同审查技能（cn-contract-review）

[![Python](https://img.shields.io/badge/Python-3.9%2B-blue.svg)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Agent Skill](https://img.shields.io/badge/Agent-Skill-orange.svg)](SKILL.md)

面向中国法律实务的合同审查 Agent Skill，专注**国内民商事合同**与**诉讼/执行/非诉和解协议**。采用“结构化解析 → 律师视角修订计划 → 原生Word修订与批注写入 → 独立重读成品逐项对账”闭环，输出保留原排版的修订版 `.docx`。

---

## 核心能力

1. **原生Word修订与格式保真**：直接操作原 `.docx` 副本的 OOXML（`<w:ins>`/`<w:del>` 与 `word/comments.xml`），覆盖正文与表格（合并单元格去重），逐Run保留原字体/字号/加粗等样式，支持整段增删（同步标记段落符避免留空行或空编号），批注精准锚定并支持 `review_id` 关联多处改动。
2. **独立成品对账（`verify`）**：写入后从磁盘重新打开成品 `.docx`，校验批注与修订配对完整性、模拟只拒绝本轮修订验证100%还原原件与既有审阅记录、模拟只接受本轮修订复检最终文本、条款编号连续性与交叉引用断链。
3. **规则兼容 + 律师视角 + 动态作者名**：支持用户立场/要求与自定义规则（`references/custom-rules.md`）优先兼容，存疑事项不动原文仅挂批注，支持多轮续改；修订作者名自动动态解析当前用户名，查不到时兜底 **`修改提示`**，零硬编码。
4. **国内民商事 + 四阶段和解实务清单**：涵盖民商事通用清单、和解协议四阶段专项清单（庭外/调解组织/诉中/执行）及高频细分合同清单，并内置大小写金额、身份/信用代码、日期、编号与覆盖盲区扫描，可选联动元典MCP。

---

## 环境要求

Python 3.9+，安装以下两个依赖：

```bash
pip install python-docx lxml
```

---

## 命令行流程

```bash
# 1. 解析原合同（正文+表格、规则预检、既有批注与覆盖盲区）
python scripts/contract_redline.py extract --input "原合同.docx" --output "review-context.json"

# 2. 原地写入原生修订痕迹与批注，并输出内部对账报告
python scripts/contract_redline.py apply \
  --source "原合同.docx" \
  --context "review-context.json" \
  --plan "revision-plan.json" \
  --output "原合同（审查修订版）.docx" \
  --report "apply-report.json"

# 3. 重新打开成品逐项对账，并模拟只接受/只拒绝本轮修订
python scripts/contract_redline.py verify \
  --source "原合同.docx" \
  --revised "原合同（审查修订版）.docx" \
  --report "apply-report.json" \
  --accepted-out "accepted-snapshot.txt"

# 4. 按需生成清洁定稿版
python scripts/contract_redline.py clean --input "原合同（审查修订版）.docx" --output "原合同（清洁版）.docx"

# 5. 查看当前自动解析到的默认修订作者名
python scripts/contract_redline.py whoami
```

## 自定义配置

- **自定义规则**：在 `references/custom-rules.md` 中添加个人或团队偏好（如固定管辖地、违约金标准、行业红线），审查时自动优先适用并与默认规则兼容。
- **固定作者名**：设置环境变量 `CONTRACT_REVIEW_AUTHOR=你的姓名`，或在对话中直接告知AI。
