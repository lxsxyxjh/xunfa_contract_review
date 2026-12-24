# 合同与协议审查修订技能（xunfa-contract-review）

[![Python](https://img.shields.io/badge/Python-3.9%2B-blue.svg)](https://www.python.org/)
[![Agent Skill](https://img.shields.io/badge/Agent-Skill-orange.svg)](SKILL.md)

面向中国法律实务的合同与协议审查 Agent Skill，支持各类民商事合同及和解/调解/还款协议。核心工作方式是“**解析原件 → 整体初审 → 逐条复核与盲区查漏 → 原地写入 Word 原生修订与批注 → 独立回读核对成品**”，保留原合同排版，直接输出可发给客户的 `.docx` 修订版。

---

## 核心特性

- **双轮审查把关（防丢条 + 强查漏）**：初审后先不落盘，第二轮对初审条目逐一核对纠偏（成立项原样保留防丢条、错误项据实修正或删除），再专门通读初审未涉及段落并检查整体缺失的关键保护条款，确保成稿质量只增不减。
- **原生 Word 修订模式**：直接操作原 `.docx` 副本的 OOXML（`<w:ins>`/`<w:del>`、`word/comments.xml`、`word/settings.xml`），自动开启 Word/WPS 修订模式，兼容清理 WPS 保存时可能遗留的孤立包项，逐段保留原字体、字号、加粗、颜色等样式，支持正文与表格（含合并单元格去重），并完整保留原件既有批注与修订作者记录。
- **灵活写入与已有修订批注操作**：支持 `revision_comment`（修订并批注）、`revision_only`（仅修订不挂批注）、`comment_only`（仅批注不动原文）三种写入模式；多轮续改时支持按段落或全文执行 `delete_comment`、`reject_revision`、`accept_revision`。
- **防发散 + 存疑不动**：只修改明确错误或确有实质风险的条款，正常无害条款保持原样；涉及金额、账期、违约金比例、让步幅度等商业决策或存疑内容不动原文，仅在对应词句旁挂自然口吻批注提醒确认。
- **多轮续改与自然命名**：首版默认输出 `原文件名（修订版）.docx`，后续按用户新立场或新要求继续修改时自动顺次输出 `原文件名（修订版1）.docx`、`（修订版2）.docx`，绝不覆盖原件。
- **独立回读对账（`verify`）**：写入后重新从磁盘读取成品，校验批注与修订配对完整性、模拟只拒绝本轮修订验证 100% 还原原件、检查条款跳号与交叉引用断链。
- **动态作者名（严禁 AI 名称）**：自动拦截一切 AI/模型名称，依次从显式参数、环境变量、本机 WPS/Office 用户配置、系统显示名、Git 全局用户名、系统登录名获取真实姓名，查不到时自动兜底 **`修改建议`**。

---

## 目录结构

```text
xunfa-contract-review/
├── SKILL.md              # 技能主文件（触发条件、审改心法、实务要点与工具用法）
├── contract_redline.py   # 本地 Word 解析、预检、原生修订与独立 verify 引擎
├── README.md             # 项目说明文档
└── .gitignore
```

---

## 安装与准备

1. **安装 Python 依赖**（需 Python 3.9+）：
   ```bash
   pip install python-docx lxml
   ```
2. **安装到 Agent 技能目录**：
   将本目录中的 `SKILL.md` 与 `contract_redline.py` 复制到你的 Agent 技能目录（例如 `xunfa-contract-review/`）即可生效。
3. **可选联动**：如当前 Agent 已配置元典开放平台 MCP（`yuandian-open-platform`），审查时可自动联动核查相对方工商风险与现行法条原文；未配置也不影响本地审查与出稿。

---

## 日常使用方式

在对话中直接发送合同路径或文件，并用日常口语提问即可，例如：
- `帮我审查 D:\...\XX买卖合同.docx，我方是卖方。`
- `看看这份和解协议有没有坑，我方是债权人，重点保分期违约恢复原诉请。`
- `第3条违约金改成日万分之五，第5条保留原话，继续出一版。`

### 适用范围说明
- **直接原地保真修订**：标准 `.docx` 文件（正文、表格、超链接、既有批注与修订）；
- **覆盖边界自动提醒**：非空页眉/页脚、脚注/尾注、文本框、图片内文字与 `REF` 域暂不自动改写，脚本会在解析时自动扫描并在回复中明确提示；`.doc` 或扫描 PDF 需先转为 `.docx` 后再做原地修订。

---

## 自定义配置

- **自定义审查规则**：在同级目录新建 `custom-rules.md` 写入个人或团队审查偏好（如常用管辖法院、违约金标准、特定行业条款），审查时自动优先适用。
- **固定作者名**：设置环境变量 `CONTRACT_REVIEW_AUTHOR=你的姓名`，或在对话中直接告知 AI。

---

## 命令行参考

```bash
# 1. 解析原合同（正文+表格、规则预检、既有批注与覆盖盲区）
python contract_redline.py extract --input "原合同.docx" --output "review-context.json"

# 2. 原地写入原生修订痕迹与批注（省略 --output 时默认生成 原合同（修订版）.docx；可选 --write-mode revision_only|comment_only）
python contract_redline.py apply \
  --source "原合同.docx" \
  --context "review-context.json" \
  --plan "revision-plan.json" \
  --output "原合同（修订版）.docx" \
  --report "apply-report.json"

# 3. 重新打开成品逐项对账，并模拟只接受/只拒绝本轮修订
python contract_redline.py verify \
  --source "原合同.docx" \
  --revised "原合同（修订版）.docx" \
  --report "apply-report.json" \
  --accepted-out "accepted-snapshot.txt"

# 4. 查看当前自动解析到的默认修订作者名
python contract_redline.py whoami
```

---

## 开发与同步说明

本仓库为该Skill的唯一开发维护源。凡需修改脚本、规则或文档，应先在开发目录完成编辑与检查，再覆盖同步至对应Agent技能安装目录；不要直接只改安装目录，避免版本漂移。本机具体路径与同步命令见`AGENTS.md`。
