# xunfa 合同与协议审查修订技能（xunfa-contract-review）

[![Python](https://img.shields.io/badge/Python-3.9%2B-blue.svg)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Agent Skill](https://img.shields.io/badge/Agent-Skill-orange.svg)](SKILL.md)

面向法律实务的合同与协议审查 Agent Skill，支持各类民商事合同及和解/调解/还款协议。采用“结构化解析 → 律师视角审改 → 原生Word修订与批注写入 → 独立回读核对”流程，保留原排版直出修订版 `.docx`。

---

## 核心特性

1. **原生Word修订与格式保真**：直接操作原 `.docx` 副本的 OOXML（`<w:ins>`/`<w:del>`、`word/comments.xml`、`word/settings.xml` 修订模式开关），覆盖正文与表格（合并单元格去重），逐Run保留原字体/字号/加粗/下划线，支持整段增删不留空行/空编号，批注精准锚定并保留既有审阅记录。
2. **独立成品对账（`verify`）**：写入后重新从磁盘打开成品 `.docx`，校验批注与修订配对完整性、模拟只拒绝本轮修订验证100%还原原件、模拟只接受本轮修订检查最终文本与条款编号/交叉引用。
3. **防发散 + 存疑不动 + 规则兼容**：只改明确错误或确有实质风险的地方，正常条款一字不动，存疑或商业决策项仅挂批注；支持用户立场/要求与自定义规则（`references/custom-rules.md`）优先兼容，支持多轮续改。
4. **动态作者名（开箱即用）**：自动使用当前用户姓名（`--author` → `CONTRACT_REVIEW_AUTHOR` → Git全局 `user.name` → 系统显示名），查不到时兜底 **`修改提示`**，零硬编码。

---

## 目录结构

```text
xunfa-contract-review/
├── SKILL.md                             # 技能主入口、触发条件、防发散铁律与审查流程
├── README.md                            # 使用说明
├── LICENSE                              # MIT许可证
├── references/
│   ├── civil-contracts.md               # 民商事合同通用与高频细分审查清单
│   └── settlement-agreements.md         # 和解/调解/执行和解四阶段专项审查清单
└── scripts/
    └── contract_redline.py              # 本地Word解析、预检、原生修订与独立verify引擎
```

---

## 环境要求与命令行参考

Python 3.9+，安装 `pip install python-docx lxml`。

```bash
# 1. 解析原合同（正文+表格、规则预检、既有批注与覆盖盲区）
python scripts/contract_redline.py extract --input "原合同.docx" --output "review-context.json"

# 2. 原地写入原生修订痕迹与批注，并输出内部对账报告（省略 --output 时默认生成 原合同（修订版）.docx）
python scripts/contract_redline.py apply \
  --source "原合同.docx" \
  --context "review-context.json" \
  --plan "revision-plan.json" \
  --output "原合同（修订版）.docx" \
  --report "apply-report.json"

# 3. 重新打开成品逐项对账，并模拟只接受/只拒绝本轮修订
python scripts/contract_redline.py verify \
  --source "原合同.docx" \
  --revised "原合同（修订版）.docx" \
  --report "apply-report.json" \
  --accepted-out "accepted-snapshot.txt"

# 4. 查看当前自动解析到的默认修订作者名
python scripts/contract_redline.py whoami
```

## 自定义配置

- **自定义规则**：新建 `references/custom-rules.md` 写入个人或团队审查偏好，审查时自动优先适用并与默认规则兼容。
- **固定作者名**：设置环境变量 `CONTRACT_REVIEW_AUTHOR=你的姓名`，或在对话中直接告知AI。
