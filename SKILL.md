---
name: cn-contract-review
description: 中国法民商事合同与和解协议的专业审查、条款修改及原生Word修订版生成。适用于客户发来各类民商事合同（买卖、租赁、服务、承揽、建工、借款担保、合作股权等）及诉讼/执行/非诉和解协议，需解析原.docx（含表格）、按律师视角精准修改并输出带原生修订痕迹（Track Changes）与批注的Word成品，或接收用户进一步立场与要求进行多轮续改的场景。
---

# 国内民商事与和解协议合同审查（cn-contract-review）

用于国内民商事合同与和解协议的实务审查、原地修改，以及输出保留原排版的原生Word修订版（`.docx`）。采用“解析原件 → 编制审查计划 → 原地写入修订与批注 → 独立打开成品逐项对账”闭环，让成品尽量无需二次返工即可发给客户。

---

## 一、核心原则与规则兼容

1. **默认规则与用户规则兼容（优先级铁律）**：
   - 优先级：**本轮用户指令与立场要求 > 用户自定义规则（如 `references/custom-rules.md`） > 本技能默认规则**。
   - 冲突项严格按用户要求执行；用户未涉及的条款继续按默认风控底线审查。
2. **默认律师视角（简洁直接、存疑不动）**：
   - 批注不废话、简单直接、有问题直接提示；严禁出现“AI建议/未核验限制”等机器话术与大厂黑话。
   - **存疑或不确定绝不动原文**：涉及商业决策（金额、账期、违约金比例、让步幅度、分期安排）、缺乏事实材料核实或需客户取舍的条款，严禁擅自改正文，一律用 `comment` 挂在对应词句处直接提示确认。
   - **按事项组织批注，拒绝刷屏**：同一实质问题影响多处（如付款表、正文与违约条款）时，使用同一 `review_id`（如 `审查01`）关联，主位置写核心理由，关联位置仅在需要独立理解时补简短批注；明显错字、标点、机械顺延条号留修订痕迹即可，不必每处强加长批注。
3. **默认修订与批注作者名（动态解析、零硬编码）**：
   - 优先级：① 本轮用户指定作者名 → ② 当前AI在对话/记忆/用户配置中已确认的当前用户真实姓名（通过 `--author` 传入） → ③ 脚本自动检测（`CONTRACT_REVIEW_AUTHOR` → Git全局 `user.name` → 系统显示名，过滤 `antigravity`/`admin`/`root` 等非人名） → ④ 兜底 **`修改提示`**。
   - 严禁猜测编造人名，严禁填入“AI”“助手”“审查结果”等机器名。
4. **多轮续改与版本保护**：
   - 支持接收用户后续立场与修改要求，基于上一版修订稿（或按用户要求基于原合同）重新 `extract` → `apply` → `verify`，按递增版本号输出（如 `原文件名（审查修订版1）.docx`、`原文件名（审查修订版2）.docx`），绝不覆盖原文件。

---

## 二、标准执行流程

### 第1步：确认立场与要求（缺则简问，明则直干）
- 若用户已明确立场（如甲方/乙方/卖方/债权人/被告等）或合同背景已清晰，直接进入解析。
- 若立场不明且条款高度不对称，先用一句话简短确认己方立场及特殊要求。

### 第2步：解析原件、结构体检与覆盖盲区扫描（`extract`）
- 仅直接对 `.docx` 做保真修订；遇到 `.doc`、PDF或扫描件，先明确说明可审范围并转换为 `.docx` 后再写入修订。
- 执行解析（Windows下临时文件路径必须使用原生Windows路径，勿用 `/tmp/...`）：
  ```bash
  python scripts/contract_redline.py extract --input "<原合同.docx>" --output "<临时目录>/review-context.json"
  ```
- 重点核查 `review-context.json`：
  - `formattedText`：按文档真实阅读顺序提取的正文（`P0`...）与表格（`T0.R0.C0.P0`...），含 `[已有修订]`、`[自动编号]` 标记；
  - `ruleIssues`：大小写金额不一致（含万元）、身份证/信用代码校验错、手机号/账号/日期错误、手打条款跳号/重号、交叉引用疑似断链、正文未填占位符、常见错别字；
  - `existingComments` 与 `existingRevisionSummary`：核对原件既有批注与修订作者，避免重复提醒或破坏既有审阅记录；
  - `coverage.warnings`：若存在非空页眉/页脚、脚注/尾注、文本框、图片内文字或 `REF` 域，记住并在最终交付摘要中如实提示未覆盖范围。

### 第3步：按合同类型加载清单 + 元典MCP轻量核查
- **按需加载 `references/`**：
  - 必读：[通用民商事审查清单](references/playbook-general-civil.md)、[律师视角措辞与批注规范](references/comment-style-guide.md)；
  - 和解/调解/分期还款/执行和解/债务重组协议必读：[和解协议专项审查清单](references/playbook-settlement.md)；
  - 买卖、租赁、服务承揽、建工装修、借款担保、合作股权按需参阅：[细分合同补充清单](references/playbook-common-types.md)；
  - 若存在 `references/custom-rules.md`，一并读取并优先适用。
- **元典MCP轻量联动（如已连接 `yuandian-open-platform`）**：
  - 顺手查相对方企业工商状态与重大涉诉风险（正常不啰嗦，有异常在交付摘要高亮提示）；
  - 批注确需援引法条时用法条详情接口核验现行原文，严禁编造条号；MCP不可用时正常基于实务规则审查，绝不在批注中写“无法核验”等系统话术。

### 第4步：编制修订计划并确定性写入（`apply`）
编写 `revision-plan.json`（UTF-8编码，强制带 `docSha256`）：
```json
{
  "docSha256": "<来自review-context.json的docSha256>",
  "revisions": [
    {
      "review_id": "审查01",
      "type": "replace",
      "node_id": "P12",
      "search_text": "甲方收到发票后尽快付款",
      "new_text": "甲方应在收到乙方合法有效增值税专用发票后10个工作日内付款",
      "comment": "“尽快”无明确期限，改为具体工作日便于起算逾期责任。"
    },
    {
      "review_id": "审查02",
      "type": "comment",
      "node_id": "T0.R3.C1.P0",
      "search_text": "日万分之三",
      "comment": "请确认该逾期违约金比例是否符合预期，当前未改原文。"
    },
    {
      "review_id": "审查03",
      "type": "insert_after",
      "node_id": "P28",
      "search_text": "争议解决",
      "new_text": "违约方应承担守约方维权支出的律师费、诉讼费、保全费及保全担保保险费。",
      "comment": "补充维权费用由违约方承担。"
    }
  ]
}
```
支持动作：`replace`、`delete`、`delete_paragraph`（整段删除并标记段落符，接受修订不留空行/空编号）、`comment`（不动原文精准挂批注）、`insert_after`、`insert_before`。
- 段内重复文字消歧：扩大 `search_text` 上下文，或传 `occurrence`（1-based），或传显式 `start`/`end` 字符范围。
- 条款增删引起条号顺延时，必须在同一计划中同步更新后续手打条号及正文/附件中的交叉引用。

执行写入并输出内部对账报告（`--report`）：
```bash
python scripts/contract_redline.py apply \
  --source "<原合同.docx>" \
  --context "<临时目录>/review-context.json" \
  --plan "<临时目录>/revision-plan.json" \
  --output "<输出路径>/<原文件名>（审查修订版）.docx" \
  --report "<临时目录>/apply-report.json" \
  --author "<已确认的当前用户姓名，未确认时省略由脚本自动解析>"
```
若返回 `failed > 0`，读取 `failedItems` 修正定位并重跑（加 `--overwrite`），直至 `failed == 0`。

### 第5步：独立打开成品逐项对账（`verify`）与最终交付
写入完成必须执行 `verify`，重新从磁盘读取成品核对：
```bash
python scripts/contract_redline.py verify \
  --source "<原合同.docx>" \
  --revised "<输出路径>/<原文件名>（审查修订版）.docx" \
  --report "<临时目录>/apply-report.json" \
  --accepted-out "<临时目录>/accepted-snapshot.txt"
```
- **验收硬门槛**：
  1. `ok` 必须为 `true`（批注配对、修订ID完整、新增文本全部落位、模拟拒绝本轮修订100%还原原件且未丢失既有批注与审阅记录）；
  2. 检查 `warnings` 中的修订后跳号/重号、交叉引用断链及自动编号变动提示，属于本轮引入的必须先修再发；
  3. 结合 `accepted-snapshot.txt` 快速复核改后条款之间有无引入新矛盾（如付款节点、违约救济、放弃权利条件是否自洽）。
- **清洁版按需生成**：默认只交付一份修订版 `.docx`；仅用户明确要求“清洁版/定稿版”时执行：
  ```bash
  python scripts/contract_redline.py clean --input "<修订版.docx>" --output "<原文件名>（清洁版）.docx"
  ```
- **最终回复（简明、可直接复核或转发客户）**：
  1. 修订版Word绝对路径（含修订作者名、实际生效修改/批注条数）；
  2. **重要改动摘要**（按核心风险列3~6条，对应审查编号，简明直白）；
  3. **待客户确认事项**（存疑未改原文的商业/事实问题，无则省去）；
  4. **未覆盖范围与核对提示**（仅当存在非空页眉/页脚/脚注/文本框/图片/REF域或自动编号增删时如实列出，无则省去）。
