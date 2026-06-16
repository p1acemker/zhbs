# 投标文件审核优化设计

日期：2026-06-16
分支：feature/audit-optimization

## 背景

当前 `/api/v1/audit` 已经支持投标 DOCX 的格式审核，能输出 JSON、Markdown 和可选 DOCX 审核报告。现有审核入口接收 `requirements_file`，主要用于驱动格式规则；服务层只调用 `audit_format_docx`，所有问题归类为 `format`。

下一阶段需要把审核能力从“格式检查”扩展为“投标文件综合审核”：允许上传标准文件模板，未上传时使用公司默认模板，并在格式审核之外增加语句级审核。语句级审核需要检查投标文件中关键承诺、响应性表达、风险语句、必查条款等内容，并把问题合并到现有审核接口和报告中。

## 目标

1. `/api/v1/audit` 保持兼容，现有客户端不需要修改即可继续使用格式审核。
2. 新增可选 `standard_template_file`，支持上传 Excel 标准审核模板；未上传时使用公司默认模板。
3. 将审核流程升级为“审核编排器”，统一执行格式审核和内容审核。
4. 增加语句级审核：按标准模板逐条检查投标文件语句，输出证据、风险等级、问题说明和修改建议。
5. JSON、Markdown、DOCX 报告继续使用现有字段，并通过 `category` 区分不同问题类型。

## 非目标

1. 第一版不自动修改源 DOCX。
2. 第一版不做 Word 标准模板的自动规则抽取。
3. 第一版不要求 PDF 投标文件走综合审核，仍以 DOCX 为主。
4. 第一版不实现复杂跨文件报价表计算，只预留报价一致性规则类型。

## 标准模板方案

标准模板使用 Excel `.xlsx`。API 参数名为 `standard_template_file`，字段可选。

模板来源优先级：

1. 用户上传的 `standard_template_file`
2. 公司默认模板 `config/audit_templates/default.xlsx`
3. 若默认模板不存在，则只执行格式审核，并在 `notes` 中提示内容审核未启用

模板建议包含以下 sheet：

### 基础信息

用于声明模板版本和审核策略。

| 字段 | 说明 |
|---|---|
| template_name | 模板名称 |
| version | 模板版本 |
| description | 模板说明 |
| llm_enabled | 是否启用大模型语义判断，默认 true |
| max_evidence_per_rule | 每条规则最多返回证据数，默认 3 |

### 必查条款

用于检查投标文件是否覆盖关键内容。

| 字段 | 说明 |
|---|---|
| rule_id | 规则唯一标识 |
| title | 审核项名称 |
| category | 分类，例如 responsiveness、qualification、commercial、technical |
| severity | ERROR 或 WARN |
| requirement | 标准要求 |
| keywords | 关键词，多个用分号分隔 |
| expected_response | 期望响应方式 |
| check_mode | keyword、semantic、keyword_then_semantic |
| suggestion | 默认修改建议 |

### 风险语句

用于识别不应出现或需要人工确认的表达。

| 字段 | 说明 |
|---|---|
| rule_id | 规则唯一标识 |
| title | 风险名称 |
| severity | ERROR 或 WARN |
| forbidden_patterns | 禁用词、风险短语或正则，多个用分号分隔 |
| risk_reason | 风险原因 |
| suggestion | 修改建议 |

### 标准语句

用于检查关键承诺和标准表达是否缺失、弱化或冲突。

| 字段 | 说明 |
|---|---|
| rule_id | 规则唯一标识 |
| title | 标准语句名称 |
| section_hint | 章节提示 |
| standard_text | 公司标准表达 |
| acceptable_variants | 可接受变体 |
| check_mode | exact、semantic、semantic_similarity |
| severity | ERROR 或 WARN |
| suggestion | 修改建议 |

### 报价一致性

第一版先作为规则声明和轻量检查入口，后续扩展表格计算。

| 字段 | 说明 |
|---|---|
| rule_id | 规则唯一标识 |
| title | 审核项名称 |
| field_names | 需要对比的字段或表头 |
| check_mode | presence、same_value、sum_match |
| severity | ERROR 或 WARN |
| suggestion | 修改建议 |

## 审核架构

新增审核编排层，服务层不再直接只调用格式审核。

```mermaid
flowchart TD
    A["/api/v1/audit"] --> B["保存投标文件和可选标准模板"]
    B --> C["AuditOrchestrator"]
    C --> D["FormatAuditRunner"]
    C --> E["TemplateLoader"]
    E --> F["StatementAuditRunner"]
    C --> G["ReportMerger"]
    D --> G
    F --> G
    G --> H["JSON / Markdown / DOCX 报告"]
```

组件职责：

| 组件 | 职责 |
|---|---|
| `AuditOrchestrator` | 编排格式审核、模板加载、语句级审核和报告合并 |
| `TemplateLoader` | 读取上传模板或公司默认模板，返回结构化规则 |
| `StatementAuditRunner` | 根据规则对投标文本做关键词和语义审核 |
| `EvidenceFinder` | 从 `DocumentIR` 中定位候选段落、表格和上下文 |
| `LLMStatementJudge` | 对需要语义判断的规则调用大模型 |
| `ReportMerger` | 将不同审核器输出统一合并为 `AuditReport` |

## 数据流

1. API 保存主投标文件。
2. API 若收到 `standard_template_file`，校验扩展名为 `.xlsx` 并保存。
3. API 将 `standard_template_file` 路径写入任务。
4. `_run_audit` 调用 `audit_bid_document` 时传入标准模板路径。
5. `audit_bid_document` 创建 `AuditOrchestrator`。
6. 格式审核按现有逻辑执行，继续支持 `requirements_file`。
7. 模板加载器读取 Excel 标准模板；没有模板时跳过内容审核。
8. 文档读取器生成 `DocumentIR`，语句审核器逐条规则找证据并判断。
9. 合并报告：格式问题和语句问题都进入 `issues`。
10. 写出 JSON、Markdown、可选 DOCX 报告，下载结构保持兼容。

## 语句级审核策略

语句级审核采用“两段式”：

1. 本地候选召回：按关键词、章节提示、表格表头、规则分类，从 `DocumentIR.blocks` 中找候选证据。
2. 语义判断：对 `semantic` 或 `keyword_then_semantic` 规则调用大模型，判断是否满足、是否冲突、风险等级和建议。

大模型输出必须是结构化 JSON，字段如下：

| 字段 | 说明 |
|---|---|
| passed | 是否通过 |
| severity | ERROR、WARN 或 INFO |
| reason | 审核理由 |
| evidence_text | 引用原文片段 |
| suggestion | 修改建议 |
| confidence | 0 到 1 的置信度 |

若大模型调用失败，该规则降级为 WARN，`code` 使用 `STATEMENT_LLM_FAILED`，并在 `notes` 中记录失败原因。整体任务不因为单条语义审核失败而失败。

## 报告结构

保持现有返回字段：

```json
{
  "passed": false,
  "summary": {},
  "sections": [],
  "findings": [],
  "issues": [],
  "files": {},
  "downloads": []
}
```

新增或扩展字段：

| 字段 | 说明 |
|---|---|
| `summary.content_issues` | 内容/语句问题总数 |
| `summary.statement_rules` | 实际执行的语句规则数 |
| `summary.statement_passed` | 通过的语句规则数 |
| `issues[].category` | `format`、`statement`、`content`、`compliance`、`pricing` |
| `issues[].evidence` | block_id、章节、原文片段、规则来源 |
| `issues[].confidence` | 置信度 |

DOCX 报告需要增加“内容审核问题”章节。Markdown 报告继续使用统一问题清单，同时增加分类统计。

## API 变更

`POST /api/v1/audit` 新增表单字段：

| 参数 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `standard_template_file` | UploadFile | 否 | Excel 标准审核模板 |
| `enable_statement_audit` | bool | 否 | 是否启用语句级审核，默认 true |

兼容策略：

1. 不传 `standard_template_file` 时使用公司默认模板。
2. 不传 `enable_statement_audit` 时默认启用；若默认模板不存在则自动跳过内容审核。
3. `requirements_file` 继续只用于格式规则，不与标准审核模板混用。

## 默认模板文件

新增默认模板路径：

```text
config/audit_templates/default.xlsx
```

为了方便部署和版本管理，同时提供一个可读的源配置：

```text
config/audit_templates/default.yaml
```

`default.xlsx` 是业务人员维护版本，`default.yaml` 用于测试 fixture 和部署兜底。第一版实现时可以先支持 `.xlsx` 和 `.yaml` 两种加载器，但 API 上传仅开放 `.xlsx`。

默认模板加载顺序固定为：先读 `config/audit_templates/default.xlsx`；若文件不存在，再读 `config/audit_templates/default.yaml`；两者都不存在时跳过内容审核。

## 错误处理

| 场景 | 行为 |
|---|---|
| 上传模板不是 `.xlsx` | API 返回 400 |
| 上传模板缺少必要 sheet | 任务失败，错误说明缺失 sheet |
| 默认模板不存在 | 任务继续，仅执行格式审核 |
| 单条规则解析失败 | 跳过该规则，写入 `notes` |
| 大模型语义判断失败 | 产生 WARN 或跳过该规则，任务继续 |
| 投标文件读取失败 | 任务失败 |

## 测试计划

新增测试覆盖：

1. API 接收 `standard_template_file` 并写入任务。
2. API 拒绝非 `.xlsx` 标准模板。
3. 未上传模板时加载公司默认模板。
4. 默认模板不存在时仍能完成格式审核。
5. `TemplateLoader` 能读取“必查条款”“风险语句”“标准语句”。
6. 关键词规则能发现缺失条款。
7. 风险语句规则能命中投标正文中的风险表达。
8. 语义规则能通过 mock LLM 返回结构化问题。
9. 合并后的 JSON 保留 `passed`、`summary`、`sections`、`issues`。
10. DOCX 报告包含格式问题和内容审核问题。

回归验证：

```powershell
python -m pytest -q
python -m compileall -q zhbs tests
```

## 分阶段实施

第一阶段：模板输入和规则加载

1. API 增加 `standard_template_file` 和 `enable_statement_audit`。
2. 增加模板保存、校验和任务字段。
3. 增加 `TemplateLoader` 和规则模型。
4. 提供公司默认模板 fixture。

第二阶段：语句级审核

1. 复用 `DocumentReader` 生成 `DocumentIR`。
2. 实现关键词、风险语句和标准语句检查。
3. 增加 mockable 的大模型判断接口。
4. 统一转换为 `AuditFinding`。

第三阶段：报告整合

1. `AuditReport.summary` 增加内容审核统计。
2. Markdown 和 DOCX 报告增加分类统计和内容问题章节。
3. 保持现有 JSON 字段兼容。

第四阶段：回归和样本验证

1. 使用现有测试 DOCX fixture。
2. 使用当前大标书样本做人工抽查。
3. 对比未启用内容审核和启用内容审核的结果差异。

## 设计决策

1. 标准模板主格式选择 Excel，因为业务人员更容易维护。
2. Word 标准模板不作为第一版输入，避免规则抽取不稳定。
3. 语句级审核以规则驱动为主，大模型只做语义判断和建议生成。
4. 语句级审核失败不影响格式审核产出，避免单点失败导致整份审核不可用。
5. 所有审核结果统一进入 `issues`，用 `category` 和 `code` 区分来源。
