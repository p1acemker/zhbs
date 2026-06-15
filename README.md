# zhbs - 招标解析与投标格式审核

`zhbs` 保留两个核心功能：

- 招标文件解析：从 PDF/DOCX 招标文件中提取项目基础信息和评分标准，输出 JSON 与 XLSX。
- 投标文件格式审核：审核 DOCX 投标文件的页面、字体、标题、目录、页码、图片、表格等格式要求，输出 JSON 与 Markdown 报告。

## 安装

```bash
pip install -e .
```

API 或 MCP 部署可按需安装：

```bash
pip install -e ".[api]"
pip install -e ".[mcp]"
```

## 配置

编辑 `config.yaml`：

```yaml
llm:
  base_url: "http://your-server:port/v1"
  api_key: "your-api-key"
  model: "your-model-name"

paths:
  output_dir: "data/output"
```

如需对扫描版 PDF 使用视觉模型，继续配置 `vl` 节点。

## CLI

解析招标文件：

```bash
zhbs-extract data/pdf/招标文件.pdf -o output/extract
zhbs-extract data/pdf/扫描版招标文件.pdf --vl -o output/extract
```

审核投标文件格式：

```bash
zhbs-audit 投标文件.docx -o output/audit
zhbs-audit 投标文件.docx --requirements-file config/audit_rules/default.yaml
```

## API

启动：

```bash
zhbs-api
```

核心接口：

- `GET /health`
- `POST /api/v1/extract`：表单字段 `file`、可选 `use_vl`
- `GET /api/v1/tasks/{task_id}`
- `GET /api/v1/tasks/{task_id}/result`
- `GET /api/v1/tasks/{task_id}/files`
- `GET /api/v1/tasks/{task_id}/files/{filename}`
- `POST /api/v1/audit`：表单字段 `file`、可选 `requirements_file`、`return_detail`、`generate_markdown`
- `GET /api/v1/audits/{audit_id}`
- `GET /api/v1/audits/{audit_id}/result`
- `GET /api/v1/audits/{audit_id}/files`
- `GET /api/v1/audits/{audit_id}/files/{filename}`

## MCP

启动：

```bash
zhbs-mcp
```

工具：

- `zhbs_health`
- `zhbs_extract_bid_document(file_path, config_path=None, output_dir=None, use_vl=False)`
- `zhbs_audit_bid_document(bid_file_path, requirements_file_path=None, output_dir=None)`

## 非核心能力

批量解析、结果合并、证书匹配、内容响应审核、资质/签章/错别字检查、自动修复、风险提示、模板 DOCX 导出和 Excel 模板回填已从核心包入口中移除。
