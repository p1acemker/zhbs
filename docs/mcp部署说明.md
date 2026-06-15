# zhbs MCP 服务部署说明

MCP 服务暴露三个工具：

| 工具 | 作用 |
|---|---|
| `zhbs_health` | 检查配置、LLM 地址和允许目录 |
| `zhbs_extract_bid_document` | 解析 PDF/DOCX 招标文件，输出基础信息、评分标准、JSON、XLSX |
| `zhbs_audit_bid_document` | 审核 DOCX 投标文件格式，输出 JSON/Markdown 报告 |

## 安装

```bash
cd /workspace/zhbs
python -m venv .venv
source .venv/bin/activate
pip install -e ".[mcp]"
```

## 配置

```bash
export ZHBS_CONFIG=/workspace/zhbs/config.yaml
export ZHBS_ALLOWED_ROOTS=/workspace/zhbs:/workspace/data/zhbs/uploads:/workspace/data/zhbs/output
```

Windows 多路径分隔符使用分号 `;`。

## 启动

本机 stdio：

```bash
cd /workspace/zhbs
source .venv/bin/activate
export ZHBS_MCP_TRANSPORT=stdio
python -m zhbs.mcp_server
```

远程 Streamable HTTP：

```bash
cd /workspace/zhbs
source .venv/bin/activate
export ZHBS_MCP_TRANSPORT=streamable-http
export ZHBS_MCP_HOST=0.0.0.0
export ZHBS_MCP_PORT=8000
python -m zhbs.mcp_server
```

## 调用参数

解析：

```text
zhbs_extract_bid_document(
  file_path="/workspace/data/zhbs/uploads/招标文件.pdf",
  output_dir="/workspace/data/zhbs/output",
  use_vl=false
)
```

格式审核：

```text
zhbs_audit_bid_document(
  bid_file_path="/workspace/data/zhbs/uploads/投标文件.docx",
  requirements_file_path="/workspace/zhbs/config/audit_rules/default.yaml",
  output_dir="/workspace/data/zhbs/output/audit"
)
```

返回均包含 `ok`、`input_file`、`files`、`result`。生产环境建议通过 `ZHBS_ALLOWED_ROOTS` 限制可访问路径，并在外层加 HTTPS 和鉴权。
