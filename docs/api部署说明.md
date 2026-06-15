# zhbs API 部署说明

本 API 只保留两个核心能力：招标文件解析、投标文件 DOCX 格式审核。

## 目录规划

```text
/workspace/zhbs                       # 代码
/workspace/data/zhbs/uploads          # 解析上传文件
/workspace/data/zhbs/output           # 解析结果
/workspace/data/zhbs/tasks            # 解析任务状态
/workspace/data/zhbs/audit-uploads    # 审核上传文件
/workspace/data/zhbs/audit-output     # 审核结果
/workspace/data/zhbs/audit-tasks      # 审核任务状态
```

## 安装与启动

```bash
cd /workspace/zhbs
pip install -e ".[api]"
export ZHBS_CONFIG=/workspace/zhbs/config.yaml
export ZHBS_DATA_DIR=/workspace/data/zhbs
zhbs-api
```

默认监听 `0.0.0.0:8000`。可用 `ZHBS_API_HOST`、`ZHBS_API_PORT` 修改。

健康检查：

```bash
curl http://127.0.0.1:8000/health
```

## 创建解析任务

```bash
curl -X POST "http://服务器IP:8000/api/v1/extract" \
  -F "file=@/本地路径/招标文件.pdf" \
  -F "use_vl=false"
```

输出文件固定为：

- `{文件名}_提取结果.json`
- `{文件名}_提取表.xlsx`

## 创建格式审核任务

```bash
curl -X POST "http://服务器IP:8000/api/v1/audit" \
  -F "file=@/本地路径/投标文件.docx" \
  -F "generate_markdown=true"
```

可选上传格式规则文件：

```bash
curl -X POST "http://服务器IP:8000/api/v1/audit" \
  -F "file=@/本地路径/投标文件.docx" \
  -F "requirements_file=@/本地路径/default.yaml"
```

输出文件固定为：

- `{文件名}_格式审核.json`
- `{文件名}_格式审核.md`，当 `generate_markdown=true`

## 查询和下载

解析任务：

```bash
curl http://服务器IP:8000/api/v1/tasks/任务ID
curl http://服务器IP:8000/api/v1/tasks/任务ID/result
curl http://服务器IP:8000/api/v1/tasks/任务ID/files
curl -OJ http://服务器IP:8000/api/v1/tasks/任务ID/files/结果文件名.xlsx
```

审核任务：

```bash
curl http://服务器IP:8000/api/v1/audits/审核ID
curl http://服务器IP:8000/api/v1/audits/审核ID/result
curl http://服务器IP:8000/api/v1/audits/审核ID/files
curl -OJ http://服务器IP:8000/api/v1/audits/审核ID/files/结果文件名.md
```

生产环境建议在 API 外层加 HTTPS、鉴权、上传大小限制和访问日志。
