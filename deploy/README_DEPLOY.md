# zhbs API deployment package

## Quick start

```bash
unzip zhbs-deploy-*.zip
cd zhbs-deploy-*
bash deploy/install_bundle.sh
bash deploy/start_api_bundle.sh
```

The API listens on `0.0.0.0:8001` by default.

Health check:

```bash
curl http://127.0.0.1:8001/health
```

## Configuration

`deploy/install_bundle.sh` creates `.env` on first install. Edit `.env` when you need to change ports or data paths.

Edit `config.yaml` to point to the production LLM and vision model endpoints:

```yaml
llm:
  base_url: "http://your-llm-host:port/v1"
  api_key: ""
  model: "your-model"

vl:
  base_url: "http://your-vl-host:port/v1"
  model: "your-vl-model"
```

Runtime uploads, task state, and generated files are written to `data_runtime/` by default.

## API endpoints

- `GET /health`
- `POST /api/v1/extract`
- `GET /api/v1/tasks/{task_id}`
- `GET /api/v1/tasks/{task_id}/result`
- `GET /api/v1/tasks/{task_id}/files`
- `GET /api/v1/tasks/{task_id}/files/{filename}`
- `POST /api/v1/audit`
- `GET /api/v1/audits/{audit_id}`
- `GET /api/v1/audits/{audit_id}/result`
- `GET /api/v1/audits/{audit_id}/files`
- `GET /api/v1/audits/{audit_id}/files/{filename}`

## Systemd option

If you deploy to `/workspace/zhbs`, the existing service file can be used:

```bash
sudo cp deploy/zhbs-api.service /etc/systemd/system/zhbs-api.service
sudo systemctl daemon-reload
sudo systemctl enable --now zhbs-api
```

For other directories, update `WorkingDirectory`, `EnvironmentFile`, and `ExecStart` in the service file first.
