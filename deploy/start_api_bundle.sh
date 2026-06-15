#!/usr/bin/env bash
set -euo pipefail

APP_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$APP_DIR"

if [ -f .env ]; then
  set -a
  . ./.env
  set +a
fi

source .venv/bin/activate

export ZHBS_CONFIG="${ZHBS_CONFIG:-$APP_DIR/config.yaml}"
export ZHBS_DATA_DIR="${ZHBS_DATA_DIR:-$APP_DIR/data_runtime}"
export ZHBS_UPLOAD_DIR="${ZHBS_UPLOAD_DIR:-$ZHBS_DATA_DIR/uploads}"
export ZHBS_OUTPUT_DIR="${ZHBS_OUTPUT_DIR:-$ZHBS_DATA_DIR/output}"
export ZHBS_TASK_DIR="${ZHBS_TASK_DIR:-$ZHBS_DATA_DIR/tasks}"
export ZHBS_AUDIT_UPLOAD_DIR="${ZHBS_AUDIT_UPLOAD_DIR:-$ZHBS_DATA_DIR/audit-uploads}"
export ZHBS_AUDIT_OUTPUT_DIR="${ZHBS_AUDIT_OUTPUT_DIR:-$ZHBS_DATA_DIR/audit-output}"
export ZHBS_AUDIT_TASK_DIR="${ZHBS_AUDIT_TASK_DIR:-$ZHBS_DATA_DIR/audit-tasks}"
export ZHBS_API_HOST="${ZHBS_API_HOST:-0.0.0.0}"
export ZHBS_API_PORT="${ZHBS_API_PORT:-8001}"
export ZHBS_API_WORKERS="${ZHBS_API_WORKERS:-2}"

python -m zhbs.api_server
