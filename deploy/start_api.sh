#!/usr/bin/env bash
set -euo pipefail

cd /workspace/zhbs

if [ -f .env ]; then
  set -a
  . ./.env
  set +a
fi

source .venv/bin/activate

export ZHBS_CONFIG="${ZHBS_CONFIG:-/workspace/zhbs/config.yaml}"
export ZHBS_DATA_DIR="${ZHBS_DATA_DIR:-/workspace/data/zhbs}"
export ZHBS_UPLOAD_DIR="${ZHBS_UPLOAD_DIR:-/workspace/data/zhbs/uploads}"
export ZHBS_OUTPUT_DIR="${ZHBS_OUTPUT_DIR:-/workspace/data/zhbs/output}"
export ZHBS_TASK_DIR="${ZHBS_TASK_DIR:-/workspace/data/zhbs/tasks}"
export ZHBS_AUDIT_UPLOAD_DIR="${ZHBS_AUDIT_UPLOAD_DIR:-/workspace/data/zhbs/audit-uploads}"
export ZHBS_AUDIT_OUTPUT_DIR="${ZHBS_AUDIT_OUTPUT_DIR:-/workspace/data/zhbs/audit-output}"
export ZHBS_AUDIT_TASK_DIR="${ZHBS_AUDIT_TASK_DIR:-/workspace/data/zhbs/audit-tasks}"
export ZHBS_API_HOST="${ZHBS_API_HOST:-0.0.0.0}"
export ZHBS_API_PORT="${ZHBS_API_PORT:-8001}"
export ZHBS_API_WORKERS="${ZHBS_API_WORKERS:-2}"

python -m zhbs.api_server
