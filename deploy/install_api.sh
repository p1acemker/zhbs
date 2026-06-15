#!/usr/bin/env bash
set -euo pipefail

cd /workspace/zhbs

PYTHON_BIN="${PYTHON_BIN:-python3}"

"$PYTHON_BIN" -m venv .venv
source .venv/bin/activate

python -m pip install -U pip
python -m pip install ".[api]"
python -m pip install -r requirements.txt

mkdir -p \
  /workspace/data/zhbs/uploads \
  /workspace/data/zhbs/output \
  /workspace/data/zhbs/tasks \
  /workspace/data/zhbs/audit-uploads \
  /workspace/data/zhbs/audit-output \
  /workspace/data/zhbs/audit-tasks \
  /workspace/data/zhbs/logs

echo "API install complete."
echo "Next:"
echo "  cp deploy/api.env.example .env"
echo "  vim config.yaml"
echo "  bash deploy/start_api.sh"
