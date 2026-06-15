#!/usr/bin/env bash
set -euo pipefail

APP_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$APP_DIR"

PYTHON_BIN="${PYTHON_BIN:-}"
if [ -z "$PYTHON_BIN" ]; then
  for candidate in python3.12 python3.11 python3.10 python3.9 python3; do
    if command -v "$candidate" >/dev/null 2>&1; then
      PYTHON_BIN="$candidate"
      break
    fi
  done
fi

if [ -z "$PYTHON_BIN" ]; then
  echo "ERROR: python3 was not found. Install Python 3.9+ first, or set PYTHON_BIN=/path/to/python." >&2
  exit 1
fi

"$PYTHON_BIN" -m venv .venv
source .venv/bin/activate

python -m pip install -U pip
python -m pip install ".[api]"
python -m pip install -r requirements.txt

if [ ! -f .env ]; then
  cp deploy/api.env.example .env
  python - <<'PY'
from pathlib import Path

root = Path.cwd().as_posix()
data = f"{root}/data_runtime"
env = Path(".env")
text = env.read_text(encoding="utf-8")
replacements = {
    "/workspace/zhbs/config.yaml": f"{root}/config.yaml",
    "/workspace/data/zhbs": data,
}
for old, new in replacements.items():
    text = text.replace(old, new)
env.write_text(text, encoding="utf-8")
PY
fi

mkdir -p \
  data_runtime/uploads \
  data_runtime/output \
  data_runtime/tasks \
  data_runtime/audit-uploads \
  data_runtime/audit-output \
  data_runtime/audit-tasks \
  data_runtime/logs

echo "Install complete."
echo "Start API with: bash deploy/start_api_bundle.sh"
