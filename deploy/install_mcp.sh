#!/usr/bin/env bash
set -euo pipefail

cd /workspace/zhbs

PYTHON_BIN="${PYTHON_BIN:-}"
if [ -z "$PYTHON_BIN" ]; then
  for candidate in python3.12 python3.11 python3.10 python3; do
    if command -v "$candidate" >/dev/null 2>&1; then
      if "$candidate" - <<'PY'
import sys
raise SystemExit(0 if sys.version_info >= (3, 10) else 1)
PY
      then
        PYTHON_BIN="$candidate"
        break
      fi
    fi
  done
fi

if [ -z "$PYTHON_BIN" ]; then
  echo "ERROR: MCP SDK requires Python >= 3.10, but no python3.10+ was found." >&2
  echo "Install Python 3.10/3.11 first, or set PYTHON_BIN=/path/to/python3.10." >&2
  exit 1
fi

echo "Using Python: $($PYTHON_BIN -V)"

"$PYTHON_BIN" -m venv .venv
source .venv/bin/activate

python -m pip install -U pip
python -m pip install ".[mcp]"
python -m pip install -r requirements.txt

mkdir -p /workspace/data/zhbs/uploads /workspace/data/zhbs/output /workspace/data/zhbs/logs

echo "Install complete."
echo "Next:"
echo "  cp deploy/env.example .env"
echo "  edit config.yaml"
echo "  bash deploy/start_mcp.sh"
