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
export ZHBS_ALLOWED_ROOTS="${ZHBS_ALLOWED_ROOTS:-/workspace/zhbs:/workspace/data/zhbs/uploads:/workspace/data/zhbs/output}"
export ZHBS_MCP_TRANSPORT="${ZHBS_MCP_TRANSPORT:-streamable-http}"
export ZHBS_MCP_HOST="${ZHBS_MCP_HOST:-0.0.0.0}"
export ZHBS_MCP_PORT="${ZHBS_MCP_PORT:-8000}"

python -m zhbs.mcp_server
