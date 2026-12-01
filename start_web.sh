#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"

if [ -x "./venv/bin/python" ]; then
  exec ./venv/bin/python -m web_app.server --host 0.0.0.0 --port 8000 --open
else
  exec python3 -m web_app.server --host 0.0.0.0 --port 8000 --open
fi
