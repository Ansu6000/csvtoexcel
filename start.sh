#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"
PORT="${PORT:-8765}"

echo "Starting PureSheet on http://127.0.0.1:${PORT}"
if command -v open >/dev/null 2>&1; then
  (sleep 0.8 && open "http://127.0.0.1:${PORT}") &
fi
exec python3 app.py --port "${PORT}"
