#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"

PYTHON_BIN="${PYTHON_BIN:-python3}"
VENV_DIR="$SCRIPT_DIR/.venv"
HOST="127.0.0.1"
PORT="${PORT:-7964}"
URL="http://${HOST}:${PORT}"

if [ ! -d "$VENV_DIR" ]; then
  echo "[TumorBoard Mate] Creating local Python virtual environment..."
  "$PYTHON_BIN" -m venv "$VENV_DIR"
fi

echo "[TumorBoard Mate] Ensuring dependencies are installed..."
"$VENV_DIR/bin/pip" install --quiet --disable-pip-version-check -r requirements.txt

echo "[TumorBoard Mate] Starting 100% offline local server at ${URL}"
echo "[TumorBoard Mate] Press Ctrl+C to stop."

# Open default browser shortly after server starts (best-effort)
(
  sleep 1.2
  if command -v open >/dev/null 2>&1; then
    open "$URL" >/dev/null 2>&1 || true
  elif command -v xdg-open >/dev/null 2>&1; then
    xdg-open "$URL" >/dev/null 2>&1 || true
  fi
) &

exec "$VENV_DIR/bin/uvicorn" app.main:app --host "$HOST" --port "$PORT"
