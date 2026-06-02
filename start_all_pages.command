#!/bin/zsh

set -u

PROJECT_DIR="$(cd "$(dirname "$0")" && pwd)"
PYTHON_BIN="python3"
LOG_DIR="$PROJECT_DIR/logs"

mkdir -p "$LOG_DIR"
cd "$PROJECT_DIR" || exit 1

echo "Starting Streamlit pages from:"
echo "$PROJECT_DIR"
echo

ensure_dependency() {
  "$PYTHON_BIN" - <<'PY' >/dev/null 2>&1
import altair
import numpy
import openpyxl
import pandas
import streamlit
PY
  if [ $? -ne 0 ]; then
    echo "Installing missing Python dependencies"
    "$PYTHON_BIN" -m pip install -r requirements.txt
  fi
}

stop_port() {
  local port="$1"
  local pids
  pids=$(lsof -tiTCP:"$port" -sTCP:LISTEN 2>/dev/null || true)
  if [ -n "$pids" ]; then
    echo "Port $port is already in use. Stopping old process..."
    echo "$pids" | xargs kill
    sleep 1
  fi
}

start_app() {
  local name="$1"
  local file="$2"
  local port="$3"
  local log_file="$LOG_DIR/${name}.log"

  stop_port "$port"
  echo "Starting $name on http://127.0.0.1:$port"
  "$PYTHON_BIN" -m streamlit run "$file" \
    --server.port "$port" \
    --server.address 127.0.0.1 \
    --server.headless true \
    > "$log_file" 2>&1 &
}

ensure_dependency

start_app "pickup_workflow" "app_pickup_workflow.py" 8502
start_app "pickup_dashboard" "app_unified_pickup_dashboard.py" 8503

sleep 4

open "http://127.0.0.1:8502"
open "http://127.0.0.1:8503"

echo
echo "All pages started:"
echo "Self-pickup forecast console:     http://127.0.0.1:8502"
echo "Self-pickup dashboard:          http://127.0.0.1:8503"
echo
echo "Logs are saved in:"
echo "$LOG_DIR"
echo
echo "Keep this terminal window open while using the pages."
echo "Close this window when you want to stop them."
echo

wait
