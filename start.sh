#!/bin/sh
set -eu

APP_PORT="${PORT:-8080}"
STREAMLIT_BASE_URL_PATH="${STREAMLIT_BASE_URL_PATH:-}"

set -- \
  --server.port="$APP_PORT" \
  --server.address=0.0.0.0 \
  --server.headless=true \
  --browser.gatherUsageStats=false

if [ -n "$STREAMLIT_BASE_URL_PATH" ]; then
  set -- "$@" --server.baseUrlPath="$STREAMLIT_BASE_URL_PATH"
fi

echo "=== Khoi dong Streamlit tren port ${APP_PORT} ==="
exec streamlit run app.py "$@"
