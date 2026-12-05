#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"

PORT="${1:-8765}"
URL="http://127.0.0.1:${PORT}/"

# 自动检查依赖，缺少则尝试安装
if ! python3 -c "import PIL, numpy" >/dev/null 2>&1; then
  echo "检测到缺少依赖（Pillow / numpy），正在自动安装..."
  python3 -m pip install -r requirements.txt
fi

echo "============================================"
echo "  手写工坊 · 本地版 (Linux / macOS)"
echo "  地址: ${URL}"
echo "  启动后会自动打开浏览器，按 Ctrl+C 停止服务"
echo "============================================"

# 延迟 1 秒自动打开浏览器
(
  sleep 1
  if command -v xdg-open >/dev/null 2>&1; then
    xdg-open "${URL}" >/dev/null 2>&1 || true
  elif command -v open >/dev/null 2>&1; then
    open "${URL}" >/dev/null 2>&1 || true
  fi
) &

exec python3 server.py --port "${PORT}"
