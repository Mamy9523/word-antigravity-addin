#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR"

if ! command -v agy >/dev/null 2>&1; then
  echo "❌ 未检测到 agy 命令，请先确认 Antigravity CLI 已正确安装并加入 PATH。"
  exit 1
fi

if ! command -v node >/dev/null 2>&1; then
  echo "❌ 未检测到 node 命令。"
  exit 1
fi

DEV_CERT="$HOME/.office-addin-dev-certs/localhost.crt"
DEV_KEY="$HOME/.office-addin-dev-certs/localhost.key"
LOCAL_CERT="$SCRIPT_DIR/certs/localhost.crt"
LOCAL_KEY="$SCRIPT_DIR/certs/localhost.key"

if [[ -f "$DEV_CERT" && -f "$DEV_KEY" ]]; then
  echo "✅ 检测到受信任开发证书: $DEV_CERT"
elif [[ -f "$LOCAL_CERT" && -f "$LOCAL_KEY" ]]; then
  echo "⚠️  未检测到 ~/.office-addin-dev-certs，将使用项目内自测证书 ($LOCAL_CERT)。"
  echo "   Mac Word 正式加载需要受信任证书，如未安装请先运行: ./install_mac_word.sh"
else
  echo "❌ 未找到可用 HTTPS 证书，请先运行: ./install_mac_word.sh"
  exit 1
fi

echo "🚀 正在启动 Word-Antigravity 本地共创服务 (https://127.0.0.1:38443)..."
exec node "$SCRIPT_DIR/server.mjs"
