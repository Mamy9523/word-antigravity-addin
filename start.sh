#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR"

if ! command -v agy >/dev/null 2>&1; then
  echo "ℹ️  未检测到 agy CLI，将以 OpenAI 兼容模式运行（支持 OpenAI / DeepSeek / OpenRouter / Ollama 等）。"
else
  echo "✅ 检测到 Antigravity CLI (agy)，支持双引擎切换。"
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
