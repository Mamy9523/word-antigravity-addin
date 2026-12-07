#!/usr/bin/env bash
set -euo pipefail

# Mac 版 Word 本地插件安装脚本
# 注意：本脚本会修改 macOS 钥匙串（安装 localhost 开发证书）并向 Word 沙盒目录复制 manifest.xml

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
WEF_DIR="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"

echo "=== 第 1 步：安装并信任本地 HTTPS 开发证书（macOS 可能会弹窗要求输入密码/指纹） ==="
npx --yes office-addin-dev-certs install

echo "=== 第 2 步：侧载 manifest.xml 到 Mac 版 Microsoft Word 本地加载项目录 ==="
mkdir -p "$WEF_DIR"
cp "$SCRIPT_DIR/manifest.xml" "$WEF_DIR/antigravity-word-addin.xml"

echo "✅ 安装完成！已写入: $WEF_DIR/antigravity-word-addin.xml"
echo "👉 下一步操作："
echo "   1. 完全退出并重新打开 Microsoft Word（Cmd+Q 后再启动）"
echo "   2. 在终端运行 ./start.sh 启动本地服务"
echo "   3. 在 Word 顶部「开始」选项卡右侧点击「Antigravity 共创」即可使用"
