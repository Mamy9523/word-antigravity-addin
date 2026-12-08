#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
ROOT_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"
cd "$ROOT_DIR"

VERSION="$(node -e "const p=require('./package.json'); console.log(p.version)")"
PKG_NAME="word-antigravity-addin"
DIST_DIR="$ROOT_DIR/dist"
STAGE_ROOT="$DIST_DIR/.stage"
STAGE_DIR="$STAGE_ROOT/$PKG_NAME"
ZIP_NAME="${PKG_NAME}-v${VERSION}-macos.zip"
ZIP_PATH="$DIST_DIR/$ZIP_NAME"
NOTES_PATH="$DIST_DIR/RELEASE_NOTES_v${VERSION}.md"

rm -rf "$STAGE_ROOT" "$ZIP_PATH"
mkdir -p "$STAGE_DIR/sandbox_cwd"

cp "$ROOT_DIR/server.mjs" "$STAGE_DIR/"
cp "$ROOT_DIR/manifest.xml" "$STAGE_DIR/"
cp "$ROOT_DIR/package.json" "$STAGE_DIR/"
cp "$ROOT_DIR/LICENSE" "$STAGE_DIR/"
cp "$ROOT_DIR/README.md" "$STAGE_DIR/"
cp "$ROOT_DIR/start.sh" "$STAGE_DIR/"
cp "$ROOT_DIR/install_mac_word.sh" "$STAGE_DIR/"
cp -R "$ROOT_DIR/public" "$STAGE_DIR/public"
cp "$ROOT_DIR/sandbox_cwd/.gitkeep" "$STAGE_DIR/sandbox_cwd/.gitkeep"

chmod +x "$STAGE_DIR/start.sh" "$STAGE_DIR/install_mac_word.sh"
find "$STAGE_DIR" -name '.DS_Store' -delete

(
  cd "$STAGE_ROOT"
  zip -r -q -X "$ZIP_PATH" "$PKG_NAME"
)

rm -rf "$STAGE_ROOT"

cat > "$NOTES_PATH" <<EOF
# Word-Antigravity 共创助手 v${VERSION}

一个轻量、免费、零第三方中转的 **macOS Microsoft Word（Office.js）本地共创插件**，支持 **Antigravity CLI（\`agy\`）** 与 **OpenAI 兼容接口（OpenAI / DeepSeek / OpenRouter / 本地 Ollama 等）** 双引擎切换。

## 本版本亮点

* **双引擎开箱即用**：
  * **Antigravity 模式**：直连本机 \`agy\` CLI，支持多轮共创续接、对话命名，以及只读引用 Antigravity 桌面端工作区对话真实标题与 Markdown 产物；
  * **OpenAI 兼容模式**：**无需安装 Antigravity** 也能直接下载使用，内置 OpenAI / DeepSeek / OpenRouter / Ollama 一键预设，支持流式输出与多轮对话（API Key 仅保存在本机浏览器 \`localStorage\`）。
* **Word 原生修订写回**：自动解析 \`<revised>\` 与 \`<explanation>\`，支持 **修订模式（Track Changes）替换**、**插入批注**、**直接替换**与**复制**。
* **隐私与安全**：仅监听 \`127.0.0.1:38443\`，默认仅发送选区文本，手稿正文与密钥零日志落盘。

## 快速安装（macOS）

1. 下载本页附件 \`${ZIP_NAME}\` 并解压，进入 \`${PKG_NAME}\` 目录；
2. 确认本机已安装 Node.js \`>= 22.5.0\`；
3. 运行一次性安装脚本（安装本机受信任 HTTPS 开发证书并侧载 \`manifest.xml\` 到 Word）：
   \`\`\`bash
   chmod +x install_mac_word.sh start.sh
   ./install_mac_word.sh
   \`\`\`
   *(如遇 macOS 沙盒提示 \`Operation not permitted\`，请在系统自带「终端」中手动将 \`manifest.xml\` 复制到 \`~/Library/Containers/com.microsoft.Word/Data/Documents/wef/antigravity-word-addin.xml\`。)*
4. 按 \`Cmd + Q\` 完全退出并重新打开 Word，打开任意文档后在 **「插入 → 加载项 → 我的加载项」** 中点击加载 **「Antigravity 共创助手」**；
5. 运行 \`./start.sh\` 启动本地服务，在 Word 顶部 **「开始」** 选项卡右侧点击 **「Antigravity 共创」** 即可使用。
EOF

echo "✅ 已生成 Release 压缩包: $ZIP_PATH"
echo "✅ 已生成 Release 说明:   $NOTES_PATH"
