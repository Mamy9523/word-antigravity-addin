# Word-Antigravity 共创助手（macOS Microsoft Word 本地插件）

一个轻量、免费、零第三方中转的 **macOS Microsoft Word（Office.js）本地插件**：在 Word 右侧任务窗格中直接调用 **Antigravity CLI（`agy`）** 或任何 **OpenAI 兼容模型（OpenAI / DeepSeek / OpenRouter / 本地 Ollama 等）**，实现「划选句子 → 协同润色/挑刺 → 修订模式（Track Changes）或批注写回」的无缝写作体验。

---

## 核心特性

* **双引擎支持（无需绑定单一工具）**：
  * **Antigravity 模式**：直连本机 `agy` CLI，支持多轮对话续接、对话命名，以及**只读引用 Antigravity 桌面端工作区历史对话**（自动读取真实标题与 Markdown 产物）。
  * **OpenAI 兼容模式**：**未安装 Antigravity 也可直接使用**。内置 OpenAI、DeepSeek、OpenRouter、本地 Ollama 一键预设，支持任意兼容 `/v1/chat/completions` 的接口与多轮对话。
* **选区感知与上下文可控**：自动或手动读取 Word 中当前选中的句子；支持按需勾选「附带全文上下文」或挂载本地参考资料目录（默认全部关闭，保护未公开文稿）。
* **多维快捷共创**：内置「学术润色」「精简压缩」「逻辑挑刺」「扩写充实」「中英互译」快捷按钮，支持思考深度切换与随时停止生成。
* **结构化输出与 Word 原生写回**：自动分离模型返回的 `<revised>`（纯净改写文本）与 `<explanation>`（修改理由），提供 4 种写回操作：
  * **修订替换（推荐）**：自动切换 Word 原生修订模式（Track Changes）后替换选区，修改痕迹清晰可审阅、可一键接受或拒绝；
  * **插入批注**：保留原文不变，把修改建议直接挂在右侧批注栏；
  * **直接替换 / 复制**：干净替换（支持 `Cmd + Z` 撤销）或复制到剪贴板。

---

## 隐私与安全设计

* **仅监听本机回环地址**：HTTPS 服务严格绑定 `127.0.0.1:38443`，局域网和公网均无法访问。
* **零第三方中转**：直连本机 `agy` 或你自己在浏览器里填写的 API 端点，不经过任何第三方插件平台。
* **密钥仅存浏览器本地**：OpenAI 兼容模式下的 `API Key` 只保存在当前 Word 加载项页面的 `localStorage` 中，绝不写入服务端文件或日志文件。
* **默认最小传输与沙盒隔离**：默认仅发送选中的那一句话，「附带全文上下文」与「引用桌面端对话」均默认关闭；`agy` 默认在空目录 `sandbox_cwd/` 中运行。
* **手稿零日志落盘**：`server.mjs` 不在控制台打印、也不向本地日志文件写入任何手稿正文、对话标题或模型回复。

---

## 环境要求

* **操作系统**：macOS
* **Microsoft Word**：Word for Mac（推荐 Microsoft 365 订阅版或 Word 2021 及以上，以获得完整的修订模式与批注 API 支持）
* **Node.js**：`v22.5.0` 及以上（项目零第三方 npm 运行时依赖）
* **AI 后端（二选一即可）**：
  * 已安装并登录的本机 `agy`（Antigravity CLI）；或
  * 任意 OpenAI 兼容 API Key（OpenAI / DeepSeek / OpenRouter 等）或本地运行的 **Ollama**

---

## 安装与侧载（仅需一次）

### 方式一：直接下载 Release 压缩包（推荐）
前往 [GitHub Releases](https://github.com/Mamy9523/word-antigravity-addin/releases) 下载最新的 `word-antigravity-addin-v*-macos.zip` 并解压，在终端进入解压目录：
```bash
cd word-antigravity-addin
chmod +x install_mac_word.sh start.sh
```

### 方式二：通过 Git 克隆仓库
```bash
git clone https://github.com/Mamy9523/word-antigravity-addin.git
cd word-antigravity-addin
```

---

### 安装本机受信任 HTTPS 证书并侧载到 Word
Mac 版 Word 强制要求本地插件走受信任的 HTTPS 连接。运行安装脚本：
```bash
./install_mac_word.sh
```
脚本会自动完成两件事：
1. 调用 `npx --yes office-addin-dev-certs install` 生成并信任 `~/.office-addin-dev-certs/localhost.crt`（macOS 可能会弹窗要求输入密码或指纹确认）；
2. 将 `manifest.xml` 复制到 Mac 版 Word 本地加载项目录 `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/antigravity-word-addin.xml`。

> **提示（macOS 沙盒权限拦截）**：如果你在第三方终端或 IDE 内运行脚本时，第 2 步提示 `mkdir: .../Containers/com.microsoft.Word/...: Operation not permitted`，说明受 macOS 容器隐私保护限制。请直接打开系统自带的 **「终端（Terminal）」** 手动执行以下两行（或通过「访达」按 `Cmd + Shift + G` 前往该目录新建 `wef` 文件夹并放入重命名后的 `manifest.xml`）：
> ```bash
> mkdir -p ~/Library/Containers/com.microsoft.Word/Data/Documents/wef
> cp manifest.xml ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/antigravity-word-addin.xml
> ```

### 首次在 Word 中激活插件
1. 按 `Cmd + Q` **完全退出并重新打开 Microsoft Word**，新建或打开任意 `.docx` 文档；
2. 在顶部菜单栏点击 **「插入」→「加载项」→「我的加载项」**（或点击「开始」选项卡右侧的加载项图标），在列表中找到 **「Antigravity 共创助手」** 点击加载；
3. 激活后，Word 顶部 **「开始」** 选项卡最右侧会出现 **「Antigravity 共创」** 按钮。

---

## 日常使用与 OpenAI 兼容配置

1. 启动本地桥接服务（使用期间保持终端窗口运行）：
   ```bash
   ./start.sh
   # 或使用 npm start
   ```
2. 在 Word 顶部 **「开始」** 选项卡点击 **「Antigravity 共创」** 打开右侧边栏；
3. **选择引擎**：
   * 若本机已装 `agy`，默认可使用 **Antigravity** 模式（也可随时切换到 **OpenAI 兼容**）；
   * 若本机未装 `agy`，侧边栏会自动切到 **OpenAI 兼容** 模式，可点击 **OpenAI / DeepSeek / OpenRouter / Ollama** 一键填入默认端点，再输入你的 `API Key`（Ollama 本地模型可留空）和 `Model` 名称即可。
4. 在正文中选中一句话，点击快捷按钮或输入修改要求，随后点击 **「修订替换」** 或 **「插入批注」**。

---

## 目录结构

```text
word-antigravity-addin/
├── server.mjs             # 单进程 Node.js HTTPS 服务（agy CLI + OpenAI 兼容双引擎）
├── manifest.xml           # Microsoft Word (Office.js) 插件清单
├── public/
│   ├── taskpane.html      # Word 右侧任务窗格界面
│   ├── taskpane.css       # 窄栏适配样式
│   ├── taskpane.js        # Office.js 选区读取、SSE 接收与修订/批注写回逻辑
│   └── assets/            # 插件图标 (32 / 64 / 80 px)
├── scripts/
│   └── build_release.sh   # 打包干净的 GitHub Release 压缩包与发布说明
├── sandbox_cwd/           # agy 默认空沙盒工作目录
├── install_mac_word.sh    # 本机开发证书安装与 Word 侧载脚本
├── start.sh               # 本地服务一键启动脚本
├── package.json
├── LICENSE                # MIT License
└── .gitignore
```

---

## 常见排障

* **Word 里看不到「Antigravity 共创」按钮**：确认已打开具体文档（非启动页），按上文「首次在 Word 中激活插件」在「我的加载项」里点选一次；确认 `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/antigravity-word-addin.xml` 存在，且 Word「设置 → 隐私」中开启了可选连接体验。
* **侧边栏显示空白或提示证书错误**：确认已运行 `./install_mac_word.sh` 信任 `localhost` 开发证书，且 `./start.sh` 正在运行中（可通过 `curl -sk https://localhost:38443/api/health` 验证）。
* **「修订替换」提示版本不支持**：部分非订阅旧版 Word 不支持通过 Office.js 切换 `changeTrackingMode`，插件会自动降级为直接替换（支持 `Cmd + Z` 撤销），也可改用「插入批注」或「复制」。

---

## License

本项目基于 [MIT License](LICENSE) 开源。
