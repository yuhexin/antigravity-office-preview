<div align="center">
  <img src="./assets/logo.svg" width="96" height="96" alt="Antigravity Office Preview Logo" />
  <h1>Antigravity Office &amp; Document Preview</h1>
  <p><strong>专为 Google Antigravity 打造的原生纯离线 Word (<code>.docx</code>)、Excel (<code>.xlsx</code>/<code>.csv</code>)、PowerPoint (<code>.pptx</code>) 与 PDF 预览插件。</strong></p>

  <p>
    <a href="./README.md">English Documentation</a> •
    <a href="#核心特性">核心特性</a> •
    <a href="#一键安装">一键安装</a> •
    <a href="#账号安全与合规声明">零封号风险声明</a> •
    <a href="#目录结构与架构">项目架构</a>
  </p>
</div>

---

## 解决什么痛点？

Google Antigravity 对话中的原生蓝色文件链接（`file:///...`）默认调用内置文本查看器，只能直接渲染代码与 Markdown，遇到 `.docx`、`.xlsx`、`.pptx` 等二进制 OOXML 办公文档时会乱码或无法打开。

本项目严格基于官方支持的 **Plugin + MCP Apps (`SEP-1865`, `ui://`) + Antigravity 原生文件查看器（`"type": "file"` 入口）** 标准开发：

1. **点击对话蓝色文件链接，右侧直接渲染**：插件通过官方 `"type": "file"` 扩展点接管 `.docx`、`.xlsx`、`.xls`、`.csv`、`.tsv`、`.pptx` 文件类型，直接替换原生的 *"Preview is not available for this file type"* 提示！在对话里点任何蓝色文档链接，或在文件树里点击文件，都会直接在右侧标签页打开真实排版预览，无需通过“插件浏览器找文件”。
2. **选中内容一键反推回对话（双向协作）**：在 Word 中划选段落，或在 Excel 中 `Click + Shift-Click` 框选单元格区域，点击底部 **「Attach to Next Message」**，即可将选区转为结构化 Markdown 胶囊挂载到下一条提问中！
3. **零依赖开箱即用**：无需执行 `npm install`，直接复用 Antigravity 内置 Node.js 运行 [dist/server.mjs](file:///d:/反重力/antigravity-office-preview/dist/server.mjs)；同时仓库附带原生 Windows PowerShell/.NET 独立脚本以供命令行测试。

---

## 账号安全与合规声明

- **0% 封号风险**：绝不提取、触碰或反代任何 Google OAuth 令牌与模型接口，完全运行在官方扩展沙箱边界内。
- **零客户端篡改**：不注入任何 DLL（如 `winmm.dll`），不修改 Antigravity 客户端文件或 `config.json`。
- **100% 本地离线**：前端单文件体积仅约 `78 KB`，严格遵守 `default-src 'none'` 离线 CSP 策略，文档绝不上传任何第三方服务器。

---

## 核心特性

- **Word (`.docx`)**：支持多级标题与侧边栏目录大纲跳转、加粗/斜体/下划线/颜色/高亮/字号、项目符号列表、跨行跨列合并表格（`gridSpan` / `vMerge`）、页眉页脚及内嵌图片渲染。
- **Excel / 表格 (`.xlsx`, `.xls`, `.csv`, `.tsv`)**：底部多 Sheet 标签页切换、Excel 序列号日期自动格式化、冻结行列头（`A, B, C...`）、实时关键字过滤、选中数值自动统计（`Count / Sum / Avg`）及选区一键导出 Markdown。
- **PowerPoint (`.pptx`)**：支持 **单页幻灯片模式（键盘 `←`/`→` 翻页）** 与 **全片瀑布流模式** 一键切换，保留版式坐标、表格、图片与 **演讲者备注（Speaker Notes）**。
- **PDF (`.pdf`)**：离线提取页数与文本摘要，并提供一键跳转至 Antigravity 原生标签页查看完整矢量 PDF。
- **深浅色主题同步 + 白纸护眼开关**：自动跟随 Antigravity 主题切换，且支持在深色模式下保持文档纸张白底（`Paper` 开关）。

---

## 一键安装

### 方式一：Windows 一键安装（无需预装 Node.js 也可运行）

克隆或下载本仓库后，直接双击根目录的 **`install.cmd`**，或在 PowerShell 中运行：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install.ps1
```

### 方式二：macOS / Linux（需 Node.js >= 18）

```bash
git clone https://github.com/yuhexin/antigravity-office-preview.git
cd antigravity-office-preview
bash ./scripts/install.sh
```

### 方式三：使用官方 `agy` CLI（将本仓库上传至你的 GitHub 后）

```bash
agy plugin install https://github.com/yuhexin/antigravity-office-preview
```

安装完成后，可在 Antigravity 左侧 **Customizations -> Plugins** 中看到 **Office & Document Preview**，也可以直接把 `examples/` 目录下的示例 `.docx` / `.xlsx` / `.pptx` 拖入面板体验！

---

## 目录结构与架构

- `plugin.json` / `mcp_config.json`：官方标准插件与 MCP 服务配置。
- `dist/app.html`：预构建好的单文件沙箱前端（无任何外链请求）。
- `dist/server.mjs`：零第三方 npm 运行时依赖的跨平台 Node.js MCP 服务端（支持 512 KB 分块流式传输，突破 1 MiB 轨迹限制）。
- `scripts/windows-mcp-server.ps1`：Windows 无 Node 环境下的原生 `.NET` 等价 MCP 服务端。
- `src/web/`：模块化前端源码（MCP Apps 协议桥接、基于浏览器原生 `DecompressionStream` 的 ZIP/OOXML 解析器与四类渲染器）。
- `tests/`：跨平台自动化端到端 JSON-RPC 测试套件。

---

## 开源协议

基于 [MIT License](./LICENSE) 开源，欢迎自由修改、分发与发布到 GitHub！
