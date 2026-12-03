<div align="center">
  <img src="./assets/logo.svg" width="88" height="88" alt="Office & Document Preview Logo" />
  <h1>Office &amp; Document Preview for Antigravity</h1>
  <p><strong>专为 Google Antigravity 打造的轻量级纯离线 Word (<code>.docx</code>)、Excel (<code>.xlsx</code>/<code>.csv</code>/<code>.tsv</code>)、PowerPoint (<code>.pptx</code>) 与 PDF 预览及框选批注插件。</strong></p>

  <p>
    <a href="./README.md">English Documentation</a> •
    <a href="#核心亮点">核心亮点</a> •
    <a href="#核心特性">核心特性</a> •
    <a href="#安装方式">安装方式</a> •
    <a href="#项目结构">项目结构</a>
  </p>

  <p>
    <a href="https://github.com/yuhexin/antigravity-office-preview/actions/workflows/ci.yml"><img src="https://github.com/yuhexin/antigravity-office-preview/actions/workflows/ci.yml/badge.svg" alt="CI" /></a>
    <img src="https://img.shields.io/badge/Google_Antigravity-Plugin_%26_MCP_App-2563eb" alt="Antigravity Plugin" />
    <img src="https://img.shields.io/badge/Offline_CSP-100%25_Local-10b981" alt="100% Offline" />
    <img src="https://img.shields.io/badge/零外部依赖-Zero_Deps-0ea5e9" alt="Zero Dependencies" />
    <img src="https://img.shields.io/badge/License-MIT-64748b" alt="MIT License" />
  </p>
</div>

---

## 解决什么痛点？

Google Antigravity 内置的文件查看器仅支持代码与 Markdown，点击 `.docx`、`.xlsx`、`.pptx` 等办公文档链接时会显示 *"Preview is not available for this file type"*。

本插件基于官方 **MCP Apps (`SEP-1865`)** 与 **自定义文件查看器（`"type": "file"`）** 标准开发，100% 本地离线运行，**极简轻量**：

<h2 id="核心亮点">核心亮点</h2>

1. **真正轻量化：零开机后台、零硬盘缓存垃圾、零锁原文件**
   - **绝不开机常驻**：Windows 下按需拉起热 Worker（复用 `Windows.Data.Pdf` WinRT 与懒加载 Word COM），**闲置 90 秒或关闭 Antigravity 自动彻底销毁**，零孤儿 `WINWORD.EXE` 残留。
   - **不占长期硬盘空间**：彻底不做持久化磁盘缓存；单页 PNG 直接通过内存流渲染（硬盘 0 张散落图片），临时 PDF 仅暂存于系统临时目录（最多保留最近 2 份），退出软件自动整夹清除。
   - **不锁原文件**：导出前先复制临时只读副本，用完即删——侧栏看报告的同时，AI 随时可修改原 `.docx` 绝不报权限占用错误。
2. **两阶段极速出首屏 + AI 输出时后台静默预热**
   - **智能分流渐进加载**：≤ 4 页短文档一步直接出全文；长文档（如几十页含大图的课程报告）优先极速导出并渲染 **前 4 页**（屏幕优化 PDF），其余页后台静默补全，同时自动更新横版页面比例与 `Vector PDF ↗`。
   - **后台非阻塞预热**：AI 生成或修改完文档后，在输出文字总结时顺手调用 `prewarm_office_preview`（`< 5ms` 立即返回），悄悄完成准备。
3. **左侧栏自由切换点击方式 + 工具栏一键本机编辑**
   - 点击左侧插件栏 **`Office Preview`**，顶部可直接切换点击对话中蓝色文件链接时的默认方式：
     - **「侧栏无锁预览（默认）」**：原版排版快览、不锁原文件、支持画框批注。
     - **「直接用本机 Office 打开」**：点蓝字（或插件列表）直接前台呼出电脑上的 Word / Excel / PowerPoint 打开原文件。
   - 侧栏预览工具栏常驻 **`📝 本机编辑`** 按钮，随时一键交给桌面端 Office 软件精修。
4. **页面红框批注工作台（含一键「删除」快捷项）**
   - 预览原生排版时点击 **`✏️ 批注`**（或直接按住 `Alt + 拖拽`）在页面上画红框圈出不满意的段落、公式或图表；
   - 框旁即时浮窗内置 **`🗑️ 删除`** 一键快捷标注（点一下直接生成“删除”批注，免重复打字），附带 `✏️ 精简重写`、`📐 调排版`、`📊 核对数据` 与自由修改建议输入；
   - 自动按原图分辨率裁切带上下文留白的红框局部 PNG 截图，支持 **「🚀 发给 AI 修改」**、**「📎 附带到下条消息」** 与 **「📋 复制清单」**。

---

## 核心特性

- **Word (`.docx`)**：**Native 模式** 调用本机 Word / LibreOffice 100% 还原分页、横竖版混排、页眉页脚、公式与 `.emf`/`.wmf` 矢量图，支持一键弹出原生矢量 PDF 标签页；**Web 模式** 零依赖极速解析多级标题大纲、编号列表、合并表格与图片，支持划词发送给 AI。
- **Excel / 表格 (`.xlsx`, `.csv`, `.tsv`)**：底部多 Sheet 切换、合并单元格、Excel 日期格式化、冻结表头、实时过滤高亮、`点击 + Shift点击` 框选单元格并自动统计 `Count / Sum / Avg`，支持 `.csv` / `.tsv` 在线双击编辑保存。
- **PowerPoint (`.pptx`)**：原生排版或单页翻页（`←`/`→`）/ 全片瀑布流模式，支持 `slideLayout` 版式继承、组合图形、表格与 **演讲者备注（Speaker Notes）**。
- **PDF (`.pdf`)**：支持 WinRT / `pdftoppm` 原生分页渲染与离线文本预览，一键跳转 Antigravity 原生矢量 PDF 标签页。
- **全局体验**：支持 `60%–180%` 缩放比例记忆、跟随客户端深浅色主题及深色模式下白纸护眼切换（`Paper` 按钮）。

---

## 安装方式

### 方式一：下载 Release 压缩包双击安装（最简单，推荐 Windows 用户）

1. 点击页面右侧栏的 **[Releases](https://github.com/yuhexin/antigravity-office-preview/releases)**，下载最新的 `office-preview-v1.1.0.zip`。
2. 解压后，直接双击里面的 **`install.cmd`**，看到安装成功提示即可。
3. 打开 Antigravity 左侧 **Customizations -> Installed** 即可看到 **Office & Document Preview**（无需重启）。

### 方式二：使用 Antigravity CLI (`agy`)

```bash
agy plugin install https://github.com/yuhexin/antigravity-office-preview
```

### 方式三：macOS / Linux 安装

```bash
git clone https://github.com/yuhexin/antigravity-office-preview.git
cd antigravity-office-preview
bash ./scripts/install.sh
```

---

## 项目结构

```text
antigravity-office-preview/
├── plugin.json                # Antigravity 插件清单（符合 v1 官方 Schema）
├── mcp_config.json            # MCP stdio 服务配置
├── install.cmd                # Windows 一键双击安装脚本（CRLF ASCII）
├── assets/logo.svg            # 插件图标
├── dist/app.html              # 预构建单文件沙箱前端（zero external requests CSP）
├── rules/AGENTS.md            # 文档链接、后台预热与批注截图读取规范
├── skills/office-preview/     # 文档大纲提取、预热与预览技能说明
├── scripts/
│   ├── mcp-server.mjs         # 零依赖 Node.js >= 18 MCP 服务端（14 个工具）
│   ├── native-renderer.mjs    # 按需热 Worker、两阶段导出、WinRT/LibreOffice 与批注暂存
│   ├── build.mjs              # 隔离模块打包器与 Release ZIP 构建脚本
│   └── install.sh             # macOS / Linux 安装脚本
├── src/web/                   # 模块化前端源码
│   ├── app.html, styles.css   # 顶栏工具条与宿主自适应主题样式
│   ├── bridge.js              # SEP-1865 + Antigravity 扩展协议桥
│   ├── annotator.js           # 页面红框批注工作台与 <canvas> 局部高清裁图
│   ├── zip.js                 # 零依赖浏览器端 OOXML/ZIP 解析器
│   ├── parsers/               # docx.js, xlsx.js, pptx.js, pdf.js, native.js
│   └── main.js                # 主控、左侧栏点击行为设置与热重载保护
└── tests/server.test.mjs      # 端到端 MCP JSON-RPC 自动化测试
```

## 本地开发

```bash
npm run build    # 重新打包 dist/app.html
npm test         # 运行端到端自动化测试
npm run release  # 生成干净的 office-preview-v1.1.0.zip
```

## 开源协议

基于 [MIT License](./LICENSE) 开源。
