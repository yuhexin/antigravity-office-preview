<div align="center">
  <img src="./assets/logo.svg" width="88" height="88" alt="Office & Document Preview Logo" />
  <h1>Office &amp; Document Preview for Antigravity</h1>
  <p><strong>Lightweight, 100% offline Word (<code>.docx</code>), Excel (<code>.xlsx</code>/<code>.csv</code>/<code>.tsv</code>), PowerPoint (<code>.pptx</code>), and PDF previewer &amp; visual annotation plugin for Google Antigravity.</strong></p>

  <p>
    <a href="./README.zh-CN.md">简体中文文档</a> •
    <a href="#why-this-plugin">Highlights</a> •
    <a href="#features">Features</a> •
    <a href="#installation">Installation</a> •
    <a href="#architecture">Architecture</a>
  </p>

  <p>
    <a href="https://github.com/yuhexin/antigravity-office-preview/actions/workflows/ci.yml"><img src="https://github.com/yuhexin/antigravity-office-preview/actions/workflows/ci.yml/badge.svg" alt="CI" /></a>
    <img src="https://img.shields.io/badge/Google_Antigravity-Plugin_%26_MCP_App-2563eb" alt="Antigravity Plugin" />
    <img src="https://img.shields.io/badge/Offline_CSP-100%25_Local-10b981" alt="100% Offline" />
    <img src="https://img.shields.io/badge/Dependencies-Zero-0ea5e9" alt="Zero Dependencies" />
    <img src="https://img.shields.io/badge/License-MIT-64748b" alt="MIT License" />
  </p>
</div>

---

## Why This Plugin?

Google Antigravity's built-in file viewer only renders source code and Markdown, showing *"Preview is not available for this file type"* when clicking `.docx`, `.xlsx`, or `.pptx` links.

**Office & Document Preview** integrates with Antigravity's **MCP Apps (`SEP-1865`)** and **Custom File Viewer (`"type": "file"`)** APIs while keeping your system light and your source files unlocked:

- **Lightweight, Zero-Residue Architecture**:
  - **No startup daemons or persistent disk caches**: Uses an on-demand Windows worker (`Windows.Data.Pdf` WinRT + lazy Word COM) that **auto-exits after 90s idle** or when Antigravity closes, leaving zero orphan Office processes.
  - **Memory-stream page rendering**: Exported session PDFs live temporarily in the OS temp folder (max 2 recent docs) and are cleaned up on exit; rendered page PNGs never litter your disk.
  - **Zero source file locking**: Documents are copied to a short-lived temp staging file during export, so Antigravity can keep editing `.docx`/`.pptx` files with zero `PermissionError` locks.
- **Fast Progressive Native Layout + AI Background Prewarm**:
  - **Two-phase progressive loading** (for long `.docx` files): Exports and renders **Pages 1–4 first** (`OptimizeForOnScreen=1`) while completing the remaining pages in the background and dynamically updating landscape page dimensions. Short documents (`<= 4` pages) export in a single pass.
  - **Non-blocking prewarm**: Agents call `prewarm_office_preview` right after writing/editing an Office file (`< 5ms` return) so pages render while the reply is streamed.
  - **Web Mode Fallback**: Automatic zero-dependency DOM/spreadsheet parser (default for `.xlsx`/`.csv`/`.tsv`, and seamless fallback when neither Microsoft Office nor LibreOffice is installed).
- **Configurable Link Behavior & 1-Click Local Editing**:
  - Open **Office Preview** from the left plugin sidebar to choose what clicking blue `file:///...` links does: **Side-Pane Non-Locking Preview** (default) or **Direct Local Office Open** (foreground launch via native desktop app).
  - Use **`📝 Edit Locally`** in the preview toolbar anytime to open the active file in Word, Excel, or PowerPoint.
- **Visual Box-Selection Annotator (`✏️ Annotate` / `Alt + Drag`)**:
  - Draw red boxes directly over print-accurate pages.
  - Built-in **1-click `🗑️ Delete`** shortcut button (no repetitive typing) plus preset chips (`✏️ Rewrite`, `📐 Layout`, `📊 Verify Data`) and custom notes right beside the box.
  - Automatically crops a Retina context-padded PNG with red box highlighting and attaches the structured Markdown checklist + image snapshots (`annotation://...`) straight to chat.

---

## Features

| Format / Capability | Details |
| :--- | :--- |
| **Word (`.docx`)** | **Native Mode**: Print-accurate Microsoft Word / LibreOffice pagination, mixed Portrait & Landscape sections, formulas, `.emf`/`.wmf` graphics, and one-click `Vector PDF ↗`. **Web Mode**: Headings (`H1`–`H4`) TOC, numbering lists, merged tables, images, and text selection. |
| **Excel & Delimited (`.xlsx`, `.csv`, `.tsv`)** | Multi-sheet tabs, merged cells, Excel serial dates, sticky headers, instant filter search, `Click + Shift-Click` cell range selection with `Count / Sum / Avg`, and direct inline `.csv`/`.tsv` editing & saving. |
| **PowerPoint (`.pptx`)** | Native slide rendering or fast Web deck view (`←`/`→` slide navigation & waterfall view), `slideLayout` inheritance, group shapes, tables, and Speaker Notes. |
| **PDF (`.pdf`)** | WinRT / `pdftoppm` paginated native layout + Web `FlateDecode` outline fallback + native vector tab launch (`com.google.antigravity/toggle-aux-pane`). |
| **Toolbar & Comfort** | Cross-mode zoom (`60%–180%`), Dark/Light theme sync, **Paper** toggle for white sheets in dark mode, **✏️ Annotate**, and **📝 Edit Locally**. |

---

## Installation

### Option 1: Download Release ZIP (Recommended for Windows)

1. Open **[Releases](https://github.com/yuhexin/antigravity-office-preview/releases)** on the right sidebar and download `office-preview-v1.1.0.zip`.
2. Extract the archive and double-click **`install.cmd`**.
3. Open **Antigravity -> Customizations -> Installed** to see **Office & Document Preview** (no restart required).

### Option 2: Antigravity CLI (`agy`)

```bash
agy plugin install https://github.com/yuhexin/antigravity-office-preview
```

### Option 3: macOS / Linux

```bash
git clone https://github.com/yuhexin/antigravity-office-preview.git
cd antigravity-office-preview
bash ./scripts/install.sh
```

---

## Architecture

```text
antigravity-office-preview/
├── plugin.json                # Antigravity plugin manifest (v1 schema)
├── mcp_config.json            # MCP stdio server registration
├── install.cmd                # Double-click Windows CMD installer (CRLF ASCII)
├── assets/logo.svg            # Plugin icon
├── dist/app.html              # Single-file MCP App UI (default-src 'none' CSP)
├── rules/AGENTS.md            # Guidelines for links, prewarming & visual annotations
├── skills/office-preview/     # Agent skill for outline inspection & preview workflow
├── scripts/
│   ├── mcp-server.mjs         # Zero-dependency Node.js >= 18 MCP stdio server (14 tools)
│   ├── native-renderer.mjs    # On-demand warm worker, 2-phase export, WinRT/LibreOffice & annotation store
│   ├── build.mjs              # Isolated single-file bundler & Release ZIP packager
│   └── install.sh             # macOS / Linux installer
├── src/web/                   # Frontend source
│   ├── app.html, styles.css   # Toolbar & host-themed layout
│   ├── bridge.js              # SEP-1865 + Antigravity extensions bridge
│   ├── annotator.js           # Box-selection annotator & <canvas> snapshot cropper
│   ├── zip.js                 # Zero-dependency browser OOXML/ZIP reader
│   ├── parsers/               # docx.js, xlsx.js, pptx.js, pdf.js, native.js
│   └── main.js                # App controller, click-mode settings & live watcher
└── tests/server.test.mjs      # End-to-end MCP JSON-RPC automated test suite
```

## Development

```bash
npm run build    # Rebuild single-file dist/app.html
npm test         # Run end-to-end MCP server & parser tests
npm run release  # Package clean office-preview-v1.1.0.zip
```

## License

[MIT](./LICENSE)
