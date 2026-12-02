<div align="center">
  <img src="./assets/logo.svg" width="96" height="96" alt="Antigravity Office Preview Logo" />
  <h1>Antigravity Office &amp; Document Preview</h1>
  <p><strong>Native, 100% offline Word (<code>.docx</code>), Excel (<code>.xlsx</code>/<code>.csv</code>), PowerPoint (<code>.pptx</code>), and PDF previewer for Google Antigravity.</strong></p>

  <p>
    <a href="./README.zh-CN.md">简体中文文档</a> •
    <a href="#features">Features</a> •
    <a href="#quick-install">Quick Install</a> •
    <a href="#architecture">Architecture</a> •
    <a href="#safety--tos-compliance">100% ToS Safe</a>
  </p>

  <p>
    <a href="https://github.com/yuhexin/antigravity-office-preview/actions/workflows/ci.yml"><img src="https://github.com/yuhexin/antigravity-office-preview/actions/workflows/ci.yml/badge.svg" alt="CI" /></a>
    <img src="https://img.shields.io/badge/Google_Antigravity-Plugin_%26_MCP_App-2563eb" alt="Antigravity Plugin" />
    <img src="https://img.shields.io/badge/Offline_CSP-100%25_Local-10b981" alt="100% Offline" />
    <img src="https://img.shields.io/badge/Account_Ban_Risk-Zero_(Official_API)-059669" alt="Zero Ban Risk" />
    <img src="https://img.shields.io/badge/License-MIT-64748b" alt="MIT License" />
  </p>
</div>

---

## Why This Plugin?

Google Antigravity's built-in `fileView` side pane renders code and Markdown, but clicking generated `.docx`, `.xlsx`, or `.pptx` binary files cannot render rich Office layouts out of the box.

**Antigravity Office & Document Preview** bridges that gap natively using the official **MCP Apps (`SEP-1865`) + Antigravity Custom File Viewer (`"type": "file"`)** architecture:

- **Click Blue File Links -> Instant Side-Pane Preview (`"type": "file"`)**: Replaces Antigravity's `"Preview is not available for this file type"` screen for `.docx`, `.xlsx`, `.xls`, `.csv`, `.tsv`, and `.pptx`. Simply click any blue `[file.docx](file:///...)` link in chat—or click a file in the explorer—and it renders immediately in the right-hand tab!
- **Bidirectional AI Context (Select -> Chat)**: Highlight paragraphs in Word or Shift-click cell ranges in Excel and click **"Attach to Next Message"** (`ui/update-model-context`) to send exact Markdown slices back to the agent!
- **Optional Workspace Browser & Inline Cards**: Open the workspace Office browser anytime from the side pane **`+`** menu (`aux_pane`), or render compact inline cards in chat when requested.
- **Zero-Dependency Runtime**: Runs out of the box via Antigravity's built-in bundled Node.js (`dist/server.mjs`, zero `npm install` needed), plus a native Windows PowerShell/.NET CLI script (`scripts/windows-mcp-server.ps1`).

---

## Features

| Format | Capabilities |
| :--- | :--- |
| **Word (`.docx`)** | Headings (`H1`–`H4`) + clickable Outline TOC, bold/italic/underline/color/highlight runs, lists, merged tables (`gridSpan`/`vMerge`), headers/footers, and embedded images (`blob:` URLs). |
| **Excel & Delimited (`.xlsx`, `.xls`, `.csv`, `.tsv`)** | Multi-sheet bottom tabs, Excel date serial formatting, sticky row/column headers (`A, B, C…`), live row filter, numeric `Count / Sum / Avg` status bar, and cell-range Markdown export to chat. |
| **PowerPoint (`.pptx`)** | Switch between **Single-Slide Deck Mode** (`←` / `→` keyboard navigation) and **Waterfall Storyboard Mode**, preserving EMU layout geometry, tables, images, and **Speaker Notes**. |
| **PDF (`.pdf`)** | Offline page count & text excerpt inspector plus one-click bridge to Antigravity's native vector PDF tab (`com.google.antigravity/toggle-aux-pane`). |
| **Theme & Paper Mode** | Syncs automatically with Antigravity Light/Dark themes (`onhostcontextchanged`), with a one-click **Paper Mode** toggle to keep realistic white pages in dark mode. |

---

## Safety & ToS Compliance

- **Zero Reverse Proxy / Zero OAuth Touching**: Does **not** touch user credentials, OAuth tokens, or model traffic.
- **Zero Client Patching / No DLL Injection**: Never modifies Antigravity's Electron binaries or `config.json`.
- **100% Local Sandboxed Rendering**: Strict `default-src 'none'` CSP single-file bundle (`~78 KB`); documents never leave your machine.

---

## Quick Install

### Option A: Antigravity CLI (`agy`)

```bash
agy plugin install https://github.com/yuhexin/antigravity-office-preview
```

### Option B: Windows (Works With or Without Node.js!)

Clone or download this repository, then double-click **`install.cmd`** or run in PowerShell:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install.ps1
```

> Uses `"command": "node"` (`dist/server.mjs`), which automatically runs on system Node.js or Antigravity's built-in bundled Node.js runtime—no manual Node.js setup required.

### Option C: macOS / Linux

```bash
git clone https://github.com/yuhexin/antigravity-office-preview.git
cd antigravity-office-preview
bash ./scripts/install.sh
```

After installation, open **Antigravity -> Customizations -> Plugins** to verify **Office & Document Preview** is enabled, or launch **Office Preview** anytime from the side pane **`+`** menu!

---

## Architecture

```text
antigravity-office-preview/
├── plugin.json                  # Official Antigravity plugin manifest
├── mcp_config.json              # Namespaced MCP stdio server registration
├── assets/logo.svg              # High-contrast vector icon
├── rules/AGENTS.md              # Auto-triggers visual preview on Office workflows
├── skills/office-preview/       # Agent playbook for previewing & outline extraction
├── dist/
│   ├── app.html                 # Prebuilt self-contained MCP App (~78 KB, CSP-clean)
│   └── server.mjs               # Zero-dependency Node.js >= 18 MCP stdio server
├── src/web/                     # Modular frontend source (bridge, OOXML zip, parsers)
├── scripts/
│   ├── windows-mcp-server.ps1   # Native Windows .NET fallback when Node.js is absent
│   ├── bundle-singlefile.mjs    # Deterministic single-file HTML bundler
│   ├── install.ps1 / install.sh # Cross-platform installers
│   └── generate-samples.ps1     # Generates sample .docx/.xlsx/.pptx/.csv fixtures
├── examples/                    # Ready-to-preview sample Office files
└── tests/                       # Automated end-to-end MCP JSON-RPC test suites
```

### Key Engineering Decisions

1. **Bypassing the 1 MiB Trajectory Cap**: `preview_office_file` returns compact metadata (`< 400 KB`), while large Office files stream in 512 KB Base64 chunks through the `visibility: ["app"]` tool `app_read_file_chunk`.
2. **Zero External Dependencies in Browser**: Uses Chromium's built-in C++ `DecompressionStream("deflate-raw")` and `DOMParser` to unpack and render OOXML archives cleanly inside isolated iframes.

---

## License

Released under the [MIT License](./LICENSE).
