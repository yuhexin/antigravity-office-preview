# Changelog

All notable changes to this project will be documented in this file.

## [1.0.0] - 2026-12-02

### Added
- Native Google Antigravity MCP App (`ui://office-preview/app.html`) with `aux_pane`, `global`, and inline chat entrypoints.
- Offline OOXML & tabular renderers for Word (`.docx`), Excel (`.xlsx`, `.xls`, `.csv`, `.tsv`), PowerPoint (`.pptx` deck + waterfall modes + speaker notes), and PDF (`.pdf`).
- Bidirectional AI collaboration: select text or spreadsheet cell ranges to attach directly to the next chat message (`ui/update-model-context`) or ask Antigravity immediately (`ui/message`).
- Live file-watcher reload (`app_stat_file`) when AI agents modify local documents.
- Dual-runtime MCP stdio server: zero-dependency Node.js ESM (`dist/server.mjs`) plus automatic Windows PowerShell/.NET fallback (`scripts/windows-mcp-server.ps1`) when Node.js is absent.
