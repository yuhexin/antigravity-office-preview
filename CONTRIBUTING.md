# Contributing to Antigravity Office & Document Preview

Thank you for helping improve native document workflows in Google Antigravity!

## Development Setup

```bash
# 1. Rebuild the self-contained single-file MCP App HTML (`dist/app.html`)
npm run build

# 2. Run the automated MCP stdio & OOXML parser test suite
npm test
```

On Windows without Node.js installed, you can also run the native PowerShell bundler and smoke tests directly:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\bundle-singlefile.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File .\tests\smoke-test.ps1
```

## Architecture Guardrails

1. **Zero Account / ToS Risk**: Never touch OAuth tokens, reverse-proxy model endpoints, or patch Antigravity binaries. Use only official Antigravity Plugin (`plugin.json`), MCP Server (`mcp_config.json`), and MCP Apps (`ui://`, SEP-1865) APIs.
2. **Strict Offline CSP**: Antigravity renders MCP Apps under `default-src 'none'`. All scripts and styles must be bundled inline inside `dist/app.html` (< 10 MiB), and embedded document images must use `blob:` or `data:` URLs.
3. **1 MiB Trajectory Cap**: Keep model-visible `CallToolResult` payloads compact; stream large document binaries exclusively via the `visibility: ["app"]` tool `app_read_file_chunk`.
