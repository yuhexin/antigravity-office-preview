<#
.SYNOPSIS
  One-click Windows installer for Antigravity Office & Document Preview.
  Copies the plugin bundle and preserves `"command": "node"` in `mcp_config.json`
  so Antigravity runs `dist/server.mjs` using its built-in bundled Node.js runtime.
#>
param(
  [string]$TargetDir = (Join-Path $HOME ".gemini\config\plugins\office-preview")
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $PSScriptRoot

Write-Host "==> Installing Antigravity Office & Document Preview to: $TargetDir" -ForegroundColor Cyan

if (-not (Test-Path $TargetDir)) {
  New-Item -ItemType Directory -Force -Path $TargetDir | Out-Null
}

$CopyItems = @("plugin.json", "mcp_config.json", "README.md", "LICENSE", "assets", "rules", "skills", "dist", "scripts")
foreach ($item in $CopyItems) {
  $src = Join-Path $RepoRoot $item
  if (Test-Path $src) {
    $dest = Join-Path $TargetDir $item
    if ((Get-Item $src).PSIsContainer) {
      Copy-Item -Recurse -Force $src $TargetDir
    } else {
      Copy-Item -Force $src $dest
    }
  }
}

Write-Host "==> Configured 'node' ESM runtime (Antigravity uses system Node.js or its built-in bundled Node.js automatically)." -ForegroundColor Green
Write-Host "==> Installed successfully! Open Antigravity -> Customizations -> Plugins to verify 'Office & Document Preview'." -ForegroundColor Green
