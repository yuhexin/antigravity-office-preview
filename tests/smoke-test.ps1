<#
.SYNOPSIS
  Automated end-to-end test suite verifying plugin manifest validity, UI bundle integrity,
  and full MCP JSON-RPC stdio execution against sample .docx, .xlsx, .pptx, and .csv files.
#>
$ErrorActionPreference = "Stop"
$OutputEncoding = [System.Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
Add-Type -AssemblyName System.Web.Extensions

$RootDir    = Split-Path -Parent $PSScriptRoot
$ServerPs1  = Join-Path $RootDir "scripts\windows-mcp-server.ps1"
$ExDir      = Join-Path $RootDir "examples"
$DataDir    = Join-Path $RootDir ".plugin-data"
$Serializer = New-Object System.Web.Script.Serialization.JavaScriptSerializer
$Serializer.MaxJsonLength = 67108864

function Assert-True([bool]$cond, [string]$msg) {
  if (-not $cond) { throw "ASSERTION FAILED: $msg" }
}

# 1. Validate plugin.json strict top-level keys
$PluginJson = $Serializer.DeserializeObject([System.IO.File]::ReadAllText((Join-Path $RootDir "plugin.json"), [System.Text.Encoding]::UTF8))
$AllowedKeys = @("name", "description", "logo", "suggestedPrompts", "displayName", "version", "author", "homepage", "repository", "disabled")
foreach ($k in $PluginJson.Keys) {
  Assert-True ($AllowedKeys -contains $k) "Disallowed top-level key '$k' in plugin.json"
}
Assert-True ($PluginJson["name"] -eq "office-preview") "Plugin name must be office-preview"

# 2. Validate dist/app.html single-file CSP compliance and antigravity-file resource reader
$AppHtmlPath = Join-Path $RootDir "dist\app.html"
Assert-True (Test-Path $AppHtmlPath) "dist/app.html must exist"
$AppHtml = [System.IO.File]::ReadAllText($AppHtmlPath, [System.Text.Encoding]::UTF8)
Assert-True (-not ($AppHtml -match '<script[^>]+src=')) "dist/app.html must not contain external script tags"
Assert-True (-not ($AppHtml -match '<link[^>]+rel="stylesheet"')) "dist/app.html must not contain external stylesheets"
Assert-True ($AppHtml -match 'ui/initialize') "dist/app.html must implement MCP Apps ui/initialize handshake"
Assert-True ($AppHtml -match 'readHostResource') "dist/app.html must implement antigravity-file host resource reading"

# 3. Run batch JSON-RPC calls over stdio pipeline (non-blocking)
$requests = @(
  @{ jsonrpc = "2.0"; id = 1; method = "initialize"; params = @{ protocolVersion = "2025-03-26" } },
  @{ jsonrpc = "2.0"; id = 2; method = "tools/list"; params = @{} },
  @{ jsonrpc = "2.0"; id = 3; method = "resources/read"; params = @{ uri = "ui://office-preview/app.html" } },
  @{ jsonrpc = "2.0"; id = 4; method = "tools/call"; params = @{ name = "preview_office_file"; arguments = @{} } },
  @{ jsonrpc = "2.0"; id = 5; method = "tools/call"; params = @{ name = "open_office_file_viewer"; arguments = @{ file = @{ name = "sample-report.docx"; resourceUri = "antigravity-file://uuid/sample-report.docx" } } } },
  @{ jsonrpc = "2.0"; id = 6; method = "tools/call"; params = @{ name = "extract_office_outline"; arguments = @{ path = (Join-Path $ExDir "sample-report.docx") } } },
  @{ jsonrpc = "2.0"; id = 7; method = "tools/call"; params = @{ name = "extract_office_outline"; arguments = @{ path = (Join-Path $ExDir "sample-metrics.xlsx") } } },
  @{ jsonrpc = "2.0"; id = 8; method = "tools/call"; params = @{ name = "extract_office_outline"; arguments = @{ path = (Join-Path $ExDir "sample-deck.pptx") } } },
  @{ jsonrpc = "2.0"; id = 9; method = "tools/call"; params = @{ name = "app_read_file_chunk"; arguments = @{ path = (Join-Path $ExDir "sample-report.docx"); offset = 0; length = 1024 } } }
)

$inputLines = ($requests | ForEach-Object { ConvertTo-Json -InputObject $_ -Compress -Depth 15 }) -join "`n"

try {
  $rawOut = $inputLines | powershell.exe -NoProfile -NoLogo -ExecutionPolicy Bypass -File $ServerPs1 -DataDir $DataDir
  $lines = @($rawOut | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
  Assert-True ($lines.Count -eq 9) "Expected 9 JSON-RPC responses, got $($lines.Count)"

  $byId = @{}
  foreach ($ln in $lines) {
    $obj = $Serializer.DeserializeObject($ln)
    $byId[[int]$obj["id"]] = $obj
  }

  $r1 = $byId[1]
  Assert-True ($r1["result"]["serverInfo"]["name"] -eq "office-preview") "Initialize serverInfo mismatch"
  Assert-True ($null -ne $r1["result"]["capabilities"]["resources"]) "Must declare resources capability"

  $r2 = $byId[2]
  $tools = @($r2["result"]["tools"])
  Assert-True ($tools.Count -eq 8) "Expected 8 registered tools, got $($tools.Count)"
  $fileTool = $tools | Where-Object { $_["name"] -eq "open_office_file_viewer" } | Select-Object -First 1
  Assert-True ($null -ne $fileTool) "open_office_file_viewer must be listed"
  $ep = $fileTool["_meta"]["com.google.antigravity/ui"]["entrypoints"][0]
  Assert-True ($ep["type"] -eq "file") "open_office_file_viewer entrypoint must have type 'file'"
  foreach ($ext in @(".docx", ".xlsx", ".pptx", ".csv")) {
    Assert-True ($ep["extensions"] -contains $ext) "Missing extension $ext on file viewer entrypoint"
  }

  $r3 = $byId[3]
  $resItem = $r3["result"]["contents"][0]
  Assert-True ($resItem["mimeType"] -eq "text/html;profile=mcp-app") "MIME type must be text/html;profile=mcp-app"
  Assert-True ($resItem["text"].Length -gt 10000) "App HTML payload unexpectedly small"

  $r4 = $byId[4]
  Assert-True ($r4["result"]["structuredContent"]["mode"] -eq "browser") "Empty input must return browser view"

  $r5 = $byId[5]
  Assert-True ($r5["result"]["structuredContent"]["mode"] -eq "antigravity_file") "open_office_file_viewer must return antigravity_file mode"
  Assert-True ($r5["result"]["structuredContent"]["file"]["format"] -eq "docx") "File format detection failed"
  Assert-True ($r5["result"]["structuredContent"]["file"]["resourceUri"] -eq "antigravity-file://uuid/sample-report.docx") "resourceUri mismatch"

  $r6 = $byId[6]
  if ($r6["result"]["isError"]) { throw "r6 error: $($r6['result']['content'][0]['text'])" }
  Assert-True ($r6["result"]["structuredContent"]["format"] -eq "docx") "DOCX outline failed"
  Assert-True ($r6["result"]["structuredContent"]["headings"].Count -ge 2) "Expected >= 2 headings in sample-report.docx"

  $r7 = $byId[7]
  Assert-True ($r7["result"]["structuredContent"]["sheets"][0]["name"] -eq "Q4 Metrics") "XLSX sheet name mismatch"

  $r8 = $byId[8]
  Assert-True ($r8["result"]["structuredContent"]["slideCount"] -eq 1) "PPTX slide count mismatch"

  $r9 = $byId[9]
  Assert-True ($r9["result"]["structuredContent"]["bytesRead"] -gt 100) "Chunk read failed"

  Write-Output "PASS: All 9 end-to-end verification checks succeeded!"
} finally {
  if (Test-Path $DataDir) {
    Remove-Item -Recurse -Force $DataDir
  }
}
