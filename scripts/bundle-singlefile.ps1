$ErrorActionPreference = "Stop"
$RootDir = Split-Path -Parent $PSScriptRoot
$WebDir  = Join-Path $RootDir "src\web"
$OutDir  = Join-Path $RootDir "dist"
$Utf8NoBom = [System.Text.UTF8Encoding]::new($false)

$Modules = @(
  "bridge.js",
  "zip.js",
  "parsers\docx.js",
  "parsers\xlsx.js",
  "parsers\pptx.js",
  "parsers\pdf.js",
  "main.js"
)

$Css = [System.IO.File]::ReadAllText((Join-Path $WebDir "styles.css"), $Utf8NoBom)
$JsBuilder = New-Object System.Text.StringBuilder
[void]$JsBuilder.AppendLine("(() => {")
[void]$JsBuilder.AppendLine('"use strict";')

foreach ($rel in $Modules) {
  $raw = [System.IO.File]::ReadAllText((Join-Path $WebDir $rel), $Utf8NoBom)
  $clean = [regex]::Replace($raw, '(?m)^\s*import\s+[\s\S]*?from\s+["''][^"'']+["''];?\s*$', '')
  $clean = [regex]::Replace($clean, '(?m)^\s*export\s+(async\s+function|function|class|const|let)\s+', '$1 ')
  [void]$JsBuilder.AppendLine("/* === $($rel.Replace('\','/')) === */")
  [void]$JsBuilder.AppendLine($clean)
}
[void]$JsBuilder.AppendLine("})();")

$Html = [System.IO.File]::ReadAllText((Join-Path $WebDir "app.html"), $Utf8NoBom)
$Html = $Html.Replace('<link rel="stylesheet" href="./styles.css" />', "<style>`n$Css`n</style>")
$Html = $Html.Replace('<script type="module" src="./main.js"></script>', "<script>`n$($JsBuilder.ToString())`n</script>")

if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Force -Path $OutDir | Out-Null }
$OutPath = Join-Path $OutDir "app.html"
[System.IO.File]::WriteAllText($OutPath, $Html, $Utf8NoBom)
$kb = [Math]::Round(([System.IO.FileInfo]::new($OutPath).Length / 1024.0), 1)
Write-Output "Bundled $OutPath ($kb KB)"
