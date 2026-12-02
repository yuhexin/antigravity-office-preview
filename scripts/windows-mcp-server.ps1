<#
.SYNOPSIS
  Native Zero-Dependency Windows PowerShell/.NET MCP Stdio Server for Antigravity Office Preview.
  Automatically used on Windows systems when Node.js is not installed, providing 100% feature parity
  with `dist/server.mjs` using built-in .NET Framework (`System.IO.Compression` & `System.Xml`).
#>
param(
  [string]$DataDir = ""
)

$ErrorActionPreference = "Stop"
$Utf8NoBom = [System.Text.UTF8Encoding]::new($false)
$StdinReader  = [System.IO.StreamReader]::new([Console]::OpenStandardInput(), $Utf8NoBom)
$StdoutWriter = [System.IO.StreamWriter]::new([Console]::OpenStandardOutput(), $Utf8NoBom)
$StdoutWriter.AutoFlush = $true

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Web.Extensions

$PluginRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($DataDir)) {
  if ($env:OFFICE_PREVIEW_DATA_DIR) {
    $DataDir = $env:OFFICE_PREVIEW_DATA_DIR
  } else {
    $DataDir = Join-Path $HOME ".gemini\config\plugin-data\office-preview"
  }
}

$AppUri = "ui://office-preview/app.html"
$AppMime = "text/html;profile=mcp-app"
$SupportedExts = @(".docx", ".xlsx", ".xls", ".csv", ".tsv", ".pptx", ".pdf")
$DefaultChunkBytes = 524288
$MaxChunkBytes = 716800

$JsonSerializer = New-Object System.Web.Script.Serialization.JavaScriptSerializer
$JsonSerializer.MaxJsonLength = 67108864 # 64 MB

function ConvertTo-CompactJson($obj) {
  return (ConvertTo-Json -InputObject $obj -Compress -Depth 20)
}

function Send-JsonRpc($payload) {
  $line = ConvertTo-CompactJson $payload
  $StdoutWriter.WriteLine($line)
}

function Resolve-NormalizedPath([string]$rawPath) {
  if ([string]::IsNullOrWhiteSpace($rawPath)) { return "" }
  $p = $rawPath.Trim()
  if ($p.StartsWith("file://")) {
    try {
      $p = ([System.Uri]$p).LocalPath
    } catch {
      $p = [System.Uri]::UnescapeDataString(($p -replace '^file:///?', ''))
    }
  }
  if ($p -eq "~") { $p = $HOME }
  elseif ($p.StartsWith("~/") -or $p.StartsWith("~\")) {
    $p = Join-Path $HOME $p.Substring(2)
  }
  return [System.IO.Path]::GetFullPath($p)
}

function ConvertTo-FileUri([string]$absPath) {
  return ([System.Uri]$absPath).AbsoluteUri
}

function Get-DocFormat([string]$filePath) {
  $ext = [System.IO.Path]::GetExtension($filePath).ToLowerInvariant()
  switch ($ext) {
    ".docx" { return "docx" }
    ".xlsx" { return "xlsx" }
    ".xls"  { return "xlsx" }
    ".csv"  { return "csv" }
    ".tsv"  { return "csv" }
    ".pptx" { return "pptx" }
    ".pdf"  { return "pdf" }
    default { return "unknown" }
  }
}

function Get-EpochMs([datetime]$dt) {
  $dto = [System.DateTimeOffset]$dt.ToUniversalTime()
  return [int64]$dto.ToUnixTimeMilliseconds()
}

function Read-ViewerState {
  try {
    if (-not (Test-Path $DataDir)) { New-Item -ItemType Directory -Force -Path $DataDir | Out-Null }
    $sf = Join-Path $DataDir "state.json"
    if (Test-Path $sf) {
      $raw = [System.IO.File]::ReadAllText($sf, [System.Text.UTF8Encoding]::new($false))
      $parsed = $JsonSerializer.DeserializeObject($raw)
      if ($null -ne $parsed) { return $parsed }
    }
  } catch {}
  return @{
    recentFiles = @()
    preferences = @{ paperMode = $true; zoom = 100 }
  }
}

function Write-ViewerState($state) {
  try {
    if (-not (Test-Path $DataDir)) { New-Item -ItemType Directory -Force -Path $DataDir | Out-Null }
    $sf = Join-Path $DataDir "state.json"
    [System.IO.File]::WriteAllText($sf, (ConvertTo-CompactJson $state), [System.Text.UTF8Encoding]::new($false))
  } catch {}
}

function Add-RecentFile([string]$absPath, [System.IO.FileInfo]$fi) {
  $state = Read-ViewerState
  $entry = @{
    path     = $absPath
    name     = $fi.Name
    format   = (Get-DocFormat $absPath)
    size     = [int64]$fi.Length
    mtimeMs  = (Get-EpochMs $fi.LastWriteTimeUtc)
    openedAt = [DateTime]::UtcNow.ToString("o")
  }
  $list = New-Object System.Collections.ArrayList
  [void]$list.Add($entry)
  if ($state["recentFiles"]) {
    foreach ($item in $state["recentFiles"]) {
      if ($item["path"] -ne $absPath -and $list.Count -lt 20) {
        [void]$list.Add($item)
      }
    }
  }
  $state["recentFiles"] = $list.ToArray()
  Write-ViewerState $state
  return $state
}

function Find-WorkspaceOfficeFiles([string]$rootDir, [int]$maxDepth = 4, [int]$limit = 100) {
  $results = New-Object System.Collections.ArrayList
  if ([string]::IsNullOrWhiteSpace($rootDir) -or -not (Test-Path $rootDir)) { return @() }
  $ignored = @("node_modules", ".git", ".hg", ".svn", "dist", "build", "__pycache__", ".venv", "venv")

  function Walk([string]$dir, [int]$depth) {
    if ($depth -gt $maxDepth -or $results.Count -ge $limit) { return }
    try {
      $items = [System.IO.Directory]::GetFileSystemEntries($dir)
    } catch { return }
    foreach ($full in $items) {
      if ($results.Count -ge $limit) { break }
      $name = [System.IO.Path]::GetFileName($full)
      if ($name.StartsWith("~$") -or $name.StartsWith(".")) { continue }
      if ([System.IO.Directory]::Exists($full)) {
        if ($ignored -notcontains $name) { Walk $full ($depth + 1) }
      } elseif ([System.IO.File]::Exists($full)) {
        $ext = [System.IO.Path]::GetExtension($name).ToLowerInvariant()
        if ($SupportedExts -contains $ext) {
          try {
            $fi = [System.IO.FileInfo]::new($full)
            [void]$results.Add(@{
              path    = $fi.FullName
              uri     = (ConvertTo-FileUri $fi.FullName)
              name    = $fi.Name
              format  = (Get-DocFormat $fi.FullName)
              size    = [int64]$fi.Length
              mtimeMs = (Get-EpochMs $fi.LastWriteTimeUtc)
            })
          } catch {}
        }
      }
    }
  }

  Walk $rootDir 0
  return ,$results.ToArray()
}

function Read-ZipEntryText([System.IO.Compression.ZipArchive]$zip, [string]$entryPath) {
  $entry = $zip.GetEntry($entryPath)
  if ($null -eq $entry) { return $null }
  $stream = $entry.Open()
  try {
    $sr = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8)
    return $sr.ReadToEnd()
  } finally {
    $stream.Dispose()
  }
}

function Take-Items($list, [int]$skip = 0, [int]$first = 20) {
  $out = New-Object System.Collections.ArrayList
  if ($null -eq $list) { return ,$out.ToArray() }
  $arr = @($list)
  $end = [Math]::Min($arr.Count, $skip + $first)
  for ($k = $skip; $k -lt $end; $k++) {
    $item = $arr[$k]
    if ($item -is [psobject]) { $item = $item.PSObject.BaseObject }
    [void]$out.Add($item)
  }
  return ,$out.ToArray()
}

function Get-OfficeOutline([string]$absPath) {
  $fmt = Get-DocFormat $absPath
  $fi = [System.IO.FileInfo]::new($absPath)

  if ($fmt -eq "csv") {
    $allLines = [System.IO.File]::ReadAllLines($absPath, [System.Text.Encoding]::UTF8)
    $lines = New-Object System.Collections.ArrayList
    foreach ($ln in $allLines) { if ($ln.Length -gt 0) { [void]$lines.Add($ln) } }
    $sep = if ($absPath.ToLowerInvariant().EndsWith(".tsv")) { "`t" } else { "," }
    $headers = if ($lines.Count -gt 0) { Take-Items ($lines[0].Split($sep)) 0 25 } else { @() }
    return @{
      format      = $fmt
      rowCount    = $lines.Count
      headers     = $headers
      previewRows = (Take-Items $lines 0 6)
    }
  }

  if ($fmt -eq "pdf") {
    $bytes = [System.IO.File]::ReadAllBytes($absPath)
    $latin = [System.Text.Encoding]::GetEncoding("ISO-8859-1").GetString($bytes)
    $pages = ([regex]::Matches($latin, '/Type\s*/Page\b')).Count
    return @{ format = $fmt; size = [int64]$fi.Length; estimatedPages = $pages }
  }

  $zip = [System.IO.Compression.ZipFile]::OpenRead($absPath)
  try {
    if ($fmt -eq "docx") {
      $xml = Read-ZipEntryText $zip "word/document.xml"
      if (-not $xml) { return @{ format = $fmt; paragraphCount = 0; headings = @(); excerpt = @() } }
      $paragraphs = New-Object System.Collections.ArrayList
      $headings = New-Object System.Collections.ArrayList
      foreach ($pm in [regex]::Matches($xml, '<w:p\b[^>]*>([\s\S]*?)</w:p>')) {
        $inner = $pm.Groups[1].Value
        $styleM = [regex]::Match($inner, '<w:pStyle\s+w:val="([^"]+)"')
        $sb = New-Object System.Text.StringBuilder
        foreach ($tm in [regex]::Matches($inner, '<w:t(?:\s[^>]*)?>([\s\S]*?)</w:t>')) {
          [void]$sb.Append([System.Net.WebUtility]::HtmlDecode($tm.Groups[1].Value))
        }
        $line = $sb.ToString().Trim()
        if ($line.Length -eq 0) { continue }
        [void]$paragraphs.Add($line)
        if ($styleM.Success -and $styleM.Groups[1].Value -match '^(Heading\d|Title|标题)') {
          [void]$headings.Add(@{ style = $styleM.Groups[1].Value; text = $line })
        }
      }
      return @{
        format         = $fmt
        paragraphCount = $paragraphs.Count
        headings       = (Take-Items $headings 0 40)
        excerpt        = (Take-Items $paragraphs 0 8)
      }
    }

    if ($fmt -eq "xlsx") {
      $wbXml = Read-ZipEntryText $zip "xl/workbook.xml"
      $shXml = Read-ZipEntryText $zip "xl/sharedStrings.xml"
      $shared = New-Object System.Collections.ArrayList
      if ($shXml) {
        foreach ($sm in [regex]::Matches($shXml, '<si\b[^>]*>([\s\S]*?)</si>')) {
          $sb = New-Object System.Text.StringBuilder
          foreach ($tm in [regex]::Matches($sm.Groups[1].Value, '<t(?:\s[^>]*)?>([\s\S]*?)</t>')) {
            [void]$sb.Append([System.Net.WebUtility]::HtmlDecode($tm.Groups[1].Value))
          }
          [void]$shared.Add($sb.ToString())
        }
      }
      $sheets = New-Object System.Collections.ArrayList
      $idx = 1
      if ($wbXml) {
        foreach ($shm in [regex]::Matches($wbXml, '<sheet\b[^>]*name="([^"]+)"[^>]*>')) {
          $wsXml = Read-ZipEntryText $zip "xl/worksheets/sheet$idx.xml"
          $rowCount = if ($wsXml) { ([regex]::Matches($wsXml, '<row\b')).Count } else { 0 }
          $headers = New-Object System.Collections.ArrayList
          if ($wsXml) {
            $firstRow = [regex]::Match($wsXml, '<row\b[^>]*>([\s\S]*?)</row>')
            if ($firstRow.Success) {
              foreach ($cm in [regex]::Matches($firstRow.Groups[1].Value, '<c\b([^>]*)>([\s\S]*?)</c>')) {
                $vm = [regex]::Match($cm.Groups[2].Value, '<v>([\s\S]*?)</v>')
                if ($vm.Success) {
                  $rv = $vm.Groups[1].Value
                  if ($cm.Groups[1].Value -match 't="s"' -and [int]$rv -lt $shared.Count) {
                    [void]$headers.Add($shared[[int]$rv])
                  } else {
                    [void]$headers.Add([System.Net.WebUtility]::HtmlDecode($rv))
                  }
                }
              }
            }
          }
          [void]$sheets.Add(@{
            name     = [System.Net.WebUtility]::HtmlDecode($shm.Groups[1].Value)
            rowCount = $rowCount
            headers  = (Take-Items $headers 0 20)
          })
          $idx++
        }
      }
      return @{ format = $fmt; sheetCount = $sheets.Count; sheets = $sheets.ToArray() }
    }

    if ($fmt -eq "pptx") {
      $slideList = New-Object System.Collections.ArrayList
      foreach ($ze in $zip.Entries) {
        if ($ze.FullName -match '^ppt/slides/slide(\d+)\.xml$') {
          [void]$slideList.Add($ze.FullName)
        }
      }
      $slides = New-Object System.Collections.ArrayList
      for ($i = 0; $i -lt $slideList.Count; $i++) {
        $sXml = Read-ZipEntryText $zip ("ppt/slides/slide$($i + 1).xml")
        if (-not $sXml) { $sXml = Read-ZipEntryText $zip $slideList[$i] }
        $texts = New-Object System.Collections.ArrayList
        if ($sXml) {
          foreach ($am in [regex]::Matches($sXml, '<a:t>([\s\S]*?)</a:t>')) {
            $t = [System.Net.WebUtility]::HtmlDecode($am.Groups[1].Value).Trim()
            if ($t.Length -gt 0) { [void]$texts.Add($t) }
          }
        }
        $nXml = Read-ZipEntryText $zip ("ppt/notesSlides/notesSlide$($i + 1).xml")
        $notes = New-Object System.Collections.ArrayList
        if ($nXml) {
          foreach ($nm in [regex]::Matches($nXml, '<a:t>([\s\S]*?)</a:t>')) {
            $t = [System.Net.WebUtility]::HtmlDecode($nm.Groups[1].Value).Trim()
            if ($t.Length -gt 0) { [void]$notes.Add($t) }
          }
        }
        [void]$slides.Add(@{
          slide    = $i + 1
          title    = if ($texts.Count -gt 0) { $texts[0] } else { "Slide $($i + 1)" }
          snippets = (Take-Items $texts 1 5)
          notes    = ((Take-Items $notes 0 4) -join " ")
        })
      }
      return @{ format = $fmt; slideCount = $slides.Count; slides = $slides.ToArray() }
    }
  } finally {
    $zip.Dispose()
  }
  return @{ format = $fmt; size = [int64]$fi.Length }
}

function Build-PreviewPayload($argsMap) {
  $state = Read-ViewerState
  $wsRaw = if ($argsMap -and $argsMap.ContainsKey("workspaceDir") -and $argsMap["workspaceDir"]) { [string]$argsMap["workspaceDir"] } else { (Get-Location).Path }
  $wsDir = Resolve-NormalizedPath $wsRaw
  $wsFiles = Find-WorkspaceOfficeFiles $wsDir 3 80

  if (-not $argsMap -or -not $argsMap.ContainsKey("path") -or [string]::IsNullOrWhiteSpace([string]$argsMap["path"])) {
    return @{
      mode           = "browser"
      workspaceDir   = $wsDir
      workspaceFiles = $wsFiles
      recentFiles    = $state["recentFiles"]
      preferences    = $state["preferences"]
    }
  }

  $absPath = Resolve-NormalizedPath ([string]$argsMap["path"])
  if (-not [System.IO.File]::Exists($absPath)) {
    throw "File not found: $absPath"
  }
  $fi = [System.IO.FileInfo]::new($absPath)
  $fmt = Get-DocFormat $absPath
  if ($fmt -eq "unknown") {
    throw "Unsupported file extension '$([System.IO.Path]::GetExtension($absPath))'. Supported: .docx, .xlsx, .xls, .csv, .tsv, .pptx, .pdf"
  }

  $updated = Add-RecentFile $absPath $fi
  $inlineB64 = $null
  if ($fi.Length -le 393216) {
    $inlineB64 = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($absPath))
  }

  return @{
    mode = "document"
    file = @{
      path         = $absPath
      uri          = (ConvertTo-FileUri $absPath)
      name         = $fi.Name
      format       = $fmt
      size         = [int64]$fi.Length
      mtimeMs      = (Get-EpochMs $fi.LastWriteTimeUtc)
      inlineBase64 = $inlineB64
    }
    focus = @{
      sheet = if ($argsMap.ContainsKey("sheet")) { $argsMap["sheet"] } else { $null }
      slide = if ($argsMap.ContainsKey("slide")) { $argsMap["slide"] } else { $null }
    }
    workspaceDir   = $wsDir
    workspaceFiles = $wsFiles
    recentFiles    = $updated["recentFiles"]
    preferences    = $updated["preferences"]
  }
}

$ToolsList = @(
  @{
    name        = "open_office_file_viewer"
    title       = "Office Preview"
    description = "Custom file viewer replacing the built-in viewer for .docx, .xlsx, .xls, .csv, .tsv, and .pptx files."
    inputSchema = @{
      type       = "object"
      properties = @{
        file = @{
          type       = "object"
          properties = @{
            name        = @{ type = "string" }
            resourceUri = @{ type = "string" }
          }
        }
      }
    }
    _meta = @{
      ui = @{ resourceUri = $AppUri }
      "ui/resourceUri" = $AppUri
      "com.google.antigravity/ui" = @{
        entrypoints = @(
          @{
            type       = "file"
            title      = "Office Preview"
            extensions = @(".docx", ".xlsx", ".xls", ".csv", ".tsv", ".pptx")
          }
        )
      }
    }
  },
  @{
    name        = "preview_office_file"
    title       = "Office Preview"
    description = "Open and render a local Word (.docx), Excel (.xlsx/.xls/.csv/.tsv), PowerPoint (.pptx), or PDF (.pdf) document in Antigravity's side pane (`aux_pane`). Call with empty arguments `{}` to open the workspace document browser."
    inputSchema = @{
      type       = "object"
      properties = @{
        path         = @{ type = "string"; description = "Absolute path or file:// URI to the document to preview." }
        sheet        = @{ type = "string"; description = "Optional worksheet tab name to activate for Excel files." }
        slide        = @{ type = "integer"; description = "Optional 1-based slide index to focus for PowerPoint files." }
        workspaceDir = @{ type = "string"; description = "Optional workspace directory to list sibling Office files." }
      }
    }
    _meta = @{
      ui = @{ resourceUri = $AppUri; visibility = @("model", "app") }
      "ui/resourceUri" = $AppUri
      "com.google.antigravity/ui" = @{
        entrypoints = @(
          @{ type = "aux_pane"; title = "Office Preview" },
          @{ type = "global"; title = "Office Preview" }
        )
      }
    }
  },
  @{
    name        = "preview_office_inline"
    title       = "Preview Office Document Inline"
    description = "Render a compact interactive Office (.docx, .xlsx, .csv, .pptx, .pdf) preview card directly inline inside the conversation stream."
    inputSchema = @{
      type       = "object"
      properties = @{
        path  = @{ type = "string"; description = "Absolute path or file:// URI to the document to preview inline." }
        sheet = @{ type = "string" }
        slide = @{ type = "integer" }
      }
    }
    _meta = @{
      ui = @{ resourceUri = $AppUri; visibility = @("model", "app") }
      "ui/resourceUri" = $AppUri
    }
  },
  @{
    name        = "list_workspace_office_files"
    title       = "List Workspace Office Documents"
    description = "Discover all .docx, .xlsx, .xls, .csv, .tsv, .pptx, and .pdf files in a directory."
    inputSchema = @{
      type       = "object"
      properties = @{
        directory = @{ type = "string" }
        maxDepth  = @{ type = "integer" }
      }
    }
    _meta = @{ ui = @{ visibility = @("model", "app") } }
  },
  @{
    name        = "extract_office_outline"
    title       = "Extract Office Document Outline"
    description = "Inspect headings, paragraph excerpts, worksheet names & headers, or slide titles & speaker notes of a local Office file."
    inputSchema = @{
      type       = "object"
      properties = @{ path = @{ type = "string" } }
      required   = @("path")
    }
    _meta = @{ ui = @{ visibility = @("model", "app") } }
  },
  @{
    name        = "app_read_file_chunk"
    title       = "Read File Chunk (App Only)"
    description = "Stream binary file chunks to the sandboxed previewer UI."
    inputSchema = @{
      type       = "object"
      properties = @{
        path   = @{ type = "string" }
        offset = @{ type = "integer" }
        length = @{ type = "integer" }
      }
      required   = @("path")
    }
    _meta = @{ ui = @{ visibility = @("app") } }
  },
  @{
    name        = "app_stat_file"
    title       = "Stat File (App Only)"
    description = "Check file modification timestamp for live auto-reload."
    inputSchema = @{
      type       = "object"
      properties = @{ path = @{ type = "string" } }
      required   = @("path")
    }
    _meta = @{ ui = @{ visibility = @("app") } }
  },
  @{
    name        = "app_update_preferences"
    title       = "Save Viewer Preferences (App Only)"
    description = "Persist viewer preferences in plugin data directory."
    inputSchema = @{
      type       = "object"
      properties = @{
        paperMode = @{ type = "boolean" }
        zoom      = @{ type = "number" }
      }
    }
    _meta = @{ ui = @{ visibility = @("app") } }
  }
)

function Invoke-McpTool([string]$toolName, $argsMap) {
  if ($null -eq $argsMap) { $argsMap = @{} }

  if ($toolName -eq "open_office_file_viewer") {
    $fileObj = if ($argsMap.ContainsKey("file") -and $null -ne $argsMap["file"]) { $argsMap["file"] } else { @{} }
    $fileName = if ($fileObj.ContainsKey("name") -and $fileObj["name"]) { [string]$fileObj["name"] } else { "Document" }
    $resourceUri = if ($fileObj.ContainsKey("resourceUri") -and $fileObj["resourceUri"]) { [string]$fileObj["resourceUri"] } else { "" }
    $fmt = Get-DocFormat $fileName
    if ($fmt -eq "unknown") { $fmt = "docx" }
    $state = Read-ViewerState
    return @{
      content = @(@{ type = "text"; text = "Viewing $fileName in Office Preview." })
      structuredContent = @{
        mode = "antigravity_file"
        file = @{
          name        = $fileName
          resourceUri = $resourceUri
          format      = $fmt
        }
        preferences = $state["preferences"]
      }
    }
  }

  if ($toolName -eq "preview_office_file" -or $toolName -eq "preview_office_inline") {
    $payload = Build-PreviewPayload $argsMap
    if ($payload["mode"] -eq "document") {
      $f = $payload["file"]
      $kb = [Math]::Round(($f["size"] / 1024.0), 1)
      $txt = "Opened $($f['name']) ($($f['format'].ToUpperInvariant()), $kb KB) in Office Preview."
    } else {
      $txt = "Opened Office Preview browser ($($payload['workspaceFiles'].Count) document(s) found in $($payload['workspaceDir']))."
    }
    return @{
      content           = @(@{ type = "text"; text = $txt })
      structuredContent = $payload
    }
  }

  if ($toolName -eq "list_workspace_office_files") {
    $dirRaw = if ($argsMap.ContainsKey("directory") -and $argsMap["directory"]) { [string]$argsMap["directory"] } else { (Get-Location).Path }
    $dir = Resolve-NormalizedPath $dirRaw
    $depth = if ($argsMap.ContainsKey("maxDepth") -and $null -ne $argsMap["maxDepth"]) { [int]$argsMap["maxDepth"] } else { 4 }
    $files = Find-WorkspaceOfficeFiles $dir $depth 150
    $res = @{ directory = $dir; count = $files.Count; files = $files }
    return @{
      content           = @(@{ type = "text"; text = (ConvertTo-CompactJson $res) })
      structuredContent = $res
    }
  }

  if ($toolName -eq "extract_office_outline") {
    $absPath = Resolve-NormalizedPath ([string]$argsMap["path"])
    if (-not [System.IO.File]::Exists($absPath)) { throw "File not found: $absPath" }
    $outline = Get-OfficeOutline $absPath
    return @{
      content           = @(@{ type = "text"; text = (ConvertTo-CompactJson $outline) })
      structuredContent = $outline
    }
  }

  if ($toolName -eq "app_read_file_chunk") {
    $absPath = Resolve-NormalizedPath ([string]$argsMap["path"])
    if (-not [System.IO.File]::Exists($absPath)) { throw "File not found: $absPath" }
    $fmt = Get-DocFormat $absPath
    if ($fmt -eq "unknown") { throw "Access denied for unsupported file type: $absPath" }
    $fi = [System.IO.FileInfo]::new($absPath)
    $offset = if ($argsMap.ContainsKey("offset") -and $null -ne $argsMap["offset"]) { [Math]::Max(0, [int64]$argsMap["offset"]) } else { 0L }
    $reqLen = if ($argsMap.ContainsKey("length") -and $null -ne $argsMap["length"]) { [Math]::Min($MaxChunkBytes, [Math]::Max(1024, [int]$argsMap["length"])) } else { $DefaultChunkBytes }
    $toRead = [int][Math]::Max(0L, [Math]::Min([int64]$reqLen, $fi.Length - $offset))
    $buf = New-Object byte[] $toRead
    if ($toRead -gt 0) {
      $fs = [System.IO.File]::Open($absPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
      try {
        [void]$fs.Seek($offset, [System.IO.SeekOrigin]::Begin)
        $readTotal = 0
        while ($readTotal -lt $toRead) {
          $n = $fs.Read($buf, $readTotal, $toRead - $readTotal)
          if ($n -le 0) { break }
          $readTotal += $n
        }
      } finally {
        $fs.Dispose()
      }
    }
    $chunkRes = @{
      path      = $absPath
      name      = $fi.Name
      format    = $fmt
      offset    = $offset
      bytesRead = $toRead
      totalSize = [int64]$fi.Length
      eof       = (($offset + $toRead) -ge $fi.Length)
      mtimeMs   = (Get-EpochMs $fi.LastWriteTimeUtc)
      base64    = [Convert]::ToBase64String($buf)
    }
    return @{
      content           = @(@{ type = "text"; text = "Chunk $offset+$toRead/$($fi.Length)" })
      structuredContent = $chunkRes
    }
  }

  if ($toolName -eq "app_stat_file") {
    $absPath = Resolve-NormalizedPath ([string]$argsMap["path"])
    if (-not [System.IO.File]::Exists($absPath)) {
      return @{ content = @(@{ type = "text"; text = "missing" }); structuredContent = @{ exists = $false } }
    }
    $fi = [System.IO.FileInfo]::new($absPath)
    $st = @{ exists = $true; size = [int64]$fi.Length; mtimeMs = (Get-EpochMs $fi.LastWriteTimeUtc) }
    return @{ content = @(@{ type = "text"; text = (ConvertTo-CompactJson $st) }); structuredContent = $st }
  }

  if ($toolName -eq "app_update_preferences") {
    $state = Read-ViewerState
    if (-not $state["preferences"]) { $state["preferences"] = @{ paperMode = $true; zoom = 100 } }
    if ($argsMap.ContainsKey("paperMode")) { $state["preferences"]["paperMode"] = [bool]$argsMap["paperMode"] }
    if ($argsMap.ContainsKey("zoom"))      { $state["preferences"]["zoom"]      = [double]$argsMap["zoom"] }
    Write-ViewerState $state
    return @{ content = @(@{ type = "text"; text = "ok" }); structuredContent = @{ preferences = $state["preferences"] } }
  }

  throw "Unknown tool: $toolName"
}

function Handle-RpcMessage($msg) {
  if ($null -eq $msg -or $msg["jsonrpc"] -ne "2.0") { return }
  if (-not $msg.ContainsKey("id") -or $null -eq $msg["id"]) { return }

  $id = $msg["id"]
  $method = [string]$msg["method"]
  $params = $msg["params"]

  try {
    if ($method -eq "initialize") {
      $ver = if ($params -and $params.ContainsKey("protocolVersion")) { [string]$params["protocolVersion"] } else { "2025-03-26" }
      Send-JsonRpc @{
        jsonrpc = "2.0"
        id      = $id
        result  = @{
          protocolVersion = $ver
          capabilities    = @{
            tools     = @{ listChanged = $false }
            resources = @{ subscribe = $false; listChanged = $false }
          }
          serverInfo      = @{ name = "office-preview"; version = "1.0.0" }
        }
      }
      return
    }

    if ($method -eq "ping") {
      Send-JsonRpc @{ jsonrpc = "2.0"; id = $id; result = @{} }
      return
    }

    if ($method -eq "tools/list") {
      Send-JsonRpc @{ jsonrpc = "2.0"; id = $id; result = @{ tools = $ToolsList } }
      return
    }

    if ($method -eq "tools/call") {
      $tName = [string]$params["name"]
      $tArgs = if ($params.ContainsKey("arguments")) { $params["arguments"] } else { @{} }
      try {
        $res = Invoke-McpTool $tName $tArgs
        Send-JsonRpc @{ jsonrpc = "2.0"; id = $id; result = $res }
      } catch {
        Send-JsonRpc @{
          jsonrpc = "2.0"
          id      = $id
          result  = @{
            isError = $true
            content = @(@{ type = "text"; text = $_.Exception.Message })
          }
        }
      }
      return
    }

    if ($method -eq "resources/list") {
      Send-JsonRpc @{
        jsonrpc = "2.0"
        id      = $id
        result  = @{
          resources = @(
            @{
              uri         = $AppUri
              name        = "Office & Document Preview App"
              description = "Sandboxed offline Office & PDF viewer UI"
              mimeType    = $AppMime
              _meta       = @{ ui = @{ prefersBorder = $false } }
            }
          )
        }
      }
      return
    }

    if ($method -eq "resources/templates/list") {
      Send-JsonRpc @{ jsonrpc = "2.0"; id = $id; result = @{ resourceTemplates = @() } }
      return
    }

    if ($method -eq "resources/read") {
      $uri = if ($params) { [string]$params["uri"] } else { "" }
      if ($uri -ne $AppUri) {
        Send-JsonRpc @{ jsonrpc = "2.0"; id = $id; error = @{ code = -32602; message = "Unknown resource URI: $uri" } }
        return
      }
      $htmlPath = if ($env:OFFICE_PREVIEW_APP_HTML) { $env:OFFICE_PREVIEW_APP_HTML } else { Join-Path $PluginRoot "dist\app.html" }
      if (-not [System.IO.File]::Exists($htmlPath)) {
        throw "UI bundle missing at $htmlPath"
      }
      $htmlText = [System.IO.File]::ReadAllText($htmlPath, [System.Text.UTF8Encoding]::new($false))
      Send-JsonRpc @{
        jsonrpc = "2.0"
        id      = $id
        result  = @{
          contents = @(
            @{
              uri      = $AppUri
              mimeType = $AppMime
              text     = $htmlText
              _meta    = @{ ui = @{ prefersBorder = $false } }
            }
          )
        }
      }
      return
    }

    Send-JsonRpc @{ jsonrpc = "2.0"; id = $id; error = @{ code = -32601; message = "Method not found: $method" } }
  } catch {
    Send-JsonRpc @{ jsonrpc = "2.0"; id = $id; error = @{ code = -32603; message = $_.Exception.Message } }
  }
}

while ($null -ne ($line = $StdinReader.ReadLine())) {
  $trimmed = $line.Trim()
  if ($trimmed.Length -eq 0 -or $trimmed.StartsWith("Content-Length:")) { continue }
  try {
    $parsed = $JsonSerializer.DeserializeObject($trimmed)
    Handle-RpcMessage $parsed
  } catch {
    [Console]::Error.WriteLine("[office-preview] Parse error: $($_.Exception.Message)")
  }
}
