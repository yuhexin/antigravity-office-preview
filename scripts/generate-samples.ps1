<#
.SYNOPSIS
  Generates valid sample .docx, .xlsx, .pptx, and .csv files in `examples/`
  using standard OOXML and .NET `System.IO.Compression.ZipArchive`.
#>
$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$RootDir = Split-Path -Parent $PSScriptRoot
$ExDir   = Join-Path $RootDir "examples"
if (-not (Test-Path $ExDir)) { New-Item -ItemType Directory -Force -Path $ExDir | Out-Null }
$Utf8NoBom = [System.Text.UTF8Encoding]::new($false)

function New-ZipFromEntries([string]$outPath, [hashtable]$entries) {
  if (Test-Path $outPath) { Remove-Item -Force $outPath }
  $fs = [System.IO.File]::Open($outPath, [System.IO.FileMode]::Create)
  $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create, $false)
  try {
    foreach ($key in $entries.Keys) {
      $entry = $zip.CreateEntry($key, [System.IO.Compression.CompressionLevel]::Optimal)
      $stream = $entry.Open()
      try {
        $bytes = $Utf8NoBom.GetBytes($entries[$key])
        $stream.Write($bytes, 0, $bytes.Length)
      } finally {
        $stream.Dispose()
      }
    }
  } finally {
    $zip.Dispose()
    $fs.Dispose()
  }
}

# 1. Sample Word (.docx)
New-ZipFromEntries (Join-Path $ExDir "sample-report.docx") @{
  "[Content_Types].xml" = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>
'@
  "_rels/.rels" = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
'@
  "word/styles.xml" = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/></w:style>
</w:styles>
'@
  "word/document.xml" = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Antigravity Office Preview — Architecture Spec</w:t></w:r></w:p>
    <w:p><w:r><w:t>This sample Word document is rendered 100% offline inside Google Antigravity using native MCP Apps.</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>1. Key Capabilities</w:t></w:r></w:p>
    <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Zero Account Risk: </w:t></w:r><w:r><w:t>Built strictly on official MCP Apps &amp; Plugin APIs without reverse proxies.</w:t></w:r></w:p>
    <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Bidirectional Context: </w:t></w:r><w:r><w:t>Select any paragraph or spreadsheet range to attach directly to your next prompt.</w:t></w:r></w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:tcPr><w:shd w:fill="DBEAFE"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Format</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:shd w:fill="DBEAFE"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Engine</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:shd w:fill="DBEAFE"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Offline CSP</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>.docx / .xlsx / .pptx</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Native DecompressionStream + OOXML DOM</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Yes (Single-File HTML)</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>
'@
}

# 2. Sample Excel (.xlsx)
New-ZipFromEntries (Join-Path $ExDir "sample-metrics.xlsx") @{
  "[Content_Types].xml" = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>
'@
  "_rels/.rels" = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
'@
  "xl/workbook.xml" = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Q4 Metrics" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>
'@
  "xl/_rels/workbook.xml.rels" = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>
'@
  "xl/sharedStrings.xml" = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="7" uniqueCount="7">
  <si><t>Module</t></si>
  <si><t>Latency (ms)</t></si>
  <si><t>Bundle (KB)</t></si>
  <si><t>Word Renderer</t></si>
  <si><t>Excel Grid</t></si>
  <si><t>Slide Deck</t></si>
</sst>
'@
  "xl/worksheets/sheet1.xml" = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c></row>
    <row r="2"><c r="A2" t="s"><v>3</v></c><c r="B2"><v>14.2</v></c><c r="C2"><v>12.5</v></c></row>
    <row r="3"><c r="A3" t="s"><v>4</v></c><c r="B3"><v>9.8</v></c><c r="C3"><v>15.1</v></c></row>
    <row r="4"><c r="A4" t="s"><v>5</v></c><c r="B4"><v>18.4</v></c><c r="C4"><v>11.0</v></c></row>
  </sheetData>
</worksheet>
'@
}

# 3. Sample PowerPoint (.pptx)
New-ZipFromEntries (Join-Path $ExDir "sample-deck.pptx") @{
  "[Content_Types].xml" = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>
</Types>
'@
  "ppt/presentation.xml" = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldSz cx="12192000" cy="6858000"/>
</p:presentation>
'@
  "ppt/slides/slide1.xml" = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:sp>
        <p:nvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="914400" y="685800"/><a:ext cx="10363200" cy="1371600"/></a:xfrm></p:spPr>
        <p:txBody>
          <a:p><a:r><a:rPr b="1" sz="3200"><a:solidFill><a:srgbClr val="2563EB"/></a:solidFill></a:rPr><a:t>Antigravity Native Office Preview</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="914400" y="2286000"/><a:ext cx="10363200" cy="3657600"/></a:xfrm></p:spPr>
        <p:txBody>
          <a:p><a:pPr lvl="0"><a:buChar char="•"/></a:pPr><a:r><a:rPr sz="1800"/><a:t>Instant side-pane (.docx, .xlsx, .pptx, .pdf) rendering</a:t></a:r></a:p>
          <a:p><a:pPr lvl="0"><a:buChar char="•"/></a:pPr><a:r><a:rPr sz="1800"/><a:t>Live reload whenever the AI agent updates a file</a:t></a:r></a:p>
          <a:p><a:pPr lvl="0"><a:buChar char="•"/></a:pPr><a:r><a:rPr sz="1800"/><a:t>Click Attach Selection to send context back to chat</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>
'@
  "ppt/notesSlides/notesSlide1.xml" = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>Demo slide verifying speaker notes extraction in Antigravity.</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld>
</p:notes>
'@
}

# 4. Sample CSV
$CsvContent = @"
Feature,Status,OfflineSafe,BanRisk
Word (.docx) Preview,Ready,true,None
Excel (.xlsx/.csv) Grid,Ready,true,None
PowerPoint (.pptx) Slides,Ready,true,None
Selection to AI Context,Ready,true,None
"@
[System.IO.File]::WriteAllText((Join-Path $ExDir "sample-summary.csv"), $CsvContent, $Utf8NoBom)

Write-Output "Generated sample Office documents in $ExDir"
