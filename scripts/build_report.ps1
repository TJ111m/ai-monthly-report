<#
.SYNOPSIS
  Build a .docx from report_outline.json using OpenXML (no Word/Python required).
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory = $true)][string]$Outline,
  [Parameter(Mandatory = $true)][string]$OutFile
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function U([string]$s) {
  return [regex]::Replace($s, '\\u([0-9a-fA-F]{4})', { param($m) [char][Convert]::ToInt32($m.Groups[1].Value, 16) })
}

function XmlEscape([string]$s) {
  if ($null -eq $s) { return "" }
  return ($s -replace '&', '&amp;' -replace '<', '&lt;' -replace '>', '&gt;' -replace '"', '&quot;')
}

function New-Para([string]$Text, [hashtable]$Opt) {
  $size = 22
  if ($Opt.size) { $size = [int]($Opt.size * 2) } # half-points
  $bold = ""
  if ($Opt.bold) { $bold = '<w:b/>' }
  $jc = ""
  if ($Opt.center) { $jc = '<w:jc w:val="center"/>' }
  $indent = ""
  if ($Opt.indent) { $indent = '<w:ind w:firstLine="420"/>' }
  $after = 120
  if ($Opt.spaceAfter) { $after = [int]$Opt.spaceAfter }
  $font = "Calibri"
  $east = (U '\u5b8b\u4f53')
  if ($Opt.code) {
    $font = "Consolas"
    $east = "Consolas"
    $size = 18
  }
  $t = XmlEscape $Text
  if ([string]::IsNullOrEmpty($t)) { $t = " " }
  return @"
<w:p>
  <w:pPr>$jc$indent<w:spacing w:after="$after"/></w:pPr>
  <w:r>
    <w:rPr>$bold<w:sz w:val="$size"/><w:szCs w:val="$size"/><w:rFonts w:ascii="$font" w:hAnsi="$font" w:eastAsia="$east"/></w:rPr>
    <w:t xml:space="preserve">$t</w:t>
  </w:r>
</w:p>
"@
}

function New-CodeBlock([string]$Text) {
  $sb = New-Object System.Text.StringBuilder
  foreach ($line in (($Text -replace "`r`n", "`n") -split "`n")) {
    [void]$sb.Append((New-Para $line @{ code = $true; spaceAfter = 0 }))
  }
  return $sb.ToString()
}

if (-not (Test-Path -LiteralPath $Outline)) { throw "Outline not found: $Outline" }
$data = Get-Content -LiteralPath $Outline -Encoding UTF8 -Raw | ConvertFrom-Json
$outFull = [System.IO.Path]::GetFullPath($OutFile)
$outDir = Split-Path -Parent $outFull
if ($outDir -and -not (Test-Path $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }

$L = @{
  author = (U '\u59d3\u540d\uff1a')
  date = (U '\u65e5\u671f\uff1a')
  toc = (U '\u76ee  \u5f55')
  overview = (U '1 \u5de5\u4f5c\u6982\u8ff0')
  keyCmd = (U '\u5173\u952e\u547d\u4ee4\u4e0e\u4ee3\u7801\u5982\u4e0b\u3002')
  keyAppendix = (U '\u5173\u952e\u914d\u7f6e\u4e0e\u547d\u4ee4\u8282\u9009')
  summary = (U '\u603b\u7ed3')
  detailsSuffix = (U '\u8be6\u7ec6\u5185\u5bb9')
  defaultTitle = (U '\u5de5\u4f5c\u6708\u62a5')
}

$paras = New-Object System.Text.StringBuilder
$rels = New-Object System.Collections.Generic.List[string]
$imageParts = New-Object System.Collections.Generic.List[hashtable]
$rid = 10
$imgIndex = 0

function Add-P([string]$Text, [hashtable]$Opt) {
  if ($null -eq $Opt) { $Opt = @{} }
  [void]$script:paras.Append((New-Para $Text $Opt))
}

function Add-Image([string]$Path, [string]$Caption) {
  if ($Caption) { Add-P $Caption @{} }
  if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return }
  $script:imgIndex++
  $script:rid++
  $ext = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
  $contentType = "image/png"
  if ($ext -eq ".jpg" -or $ext -eq ".jpeg") { $contentType = "image/jpeg" }
  elseif ($ext -eq ".gif") { $contentType = "image/gif" }
  elseif ($ext -eq ".bmp") { $contentType = "image/bmp" }
  $name = "image$($script:imgIndex)$ext"
  $rId = "rId$($script:rid)"
  $bytes = [System.IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $Path))
  $script:imageParts.Add(@{ name = $name; bytes = $bytes; contentType = $contentType; rId = $rId })
  $script:rels.Add("<Relationship Id=`"$rId`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image`" Target=`"media/$name`"/>")
  # 14.5cm wide approx = 5216400 EMUs; height keep ~8cm default if unknown
  $cx = 5216400
  $cy = 3200400
  $xml = @"
<w:p>
  <w:pPr><w:jc w:val="center"/></w:pPr>
  <w:r>
    <w:drawing>
      <wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <wp:extent cx="$cx" cy="$cy"/>
        <wp:docPr id="$($script:imgIndex)" name="$name"/>
        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
            <pic:pic>
              <pic:nvPicPr><pic:cNvPr id="0" name="$name"/><pic:cNvPicPr/></pic:nvPicPr>
              <pic:blipFill><a:blip r:embed="$rId"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
              <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="$cx" cy="$cy"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </wp:inline>
    </w:drawing>
  </w:r>
</w:p>
"@
  [void]$script:paras.Append($xml)
}

function Add-SectionBody($sec) {
  if ($sec.goal) { Add-P ([string]$sec.goal) @{ indent = $true } }
  if ($sec.approach) { Add-P ([string]$sec.approach) @{ indent = $true } }
  $cmds = @()
  if ($null -ne $sec.commands) { $cmds = @($sec.commands) }
  $hasCode = -not [string]::IsNullOrWhiteSpace([string]$sec.code)
  if (($cmds.Count -gt 0) -or $hasCode) {
    Add-P $L.keyCmd @{}
    if ($cmds.Count -gt 0) { [void]$script:paras.Append((New-CodeBlock ($cmds -join "`n"))) }
    if ($hasCode) { [void]$script:paras.Append((New-CodeBlock ([string]$sec.code))) }
  }
  if ($sec.hardships) { Add-P ([string]$sec.hardships) @{ indent = $true } }
  if ($sec.result) { Add-P ([string]$sec.result) @{ indent = $true } }
  foreach ($img in @($sec.images)) {
    Add-Image ([string]$img.path) ([string]$img.caption)
  }
}

$title = if ($data.title) { [string]$data.title } else { $L.defaultTitle }
Add-P $title @{ bold = $true; size = 22; center = $true; spaceAfter = 240 }
Add-P ($L.author + $(if ([string]::IsNullOrWhiteSpace([string]$data.author)) { (U '\u5f20\u4e09') } else { [string]$data.author })) @{ size = 12; center = $true }
Add-P ($L.date + [string]$data.date) @{ size = 12; center = $true; spaceAfter = 240 }
Add-P $L.toc @{ bold = $true; size = 14; center = $true }

Add-P $L.overview @{ size = 10.5 }
$themes = @($data.themes)
for ($i = 0; $i -lt $themes.Count; $i++) {
  Add-P (("1.{0} {1}" -f ($i + 1), $themes[$i].title)) @{ size = 10.5; spaceAfter = 40 }
}
for ($i = 0; $i -lt $themes.Count; $i++) {
  $chap = $i + 2
  $th = $themes[$i]
  $chapTitle = if ($th.detail_chapter_title) { $th.detail_chapter_title } else { ($th.title + $L.detailsSuffix) }
  Add-P (("{0}{1}" -f $chap, $chapTitle)) @{ size = 10.5; spaceAfter = 40 }
  foreach ($sec in @($th.sections)) {
    Add-P (("{0} {1}" -f $sec.id, $sec.title)) @{ size = 10.5; spaceAfter = 40 }
  }
}

# page break
[void]$paras.Append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')

Add-P $title @{ bold = $true; size = 16 }
Add-P $L.overview @{ bold = $true; size = 14 }

for ($i = 0; $i -lt $themes.Count; $i++) {
  $th = $themes[$i]
  Add-P (("1.{0} {1}" -f ($i + 1), $th.title)) @{ bold = $true; size = 12 }
  if ($th.overview) { Add-P ([string]$th.overview) @{ indent = $true } }
  foreach ($b in @($th.bullets)) { Add-P ([string]$b) @{ spaceAfter = 60 } }
}

for ($i = 0; $i -lt $themes.Count; $i++) {
  $chap = $i + 2
  $th = $themes[$i]
  $chapTitle = if ($th.detail_chapter_title) { $th.detail_chapter_title } else { ($th.title + $L.detailsSuffix) }
  Add-P (("{0}{1}" -f $chap, $chapTitle)) @{ bold = $true; size = 14 }
  $sections = @($th.sections)
  foreach ($sec in $sections) {
    Add-P (("{0}  {1}" -f $sec.id, $sec.title)) @{ bold = $true; size = 12 }
    Add-SectionBody $sec
  }
  $n = $sections.Count
  $appendix = @()
  if ($null -ne $th.command_appendix) { $appendix = @($th.command_appendix) }
  if ($appendix.Count -gt 0) {
    Add-P (("{0}.{1} {2}" -f $chap, ($n + 1), $L.keyAppendix)) @{ bold = $true; size = 12 }
    foreach ($item in $appendix) {
      if ($item.name) { Add-P ([string]$item.name) @{ bold = $true; size = 10.5 } }
      if ($item.command) { [void]$paras.Append((New-CodeBlock ([string]$item.command))) }
    }
  }
  if ($th.summary) {
    $offset = 1
    if ($appendix.Count -gt 0) { $offset = 2 }
    Add-P (("{0}.{1} {2}" -f $chap, ($n + $offset), $L.summary)) @{ bold = $true; size = 12 }
    Add-P ([string]$th.summary) @{ indent = $true }
  }
}

$documentXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    $($paras.ToString())
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
    </w:sectPr>
  </w:body>
</w:document>
"@

$contentTypes = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Default Extension="gif" ContentType="image/gif"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>
"@

$relsRoot = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"@

$docRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  $($rels -join "`n")
</Relationships>
"@

if (Test-Path -LiteralPath $outFull) { Remove-Item -LiteralPath $outFull -Force }
$tmp = Join-Path $env:TEMP ("docx_build_" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Force -Path $tmp | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $tmp "_rels") | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $tmp "word") | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $tmp "word\_rels") | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $tmp "word\media") | Out-Null

$utf8 = New-Object System.Text.UTF8Encoding $false
[System.IO.File]::WriteAllText((Join-Path $tmp "[Content_Types].xml"), $contentTypes, $utf8)
[System.IO.File]::WriteAllText((Join-Path $tmp "_rels\.rels"), $relsRoot, $utf8)
[System.IO.File]::WriteAllText((Join-Path $tmp "word\document.xml"), $documentXml, $utf8)
[System.IO.File]::WriteAllText((Join-Path $tmp "word\_rels\document.xml.rels"), $docRels, $utf8)
foreach ($img in $imageParts) {
  [System.IO.File]::WriteAllBytes((Join-Path $tmp ("word\media\" + $img.name)), $img.bytes)
}

if (Test-Path $outFull) { Remove-Item $outFull -Force }
[System.IO.Compression.ZipFile]::CreateFromDirectory($tmp, $outFull, [System.IO.Compression.CompressionLevel]::Optimal, $false)
Remove-Item -Recurse -Force $tmp
Write-Host "Wrote $outFull"