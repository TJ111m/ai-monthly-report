<#
.SYNOPSIS
  Collect AI chat transcripts (Cursor / Codex / Claude) into chats_index.json
.PARAMETER StartDate
  Inclusive start date (yyyy-MM-dd). Default: first day of current month.
.PARAMETER EndDate
  Inclusive end date (yyyy-MM-dd). Default: today.
.PARAMETER OutDir
  Output directory for chats_index.json and optional excerpts.
.PARAMETER ExtraDir
  Optional extra folder of exported chats (Open WebUI, etc.).
#>
[CmdletBinding()]
param(
  [string]$StartDate = "",
  [string]$EndDate = "",
  [string]$OutDir = "",
  [string]$ExtraDir = ""
)

$ErrorActionPreference = "Continue"
$utf8NoBom = New-Object System.Text.UTF8Encoding $false

function Get-DefaultStart {
  $now = Get-Date
  return (Get-Date -Year $now.Year -Month $now.Month -Day 1).Date
}

if (-not $StartDate) { $start = Get-DefaultStart } else { $start = [datetime]::Parse($StartDate).Date }
if (-not $EndDate) { $end = (Get-Date).Date } else { $end = [datetime]::Parse($EndDate).Date }
$endExclusive = $end.AddDays(1)

if (-not $OutDir) {
  $OutDir = Join-Path (Get-Location) "reports\_ai_chats"
}
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

function Get-PreviewFromJsonl {
  param([string]$Path, [int]$MaxChars = 240)
  $preview = ""
  $userBits = New-Object System.Collections.Generic.List[string]
  try {
    $lines = Get-Content -LiteralPath $Path -Encoding UTF8 -TotalCount 40 -ErrorAction Stop
    foreach ($line in $lines) {
      if ([string]::IsNullOrWhiteSpace($line)) { continue }
      try {
        $obj = $line | ConvertFrom-Json -ErrorAction Stop
      } catch { continue }
      $role = ""
      if ($obj.PSObject.Properties.Name -contains "role") { $role = [string]$obj.role }
      $text = ""
      if ($obj.message -and $obj.message.content) {
        foreach ($c in @($obj.message.content)) {
          if ($c.type -eq "text" -and $c.text) { $text += [string]$c.text }
          elseif ($c -is [string]) { $text += $c }
        }
      } elseif ($obj.content) {
        $text = [string]$obj.content
      } elseif ($obj.text) {
        $text = [string]$obj.text
      }
      $text = $text -replace "<[^>]+>", " "
      $text = ($text -replace "\s+", " ").Trim()
      if (-not $text) { continue }
      if ($role -eq "user" -or $text -match "user_query") {
        if ($text -match "<user_query>\s*(.*?)\s*</user_query>") {
          $text = $Matches[1]
        }
        $userBits.Add($text)
      }
      if (-not $preview -and $text.Length -gt 20) { $preview = $text }
      if ($userBits.Count -ge 3) { break }
    }
  } catch {}
  if ($userBits.Count -gt 0) {
    $preview = ($userBits -join " | ")
  }
  if ($preview.Length -gt $MaxChars) {
    $preview = $preview.Substring(0, $MaxChars) + "..."
  }
  return $preview
}

function Get-Score {
  param([string]$Preview, [long]$SizeBytes)
  $score = 0
  if ($SizeBytes -gt 2000) { $score += 2 }
  if ($SizeBytes -gt 20000) { $score += 2 }
  if ($SizeBytes -gt 100000) { $score += 2 }
  $keywords = @(
    "报错", "错误", "修复", "定位", "排查", "OOM", "docker", "编译", "异常",
    "失败", "成功", "配置", "实现", "脚本", "部署", "联调", "截图", "周报", "bug",
    "error", "fix", "crash", "timeout", "404", "401", "compose"
  )
  foreach ($k in $keywords) {
    if ($Preview -match [regex]::Escape($k)) { $score += 1 }
  }
  return $score
}

$items = New-Object System.Collections.Generic.List[object]

function Add-Item {
  param(
    [string]$Source,
    [string]$Project,
    [string]$Path,
    [datetime]$When,
    [long]$SizeBytes,
    [string]$Preview
  )
  if ($When -lt $start -or $When -ge $endExclusive) { return }
  $score = Get-Score -Preview $Preview -SizeBytes $SizeBytes
  $items.Add([pscustomobject]@{
    source     = $Source
    project    = $Project
    path       = $Path
    mtime      = $When.ToString("o")
    size_bytes = $SizeBytes
    preview    = $Preview
    score      = $score
  }) | Out-Null
}

# --- Cursor agent transcripts ---
$cursorProjects = Join-Path $env:USERPROFILE ".cursor\projects"
if (Test-Path $cursorProjects) {
  Get-ChildItem -LiteralPath $cursorProjects -Directory -ErrorAction SilentlyContinue | ForEach-Object {
    $proj = $_.Name
    $transcripts = Join-Path $_.FullName "agent-transcripts"
    if (-not (Test-Path $transcripts)) { return }
    Get-ChildItem -LiteralPath $transcripts -Recurse -Filter "*.jsonl" -File -ErrorAction SilentlyContinue |
      Where-Object { $_.FullName -notmatch "\\subagents\\" } |
      ForEach-Object {
        $preview = Get-PreviewFromJsonl -Path $_.FullName
        Add-Item -Source "cursor" -Project $proj -Path $_.FullName -When $_.LastWriteTime -SizeBytes $_.Length -Preview $preview
      }
  }
}

# --- Codex ---
$codexRoots = @(
  (Join-Path $env:USERPROFILE ".codex"),
  (Join-Path $env:USERPROFILE ".codex\sessions"),
  (Join-Path $env:APPDATA "Codex")
)
foreach ($root in $codexRoots) {
  if (-not (Test-Path $root)) { continue }
  Get-ChildItem -LiteralPath $root -Recurse -File -ErrorAction SilentlyContinue |
    Where-Object {
      $_.Extension -in @(".jsonl", ".json", ".md") -or
      $_.Name -match "history|session|conversation"
    } |
    ForEach-Object {
      $preview = ""
      try {
        $raw = Get-Content -LiteralPath $_.FullName -Encoding UTF8 -TotalCount 30 -ErrorAction Stop
        $preview = (($raw -join " ") -replace "\s+", " ")
        if ($preview.Length -gt 240) { $preview = $preview.Substring(0, 240) + "..." }
      } catch {}
      Add-Item -Source "codex" -Project "codex" -Path $_.FullName -When $_.LastWriteTime -SizeBytes $_.Length -Preview $preview
    }
}

# --- Claude Code / Claude ---
$claudeRoots = @(
  (Join-Path $env:USERPROFILE ".claude"),
  (Join-Path $env:USERPROFILE ".config\claude")
)
foreach ($root in $claudeRoots) {
  if (-not (Test-Path $root)) { continue }
  Get-ChildItem -LiteralPath $root -Recurse -File -ErrorAction SilentlyContinue |
    Where-Object {
      $_.Extension -in @(".jsonl", ".json") -or
      $_.Name -match "conversation|session|history"
    } |
    ForEach-Object {
      $preview = Get-PreviewFromJsonl -Path $_.FullName
      if (-not $preview) {
        try {
          $raw = Get-Content -LiteralPath $_.FullName -Encoding UTF8 -TotalCount 20
          $preview = (($raw -join " ") -replace "\s+", " ")
          if ($preview.Length -gt 240) { $preview = $preview.Substring(0, 240) + "..." }
        } catch {}
      }
      Add-Item -Source "claude" -Project "claude" -Path $_.FullName -When $_.LastWriteTime -SizeBytes $_.Length -Preview $preview
    }
}

# --- Extra export dir ---
if ($ExtraDir -and (Test-Path $ExtraDir)) {
  Get-ChildItem -LiteralPath $ExtraDir -Recurse -File -ErrorAction SilentlyContinue |
    Where-Object { $_.Extension -in @(".jsonl", ".json", ".md", ".txt", ".html") } |
    ForEach-Object {
      $preview = Get-PreviewFromJsonl -Path $_.FullName
      if (-not $preview) {
        try {
          $raw = Get-Content -LiteralPath $_.FullName -Encoding UTF8 -TotalCount 20
          $preview = (($raw -join " ") -replace "\s+", " ")
          if ($preview.Length -gt 240) { $preview = $preview.Substring(0, 240) + "..." }
        } catch {}
      }
      Add-Item -Source "extra" -Project "extra" -Path $_.FullName -When $_.LastWriteTime -SizeBytes $_.Length -Preview $preview
    }
}

$sorted = $items | Sort-Object { $_.score } -Descending
$bySource = @{}
foreach ($it in $sorted) {
  if (-not $bySource.ContainsKey($it.source)) { $bySource[$it.source] = 0 }
  $bySource[$it.source]++
}

$index = [ordered]@{
  generated_at = (Get-Date).ToString("o")
  period       = [ordered]@{
    start = $start.ToString("yyyy-MM-dd")
    end   = $end.ToString("yyyy-MM-dd")
  }
  counts       = [ordered]@{
    total  = @($sorted).Count
    by_source = $bySource
  }
  items        = @($sorted)
}

$outFile = Join-Path $OutDir "chats_index.json"
$json = $index | ConvertTo-Json -Depth 8
[System.IO.File]::WriteAllText($outFile, $json, $utf8NoBom)

Write-Host "Wrote $outFile"
Write-Host ("Total items: {0}" -f $index.counts.total)
foreach ($k in $bySource.Keys) {
  Write-Host ("  {0}: {1}" -f $k, $bySource[$k])
}
Write-Host "Top candidates:"
$sorted | Select-Object -First 12 | ForEach-Object {
  Write-Host ("  [{0}] score={1} {2}" -f $_.source, $_.score, $_.preview.Substring(0, [Math]::Min(80, $_.preview.Length)))
}
