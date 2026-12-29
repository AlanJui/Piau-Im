<#
.SYNOPSIS
  Deterministic auditor for Taiwanese Hokkien tone sandhi (變調) Excel workbooks.
.DESCRIPTION
  Part of the han-ji-piau-pian-tiau skill. Audits:
  1. Cell fill (gray #FFE8E8E8 vs white/no-fill) vs sandhi superscript (⁻) consistency.
  2. Gray/sandhi cells immediately before punctuation or end of text.
  3. Base tone consistency between Row r-1 (digits), Row r+1 (superscript), and base sheet (漢字注音).
  4. Sandhi tone arithmetic (1->7, 2->1, 3->2, 5->7, 7->3; -p/-t/-k: 4->8, 8->4; -h: 4->2, 8->3).
  5. Outputs full structured text, all internal pauses (non-pre-punctuation white Hanzi),
     and unique (Hanzi, BasePronunciation) inventory for linguistic review.
#>
param(
  [Parameter(Mandatory=$true)]
  [string]$WorkbookPath,

  [string]$SheetName = '漢字注音【標變調】',

  [string]$BaseSheetName = '漢字注音',

  [string]$GrayFillRgb = 'FFE8E8E8',

  [string]$YellowFillRgb = 'FFFFEB9C'
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path -LiteralPath $WorkbookPath)) {
  throw "Workbook not found: $WorkbookPath"
}

$zip = [System.IO.Compression.ZipFile]::OpenRead($WorkbookPath)

function Read-Entry($name) {
  $e = $zip.GetEntry($name)
  if (-not $e) { return $null }
  $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8)
  $txt = $sr.ReadToEnd(); $sr.Close(); return $txt
}

function Resolve-SheetPath($wbXml, $relsXml, $targetName) {
  $relMap = @{}
  foreach ($r in $relsXml.Relationships.Relationship) {
    $relMap[$r.Id] = $r.Target
  }
  $rNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  foreach ($s in $wbXml.workbook.sheets.sheet) {
    if ($s.name -eq $targetName) {
      $rid = $s.GetAttribute('id', $rNs)
      $target = $relMap[$rid]
      if ($target -notmatch '^xl/') { $target = 'xl/' + ($target -replace '^/', '') }
      return $target
    }
  }
  return $null
}

function Convert-SuperToDigit([string]$s) {
  $map = @{
    ([char]0x00B9) = '1'; ([char]0x00B2) = '2'; ([char]0x00B3) = '3';
    ([char]0x2074) = '4'; ([char]0x2075) = '5'; ([char]0x2076) = '6';
    ([char]0x2077) = '7'; ([char]0x2078) = '8'; ([char]0x2079) = '9';
    ([char]0x207B) = '-'
  }
  $sb = New-Object System.Text.StringBuilder
  foreach ($ch in $s.ToCharArray()) {
    if ($map.ContainsKey($ch)) { [void]$sb.Append($map[$ch]) }
    else { [void]$sb.Append($ch) }
  }
  return $sb.ToString()
}

function Get-ExpectedSandhi([string]$syllable, [int]$baseTone) {
  $lower = $syllable.ToLower()
  $isGlottalH = ($lower -match 'h$')
  switch ($baseTone) {
    1 { return 7 }
    2 { return 1 }
    3 { return 2 }
    5 { return 7 }
    7 { return 3 }
    4 { if ($isGlottalH) { return 2 } else { return 8 } }
    8 { if ($isGlottalH) { return 3 } else { return 4 } }
    default { return $baseTone }
  }
}

try {
  [xml]$wb = Read-Entry 'xl/workbook.xml'
  [xml]$wbRels = Read-Entry 'xl/_rels/workbook.xml.rels'
  [xml]$styles = Read-Entry 'xl/styles.xml'
  [xml]$ss = Read-Entry 'xl/sharedStrings.xml'

  $targetPath = Resolve-SheetPath $wb $wbRels $SheetName
  if (-not $targetPath) {
    $avail = ($wb.workbook.sheets.sheet | ForEach-Object { $_.name }) -join ', '
    throw "Sheet '$SheetName' not found. Available sheets: $avail"
  }
  $basePath = Resolve-SheetPath $wb $wbRels $BaseSheetName

  $strings = @()
  if ($ss -and $ss.sst -and $ss.sst.si) {
    foreach ($si in $ss.sst.si) { $strings += $si.InnerText }
  }

  $fills = @()
  foreach ($f in $styles.styleSheet.fills.fill) {
    $rgb = ''
    if ($f.patternFill -and $f.patternFill.fgColor) {
      if ($f.patternFill.fgColor.rgb) { $rgb = $f.patternFill.fgColor.rgb }
      elseif ($f.patternFill.fgColor.theme) { $rgb = 'theme:' + $f.patternFill.fgColor.theme }
    }
    $fills += $rgb
  }
  $xfFill = @()
  foreach ($xf in $styles.styleSheet.cellXfs.xf) {
    $fid = if ($xf.fillId) { [int]$xf.fillId } else { 0 }
    $xfFill += $fills[$fid]
  }

  function Parse-SheetCells($entryPath) {
    [xml]$doc = Read-Entry $entryPath
    $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $ns.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
    $cells = @{}
    $maxHanziRow = 0
    foreach ($row in $doc.SelectNodes('//x:sheetData/x:row', $ns)) {
      $rNum = [int]$row.r
      foreach ($c in $row.c) {
        $ref = $c.r
        if ($ref -notmatch '^([D-R])(\d+)$') { continue }
        $val = ''
        if ($null -ne $c.v) {
          $val = if ($c.t -eq 's') { $strings[[int]$c.v] } else { [string]$c.v }
        }
        $sIdx = if ($c.s) { [int]$c.s } else { 0 }
        $cells[$ref] = @{ val=$val; s=$sIdx; fill=$xfFill[$sIdx] }
        if ((($rNum - 5) % 4 -eq 0) -and ($rNum -ge 5) -and ($val -match '\p{IsCJKUnifiedIdeographs}')) {
          if ($rNum -gt $maxHanziRow) { $maxHanziRow = $rNum }
        }
      }
    }
    return @{ cells=$cells; maxRow=$maxHanziRow }
  }

  $parsed = Parse-SheetCells $targetPath
  $cMap = $parsed.cells
  $maxRow = $parsed.maxRow
  $baseMap = if ($basePath) { (Parse-SheetCells $basePath).cells } else { @{} }

  $cols = @('D','E','F','G','H','I','J','K','L','M','N','O','P','Q','R')
  $seq = @()
  $fillMismatch = @()
  $baseMismatch = @()
  $arithMismatch = @()
  $crossSheetDiff = @()

  for ($r = 5; $r -le $maxRow; $r += 4) {
    foreach ($col in $cols) {
      $ref = "$col$r"
      $ch = if ($cMap.ContainsKey($ref)) { $cMap[$ref].val } else { '' }
      if ($ch -eq '') { continue }
      $bRef = "$col$($r-1)"
      $pRef = "$col$($r+1)"
      $base = if ($cMap.ContainsKey($bRef)) { $cMap[$bRef].val.Trim() } else { '' }
      $pho  = if ($cMap.ContainsKey($pRef)) { $cMap[$pRef].val.Trim() } else { '' }
      $fill = if ($cMap.ContainsKey($ref))  { $cMap[$ref].fill } else { '' }
      $isHanzi = ($ch -match '\p{IsCJKUnifiedIdeographs}')
      $isGray  = ($fill -eq $GrayFillRgb)
      $isYellow = ($fill -eq $YellowFillRgb)
      $phoAscii = Convert-SuperToDigit $pho
      $hasSandhi = ($phoAscii -match '(\d)-(\d)$')

      $seq += [PSCustomObject]@{
        row=$r; ref=$ref; ch=$ch; base=$base; pho=$pho; phoAscii=$phoAscii;
        fill=$fill; isHanzi=$isHanzi; isGray=$isGray; isYellow=$isYellow; hasSandhi=$hasSandhi
      }

      if ($isHanzi) {
        if (-not $isYellow) {
          if ($isGray -and -not $hasSandhi) {
            $fillMismatch += "$ref ($ch): gray fill but no sandhi mark ($pho)"
          } elseif (-not $isGray -and $hasSandhi) {
            $fillMismatch += "$ref ($ch): non-gray fill ($fill) but has sandhi mark ($pho)"
          }
        }

        if ($base -match '^([a-zA-Z]+)([1-8])$') {
          $bTone = [int]$Matches[2]
          if ($phoAscii -match '^([a-zA-Z\-]+)([1-8])(?:-([1-8]))?$') {
            $pSyll = $Matches[1]
            $pOrig = [int]$Matches[2]
            $pSand = if ($Matches[3]) { [int]$Matches[3] } else { $null }
            if ($pOrig -ne $bTone) {
              $baseMismatch += "$ref ($ch): row $($r-1)=$base vs row $($r+1)=$pho"
            }
            if ($null -ne $pSand) {
              $exp = Get-ExpectedSandhi $pSyll $pOrig
              if ($pSand -ne $exp) {
                $arithMismatch += "$ref ($ch): $pho (expected $pOrig->$exp, got $pOrig->$pSand)"
              }
            }
          }
        }

        if ($basePath) {
          $b8 = if ($baseMap.ContainsKey($bRef)) { $baseMap[$bRef].val.Trim() } else { '' }
          if ($b8 -ne $base) {
            $crossSheetDiff += "$ref ($ch): $BaseSheetName=$b8 vs $SheetName=$base"
          }
        }
      }
    }
  }

  $hanziList = $seq | Where-Object { $_.isHanzi }
  $grayCount = ($hanziList | Where-Object { $_.isGray }).Count
  $yellowCount = ($hanziList | Where-Object { $_.isYellow }).Count
  $whiteCount = $hanziList.Count - $grayCount - $yellowCount

  $prePunctGray = @()
  $internalWhite = @()
  for ($i = 0; $i -lt $seq.Count; $i++) {
    $it = $seq[$i]
    if (-not $it.isHanzi) { continue }
    $nextCh = if ($i + 1 -lt $seq.Count) { $seq[$i+1].ch } else { 'EOF' }
    $nextIsHanzi = ($nextCh -match '\p{IsCJKUnifiedIdeographs}')
    if (($it.isGray -or ($it.isYellow -and $it.hasSandhi)) -and -not $nextIsHanzi) {
      $prePunctGray += "$($it.ref) ($($it.ch): $($it.pho)) followed by '$nextCh'"
    }
    if (-not $it.hasSandhi -and $nextIsHanzi) {
      $s = [Math]::Max(0, $i - 3)
      $e = [Math]::Min($seq.Count - 1, $i + 3)
      $ctx = ($seq[$s..$e] | ForEach-Object { if ($_.ref -eq $it.ref) { "【$($_.ch)】" } else { $_.ch } }) -join ''
      $internalWhite += ("{0,-4} {1} ({2} / {3})  context: {4}" -f $it.ref, $it.ch, $it.base, $it.pho, $ctx)
    }
  }

  Write-Host "========================================="
  Write-Host "HAN-JI-PIAU-PIAN-TIAU DETERMINISTIC AUDIT"
  Write-Host "========================================="
  Write-Host "Workbook : $WorkbookPath"
  Write-Host "Sheet    : $SheetName ($targetPath)"
  Write-Host "Max Row  : $maxRow"
  Write-Host "Hanzi    : $($hanziList.Count) total | Gray(變調)=$grayCount | Yellow(待確認)=$yellowCount | White(本調)=$whiteCount"
  Write-Host "Fill/Mark Mismatches     : $($fillMismatch.Count)"
  Write-Host "Pre-Punctuation Gray     : $($prePunctGray.Count)"
  Write-Host "Base Tone Mismatches     : $($baseMismatch.Count)"
  Write-Host "Sandhi Arithmetic Errors : $($arithMismatch.Count)"
  Write-Host "Cross-Sheet Base Diffs   : $($crossSheetDiff.Count)"

  if ($fillMismatch.Count -gt 0)  { Write-Host "`n--- FILL/MARK MISMATCHES ---"; $fillMismatch | ForEach-Object { Write-Host $_ } }
  if ($prePunctGray.Count -gt 0)  { Write-Host "`n--- PRE-PUNCTUATION GRAY ---"; $prePunctGray | ForEach-Object { Write-Host $_ } }
  if ($baseMismatch.Count -gt 0)  { Write-Host "`n--- BASE TONE MISMATCHES ---"; $baseMismatch | ForEach-Object { Write-Host $_ } }
  if ($arithMismatch.Count -gt 0) { Write-Host "`n--- SANDHI ARITHMETIC ERRORS ---"; $arithMismatch | ForEach-Object { Write-Host $_ } }
  if ($crossSheetDiff.Count -gt 0){ Write-Host "`n--- CROSS-SHEET BASE DIFFS ---"; $crossSheetDiff | ForEach-Object { Write-Host $_ } }

  Write-Host "`n=== FULL LINE-BY-LINE TRANSCRIPTION ([字]=Gray/變調, {字}=Yellow/待確認) ==="
  $seq | Group-Object row | Sort-Object { [int]$_.Name } | ForEach-Object {
    $line = ($_.Group | ForEach-Object {
      if (-not $_.isHanzi) { $_.ch }
      elseif ($_.isYellow) { "{$($_.ch)($($_.ref)):$($_.pho)}" }
      elseif ($_.isGray) { "[$($_.ch)($($_.ref)):$($_.pho)]" }
      else { "$($_.ch)($($_.ref)):$($_.pho)" }
    }) -join ' '
    Write-Host ("Row {0,4}: {1}" -f $_.Name, $line)
  }

  Write-Host "`n=== INTERNAL WHITE HANZI (NON-PRE-PUNCTUATION PAUSES: $($internalWhite.Count)) ==="
  $internalWhite | ForEach-Object { Write-Host $_ }

  Write-Host "`n=== UNIQUE (HANZI, BASE) INVENTORY ==="
  $hanziList | Group-Object { "$($_.ch)|$($_.base)" } | Sort-Object Name | ForEach-Object {
    $parts = $_.Name -split '\|'
    $refs = ($_.Group | ForEach-Object { "$($_.ref)($($_.pho))" }) -join ', '
    Write-Host ("{0}  {1,-8}  count={2,-2}  {3}" -f $parts[0], $parts[1], $_.Count, $refs)
  }
}
finally {
  $zip.Dispose()
}
