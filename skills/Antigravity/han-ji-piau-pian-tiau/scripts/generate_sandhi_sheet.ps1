<#
.SYNOPSIS
  Generate an initial AI tone-sandhi worksheet (漢字注音【AI標變調】) by cloning
  the base-tone worksheet (漢字注音), applying gray/white/yellow fills, converting
  Row r+1 Tâi-lô syllables to superscript base/sandhi notation, and attaching
  Excel Threaded Comments (【註解】) to Mode B yellow advisory cells.
.DESCRIPTION
  Part of the han-ji-piau-pian-tiau skill (Mode 2: Initial Generation, Style B).
  Input PlanJsonPath format (UTF-8 JSON object):
  {
    "sandhiRefs": ["E5", "F5", ...],
    "advisory": [
      { "Ref": "G13", "IsSandhi": false, "Text": "【體例彈性／待確認】..." }
    ]
  }
  - Cells in sandhiRefs (and not in advisory) get Gray fill (#FFE8E8E8) + sandhi superscript.
  - Cells in advisory get Yellow fill (#FFFFEB9C) + Threaded Comment, and Row r+1 gets
    sandhi or base superscript according to IsSandhi (default: true if also in sandhiRefs).
  - All other Hanzi cells stay White (no fill) + base superscript.
#>
param(
  [Parameter(Mandatory=$true)]
  [string]$SourcePath,

  [Parameter(Mandatory=$true)]
  [string]$OutputPath,

  [Parameter(Mandatory=$true)]
  [string]$PlanJsonPath,

  [string]$SourceSheetName = '漢字注音',

  [string]$TargetSheetName = '漢字注音【AI標變調】',

  [string]$AuthorName = 'Antigravity AI 標變調'
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path -LiteralPath $SourcePath)) { throw "SourcePath not found: $SourcePath" }
if (-not (Test-Path -LiteralPath $PlanJsonPath)) { throw "PlanJsonPath not found: $PlanJsonPath" }
if ([System.IO.Path]::GetFullPath($SourcePath) -ieq [System.IO.Path]::GetFullPath($OutputPath)) {
  throw 'OutputPath must differ from SourcePath (non-destructive policy).'
}

$rawPlan = [System.IO.File]::ReadAllText($PlanJsonPath, [System.Text.Encoding]::UTF8)
$plan = ConvertFrom-Json $rawPlan

$sandhiSet = @{}
if ($plan.sandhiRefs) {
  foreach ($r in $plan.sandhiRefs) { $sandhiSet[$r.ToUpper()] = $true }
}

$advisoryMap = @{}
$advisoryList = @()
if ($plan.advisory) {
  $advArr = if ($plan.advisory -is [System.Array]) { $plan.advisory } else { @($plan.advisory) }
  foreach ($a in $advArr) {
    $refU = $a.Ref.ToUpper()
    if ($refU -notmatch '^([A-Z]+)(\d+)$') { throw "Invalid advisory Ref: $refU" }
    $colIdx = 0
    foreach ($ch in $Matches[1].ToCharArray()) { $colIdx = $colIdx * 26 + ([int]$ch - [int][char]'A' + 1) }
    $isS = if ($null -ne $a.PSObject.Properties['IsSandhi']) { [bool]$a.IsSandhi } else { $sandhiSet.ContainsKey($refU) }
    $obj = [PSCustomObject]@{
      Ref = $refU
      Row0 = ([int]$Matches[2]) - 1
      Col0 = $colIdx - 1
      IsSandhi = $isS
      Text = [string]$a.Text
      Guid = '{' + ([guid]::NewGuid().ToString().ToUpper()) + '}'
    }
    $advisoryMap[$refU] = $obj
    $advisoryList += $obj
    if ($isS) { $sandhiSet[$refU] = $true } else { $sandhiSet.Remove($refU) }
  }
}

$outDir = Split-Path -Parent $OutputPath
if ($outDir -and -not (Test-Path -LiteralPath $outDir)) {
  New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}
Copy-Item -LiteralPath $SourcePath -Destination $OutputPath -Force

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)

function Read-ZipText($archive, $entryName) {
  $e = $archive.GetEntry($entryName)
  if (-not $e) { return $null }
  $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8)
  $t = $sr.ReadToEnd(); $sr.Close(); return $t
}

function Write-ZipText($archive, $entryName, $content) {
  $existing = $archive.GetEntry($entryName)
  if ($existing) { $existing.Delete() }
  $entry = $archive.CreateEntry($entryName, [System.IO.Compression.CompressionLevel]::Optimal)
  $sw = New-Object System.IO.StreamWriter($entry.Open(), $utf8NoBom)
  $sw.Write($content); $sw.Close()
}

function Save-XmlDoc([xml]$xmlDoc) {
  $ms = New-Object System.IO.MemoryStream
  $settings = New-Object System.Xml.XmlWriterSettings
  $settings.Encoding = $utf8NoBom
  $settings.Indent = $false
  $settings.OmitXmlDeclaration = $false
  $xw = [System.Xml.XmlWriter]::Create($ms, $settings)
  $xmlDoc.Save($xw)
  $xw.Flush(); $xw.Close()
  return $utf8NoBom.GetString($ms.ToArray())
}

function Escape-Xml([string]$s) {
  return [System.Security.SecurityElement]::Escape($s)
}

function Get-NextRelId([xml]$relsXml) {
  $max = 0
  foreach ($r in $relsXml.Relationships.Relationship) {
    if ($r.Id -match '^rId(\d+)$') {
      $n = [int]$Matches[1]
      if ($n -gt $max) { $max = $n }
    }
  }
  return ($max + 1)
}

function Get-SuperTone([int]$t) {
  switch ($t) {
    1 { return [string][char]0x00B9 }
    2 { return [string][char]0x00B2 }
    3 { return [string][char]0x00B3 }
    4 { return [string][char]0x2074 }
    5 { return [string][char]0x2075 }
    6 { return [string][char]0x2076 }
    7 { return [string][char]0x2077 }
    8 { return [string][char]0x2078 }
    default { return [string]$t }
  }
}

function Get-ExpectedSandhi([string]$syllable, [int]$baseTone) {
  $lower = $syllable.ToLower()
  $isH = ($lower -match 'h$')
  switch ($baseTone) {
    1 { return 7 }
    2 { return 1 }
    3 { return 2 }
    5 { return 7 }
    7 { return 3 }
    4 { if ($isH) { return 2 } else { return 8 } }
    8 { if ($isH) { return 3 } else { return 4 } }
    default { return $baseTone }
  }
}

function Strip-TonesAndDiacritics([string]$s) {
  # Decompose Unicode (NFD), drop combining diacritical marks U+0300..U+036F
  $nfd = $s.Normalize([System.Text.NormalizationForm]::FormD)
  $sb = New-Object System.Text.StringBuilder
  foreach ($ch in $nfd.ToCharArray()) {
    $code = [int]$ch
    if ($code -ge 0x0300 -and $code -le 0x036F) { continue }
    [void]$sb.Append($ch)
  }
  $clean = $sb.ToString().Normalize([System.Text.NormalizationForm]::FormC)
  # Strip trailing superscript digits / hyphen or ASCII digits
  $clean = $clean -replace '[\u00B9\u00B2\u00B3\u2074-\u2079\u207B0-9-]+$', ''
  return $clean.Trim()
}

function Convert-TlpaToTailoBase([string]$tlpaBare) {
  # Fallback only if Row r+1 is empty
  $b = $tlpaBare.ToLower()
  if ($b -match '^ch') { $b = 'tsh' + $b.Substring(2) }
  elseif ($b -match '^c') { $b = 'tsh' + $b.Substring(1) }
  elseif ($b -match '^z') { $b = 'ts' + $b.Substring(1) }
  return $b
}

$personGuid = '{' + ([guid]::NewGuid().ToString().ToUpper()) + '}'
$dt = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss.00')
$superHyphen = [string][char]0x207B

$zip = [System.IO.Compression.ZipFile]::Open($OutputPath, [System.IO.Compression.ZipArchiveMode]::Update)
$modifiedParts = @()

try {
  $mainNs = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  $rNs    = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  $pkgRelNs = 'http://schemas.openxmlformats.org/package/2006/relationships'
  $ctNs   = 'http://schemas.openxmlformats.org/package/2006/content-types'
  $personNs = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments'

  [xml]$wbXml     = Read-ZipText $zip 'xl/workbook.xml'
  [xml]$wbRelsXml = Read-ZipText $zip 'xl/_rels/workbook.xml.rels'
  [xml]$stylesXml = Read-ZipText $zip 'xl/styles.xml'
  [xml]$ssXml     = Read-ZipText $zip 'xl/sharedStrings.xml'
  [xml]$ctXml     = Read-ZipText $zip '[Content_Types].xml'

  # Resolve source sheet
  $relMap = @{}
  foreach ($r in $wbRelsXml.Relationships.Relationship) { $relMap[$r.Id] = $r.Target }
  $srcSheetEntry = $null
  $maxSheetId = 0
  $existingTargetSheet = $null
  foreach ($s in $wbXml.workbook.sheets.sheet) {
    $sid = [int]$s.sheetId
    if ($sid -gt $maxSheetId) { $maxSheetId = $sid }
    if ($s.name -eq $SourceSheetName) {
      $rid = $s.GetAttribute('id', $rNs)
      $tgt = $relMap[$rid]
      $srcSheetEntry = if ($tgt -match '^xl/') { $tgt } else { 'xl/' + ($tgt -replace '^/', '') }
    }
    if ($s.name -eq $TargetSheetName) { $existingTargetSheet = $s }
  }
  if (-not $srcSheetEntry) { throw "Source sheet '$SourceSheetName' not found." }
  if ($existingTargetSheet) { throw "Target sheet '$TargetSheetName' already exists in workbook." }

  # Pick next unused sheetN.xml
  $sheetNum = 1
  while ($zip.GetEntry("xl/worksheets/sheet$sheetNum.xml")) { $sheetNum++ }
  $newSheetEntry = "xl/worksheets/sheet$sheetNum.xml"
  $newSheetFile  = "sheet$sheetNum.xml"
  $newSheetRelsEntry = "xl/worksheets/_rels/$newSheetFile.rels"
  $newSheetId = $maxSheetId + 1
  $newSheetRid = 'rId' + (Get-NextRelId $wbRelsXml)

  # Load sharedStrings into list + lookup dict
  $ssList = New-Object System.Collections.Generic.List[string]
  $ssIndex = @{}
  $idxCounter = 0
  foreach ($si in $ssXml.sst.si) {
    $txt = $si.InnerText
    $ssList.Add($txt)
    if (-not $ssIndex.ContainsKey($txt)) { $ssIndex[$txt] = $idxCounter }
    $idxCounter++
  }

  function Get-OrAddSharedString([string]$val) {
    if ($ssIndex.ContainsKey($val)) { return $ssIndex[$val] }
    $newIdx = $ssList.Count
    $ssList.Add($val)
    $ssIndex[$val] = $newIdx
    $siEl = $ssXml.CreateElement('si', $mainNs)
    $tEl  = $ssXml.CreateElement('t', $mainNs)
    if ($val -match '^\s|\s$') {
      $spAttr = $ssXml.CreateAttribute('xml', 'space', 'http://www.w3.org/XML/1998/namespace')
      $spAttr.Value = 'preserve'
      [void]$tEl.Attributes.Append($spAttr)
    }
    $tEl.InnerText = $val
    [void]$siEl.AppendChild($tEl)
    [void]$ssXml.sst.AppendChild($siEl)
    return $newIdx
  }

  # Clone source sheet XML
  [xml]$newSheetXml = Read-ZipText $zip $srcSheetEntry
  $ns = New-Object System.Xml.XmlNamespaceManager($newSheetXml.NameTable)
  $ns.AddNamespace('x', $mainNs)

  # Give cloned sheet a fresh xr:uid if present, and set tabSelected="1"
  $xrNs = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision'
  if ($newSheetXml.worksheet.HasAttribute('uid', $xrNs)) {
    [void]$newSheetXml.worksheet.SetAttribute('uid', $xrNs, ('{' + ([guid]::NewGuid().ToString().ToUpper()) + '}'))
  }
  $sv = $newSheetXml.SelectSingleNode('//x:sheetViews/x:sheetView', $ns)
  if ($sv) { $sv.SetAttribute('tabSelected', '1') }

  # Clear tabSelected on source sheet so only new sheet is selected
  [xml]$srcSheetXml = Read-ZipText $zip $srcSheetEntry
  $nsSrc = New-Object System.Xml.XmlNamespaceManager($srcSheetXml.NameTable)
  $nsSrc.AddNamespace('x', $mainNs)
  $svSrc = $srcSheetXml.SelectSingleNode('//x:sheetViews/x:sheetView', $nsSrc)
  if ($svSrc -and $svSrc.HasAttribute('tabSelected')) {
    $svSrc.RemoveAttribute('tabSelected')
    Write-ZipText $zip $srcSheetEntry (Save-XmlDoc $srcSheetXml)
    $modifiedParts += $srcSheetEntry
  }

  # Remove any legacyDrawing or pageSetup printerSettings ref we don't clone
  foreach ($ld in @($newSheetXml.SelectNodes('//x:legacyDrawing', $ns))) {
    [void]$ld.ParentNode.RemoveChild($ld)
  }
  $psNode = $newSheetXml.SelectSingleNode('//x:pageSetup', $ns)
  if ($psNode -and $psNode.HasAttribute('id', $rNs)) {
    $psNode.RemoveAttribute('id', $rNs)
  }

  # Prepare styles: ensure solid gray (#FFE8E8E8) and yellow (#FFFFEB9C) fills exist
  $fillsNode = $stylesXml.styleSheet.fills
  $xfsNode   = $stylesXml.styleSheet.cellXfs

  function Ensure-SolidFill([string]$rgb) {
    for ($i = 0; $i -lt $fillsNode.fill.Count; $i++) {
      $pf = $fillsNode.fill[$i].patternFill
      if ($pf -and $pf.patternType -eq 'solid' -and $pf.fgColor -and $pf.fgColor.rgb -eq $rgb) {
        return $i
      }
    }
    $newFid = $fillsNode.fill.Count
    $fEl  = $stylesXml.CreateElement('fill', $mainNs)
    $pfEl = $stylesXml.CreateElement('patternFill', $mainNs)
    $pfEl.SetAttribute('patternType', 'solid')
    $fgEl = $stylesXml.CreateElement('fgColor', $mainNs)
    $fgEl.SetAttribute('rgb', $rgb)
    $bgEl = $stylesXml.CreateElement('bgColor', $mainNs)
    $bgEl.SetAttribute('indexed', '64')
    [void]$pfEl.AppendChild($fgEl)
    [void]$pfEl.AppendChild($bgEl)
    [void]$fEl.AppendChild($pfEl)
    [void]$fillsNode.AppendChild($fEl)
    $fillsNode.SetAttribute('count', [string]($newFid + 1))
    return $newFid
  }

  $grayFillId   = Ensure-SolidFill 'FFE8E8E8'
  $yellowFillId = Ensure-SolidFill 'FFFFEB9C'
  $whiteFillId  = 0

  $styleCache = @{}
  function Get-ClonedStyle([int]$oldStyle, [int]$targetFillId) {
    $key = "$oldStyle|$targetFillId"
    if ($styleCache.ContainsKey($key)) { return $styleCache[$key] }
    $curFill = if ($xfsNode.xf[$oldStyle].fillId) { [int]$xfsNode.xf[$oldStyle].fillId } else { 0 }
    if ($curFill -eq $targetFillId) {
      $styleCache[$key] = $oldStyle
      return $oldStyle
    }
    $newSid = $xfsNode.xf.Count
    $cloned = $xfsNode.xf[$oldStyle].CloneNode($true)
    $cloned.SetAttribute('fillId', [string]$targetFillId)
    $cloned.SetAttribute('applyFill', '1')
    [void]$xfsNode.AppendChild($cloned)
    $xfsNode.SetAttribute('count', [string]($newSid + 1))
    $styleCache[$key] = $newSid
    return $newSid
  }

  # Index cells on cloned sheet for fast lookup
  $cellNodeMap = @{}
  $maxHanziRow = 0
  foreach ($row in $newSheetXml.SelectNodes('//x:sheetData/x:row', $ns)) {
    $rNum = [int]$row.r
    foreach ($c in $row.c) {
      if ($c.r -match '^([D-R])(\d+)$') {
        $cellNodeMap[$c.r] = $c
        if ((($rNum - 5) % 4 -eq 0) -and ($rNum -ge 5) -and ($null -ne $c.v)) {
          $vStr = if ($c.t -eq 's') { $ssList[[int]$c.v] } else { [string]$c.v }
          if ($vStr -match '\p{IsCJKUnifiedIdeographs}' -and $rNum -gt $maxHanziRow) {
            $maxHanziRow = $rNum
          }
        }
      }
    }
  }

  $cols = @('D','E','F','G','H','I','J','K','L','M','N','O','P','Q','R')
  $hanziTotal = 0; $grayCount = 0; $yellowCount = 0; $whiteCount = 0

  for ($r = 5; $r -le $maxHanziRow; $r += 4) {
    foreach ($col in $cols) {
      $ref = "$col$r"
      if (-not $cellNodeMap.ContainsKey($ref)) { continue }
      $hCell = $cellNodeMap[$ref]
      if ($null -eq $hCell.v) { continue }
      $ch = if ($hCell.t -eq 's') { $ssList[[int]$hCell.v] } else { [string]$hCell.v }
      if ($ch -notmatch '\p{IsCJKUnifiedIdeographs}') { continue }
      $hanziTotal++

      $bRef = "$col$($r-1)"
      $pRef = "$col$($r+1)"
      $baseStr = ''
      if ($cellNodeMap.ContainsKey($bRef) -and $null -ne $cellNodeMap[$bRef].v) {
        $bc = $cellNodeMap[$bRef]
        $rawB = if ($bc.t -eq 's') { $ssList[[int]$bc.v] } else { [string]$bc.v }
        $baseStr = $rawB.Trim()
      }
      $phoStr = ''
      if ($cellNodeMap.ContainsKey($pRef) -and $null -ne $cellNodeMap[$pRef].v) {
        $pc = $cellNodeMap[$pRef]
        $rawP = if ($pc.t -eq 's') { $ssList[[int]$pc.v] } else { [string]$pc.v }
        $phoStr = $rawP.Trim()
      }

      $isAdv    = $advisoryMap.ContainsKey($ref)
      $isSandhi = $sandhiSet.ContainsKey($ref)

      # Apply fill to Hanzi cell
      $oldS = if ($hCell.s) { [int]$hCell.s } else { 0 }
      if ($isAdv) {
        $hCell.SetAttribute('s', [string](Get-ClonedStyle $oldS $yellowFillId))
        $yellowCount++
      } elseif ($isSandhi) {
        $hCell.SetAttribute('s', [string](Get-ClonedStyle $oldS $grayFillId))
        $grayCount++
      } else {
        $hCell.SetAttribute('s', [string](Get-ClonedStyle $oldS $whiteFillId))
        $whiteCount++
      }

      # Convert Row r+1 to superscript base or sandhi notation
      if ($baseStr -match '^([a-zA-Z]+)([1-8])$' -and $cellNodeMap.ContainsKey($pRef)) {
        $tlpaBare = $Matches[1]
        $baseTone = [int]$Matches[2]
        $tailoBare = if ($phoStr -ne '') { Strip-TonesAndDiacritics $phoStr } else { Convert-TlpaToTailoBase $tlpaBare }
        if ($isSandhi) {
          $sandhiTone = Get-ExpectedSandhi $tailoBare $baseTone
          $newPho = $tailoBare + (Get-SuperTone $baseTone) + $superHyphen + (Get-SuperTone $sandhiTone)
        } else {
          $newPho = $tailoBare + (Get-SuperTone $baseTone)
        }
        $pCell = $cellNodeMap[$pRef]
        $newSsIdx = Get-OrAddSharedString $newPho
        $pCell.SetAttribute('t', 's')
        if ($pCell.v) { $pCell.v = [string]$newSsIdx }
        else {
          $vEl = $newSheetXml.CreateElement('v', $mainNs)
          $vEl.InnerText = [string]$newSsIdx
          [void]$pCell.AppendChild($vEl)
        }
      }
    }
  }

  # Save updated sharedStrings & styles
  $ssXml.sst.SetAttribute('uniqueCount', [string]$ssList.Count)
  if ($ssXml.sst.HasAttribute('count')) {
    $curCount = [int]$ssXml.sst.count
    $ssXml.sst.SetAttribute('count', [string]([Math]::Max($curCount, $ssList.Count)))
  }
  Write-ZipText $zip 'xl/sharedStrings.xml' (Save-XmlDoc $ssXml)
  $modifiedParts += 'xl/sharedStrings.xml'

  Write-ZipText $zip 'xl/styles.xml' (Save-XmlDoc $stylesXml)
  $modifiedParts += 'xl/styles.xml'

  # Add Threaded Comments for Mode B advisory cells (if any)
  if ($advisoryList.Count -gt 0) {
    $cIdx = 1
    while ($zip.GetEntry("xl/comments$cIdx.xml") -or $zip.GetEntry("xl/threadedComments/threadedComment$cIdx.xml") -or $zip.GetEntry("xl/drawings/vmlDrawing$cIdx.vml")) {
      $cIdx++
    }
    $commentsEntry = "xl/comments$cIdx.xml"
    $tcEntry       = "xl/threadedComments/threadedComment$cIdx.xml"
    $vmlEntry      = "xl/drawings/vmlDrawing$cIdx.vml"

    # Sheet rels for new sheet
    $sRelsStr = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><Relationships xmlns=""$pkgRelNs""><Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing"" Target=""../drawings/vmlDrawing$cIdx.vml""/><Relationship Id=""rId2"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"" Target=""../comments$cIdx.xml""/><Relationship Id=""rId3"" Type=""http://schemas.microsoft.com/office/2017/10/relationships/threadedComment"" Target=""../threadedComments/threadedComment$cIdx.xml""/></Relationships>"
    Write-ZipText $zip $newSheetRelsEntry $sRelsStr
    $modifiedParts += $newSheetRelsEntry

    # Append <legacyDrawing r:id="rId1"/> to new sheet
    $ldEl = $newSheetXml.CreateElement('legacyDrawing', $mainNs)
    $ldAt = $newSheetXml.CreateAttribute('r', 'id', $rNs)
    $ldAt.Value = 'rId1'
    [void]$ldEl.Attributes.Append($ldAt)
    [void]$newSheetXml.worksheet.AppendChild($ldEl)

    # Update or create xl/persons/person.xml
    $existingPerson = Read-ZipText $zip 'xl/persons/person.xml'
    if ($existingPerson) {
      [xml]$pXml = $existingPerson
      $pEl = $pXml.CreateElement('person', $personNs)
      $pEl.SetAttribute('displayName', $AuthorName)
      $pEl.SetAttribute('id', $personGuid)
      $pEl.SetAttribute('userId', 'Antigravity')
      $pEl.SetAttribute('providerId', 'None')
      [void]$pXml.personList.AppendChild($pEl)
      Write-ZipText $zip 'xl/persons/person.xml' (Save-XmlDoc $pXml)
    } else {
      $escAuth = Escape-Xml $AuthorName
      Write-ZipText $zip 'xl/persons/person.xml' "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><personList xmlns=""$personNs"" xmlns:x=""$mainNs""><person displayName=""$escAuth"" id=""$personGuid"" userId=""Antigravity"" providerId=""None""/></personList>"
    }
    $modifiedParts += 'xl/persons/person.xml'

    $hasPersonRel = $false
    foreach ($r in $wbRelsXml.Relationships.Relationship) {
      if ($r.Target -match 'persons/person\.xml$') { $hasPersonRel = $true; break }
    }
    if (-not $hasPersonRel) {
      $pRid = 'rId' + (Get-NextRelId $wbRelsXml)
      $pRelEl = $wbRelsXml.CreateElement('Relationship', $pkgRelNs)
      $pRelEl.SetAttribute('Id', $pRid)
      $pRelEl.SetAttribute('Type', 'http://schemas.microsoft.com/office/2017/10/relationships/person')
      $pRelEl.SetAttribute('Target', 'persons/person.xml')
      [void]$wbRelsXml.Relationships.AppendChild($pRelEl)
    }

    # ThreadedComments XML
    $tcNodes = ($advisoryList | ForEach-Object {
      $esc = Escape-Xml $_.Text
      "<threadedComment ref=""$($_.Ref)"" dT=""$dt"" personId=""$personGuid"" id=""$($_.Guid)""><text>$esc</text></threadedComment>"
    }) -join ''
    Write-ZipText $zip $tcEntry "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><ThreadedComments xmlns=""$personNs"" xmlns:x=""$mainNs"">$tcNodes</ThreadedComments>"
    $modifiedParts += $tcEntry

    # Legacy comments mirror
    $authorsXml = ($advisoryList | ForEach-Object { "<author>tc=$($_.Guid)</author>" }) -join ''
    $cmtNodes = @()
    for ($i = 0; $i -lt $advisoryList.Count; $i++) {
      $a = $advisoryList[$i]
      $fb = "[Threaded comment]`r`n`r`nYour spreadsheet software allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel.`r`n`r`nComment:`r`n    $($a.Text)"
      $cmtNodes += "<comment ref=""$($a.Ref)"" authorId=""$i"" shapeId=""0"" xr:uid=""$($a.Guid)""><text><r><t xml:space=""preserve"">$(Escape-Xml $fb)</t></r></text></comment>"
    }
    Write-ZipText $zip $commentsEntry "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><comments xmlns=""$mainNs"" xmlns:mc=""http://schemas.openxmlformats.org/markup-compatibility/2006"" mc:Ignorable=""xr"" xmlns:xr=""$xrNs""><authors>$authorsXml</authors><commentList>$($cmtNodes -join '')</commentList></comments>"
    $modifiedParts += $commentsEntry

    # VML drawing
    $shapes = @()
    for ($i = 0; $i -lt $advisoryList.Count; $i++) {
      $a = $advisoryList[$i]
      $sid = 1025 + $i
      $c1 = $a.Col0 + 1; $r1 = [Math]::Max(0, $a.Row0 - 1)
      $c2 = $c1 + 3; $r2 = $a.Row0 + 3
      $shapes += @"
 <v:shape id="_x0000_s$sid" type="#_x0000_t202" style='position:absolute;margin-left:100pt;margin-top:10pt;width:180pt;height:80pt;z-index:$($i+1);visibility:hidden' fillcolor="infoBackground [80]" strokecolor="none [81]" o:insetmode="auto">
  <v:fill color2="infoBackground [80]"/>
  <v:shadow color="none [81]" obscured="t"/>
  <v:path o:connecttype="none"/>
  <v:textbox style='mso-direction-alt:auto'>
   <div style='text-align:left'></div>
  </v:textbox>
  <x:ClientData ObjectType="Note">
   <x:MoveWithCells/>
   <x:SizeWithCells/>
   <x:Anchor>$c1, 15, $r1, 10, $c2, 15, $r2, 10</x:Anchor>
   <x:AutoFill>False</x:AutoFill>
   <x:Row>$($a.Row0)</x:Row>
   <x:Column>$($a.Col0)</x:Column>
  </x:ClientData>
 </v:shape>
"@
    }
    $vmlXml = @"
<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">
 <o:shapelayout v:ext="edit">
  <o:idmap v:ext="edit" data="1"/>
 </o:shapelayout>
 <v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">
  <v:stroke joinstyle="miter"/>
  <v:path gradientshapeok="t" o:connecttype="rect"/>
 </v:shapetype>
$($shapes -join "`r`n")
</xml>
"@
    Write-ZipText $zip $vmlEntry $vmlXml
    $modifiedParts += $vmlEntry

    # Ensure Content_Types for vml, comments, threadedComments, person
    $hasVml = $false
    foreach ($d in $ctXml.Types.Default) { if ($d.Extension -eq 'vml') { $hasVml = $true; break } }
    if (-not $hasVml) {
      $dEl = $ctXml.CreateElement('Default', $ctNs)
      $dEl.SetAttribute('Extension', 'vml')
      $dEl.SetAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.vmlDrawing')
      [void]$ctXml.Types.PrependChild($dEl)
    }
    $ovMap = @{}
    foreach ($o in $ctXml.Types.Override) { $ovMap[$o.PartName] = $true }
    foreach ($ov in @(
      @{ Part="/$commentsEntry"; Type='application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml' },
      @{ Part="/$tcEntry";       Type='application/vnd.ms-excel.threadedcomments+xml' },
      @{ Part='/xl/persons/person.xml'; Type='application/vnd.ms-excel.person+xml' }
    )) {
      if (-not $ovMap.ContainsKey($ov.Part)) {
        $oEl = $ctXml.CreateElement('Override', $ctNs)
        $oEl.SetAttribute('PartName', $ov.Part)
        $oEl.SetAttribute('ContentType', $ov.Type)
        [void]$ctXml.Types.AppendChild($oEl)
      }
    }
  }

  # Write new worksheet XML
  Write-ZipText $zip $newSheetEntry (Save-XmlDoc $newSheetXml)
  $modifiedParts += $newSheetEntry

  # Register new sheet in workbook.xml, workbook.xml.rels, [Content_Types].xml
  $sheetEl = $wbXml.CreateElement('sheet', $mainNs)
  $sheetEl.SetAttribute('name', $TargetSheetName)
  $sheetEl.SetAttribute('sheetId', [string]$newSheetId)
  $ridAttr = $wbXml.CreateAttribute('r', 'id', $rNs)
  $ridAttr.Value = $newSheetRid
  [void]$sheetEl.Attributes.Append($ridAttr)
  [void]$wbXml.workbook.sheets.AppendChild($sheetEl)

  # Activate the new tab (0-based index)
  $tabCount = $wbXml.workbook.sheets.sheet.Count
  $wbView = $wbXml.workbook.bookViews.workbookView
  if ($wbView) { $wbView.SetAttribute('activeTab', [string]($tabCount - 1)) }

  # Force Excel to cleanly rebuild calcChain on open; remove stale calcChain.xml
  $ccEntry = $zip.GetEntry('xl/calcChain.xml')
  if ($ccEntry) { $ccEntry.Delete() }
  foreach ($r in @($wbRelsXml.Relationships.Relationship)) {
    if ($r.Target -match 'calcChain\.xml$') { [void]$wbRelsXml.Relationships.RemoveChild($r) }
  }
  foreach ($o in @($ctXml.Types.Override)) {
    if ($o.PartName -eq '/xl/calcChain.xml') { [void]$ctXml.Types.RemoveChild($o) }
  }
  if ($wbXml.workbook.calcPr) {
    $wbXml.workbook.calcPr.SetAttribute('fullCalcOnLoad', '1')
  }

  $newWbRel = $wbRelsXml.CreateElement('Relationship', $pkgRelNs)
  $newWbRel.SetAttribute('Id', $newSheetRid)
  $newWbRel.SetAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet')
  $newWbRel.SetAttribute('Target', "worksheets/$newSheetFile")
  [void]$wbRelsXml.Relationships.AppendChild($newWbRel)

  $newCtOv = $ctXml.CreateElement('Override', $ctNs)
  $newCtOv.SetAttribute('PartName', "/$newSheetEntry")
  $newCtOv.SetAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
  [void]$ctXml.Types.AppendChild($newCtOv)

  Write-ZipText $zip 'xl/workbook.xml' (Save-XmlDoc $wbXml)
  Write-ZipText $zip 'xl/_rels/workbook.xml.rels' (Save-XmlDoc $wbRelsXml)
  Write-ZipText $zip '[Content_Types].xml' (Save-XmlDoc $ctXml)
  $modifiedParts += @('xl/workbook.xml', 'xl/_rels/workbook.xml.rels', '[Content_Types].xml')
}
finally {
  $zip.Dispose()
}

# Validate all written XML parts
$vZip = [System.IO.Compression.ZipFile]::OpenRead($OutputPath)
try {
  foreach ($part in ($modifiedParts | Select-Object -Unique)) {
    $e = $vZip.GetEntry($part)
    if (-not $e) { throw "Validation failed: missing $part" }
    $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8)
    $txt = $sr.ReadToEnd(); $sr.Close()
    [xml]$chk = $txt
  }
}
finally {
  $vZip.Dispose()
}

Write-Host "Generated '$TargetSheetName' ($newSheetEntry, sheetId=$newSheetId) -> $OutputPath"
Write-Host "Hanzi=$hanziTotal | Gray(變調)=$grayCount | Yellow(待確認)=$yellowCount | White(本調)=$whiteCount | Comments=$($advisoryList.Count)"
Write-Host "Validated $($modifiedParts.Count) OOXML parts OK."
