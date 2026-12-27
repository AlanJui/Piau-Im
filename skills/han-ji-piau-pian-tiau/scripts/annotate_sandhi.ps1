<#
.SYNOPSIS
  Non-destructively highlight erroneous Hanzi cells (red fill) and attach spec-compliant
  Excel Threaded Comments (【註解】) on a target worksheet.
.DESCRIPTION
  Part of the han-ji-piau-pian-tiau skill.
  Input IssuesJsonPath format (UTF-8 JSON array):
  [
    { "Ref": "L37", "Text": "【變調調值有誤】...", "Color": "red" }
  ]
  Color supports "red" (#FFFF6B6B, default) or "yellow" (#FFFFEB9C, optional advisory).
#>
param(
  [Parameter(Mandatory=$true)]
  [string]$SourcePath,

  [Parameter(Mandatory=$true)]
  [string]$OutputPath,

  [Parameter(Mandatory=$true)]
  [string]$IssuesJsonPath,

  [string]$SheetName = '漢字注音【標變調】',

  [string]$AuthorName = 'Antigravity 校對'
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path -LiteralPath $SourcePath)) { throw "SourcePath not found: $SourcePath" }
if (-not (Test-Path -LiteralPath $IssuesJsonPath)) { throw "IssuesJsonPath not found: $IssuesJsonPath" }
if ([System.IO.Path]::GetFullPath($SourcePath) -ieq [System.IO.Path]::GetFullPath($OutputPath)) {
  throw 'OutputPath must be different from SourcePath (non-destructive policy).'
}

$rawJson = [System.IO.File]::ReadAllText($IssuesJsonPath, [System.Text.Encoding]::UTF8)
$parsedIssues = ConvertFrom-Json $rawJson
if ($parsedIssues -isnot [System.Array]) { $parsedIssues = @($parsedIssues) }
if ($parsedIssues.Count -eq 0) {
  Write-Host 'No issues provided; nothing to annotate.'
  exit 0
}

function Convert-ColToZeroIndex([string]$colLetters) {
  $idx = 0
  foreach ($ch in $colLetters.ToUpper().ToCharArray()) {
    $idx = $idx * 26 + ([int]$ch - [int][char]'A' + 1)
  }
  return ($idx - 1)
}

$items = @()
foreach ($iss in $parsedIssues) {
  if ($iss.Ref -notmatch '^([A-Za-z]+)(\d+)$') { throw "Invalid cell ref: $($iss.Ref)" }
  $col0 = Convert-ColToZeroIndex $Matches[1]
  $row0 = ([int]$Matches[2]) - 1
  $colorKey = if ($iss.Color) { $iss.Color.ToLower() } else { 'red' }
  $rgb = switch ($colorKey) {
    'yellow' { 'FFFFEB9C' }
    default  { 'FFFF6B6B' }
  }
  $items += [PSCustomObject]@{
    Ref  = $iss.Ref.ToUpper()
    Row0 = $row0
    Col0 = $col0
    Text = [string]$iss.Text
    Rgb  = $rgb
    Guid = '{' + ([guid]::NewGuid().ToString().ToUpper()) + '}'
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
  $text = $sr.ReadToEnd(); $sr.Close(); return $text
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

$personGuid = '{' + ([guid]::NewGuid().ToString().ToUpper()) + '}'
$dt = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss.00')

$zip = [System.IO.Compression.ZipFile]::Open($OutputPath, [System.IO.Compression.ZipArchiveMode]::Update)
$modifiedParts = @()

try {
  # Resolve target sheet path dynamically
  [xml]$wbXml = Read-ZipText $zip 'xl/workbook.xml'
  [xml]$wbRelsXml = Read-ZipText $zip 'xl/_rels/workbook.xml.rels'
  $relMap = @{}
  foreach ($r in $wbRelsXml.Relationships.Relationship) { $relMap[$r.Id] = $r.Target }
  $rNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  $sheetEntry = $null
  foreach ($s in $wbXml.workbook.sheets.sheet) {
    if ($s.name -eq $SheetName) {
      $rid = $s.GetAttribute('id', $rNs)
      $target = $relMap[$rid]
      $sheetEntry = if ($target -match '^xl/') { $target } else { 'xl/' + ($target -replace '^/', '') }
      break
    }
  }
  if (-not $sheetEntry) { throw "Sheet '$SheetName' not found in workbook." }

  $sheetFileName = [System.IO.Path]::GetFileName($sheetEntry)
  $sheetRelsEntry = "xl/worksheets/_rels/$sheetFileName.rels"

  # Pick next unused comment/vml/threadedComment index
  $idx = 1
  while ($zip.GetEntry("xl/comments$idx.xml") -or $zip.GetEntry("xl/threadedComments/threadedComment$idx.xml") -or $zip.GetEntry("xl/drawings/vmlDrawing$idx.vml")) {
    $idx++
  }
  $commentsEntry = "xl/comments$idx.xml"
  $tcEntry       = "xl/threadedComments/threadedComment$idx.xml"
  $vmlEntry      = "xl/drawings/vmlDrawing$idx.vml"

  # 1. Update xl/styles.xml: add solid fills per color & clone cell xf per (oldStyleId, rgb)
  [xml]$stylesXml = Read-ZipText $zip 'xl/styles.xml'
  $mainNs = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  $fillsNode = $stylesXml.styleSheet.fills
  $xfsNode   = $stylesXml.styleSheet.cellXfs

  $rgbToFillId = @{}
  foreach ($rgb in ($items | Select-Object -ExpandProperty Rgb -Unique)) {
    $newFillId = $fillsNode.fill.Count
    $fillEl = $stylesXml.CreateElement('fill', $mainNs)
    $pfEl   = $stylesXml.CreateElement('patternFill', $mainNs)
    $pfEl.SetAttribute('patternType', 'solid')
    $fgEl   = $stylesXml.CreateElement('fgColor', $mainNs)
    $fgEl.SetAttribute('rgb', $rgb)
    $bgEl   = $stylesXml.CreateElement('bgColor', $mainNs)
    $bgEl.SetAttribute('indexed', '64')
    [void]$pfEl.AppendChild($fgEl)
    [void]$pfEl.AppendChild($bgEl)
    [void]$fillEl.AppendChild($pfEl)
    [void]$fillsNode.AppendChild($fillEl)
    $fillsNode.SetAttribute('count', [string]($newFillId + 1))
    $rgbToFillId[$rgb] = $newFillId
  }

  # 2. Update target sheet XML: apply cloned highlight styles & insert <legacyDrawing>
  [xml]$sheetXml = Read-ZipText $zip $sheetEntry
  $ns = New-Object System.Xml.XmlNamespaceManager($sheetXml.NameTable)
  $ns.AddNamespace('x', $mainNs)

  $styleCache = @{}
  foreach ($it in $items) {
    $cell = $sheetXml.SelectSingleNode("//x:c[@r='$($it.Ref)']", $ns)
    if (-not $cell) { throw "Cell $($it.Ref) not found in $sheetEntry" }
    $oldStyle = if ($cell.s) { [int]$cell.s } else { 0 }
    $cacheKey = "$oldStyle|$($it.Rgb)"
    if (-not $styleCache.ContainsKey($cacheKey)) {
      $newStyleId = $xfsNode.xf.Count
      $clonedXf = $xfsNode.xf[$oldStyle].CloneNode($true)
      $clonedXf.SetAttribute('fillId', [string]$rgbToFillId[$it.Rgb])
      $clonedXf.SetAttribute('applyFill', '1')
      [void]$xfsNode.AppendChild($clonedXf)
      $xfsNode.SetAttribute('count', [string]($newStyleId + 1))
      $styleCache[$cacheKey] = $newStyleId
    }
    $cell.SetAttribute('s', [string]$styleCache[$cacheKey])
  }

  Write-ZipText $zip 'xl/styles.xml' (Save-XmlDoc $stylesXml)
  $modifiedParts += 'xl/styles.xml'

  # 3. Update or create sheet rels
  $existingSheetRels = Read-ZipText $zip $sheetRelsEntry
  if (-not $existingSheetRels) {
    $existingSheetRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'
  }
  [xml]$sRelsXml = $existingSheetRels
  $pkgRelNs = 'http://schemas.openxmlformats.org/package/2006/relationships'
  $nextRidNum = Get-NextRelId $sRelsXml
  $vmlRid = "rId$nextRidNum"; $nextRidNum++
  $cmtRid = "rId$nextRidNum"; $nextRidNum++
  $tcRid  = "rId$nextRidNum"

  foreach ($relDef in @(
    @{ Id=$vmlRid; Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing'; Target="../drawings/vmlDrawing$idx.vml" },
    @{ Id=$cmtRid; Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'; Target="../comments$idx.xml" },
    @{ Id=$tcRid;  Type='http://schemas.microsoft.com/office/2017/10/relationships/threadedComment'; Target="../threadedComments/threadedComment$idx.xml" }
  )) {
    $relEl = $sRelsXml.CreateElement('Relationship', $pkgRelNs)
    $relEl.SetAttribute('Id', $relDef.Id)
    $relEl.SetAttribute('Type', $relDef.Type)
    $relEl.SetAttribute('Target', $relDef.Target)
    [void]$sRelsXml.Relationships.AppendChild($relEl)
  }
  Write-ZipText $zip $sheetRelsEntry (Save-XmlDoc $sRelsXml)
  $modifiedParts += $sheetRelsEntry

  # Append <legacyDrawing r:id="$vmlRid"/> to sheet XML
  $legacyEl = $sheetXml.CreateElement('legacyDrawing', $mainNs)
  $legacyAttr = $sheetXml.CreateAttribute('r', 'id', $rNs)
  $legacyAttr.Value = $vmlRid
  [void]$legacyEl.Attributes.Append($legacyAttr)
  [void]$sheetXml.worksheet.AppendChild($legacyEl)
  Write-ZipText $zip $sheetEntry (Save-XmlDoc $sheetXml)
  $modifiedParts += $sheetEntry

  # 4. Update or create xl/persons/person.xml (and workbook rel if missing)
  $personNs = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments'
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
    $pStr = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><personList xmlns=""$personNs"" xmlns:x=""$mainNs""><person displayName=""$escAuth"" id=""$personGuid"" userId=""Antigravity"" providerId=""None""/></personList>"
    Write-ZipText $zip 'xl/persons/person.xml' $pStr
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
    Write-ZipText $zip 'xl/_rels/workbook.xml.rels' (Save-XmlDoc $wbRelsXml)
    $modifiedParts += 'xl/_rels/workbook.xml.rels'
  }

  # 5. Create threadedComment XML
  $tcNodes = ($items | ForEach-Object {
    $esc = Escape-Xml $_.Text
    "<threadedComment ref=""$($_.Ref)"" dT=""$dt"" personId=""$personGuid"" id=""$($_.Guid)""><text>$esc</text></threadedComment>"
  }) -join ''
  $tcXml = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><ThreadedComments xmlns=""$personNs"" xmlns:x=""$mainNs"">$tcNodes</ThreadedComments>"
  Write-ZipText $zip $tcEntry $tcXml
  $modifiedParts += $tcEntry

  # 6. Create legacy comments mirror linked via per-comment <author>tc={COMMENT_GUID}</author>
  $authorsXml = ($items | ForEach-Object { "<author>tc=$($_.Guid)</author>" }) -join ''
  $commentNodes = @()
  for ($i = 0; $i -lt $items.Count; $i++) {
    $it = $items[$i]
    $fb = "[Threaded comment]`r`n`r`nYour spreadsheet software allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel.`r`n`r`nComment:`r`n    $($it.Text)"
    $escFb = Escape-Xml $fb
    $commentNodes += "<comment ref=""$($it.Ref)"" authorId=""$i"" shapeId=""0"" xr:uid=""$($it.Guid)""><text><r><t xml:space=""preserve"">$escFb</t></r></text></comment>"
  }
  $commentsXml = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><comments xmlns=""$mainNs"" xmlns:mc=""http://schemas.openxmlformats.org/markup-compatibility/2006"" mc:Ignorable=""xr"" xmlns:xr=""http://schemas.microsoft.com/office/spreadsheetml/2014/revision""><authors>$authorsXml</authors><commentList>$($commentNodes -join '')</commentList></comments>"
  Write-ZipText $zip $commentsEntry $commentsXml
  $modifiedParts += $commentsEntry

  # 7. Create VML drawing
  $shapes = @()
  for ($i = 0; $i -lt $items.Count; $i++) {
    $it = $items[$i]
    $shapeId = 1025 + $i
    $c1 = $it.Col0 + 1; $r1 = [Math]::Max(0, $it.Row0 - 1)
    $c2 = $c1 + 3; $r2 = $it.Row0 + 3
    $shapes += @"
 <v:shape id="_x0000_s$shapeId" type="#_x0000_t202" style='position:absolute;margin-left:100pt;margin-top:10pt;width:180pt;height:80pt;z-index:$($i+1);visibility:hidden' fillcolor="infoBackground [80]" strokecolor="none [81]" o:insetmode="auto">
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
   <x:Row>$($it.Row0)</x:Row>
   <x:Column>$($it.Col0)</x:Column>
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

  # 8. Update [Content_Types].xml
  [xml]$ctXml = Read-ZipText $zip '[Content_Types].xml'
  $ctNs = 'http://schemas.openxmlformats.org/package/2006/content-types'
  $hasVml = $false
  foreach ($d in $ctXml.Types.Default) { if ($d.Extension -eq 'vml') { $hasVml = $true; break } }
  if (-not $hasVml) {
    $dEl = $ctXml.CreateElement('Default', $ctNs)
    $dEl.SetAttribute('Extension', 'vml')
    $dEl.SetAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.vmlDrawing')
    [void]$ctXml.Types.PrependChild($dEl)
  }
  $existingOverrides = @{}
  foreach ($o in $ctXml.Types.Override) { $existingOverrides[$o.PartName] = $true }
  foreach ($ov in @(
    @{ Part="/$commentsEntry"; Type='application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml' },
    @{ Part="/$tcEntry";       Type='application/vnd.ms-excel.threadedcomments+xml' },
    @{ Part='/xl/persons/person.xml'; Type='application/vnd.ms-excel.person+xml' }
  )) {
    if (-not $existingOverrides.ContainsKey($ov.Part)) {
      $oEl = $ctXml.CreateElement('Override', $ctNs)
      $oEl.SetAttribute('PartName', $ov.Part)
      $oEl.SetAttribute('ContentType', $ov.Type)
      [void]$ctXml.Types.AppendChild($oEl)
    }
  }
  Write-ZipText $zip '[Content_Types].xml' (Save-XmlDoc $ctXml)
  $modifiedParts += '[Content_Types].xml'
}
finally {
  $zip.Dispose()
}

# 9. Validate every written XML part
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

Write-Host "Annotated $($items.Count) cell(s) on '$SheetName' ($sheetEntry) -> $OutputPath (all $($modifiedParts.Count) XML parts validated OK)"
