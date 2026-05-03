param(
  [Parameter(Mandatory = $true)]
  [string]$Path,

  [Parameter(Mandatory = $true)]
  [string]$SheetEntry,

  [Parameter(Mandatory = $true)]
  [string]$UpdatesJsonPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression.FileSystem | Out-Null
Add-Type -AssemblyName System.IO.Compression | Out-Null

function Read-ZipEntryText {
  param(
    [Parameter(Mandatory = $true)]
    [System.IO.Compression.ZipArchive]$Zip,
    [Parameter(Mandatory = $true)]
    [string]$EntryName
  )
  $entry = $Zip.GetEntry($EntryName)
  if (-not $entry) {
    throw "Missing zip entry: $EntryName"
  }
  $sr = New-Object System.IO.StreamReader($entry.Open())
  try { return $sr.ReadToEnd() } finally { $sr.Close() }
}

function Write-ZipEntryText {
  param(
    [Parameter(Mandatory = $true)]
    [System.IO.Compression.ZipArchive]$Zip,
    [Parameter(Mandatory = $true)]
    [string]$EntryName,
    [Parameter(Mandatory = $true)]
    [string]$Text
  )

  $existing = $Zip.GetEntry($EntryName)
  if ($existing) { $existing.Delete() }

  $entry = $Zip.CreateEntry($EntryName)
  $sw = New-Object System.IO.StreamWriter($entry.Open())
  try { $sw.Write($Text) } finally { $sw.Close() }
}

function Get-ColumnIndex {
  param([Parameter(Mandatory = $true)][string]$ColLetters)
  $letters = $ColLetters.ToUpperInvariant()
  $sum = 0
  foreach ($ch in $letters.ToCharArray()) {
    if ($ch -lt 'A' -or $ch -gt 'Z') {
      throw "Invalid column letters: $ColLetters"
    }
    $sum = ($sum * 26) + ([int][char]$ch - [int][char]'A' + 1)
  }
  return $sum
}

function Ensure-RowNode {
  param(
    [Parameter(Mandatory = $true)][xml]$SheetXml,
    [Parameter(Mandatory = $true)][System.Xml.XmlNamespaceManager]$NsMgr,
    [Parameter(Mandatory = $true)][int]$RowNumber
  )

  $rowNode = $SheetXml.SelectSingleNode("//s:sheetData/s:row[@r='$RowNumber']", $NsMgr)
  if ($rowNode) { return $rowNode }

  $sheetData = $SheetXml.SelectSingleNode("//s:sheetData", $NsMgr)
  if (-not $sheetData) { throw "sheetData not found in sheet XML." }

  $ns = $sheetData.NamespaceURI
  $newRow = $SheetXml.CreateElement("row", $ns)
  $null = $newRow.SetAttribute("r", [string]$RowNumber)

  # Insert maintaining numeric order by @r
  $insertBefore = $null
  foreach ($existingRow in $sheetData.SelectNodes("s:row", $NsMgr)) {
    $er = [int]$existingRow.GetAttribute("r")
    if ($er -gt $RowNumber) { $insertBefore = $existingRow; break }
  }

  if ($insertBefore) {
    $null = $sheetData.InsertBefore($newRow, $insertBefore)
  } else {
    $null = $sheetData.AppendChild($newRow)
  }
  return $newRow
}

function Ensure-CellNode {
  param(
    [Parameter(Mandatory = $true)][xml]$SheetXml,
    [Parameter(Mandatory = $true)][System.Xml.XmlNamespaceManager]$NsMgr,
    [Parameter(Mandatory = $true)][int]$RowNumber,
    [Parameter(Mandatory = $true)][string]$ColLetters
  )

  $cellRef = "$ColLetters$RowNumber"
  $rowNode = Ensure-RowNode -SheetXml $SheetXml -NsMgr $NsMgr -RowNumber $RowNumber

  $cellNode = $rowNode.SelectSingleNode("s:c[@r='$cellRef']", $NsMgr)
  if ($cellNode) { return $cellNode }

  $ns = $rowNode.NamespaceURI
  $newCell = $SheetXml.CreateElement("c", $ns)
  $null = $newCell.SetAttribute("r", $cellRef)

  $targetColIndex = Get-ColumnIndex $ColLetters
  $insertBefore = $null
  foreach ($existingCell in $rowNode.SelectNodes("s:c", $NsMgr)) {
    $ref = $existingCell.GetAttribute("r")
    if (-not $ref) { continue }
    $m = [regex]::Match($ref, "^([A-Z]+)")
    if (-not $m.Success) { continue }
    $existingColIndex = Get-ColumnIndex $m.Groups[1].Value
    if ($existingColIndex -gt $targetColIndex) { $insertBefore = $existingCell; break }
  }

  if ($insertBefore) {
    $null = $rowNode.InsertBefore($newCell, $insertBefore)
  } else {
    $null = $rowNode.AppendChild($newCell)
  }

  return $newCell
}

function Set-SharedStringCellValue {
  param(
    [Parameter(Mandatory = $true)][xml]$SheetXml,
    [Parameter(Mandatory = $true)][System.Xml.XmlNamespaceManager]$SheetNs,
    [Parameter(Mandatory = $true)][xml]$SharedXml,
    [Parameter(Mandatory = $true)][System.Xml.XmlNamespaceManager]$SharedNs,
    [Parameter(Mandatory = $true)][System.Collections.Generic.Dictionary[string,int]]$SharedIndex,
    [Parameter(Mandatory = $true)][ref]$SharedList,
    [Parameter(Mandatory = $true)][int]$RowNumber,
    [Parameter(Mandatory = $true)][string]$ColLetters,
    [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Value
  )

  $cell = Ensure-CellNode -SheetXml $SheetXml -NsMgr $SheetNs -RowNumber $RowNumber -ColLetters $ColLetters

  $idx = $null
  if ($SharedIndex.TryGetValue($Value, [ref]$idx) -eq $false) {
    $idx = $SharedList.Value.Count
    $SharedIndex[$Value] = $idx
    $SharedList.Value.Add($Value) | Out-Null

    $ns = $SharedXml.DocumentElement.NamespaceURI
    $si = $SharedXml.CreateElement("si", $ns)
    $t = $SharedXml.CreateElement("t", $ns)
    $null = $t.AppendChild($SharedXml.CreateTextNode($Value))
    $null = $si.AppendChild($t)
    $null = $SharedXml.DocumentElement.AppendChild($si)
  }

  $null = $cell.SetAttribute("t", "s")
  $vNode = $cell.SelectSingleNode("s:v", $SheetNs)
  if (-not $vNode) {
    $vNode = $SheetXml.CreateElement("v", $cell.NamespaceURI)
    $null = $cell.AppendChild($vNode)
  }
  $vNode.InnerText = [string]$idx
}

function Set-InlineStringCellValue {
  param(
    [Parameter(Mandatory = $true)][xml]$SheetXml,
    [Parameter(Mandatory = $true)][System.Xml.XmlNamespaceManager]$SheetNs,
    [Parameter(Mandatory = $true)][int]$RowNumber,
    [Parameter(Mandatory = $true)][string]$ColLetters,
    [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Value
  )

  $cell = Ensure-CellNode -SheetXml $SheetXml -NsMgr $SheetNs -RowNumber $RowNumber -ColLetters $ColLetters

  while ($cell.HasChildNodes) {
    $null = $cell.RemoveChild($cell.FirstChild)
  }

  $null = $cell.SetAttribute("t", "inlineStr")
  $isNode = $SheetXml.CreateElement("is", $cell.NamespaceURI)
  $tNode = $SheetXml.CreateElement("t", $cell.NamespaceURI)
  $null = $tNode.AppendChild($SheetXml.CreateTextNode($Value))
  $null = $isNode.AppendChild($tNode)
  $null = $cell.AppendChild($isNode)
}

# --- Load updates ---
$updatesPayload = Get-Content -LiteralPath $UpdatesJsonPath -Raw | ConvertFrom-Json
if (-not $updatesPayload.updates) { throw "UpdatesJsonPath must contain an 'updates' array." }

$zip = [System.IO.Compression.ZipFile]::Open($Path, [System.IO.Compression.ZipArchiveMode]::Update)
try {
  $sharedXml = $null
  $sharedNs = $null
  $sharedList = $null
  $sharedIndex = $null
  $useSharedStrings = $false
  $sharedEntry = $zip.GetEntry("xl/sharedStrings.xml")
  if ($sharedEntry) {
    $sharedXmlText = Read-ZipEntryText -Zip $zip -EntryName "xl/sharedStrings.xml"
    $sharedXml = New-Object xml
    $sharedXml.PreserveWhitespace = $true
    $sharedXml.LoadXml($sharedXmlText)
    $sharedNs = New-Object System.Xml.XmlNamespaceManager($sharedXml.NameTable)
    $sharedNs.AddNamespace("s", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")

    $sharedList = New-Object System.Collections.Generic.List[string]
    $sharedIndex = New-Object "System.Collections.Generic.Dictionary[string,int]"
    $i = 0
    foreach ($si in $sharedXml.SelectNodes("//s:si", $sharedNs)) {
      $text = ""
      foreach ($t in $si.SelectNodes(".//s:t", $sharedNs)) { $text += $t.InnerText }
      $sharedList.Add($text) | Out-Null
      if (-not $sharedIndex.ContainsKey($text)) { $sharedIndex.Add($text, $i) }
      $i++
    }
    $useSharedStrings = $true
  }

  $sheetXmlText = Read-ZipEntryText -Zip $zip -EntryName $SheetEntry
  $sheetXml = New-Object xml
  $sheetXml.PreserveWhitespace = $true
  $sheetXml.LoadXml($sheetXmlText)
  $sheetNs = New-Object System.Xml.XmlNamespaceManager($sheetXml.NameTable)
  $sheetNs.AddNamespace("s", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")

  foreach ($u in $updatesPayload.updates) {
    $row = [int]$u.row
    $col = [string]$u.col
    $val = [string]$u.value
    if ([string]::IsNullOrWhiteSpace($col)) { throw "Update missing 'col'." }
    if ($useSharedStrings) {
      Set-SharedStringCellValue -SheetXml $sheetXml -SheetNs $sheetNs -SharedXml $sharedXml -SharedNs $sharedNs -SharedIndex $sharedIndex -SharedList ([ref]$sharedList) -RowNumber $row -ColLetters $col -Value $val
    } else {
      Set-InlineStringCellValue -SheetXml $sheetXml -SheetNs $sheetNs -RowNumber $row -ColLetters $col -Value $val
    }
  }

  # Update sharedStrings counts (approximate; acceptable for Excel)
  if ($useSharedStrings -and $sharedXml.DocumentElement) {
    $null = $sharedXml.DocumentElement.SetAttribute("count", [string]$sharedList.Count)
    $null = $sharedXml.DocumentElement.SetAttribute("uniqueCount", [string]$sharedList.Count)
  }

  if ($useSharedStrings) {
    Write-ZipEntryText -Zip $zip -EntryName "xl/sharedStrings.xml" -Text ($sharedXml.OuterXml)
  }
  Write-ZipEntryText -Zip $zip -EntryName $SheetEntry -Text ($sheetXml.OuterXml)
} finally {
  $zip.Dispose()
}

Write-Output "OK: Updated $($updatesPayload.updates.Count) cells in $Path"
