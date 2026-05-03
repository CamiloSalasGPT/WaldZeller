param(
  [Parameter(Mandatory = $true)]
  [string]$Path,

  [string]$SheetEntry = "xl/worksheets/sheet3.xml",

  [string]$Column = "BA",

  [string]$HeaderText = "RESENA BIOGRAFICA Y FUENTES",

  [double]$Width = 80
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

function Get-ColumnLetters {
  param([Parameter(Mandatory = $true)][int]$Index)
  if ($Index -lt 1) { throw "Invalid column index: $Index" }
  $letters = ""
  $n = $Index
  while ($n -gt 0) {
    $n--
    $letters = [char]([int][char]'A' + ($n % 26)) + $letters
    $n = [math]::Floor($n / 26)
  }
  return $letters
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

function Set-InlineStringCellValue {
  param(
    [Parameter(Mandatory = $true)][xml]$SheetXml,
    [Parameter(Mandatory = $true)][System.Xml.XmlNamespaceManager]$SheetNs,
    [Parameter(Mandatory = $true)][int]$RowNumber,
    [Parameter(Mandatory = $true)][string]$ColLetters,
    [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Value,
    [string]$Style
  )

  $cell = Ensure-CellNode -SheetXml $SheetXml -NsMgr $SheetNs -RowNumber $RowNumber -ColLetters $ColLetters

  while ($cell.HasChildNodes) {
    $null = $cell.RemoveChild($cell.FirstChild)
  }

  $null = $cell.SetAttribute("t", "inlineStr")
  if ($Style) {
    $null = $cell.SetAttribute("s", $Style)
  }

  $isNode = $SheetXml.CreateElement("is", $cell.NamespaceURI)
  $tNode = $SheetXml.CreateElement("t", $cell.NamespaceURI)
  $null = $tNode.AppendChild($SheetXml.CreateTextNode($Value))
  $null = $isNode.AppendChild($tNode)
  $null = $cell.AppendChild($isNode)
}

$zip = [System.IO.Compression.ZipFile]::Open($Path, [System.IO.Compression.ZipArchiveMode]::Update)
try {
  $sheetXmlText = Read-ZipEntryText -Zip $zip -EntryName $SheetEntry
  $sheetXml = New-Object xml
  $sheetXml.PreserveWhitespace = $true
  $sheetXml.LoadXml($sheetXmlText)
  $sheetNs = New-Object System.Xml.XmlNamespaceManager($sheetXml.NameTable)
  $sheetNs.AddNamespace("s", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")

  $targetIndex = Get-ColumnIndex $Column

  $dimension = $sheetXml.SelectSingleNode("//s:dimension", $sheetNs)
  if ($dimension) {
    $ref = $dimension.GetAttribute("ref")
    $m = [regex]::Match($ref, "^([A-Z]+)(\d+):([A-Z]+)(\d+)$")
    if ($m.Success) {
      $startCol = $m.Groups[1].Value
      $startRow = $m.Groups[2].Value
      $endCol = $m.Groups[3].Value
      $endRow = $m.Groups[4].Value
      if ((Get-ColumnIndex $endCol) -lt $targetIndex) {
        $null = $dimension.SetAttribute("ref", "${startCol}${startRow}:${Column}${endRow}")
      }
    }
  }

  $colsNode = $sheetXml.SelectSingleNode("//s:cols", $sheetNs)
  if (-not $colsNode) {
    throw "cols node not found in sheet XML."
  }

  $existingCol = $colsNode.SelectSingleNode("s:col[@min='$targetIndex' and @max='$targetIndex']", $sheetNs)
  if (-not $existingCol) {
    $templateCol = $colsNode.SelectSingleNode("s:col[@min='50' and @max='50']", $sheetNs)
    if (-not $templateCol) {
      $templateCol = $colsNode.SelectSingleNode("s:col[last()]", $sheetNs)
    }

    $newCol = $templateCol.CloneNode($true)
    $null = $newCol.SetAttribute("min", [string]$targetIndex)
    $null = $newCol.SetAttribute("max", [string]$targetIndex)
    $null = $newCol.SetAttribute("width", [string]$Width)
    $null = $newCol.SetAttribute("bestFit", "1")
    $null = $newCol.SetAttribute("customWidth", "1")
    $null = $colsNode.AppendChild($newCol)
  }

  $headerStyle = "108"
  $headerTemplate = $sheetXml.SelectSingleNode("//s:c[@r='AZ2']", $sheetNs)
  if ($headerTemplate -and $headerTemplate.Attributes["s"]) {
    $headerStyle = $headerTemplate.Attributes["s"].Value
  }

  Set-InlineStringCellValue -SheetXml $sheetXml -SheetNs $sheetNs -RowNumber 2 -ColLetters $Column -Value $HeaderText -Style $headerStyle

  Write-ZipEntryText -Zip $zip -EntryName $SheetEntry -Text ($sheetXml.OuterXml)
} finally {
  $zip.Dispose()
}

Write-Output "OK: Prepared column $Column in $Path"
