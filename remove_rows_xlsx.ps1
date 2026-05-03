param(
  [Parameter(Mandatory = $true)]
  [string]$Path,

  [Parameter(Mandatory = $true)]
  [int[]]$Rows,

  [string]$SheetEntry = "xl/worksheets/sheet3.xml"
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
  if (-not $entry) { throw "Missing zip entry: $EntryName" }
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

$uniqueRows = $Rows | Sort-Object -Unique

$zip = [System.IO.Compression.ZipFile]::Open($Path, [System.IO.Compression.ZipArchiveMode]::Update)
try {
  $sheetXmlText = Read-ZipEntryText -Zip $zip -EntryName $SheetEntry
  $sheetXml = New-Object xml
  $sheetXml.PreserveWhitespace = $true
  $sheetXml.LoadXml($sheetXmlText)
  $sheetNs = New-Object System.Xml.XmlNamespaceManager($sheetXml.NameTable)
  $sheetNs.AddNamespace("s", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")

  $deleted = 0
  foreach ($rowNumber in $uniqueRows) {
    $rowNode = $sheetXml.SelectSingleNode("//s:sheetData/s:row[@r='$rowNumber']", $sheetNs)
    if ($rowNode -and $rowNode.ParentNode) {
      $null = $rowNode.ParentNode.RemoveChild($rowNode)
      $deleted++
    }
  }

  Write-ZipEntryText -Zip $zip -EntryName $SheetEntry -Text ($sheetXml.OuterXml)
} finally {
  $zip.Dispose()
}

Write-Output "OK: Removed $deleted rows from $Path"
