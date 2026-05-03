param(
  [Parameter(Mandatory = $true)]
  [string]$Path,

  [Parameter(Mandatory = $true)]
  [string]$OutputJsonPath,

  [string]$SheetEntry = "xl/worksheets/sheet3.xml"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression.FileSystem | Out-Null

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

function Normalize-Text {
  param([AllowEmptyString()][string]$Value)
  if ($null -eq $Value) { return "" }
  return (($Value -replace "\s+", " ").Trim())
}

function Get-CellText {
  param(
    [Parameter(Mandatory = $true)][xml]$SheetXml,
    [Parameter(Mandatory = $true)][System.Xml.XmlNamespaceManager]$Ns,
    [Parameter(Mandatory = $true)][string]$Ref
  )

  $cell = $SheetXml.SelectSingleNode("//s:c[@r='$Ref']", $Ns)
  if (-not $cell) { return "" }
  if ($cell.t -eq "inlineStr") { return (Normalize-Text ([string]$cell.is.t)) }
  $vNode = $cell.SelectSingleNode("s:v", $Ns)
  if ($vNode) { return (Normalize-Text ([string]$vNode.InnerText)) }
  return ""
}

function Format-ExcelValue {
  param([AllowEmptyString()][string]$Value)

  $value = Normalize-Text $Value
  if (-not $value) { return "" }

  if ($value -match '^\d+(\.\d+)?$') {
    $num = [double]$value
    if ($num -ge 10000 -and $num -lt 60000) {
      return ([datetime]'1899-12-30').AddDays($num).ToString('yyyy-MM-dd')
    }
    if ($num -ge 1500 -and $num -le 2100) {
      return ([int]$num).ToString()
    }
  }

  return $value
}

function Join-Clean {
  param([string[]]$Items)

  $clean = @()
  foreach ($item in $Items) {
    $v = Normalize-Text $item
    if ($v -and -not $clean.Contains($v)) {
      $clean += $v
    }
  }
  return @($clean)
}

function Join-WithY {
  param([string[]]$Items)

  $items = @(Join-Clean $Items)
  if ($items.Count -eq 0) { return "" }
  if ($items.Count -eq 1) { return $items[0] }
  if ($items.Count -eq 2) { return "$($items[0]) y $($items[1])" }
  return (($items[0..($items.Count - 2)] -join ", ") + " y " + $items[-1])
}

function Trim-Sentence {
  param(
    [AllowEmptyString()][string]$Text,
    [int]$MaxLength = 220
  )

  $text = Normalize-Text $Text
  if (-not $text) { return "" }
  if ($text.Length -le $MaxLength) { return $text }

  $chunk = $text.Substring(0, $MaxLength)
  $lastBreak = $chunk.LastIndexOf(". ")
  if ($lastBreak -gt 40) {
    return $chunk.Substring(0, $lastBreak + 1).Trim()
  }

  $lastSpace = $chunk.LastIndexOf(" ")
  if ($lastSpace -gt 40) {
    return ($chunk.Substring(0, $lastSpace).Trim() + "...")
  }

  return ($chunk.Trim() + "...")
}

function Build-SourceSentence {
  param(
    [AllowEmptyString()][string]$Ay,
    [AllowEmptyString()][string]$Au,
    [AllowEmptyString()][string]$Av,
    [AllowEmptyString()][string]$Aw
  )

  $sourceCols = @()
  if ((Normalize-Text $Au) -match '^https?://') { $sourceCols += "AU" }
  if ((Normalize-Text $Av) -match '^https?://') { $sourceCols += "AV" }
  if ((Normalize-Text $Aw) -match '^https?://') { $sourceCols += "AW" }

  $sourceCols = @($sourceCols)
  if ($sourceCols.Count -gt 0) {
    return "Procedencia: campos consolidados en la propia fila del catalogo; referencias externas registradas en $($sourceCols -join ', ')."
  }

  $ay = Normalize-Text $Ay
  if ($ay -like 'completado_lote_*') {
    return "Procedencia: datos sintetizados a partir de la propia fila del catalogo y de la investigacion previa ya consolidada en el registro."
  }

  if ($ay -eq 'conservado_desde_catalogo') {
    return "Procedencia: catalogo original del fondo (titulo, descripcion, campos de la fila y foliacion)."
  }

  return "Procedencia: informacion conservada en la propia fila del catalogo."
}

function Build-BaText {
  param([hashtable]$Row)

  $roles = @(Join-Clean @($Row.AQ, $Row.AR, $Row.AS))
  $rolesText = Join-WithY $roles
  $placeParts = @(Join-Clean @($Row.F, $Row.G))
  $placeText = if ($placeParts.Count -gt 0) { $placeParts -join "; " } else { "" }
  $themeText = Normalize-Text $Row.AT
  $noteText = Normalize-Text $Row.AX
  $descText = Trim-Sentence $Row.H 220
  $dText = Format-ExcelValue $Row.D
  $eText = Format-ExcelValue $Row.E

  $summaryBits = @()
  if ($rolesText) { $summaryBits += "como $rolesText" }
  if ($placeText) { $summaryBits += "con referencia a $placeText" }
  if ($dText -or $eText) {
    if ($dText -and $eText) {
      $summaryBits += "con datos cronologicos consignados entre $dText y $eText"
    } elseif ($dText) {
      $summaryBits += "con dato cronologico consignado en $dText"
    } else {
      $summaryBits += "con dato cronologico consignado en $eText"
    }
  }
  if ($themeText) { $summaryBits += "vinculado a $themeText" }

  $summaryBits = @($summaryBits)
  if ($summaryBits.Count -gt 0) {
    $summary = "Resena breve: la fila presenta este registro " + ($summaryBits -join ", ") + "."
  } elseif ($descText) {
    $summary = "Resena breve: la descripcion del catalogo senala que $descText"
    if (-not $summary.EndsWith(".")) { $summary += "." }
  } elseif ($noteText) {
    $summary = "Resena breve: la principal pista conservada en la fila es la nota interna '$noteText'."
  } else {
    $summary = "Resena breve: solo se conservan el nombre del registro, la foliacion y el rango cronologico basico del expediente."
  }

  if ($noteText -and $summary -notmatch [regex]::Escape($noteText) -and $noteText.Length -le 90) {
    $summary += " Nota interna: '$noteText'."
  }

  $sources = Build-SourceSentence -Ay $Row.AY -Au $Row.AU -Av $Row.AV -Aw $Row.AW
  return ($summary + " " + $sources).Trim()
}

$zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
try {
  $sheetXmlText = Read-ZipEntryText -Zip $zip -EntryName $SheetEntry
} finally {
  $zip.Dispose()
}

$sheetXml = New-Object xml
$sheetXml.PreserveWhitespace = $true
$sheetXml.LoadXml($sheetXmlText)
$ns = New-Object System.Xml.XmlNamespaceManager($sheetXml.NameTable)
$ns.AddNamespace("s", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")

$updates = New-Object System.Collections.Generic.List[object]

for ($row = 4; $row -le 464; $row++) {
  $title = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "C$row"
  if (-not $title) { continue }

  $ba = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "BA$row"
  if ($ba) { continue }

  $rowData = @{
    C  = $title
    D  = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "D$row"
    E  = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "E$row"
    F  = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "F$row"
    G  = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "G$row"
    H  = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "H$row"
    AQ = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "AQ$row"
    AR = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "AR$row"
    AS = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "AS$row"
    AT = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "AT$row"
    AU = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "AU$row"
    AV = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "AV$row"
    AW = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "AW$row"
    AX = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "AX$row"
    AY = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "AY$row"
  }

  $baText = Build-BaText -Row $rowData
  $updates.Add([pscustomobject]@{
    row = $row
    col = "BA"
    value = $baText
  }) | Out-Null
}

$payload = [pscustomobject]@{ updates = $updates }
$json = $payload | ConvertTo-Json -Depth 4
[System.IO.File]::WriteAllText($OutputJsonPath, $json, [System.Text.Encoding]::UTF8)

Write-Output "OK: Generated $($updates.Count) BA updates in $OutputJsonPath"
