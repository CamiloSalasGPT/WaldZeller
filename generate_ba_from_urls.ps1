param(
  [Parameter(Mandatory = $true)]
  [string]$Path,

  [Parameter(Mandatory = $true)]
  [string]$OutputJsonPath,

  [string]$SheetEntry = "xl/worksheets/sheet3.xml",

  [int]$MaxSourcesPerRow = 1,

  [int]$RequestTimeoutSec = 6,

  [int]$StartRow = 4,

  [int]$EndRow = 464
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
  if (-not $entry) { throw "Missing zip entry: $EntryName" }
  $sr = New-Object System.IO.StreamReader($entry.Open())
  try { return $sr.ReadToEnd() } finally { $sr.Close() }
}

function Normalize-Text {
  param([AllowEmptyString()][string]$Value)
  if ($null -eq $Value) { return "" }
  return (($Value -replace "\s+", " ").Trim())
}

function To-Ascii {
  param([AllowEmptyString()][string]$Value)
  $text = Normalize-Text $Value
  if (-not $text) { return "" }
  $norm = $text.Normalize([Text.NormalizationForm]::FormD)
  $sb = New-Object System.Text.StringBuilder
  foreach ($ch in $norm.ToCharArray()) {
    $cat = [Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch)
    if ($cat -ne [Globalization.UnicodeCategory]::NonSpacingMark) {
      [void]$sb.Append($ch)
    }
  }
  $plain = $sb.ToString().Normalize([Text.NormalizationForm]::FormC)
  $plain = $plain.Replace([char]0x2018, "'").Replace([char]0x2019, "'")
  $plain = $plain.Replace([char]0x201C, '"').Replace([char]0x201D, '"')
  $plain = $plain.Replace([char]0x2013, '-').Replace([char]0x2014, '-')
  return ($plain -replace '[^\u0000-\u007F]', '')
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
    $v = To-Ascii $item
    if ($v -and -not $clean.Contains($v)) {
      $clean += $v
    }
  }
  return @($clean)
}

function Join-WithY {
  param([string[]]$Items)
  $items = @(Join-Clean $Items)
  if (@($items).Count -eq 0) { return "" }
  if (@($items).Count -eq 1) { return $items[0] }
  if (@($items).Count -eq 2) { return "$($items[0]) y $($items[1])" }
  return (($items[0..(@($items).Count - 2)] -join ", ") + " y " + $items[-1])
}

function Trim-Sentence {
  param(
    [AllowEmptyString()][string]$Text,
    [int]$MaxLength = 220
  )
  $text = To-Ascii $Text
  if (-not $text) { return "" }
  if ($text.Length -le $MaxLength) { return $text }
  $chunk = $text.Substring(0, $MaxLength)
  $lastBreak = $chunk.LastIndexOf(". ")
  if ($lastBreak -gt 40) { return $chunk.Substring(0, $lastBreak + 1).Trim() }
  $lastSpace = $chunk.LastIndexOf(" ")
  if ($lastSpace -gt 40) { return ($chunk.Substring(0, $lastSpace).Trim() + "...") }
  return ($chunk.Trim() + "...")
}

function Get-HostLabel {
  param([string]$Url)
  try {
    return ([uri]$Url).Host
  } catch {
    return $Url
  }
}

function Get-MetaContent {
  param(
    [string]$Html,
    [string[]]$Keys
  )

  foreach ($key in $Keys) {
    $patterns = @(
      "<meta[^>]+(?:name|property)=['""]$key['""][^>]+content=['""](.*?)['""]",
      "<meta[^>]+content=['""](.*?)['""][^>]+(?:name|property)=['""]$key['""]"
    )
    foreach ($pattern in $patterns) {
      $m = [regex]::Match($Html, $pattern, 'IgnoreCase,Singleline')
      if ($m.Success) {
        $value = [System.Net.WebUtility]::HtmlDecode(($m.Groups[1].Value -replace '<[^>]+>', ' '))
        $value = Normalize-Text $value
        if ($value) { return $value }
      }
    }
  }
  return ""
}

function Get-BestParagraph {
  param([string]$Html)

  $cleanHtml = [regex]::Replace($Html, '(?is)<script.*?</script>', ' ')
  $cleanHtml = [regex]::Replace($cleanHtml, '(?is)<style.*?</style>', ' ')
  $cleanHtml = [regex]::Replace($cleanHtml, '(?is)<noscript.*?</noscript>', ' ')

  $matches = [regex]::Matches($cleanHtml, '(?is)<p[^>]*>(.*?)</p>')
  foreach ($match in $matches) {
    $text = [System.Net.WebUtility]::HtmlDecode(($match.Groups[1].Value -replace '<[^>]+>', ' '))
    $text = Normalize-Text $text
    if (-not $text) { continue }
    if ($text.Length -lt 60) { continue }
    if ($text -match 'padding|margin|font-size|color:|display:|var\(|@media|javascript') { continue }
    return $text
  }
  return ""
}

function Get-UrlInsight {
  param(
    [Parameter(Mandatory = $true)][string]$Url,
    [Parameter(Mandatory = $true)][hashtable]$Cache,
    [Parameter(Mandatory = $true)][int]$RequestTimeoutSec
  )

  if ($Cache.ContainsKey($Url)) { return $Cache[$Url] }

  $result = [pscustomobject]@{
    Url = $Url
    Title = ""
    Snippet = ""
    Quality = 0
  }

  try {
    $headers = @{
      "User-Agent" = "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"
      "Accept-Language" = "es-CL,es;q=0.9,en;q=0.8"
    }
    $response = Invoke-WebRequest -Uri $Url -UseBasicParsing -TimeoutSec $RequestTimeoutSec -MaximumRedirection 5 -Headers $headers
    $contentType = ""
    if ($response.Headers -and $response.Headers["Content-Type"]) {
      $contentType = [string]$response.Headers["Content-Type"]
    }

    if ($Url -match '\.pdf($|[?#])' -or $contentType -match 'pdf') {
      $title = [System.IO.Path]::GetFileName(([uri]$Url).AbsolutePath)
      if (-not $title) { $title = Get-HostLabel $Url }
      $result = [pscustomobject]@{
        Url = $Url
        Title = (To-Ascii $title)
        Snippet = ("Documento consultado en " + (Get-HostLabel $Url))
        Quality = 1
      }
    } else {
      $html = [string]$response.Content
      $title = ""
      $mTitle = [regex]::Match($html, '(?is)<title[^>]*>(.*?)</title>')
      if ($mTitle.Success) {
        $title = [System.Net.WebUtility]::HtmlDecode(($mTitle.Groups[1].Value -replace '<[^>]+>', ' '))
      }

      $desc = Get-MetaContent -Html $html -Keys @('description','og:description','twitter:description')
      if (-not $desc) { $desc = Get-BestParagraph -Html $html }

      $title = To-Ascii $title
      $desc = To-Ascii $desc
      $desc = Trim-Sentence $desc 220

      $quality = 0
      if ($desc) { $quality += 2 }
      if ($title) { $quality += 1 }

      $result = [pscustomobject]@{
        Url = $Url
        Title = $title
        Snippet = $desc
        Quality = $quality
      }
    }
  } catch {
    $result = [pscustomobject]@{
      Url = $Url
      Title = (To-Ascii (Get-HostLabel $Url))
      Snippet = ""
      Quality = 0
    }
  }

  $Cache[$Url] = $result
  return $result
}

function Build-BaFromRow {
  param([hashtable]$Row)

  $name = To-Ascii $Row.C
  $roles = Join-Clean @($Row.AQ, $Row.AR, $Row.AS)
  $rolesText = Join-WithY $roles
  $places = Join-Clean @($Row.F, $Row.G)
  $placeText = if (@($places).Count -gt 0) { $places -join "; " } else { "" }
  $themeText = Trim-Sentence (To-Ascii $Row.AT) 180
  $noteText = Trim-Sentence (To-Ascii $Row.AX) 110
  $dText = Format-ExcelValue $Row.D
  $eText = Format-ExcelValue $Row.E
  $mText = Format-ExcelValue $Row.M
  $nText = Format-ExcelValue $Row.N

  $leadParts = @()
  if ($rolesText) { $leadParts += "se describe como $rolesText" }
  if ($placeText) { $leadParts += "con referencia a $placeText" }
  if ($dText -or $eText) {
    if ($dText -and $eText) { $leadParts += "con datos biograficos consignados entre $dText y $eText" }
    elseif ($dText) { $leadParts += "con dato biografico consignado en $dText" }
    else { $leadParts += "con dato biografico consignado en $eText" }
  } elseif ($mText -or $nText) {
    if ($mText -and $nText) { $leadParts += "en documentacion fechada entre $mText y $nText" }
    elseif ($mText) { $leadParts += "en documentacion fechada en $mText" }
    else { $leadParts += "en documentacion fechada en $nText" }
  }
  if ($themeText) { $leadParts += "vinculado a $themeText" }

  $summary = ""
  if (@($leadParts).Count -gt 0) {
    $summary = "$name " + ($leadParts -join ", ") + "."
  } else {
    $summary = "$name aparece registrado en el fondo en un expediente individual."
  }

  if ($noteText -and $summary -notmatch [regex]::Escape($noteText) -and $noteText.Length -le 90) {
    $summary += " Nota interna: '$noteText'."
  }

  $sourceNotes = @()
  $sourceCandidates = @($Row.SourceInsights | Where-Object { $_.Quality -gt 0 } | Select-Object -First 2)
  $sourceIndex = 0
  foreach ($insight in $sourceCandidates) {
    $sourceIndex++
    $colLabel = if ($sourceIndex -eq 1) { "Fuente" } else { "Fuente adicional" }
    if ($insight.Snippet) {
      if ($insight.Title) {
        $sourceNotes += "$colLabel ($($insight.Title)): $($insight.Snippet)."
      } else {
        $sourceNotes += "${colLabel}: $($insight.Snippet)."
      }
    } elseif ($insight.Title) {
      $sourceNotes += "$colLabel consultada: $($insight.Title)."
    }
  }

  $text = ($summary + " " + ($sourceNotes -join " ")).Trim()
  return (Trim-Sentence $text 700)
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

$urlCache = @{}
$updates = New-Object System.Collections.Generic.List[object]

for ($row = $StartRow; $row -le $EndRow; $row++) {
  try {
    if (($row - $StartRow) % 25 -eq 0) {
      Write-Output "Procesando fila $row..."
    }

    $title = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "C$row"
    if (-not $title) { continue }

    $urls = @()
    foreach ($col in @("AU","AV","AW")) {
      $url = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "$col$row"
      if ($url -match '^https?://') {
        $urls += [pscustomobject]@{ Col = $col; Url = $url }
      }
    }
    if (@($urls).Count -eq 0) { continue }

    $insights = @()
    foreach ($item in ($urls | Select-Object -First $MaxSourcesPerRow)) {
      $insight = Get-UrlInsight -Url $item.Url -Cache $urlCache -RequestTimeoutSec $RequestTimeoutSec
      $insights += $insight
      if (@($insights | Where-Object { $_.Quality -gt 1 }).Count -ge $MaxSourcesPerRow) { break }
    }

    $rowData = @{
      C = $title
      D = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "D$row"
      E = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "E$row"
      F = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "F$row"
      G = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "G$row"
      M = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "M$row"
      N = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "N$row"
      AQ = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "AQ$row"
      AR = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "AR$row"
      AS = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "AS$row"
      AT = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "AT$row"
      AX = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref "AX$row"
      SourceInsights = $insights
    }

    $baText = Build-BaFromRow -Row $rowData
    if ($baText) {
      $updates.Add([pscustomobject]@{
        row = $row
        col = "BA"
        value = $baText
      }) | Out-Null
    }
  } catch {
    Write-Warning ("Fila " + $row + " omitida por error: " + $_.Exception.Message)
  }
}

$payload = [pscustomobject]@{ updates = $updates }
$json = $payload | ConvertTo-Json -Depth 5
[System.IO.File]::WriteAllText($OutputJsonPath, $json, [System.Text.Encoding]::UTF8)

Write-Output "OK: Generated $(@($updates).Count) BA source-based updates in $OutputJsonPath"
