param(
  [Parameter(Mandatory = $true)]
  [string]$Path,

  [Parameter(Mandatory = $true)]
  [string]$OutputJsonPath,

  [int]$StartRow = 4,

  [int]$EndRow = 464,

  [int]$RequestTimeoutSec = 4,

  [string]$SheetEntry = "xl/worksheets/sheet3.xml"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression.FileSystem | Out-Null

$MonthNames = @{
  "ene" = "enero"
  "enero" = "enero"
  "feb" = "febrero"
  "febrero" = "febrero"
  "mar" = "marzo"
  "marzo" = "marzo"
  "abr" = "abril"
  "abril" = "abril"
  "may" = "mayo"
  "mayo" = "mayo"
  "jun" = "junio"
  "junio" = "junio"
  "jul" = "julio"
  "julio" = "julio"
  "ago" = "agosto"
  "agosto" = "agosto"
  "sep" = "septiembre"
  "sept" = "septiembre"
  "septiembre" = "septiembre"
  "set" = "septiembre"
  "oct" = "octubre"
  "octubre" = "octubre"
  "nov" = "noviembre"
  "noviembre" = "noviembre"
  "dic" = "diciembre"
  "diciembre" = "diciembre"
}

$KnownReplacements = @(
  @{ From = "R?ve"; To = "Rêve" },
  @{ From = "Fotografo"; To = "Fotógrafo" },
  @{ From = "fotografo"; To = "fotógrafo" },
  @{ From = "Bioetica"; To = "Bioética" },
  @{ From = "bioetica"; To = "bioética" },
  @{ From = "Surrealismo neerlandes"; To = "Surrealismo neerlandés" },
  @{ From = "surrealismo neerlandes"; To = "surrealismo neerlandés" },
  @{ From = "Poesia"; To = "Poesía" },
  @{ From = "poesia"; To = "poesía" },
  @{ From = "edicion"; To = "edición" },
  @{ From = "Edicion"; To = "Edición" },
  @{ From = "fotografia"; To = "fotografía" },
  @{ From = "Fotografia"; To = "Fotografía" },
  @{ From = "Cat?logo"; To = "Catálogo" },
  @{ From = "Gesti?n"; To = "Gestión" },
  @{ From = "Galer?a"; To = "Galería" },
  @{ From = "Librer?a"; To = "Librería" },
  @{ From = "V?deo"; To = "Vídeo" },
  @{ From = "Men?"; To = "Menú" },
  @{ From = "catalogo"; To = "catálogo" },
  @{ From = "Catalogo"; To = "Catálogo" },
  @{ From = "titulo"; To = "título" },
  @{ From = "Titulo"; To = "Título" },
  @{ From = "encontro"; To = "encontró" },
  @{ From = "Encontro"; To = "Encontró" },
  @{ From = "Ana Maria"; To = "Ana María" },
  @{ From = "homonimos"; To = "homónimos" },
  @{ From = "Homonimos"; To = "Homónimos" }
)

function Read-ZipEntryText {
  param(
    [Parameter(Mandatory = $true)][System.IO.Compression.ZipArchive]$Zip,
    [Parameter(Mandatory = $true)][string]$EntryName
  )
  $entry = $Zip.GetEntry($EntryName)
  if (-not $entry) { throw "Missing zip entry: $EntryName" }
  $sr = New-Object System.IO.StreamReader($entry.Open())
  try { return $sr.ReadToEnd() } finally { $sr.Close() }
}

function Get-MojibakeScore {
  param([AllowEmptyString()][string]$Value)
  if (-not $Value) { return 0 }
  $score = 0
  foreach ($pattern in @('\xC3', '\xC2', '\uFFFD', '\?ve')) {
    $score += ([regex]::Matches($Value, $pattern)).Count
  }
  return $score
}

function Repair-Mojibake {
  param([AllowEmptyString()][string]$Value)
  if ($null -eq $Value) { return "" }

  $text = [string]$Value

  if ($text -match '[\xC3\xC2\uFFFD]') {
    try {
      $bytes = [System.Text.Encoding]::GetEncoding(1252).GetBytes($text)
      $candidate = [System.Text.Encoding]::UTF8.GetString($bytes)
      if ((Get-MojibakeScore $candidate) -lt (Get-MojibakeScore $text)) {
        $text = $candidate
      }
    } catch {
      # Keep original text if the repair attempt fails.
    }
  }

  foreach ($replacement in $KnownReplacements) {
    $text = $text.Replace($replacement.From, $replacement.To)
  }

  return $text
}

function Clean-Text {
  param(
    [AllowEmptyString()][string]$Value,
    [switch]$SkipRepair
  )
  if ($null -eq $Value) { return "" }
  $text = [string]$Value
  $text = $text -replace '<[^>]+>', ' '
  $text = [System.Net.WebUtility]::HtmlDecode($text)
  if (-not $SkipRepair) {
    $text = Repair-Mojibake $text
  }
  $text = $text -replace '[\u00A0\u2007\u202F]', ' '
  $text = $text -replace '\s+', ' '
  $text = $text -replace '\s+([,.;:])', '$1'
  $text = $text -replace '\.\.+', '.'
  $text = $text.Trim()
  return $text
}

function Trim-To {
  param(
    [AllowEmptyString()][string]$Value,
    [int]$MaxLength,
    [switch]$SkipRepair
  )
  $text = Clean-Text -Value $Value -SkipRepair:$SkipRepair
  if (-not $text) { return "" }
  if ($text.Length -le $MaxLength) { return $text }
  $piece = $text.Substring(0, $MaxLength)
  $lastSpace = $piece.LastIndexOf(' ')
  if ($lastSpace -gt 40) {
    return ($piece.Substring(0, $lastSpace).Trim() + "...")
  }
  return ($piece.Trim() + "...")
}

function Get-CellText {
  param(
    [Parameter(Mandatory = $true)][xml]$SheetXml,
    [Parameter(Mandatory = $true)][System.Xml.XmlNamespaceManager]$Ns,
    [Parameter(Mandatory = $true)][string]$Ref
  )
  $cell = $SheetXml.SelectSingleNode("//s:c[@r='$Ref']", $Ns)
  if (-not $cell) { return "" }
  if ($cell.t -eq "inlineStr") {
    $t = $cell.SelectSingleNode("s:is/s:t", $Ns)
    if ($t) { return (Clean-Text $t.InnerText) }
  }
  $v = $cell.SelectSingleNode("s:v", $Ns)
  if ($v) { return (Clean-Text $v.InnerText) }
  return ""
}

function Join-NonEmpty {
  param([object[]]$Items)
  $out = New-Object System.Collections.Generic.List[string]
  foreach ($item in $Items) {
    $text = Clean-Text ([string]$item)
    if ($text -and -not $out.Contains($text)) {
      $out.Add($text) | Out-Null
    }
  }
  return @($out)
}

function Join-Spanish {
  param([object[]]$Items)
  $items = @(Join-NonEmpty $Items)
  if (@($items).Count -eq 0) { return "" }
  if (@($items).Count -eq 1) { return $items[0] }
  if (@($items).Count -eq 2) { return ($items[0] + " y " + $items[1]) }
  return (($items[0..(@($items).Count - 2)] -join ", ") + " y " + $items[-1])
}

function Lowercase-First {
  param([AllowEmptyString()][string]$Value)
  $text = Clean-Text $Value
  if (-not $text) { return "" }
  if ($text.Length -eq 1) { return $text.ToLowerInvariant() }
  return ($text.Substring(0, 1).ToLowerInvariant() + $text.Substring(1))
}

function Remove-Diacritics {
  param([AllowEmptyString()][string]$Value)
  $text = Clean-Text -Value $Value -SkipRepair
  if (-not $text) { return "" }
  $normalized = $text.Normalize([Text.NormalizationForm]::FormD)
  $builder = New-Object System.Text.StringBuilder
  foreach ($char in $normalized.ToCharArray()) {
    if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($char) -ne [Globalization.UnicodeCategory]::NonSpacingMark) {
      [void]$builder.Append($char)
    }
  }
  return $builder.ToString().Normalize([Text.NormalizationForm]::FormC)
}

function Get-ComparableText {
  param([AllowEmptyString()][string]$Value)
  return (Remove-Diacritics $Value).ToLowerInvariant()
}

function Get-MeaningfulTokens {
  param([AllowEmptyString()][string]$Value)
  $plain = Get-ComparableText $Value
  if (-not $plain) { return @() }
  return @(
    $plain -split '[^a-z0-9]+' |
      Where-Object { $_ -and $_.Length -ge 4 } |
      Select-Object -Unique
  )
}

function Test-SourceMentions {
  param(
    [AllowEmptyString()][string]$Text,
    [AllowEmptyString()][string]$Reference
  )
  $source = Get-ComparableText $Text
  if (-not $source) { return $false }
  foreach ($token in (Get-MeaningfulTokens $Reference)) {
    if ($source -match ("\b" + [regex]::Escape($token) + "\b")) {
      return $true
    }
  }
  return $false
}

function Get-ContextMatch {
  param(
    [AllowEmptyString()][string]$SourceText,
    [AllowEmptyString()][string]$SourceUrl,
    [object[]]$ContextTerms
  )

  $sourceComparable = (Get-ComparableText $SourceText) + " " + (Get-ComparableText $SourceUrl)
  foreach ($term in (Join-NonEmpty $ContextTerms)) {
    foreach ($token in (Get-MeaningfulTokens $term)) {
      if ($sourceComparable -match ("\b" + [regex]::Escape($token) + "\b")) {
        return $term
      }
    }
  }
  return ""
}

function Normalize-Place {
  param([AllowEmptyString()][string]$Value)
  $text = Clean-Text $Value
  if (-not $text) { return "" }
  $text = $text -replace '\bUSA\b', 'Estados Unidos'
  $text = $text -replace '\bU\.S\.A\.\b', 'Estados Unidos'
  $text = $text -replace '\bNetherlands\b', 'Países Bajos'
  return $text
}

function Get-DisplayName {
  param([AllowEmptyString()][string]$Value)
  $name = Clean-Text $Value
  if (-not $name) { return "" }
  if ($name -match '[\(\)]') {
    return $name
  }
  if ($name -match '^\s*([^,]+),\s*(.+)$') {
    return (Clean-Text ($Matches[2] + " " + $Matches[1]))
  }
  return $name
}

function Convert-TwoDigitYear {
  param([int]$Year)
  if ($Year -lt 30) { return (2000 + $Year) }
  return (1900 + $Year)
}

function Format-SpanishDate {
  param([datetime]$Date)
  $month = $MonthNames[$Date.ToString("MMM", [System.Globalization.CultureInfo]::InvariantCulture).ToLowerInvariant()]
  if (-not $month) {
    $month = $Date.ToString("MMMM", [System.Globalization.CultureInfo]::GetCultureInfo("es-CL")).ToLowerInvariant()
  }
  return ("{0} de {1} de {2}" -f $Date.Day, $month, $Date.Year)
}

function Normalize-DateValue {
  param([AllowEmptyString()][string]$Value)
  $text = Clean-Text $Value
  if (-not $text) { return "" }

  if ($text -match '^\d{4}$') {
    return $text
  }

  if ($text -match '^(?<month>ene|enero|feb|febrero|mar|marzo|abr|abril|may|mayo|jun|junio|jul|julio|ago|agosto|sep|sept|septiembre|set|oct|octubre|nov|noviembre|dic|diciembre)[\-\s\/\.]+(?<year>\d{2,4})$') {
    $monthKey = $Matches["month"].ToLowerInvariant()
    $yearText = $Matches["year"]
    $year = if ($yearText.Length -eq 2) { Convert-TwoDigitYear ([int]$yearText) } else { [int]$yearText }
    return ($MonthNames[$monthKey] + " de " + $year)
  }

  if ($text -match '^(?<day>\d{1,2})[\-\/\.](?<month>\d{1,2})[\-\/\.](?<year>\d{2,4})$') {
    $year = if ($Matches["year"].Length -eq 2) { Convert-TwoDigitYear ([int]$Matches["year"]) } else { [int]$Matches["year"] }
    try {
      $dt = Get-Date -Year $year -Month ([int]$Matches["month"]) -Day ([int]$Matches["day"])
      return (Format-SpanishDate $dt)
    } catch {
      return $text
    }
  }

  if ($text -match '^\d+(?:\.\d+)?$') {
    if ($text -match '^\d{4}$') { return $text }
    try {
      $numeric = [double]$text
      if ($numeric -ge 1000 -and $numeric -le 80000) {
        $dt = [datetime]::FromOADate($numeric)
        return (Format-SpanishDate $dt)
      }
    } catch {
      return $text
    }
  }

  $cultures = @(
    [System.Globalization.CultureInfo]::GetCultureInfo("es-CL"),
    [System.Globalization.CultureInfo]::GetCultureInfo("es-ES"),
    [System.Globalization.CultureInfo]::InvariantCulture
  )
  foreach ($culture in $cultures) {
    $dateResult = [datetime]::MinValue
    if ([datetime]::TryParse($text, $culture, [System.Globalization.DateTimeStyles]::None, [ref]$dateResult)) {
      return (Format-SpanishDate $dateResult)
    }
  }

  return $text
}

function Get-LifeDatesText {
  param(
    [AllowEmptyString()][string]$Birth,
    [AllowEmptyString()][string]$Death
  )
  $birthText = Normalize-DateValue $Birth
  $deathText = Normalize-DateValue $Death
  if ($birthText -and $deathText) { return ($birthText + " - " + $deathText) }
  if ($birthText) { return $birthText }
  if ($deathText) { return $deathText }
  return ""
}

function Get-HostName {
  param([AllowEmptyString()][string]$Url)
  try { return ([uri]$Url).Host } catch { return "" }
}

function Format-HostLabel {
  param([AllowEmptyString()][string]$Url)
  $hostName = Get-HostName $Url
  if (-not $hostName) { return "" }
  return $hostName
}

function Get-UrlScore {
  param([AllowEmptyString()][string]$Url)

  $hostName = (Get-HostName $Url).ToLowerInvariant()
  $urlLower = ([string]$Url).ToLowerInvariant()
  $score = 0

  if (-not $hostName) { return -100 }
  if ($hostName -match 'railway\.app') { return -100 }
  if ($hostName -match 'facebook|instagram|x\.com|twitter|linkedin') { return -25 }
  if ($hostName -match 'ucampus') { $score -= 10 }
  if ($urlLower -match '\.pdf($|[?#])') { $score -= 6 }
  if ($hostName -match 'wikipedia\.org|scielo|memoriachilena|poetryfoundation|legacy\.com|artistasvisualeschilenos|elem\.mx|bibliotecanacionaldigital|themorgan\.org|dbnl\.org|phasmpress\.com|arquitrave\.com') {
    $score += 18
  }
  if ($urlLower -notmatch '\?') {
    $score += 3
  }
  if ($urlLower -match '/biograf|/bio|/about|/perfil') {
    $score += 5
  }
  if ($urlLower -match '/archivo-\d') {
    $score -= 4
  }
  if ($urlLower -match '/wiki/|obituar|biograf|poeta|author|autor|bio|about|perfil') {
    $score += 6
  }

  return $score
}

function Is-BadSnippet {
  param([AllowEmptyString()][string]$Text)
  $value = (Clean-Text $Text)
  if (-not $value) { return $true }
  if ($value -match '^(Just a moment|Access denied|Loading|Please wait|Javascript is required)\b') { return $true }
  return $false
}

function Get-PdfLabel {
  param([AllowEmptyString()][string]$Url)
  if (-not $Url) { return "" }
  try {
    $uri = [uri]$Url
    $fileName = [System.IO.Path]::GetFileNameWithoutExtension($uri.AbsolutePath)
    $fileName = [System.Net.WebUtility]::UrlDecode($fileName)
    $fileName = $fileName -replace '[_\-]+', ' '
    return (Trim-To $fileName 120)
  } catch {
    return ""
  }
}

function Get-ExternalSnippet {
  param(
    [AllowEmptyString()][string]$Url,
    [int]$RequestTimeoutSec
  )

  if (-not $Url) { return "" }
  if ((Get-UrlScore $Url) -le -50) { return "" }

  try {
    if ($Url -match '\.pdf($|[?#])') {
      return (Get-PdfLabel $Url)
    }

    $html = & curl.exe -L --max-time $RequestTimeoutSec -A "Mozilla/5.0 (Windows NT 10.0; Win64; x64)" -H "Accept-Language: es-CL,es;q=0.9,en;q=0.8" -s $Url 2>$null
    if ($LASTEXITCODE -ne 0) { return "" }
    $html = [string]$html
    if (-not (Clean-Text $html)) { return "" }
    if ($html.Length -gt 180000) {
      $html = $html.Substring(0, 180000)
    }

    $title = ""
    $titleMatch = [regex]::Match($html, '(?is)<title[^>]*>(.*?)</title>')
    if ($titleMatch.Success) {
      $title = Clean-Text $titleMatch.Groups[1].Value
    }

    $desc = ""
    foreach ($pattern in @(
      '(?is)<meta[^>]+name=["'']description["''][^>]+content=["''](.*?)["'']',
      '(?is)<meta[^>]+property=["'']og:description["''][^>]+content=["''](.*?)["'']',
      '(?is)<meta[^>]+content=["''](.*?)["''][^>]+name=["'']description["'']',
      '(?is)<meta[^>]+content=["''](.*?)["''][^>]+property=["'']og:description["'']'
    )) {
      $m = [regex]::Match($html, $pattern)
      if ($m.Success) {
        $desc = Clean-Text $m.Groups[1].Value
        if ($desc) { break }
      }
    }

    if (-not $desc) {
      $paragraphs = [regex]::Matches($html, '(?is)<p[^>]*>(.*?)</p>')
      foreach ($p in $paragraphs) {
        $candidate = Clean-Text $p.Groups[1].Value
        if ($candidate.Length -ge 70 -and $candidate -notmatch 'cookie|privacy|javascript|display:|font-size|color:|subscribe|newsletter') {
          $desc = $candidate
          break
        }
      }
    }

    if ($desc -match 'Inicio\s+Poetas\s+Archivo|Entrevistas|Suscripciones|Galer|Librer|V[íi\?]deo') {
      $desc = ""
    }
    if ($desc) {
      $questionMarks = ([regex]::Matches($desc, '\?')).Count
      if ($questionMarks -ge 2) {
        $desc = ""
      }
    }

    if (Is-BadSnippet $title) { $title = "" }
    if (Is-BadSnippet $desc) { $desc = "" }

    if ($title -and $desc -and $desc.StartsWith($title, [System.StringComparison]::OrdinalIgnoreCase)) {
      $title = ""
    }

    $parts = New-Object System.Collections.Generic.List[string]
    if ($title) { $parts.Add($title) | Out-Null }
    if ($desc) { $parts.Add((Trim-To $desc 320 -SkipRepair)) | Out-Null }
    return (Clean-Text -Value ($parts -join ". ") -SkipRepair)
  } catch {
    return ""
  }
}

function Build-SourceSentence {
  param(
    [AllowEmptyString()][string]$DisplayName,
    [AllowEmptyString()][string]$SourceUrl,
    [AllowEmptyString()][string]$SourceText,
    [object[]]$ContextTerms
  )

  $text = Clean-Text $SourceText
  if (-not $text) { return "" }

  $hostLabel = Format-HostLabel $SourceUrl
  if (-not $hostLabel) { $hostLabel = "la fuente consultada" }

  $escapedName = [regex]::Escape($DisplayName)
  $candidate = $text

  if ($DisplayName) {
    $candidate = $candidate -replace ("^" + $escapedName + "\s*[-:]\s*"), ""
    $candidate = $candidate -replace ("^" + $escapedName + "\s*,\s*"), ""
  }

  $mentionsDisplayName = $false
  if ($DisplayName) {
    $mentionsDisplayName = Test-SourceMentions -Text $candidate -Reference $DisplayName
  }

  $firstSentence = ""
  $rest = ""
  if ($candidate -match '^(?<first>[^\.]{4,120})\.\s*(?<rest>.+)$') {
    $firstSentence = Clean-Text $Matches["first"]
    $rest = Clean-Text $Matches["rest"]
  } else {
    $firstSentence = $candidate
  }

  if ($mentionsDisplayName -and $DisplayName -and $firstSentence -and $firstSentence -match 'poeta|ensayista|editor|médico|bioeticista|académico|surrealista|fotógrafo|fotografo|escritor|artista|director|historiador|profesor|narrador|crítico|critico') {
    $descriptor = Lowercase-First $firstSentence
    $rest = $rest -replace ("^" + $escapedName + "\s*,?\s*"), ""
    $rest = Lowercase-First $rest
    if ($rest) {
      return ("Según {0}, {1} es {2}; además, {3}." -f $hostLabel, $DisplayName, $descriptor, (Trim-To $rest 320 -SkipRepair))
    }
    return ("Según {0}, {1} es {2}." -f $hostLabel, $DisplayName, $descriptor)
  }

  $contextMatch = Get-ContextMatch -SourceText $candidate -SourceUrl $SourceUrl -ContextTerms $ContextTerms
  if ($contextMatch) {
    return ("El sitio {0} aporta contexto sobre {1}, una referencia asociada a este registro." -f $hostLabel, $contextMatch)
  }

  if (-not $mentionsDisplayName -and $candidate -match 'catálogo|catalogo|plataforma|printed books|home page|inicio|suscripciones') {
    return ""
  }

  if ($mentionsDisplayName) {
    return ("Según {0}, {1}." -f $hostLabel, (Trim-To $candidate 360 -SkipRepair))
  }

  return ""
}

function Build-RelatedSentence {
  param(
    [AllowEmptyString()][string]$Theme,
    [AllowEmptyString()][string]$Note,
    [AllowEmptyString()][string]$Institutions,
    [AllowEmptyString()][string]$Names,
    [AllowEmptyString()][string]$Networks
  )

  $parts = New-Object System.Collections.Generic.List[string]

  if ($Theme) {
    $parts.Add("Se lo relaciona además con " + (Lowercase-First $Theme) + ".") | Out-Null
  }

  if ($Institutions) {
    $parts.Add("También aparece vinculado a " + $Institutions + ".") | Out-Null
  }

  $relatedPeople = Join-Spanish @($Names, $Networks)
  if ($relatedPeople) {
    $parts.Add("Entre los nombres o redes asociados figuran " + $relatedPeople + ".") | Out-Null
  }

  if ($Note) {
    $parts.Add("La documentación interna añade la referencia: " + $Note + ".") | Out-Null
  }

  return (Clean-Text ($parts -join " "))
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
$cache = @{}

for ($row = $StartRow; $row -le $EndRow; $row++) {
  if (($row - $StartRow) % 10 -eq 0) {
    Write-Output ("Procesando fila " + $row + "...")
  }

  try {
    $rawName = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("C" + $row)
    if (-not $rawName) { continue }

    $displayName = Get-DisplayName $rawName

    $roles = @(Join-NonEmpty @(
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("AQ" + $row)),
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("AR" + $row)),
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("AS" + $row))
    ) | ForEach-Object { Lowercase-First $_ })
    $rolesText = Join-Spanish $roles

    $place = Normalize-Place (Join-Spanish @(
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("F" + $row)),
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("G" + $row))
    ))

    $theme = Trim-To (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("AT" + $row)) 260
    $note = Trim-To (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("AX" + $row)) 320

    $birthRaw = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("D" + $row)
    $deathRaw = Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("E" + $row)
    $birth = Normalize-DateValue $birthRaw
    $death = Normalize-DateValue $deathRaw

    $names = Join-Spanish @(
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("Y" + $row)),
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("Z" + $row)),
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("AA" + $row))
    )
    $networks = Join-Spanish @(
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("AB" + $row)),
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("AC" + $row)),
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("AD" + $row)),
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("AE" + $row)),
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("AF" + $row))
    )
    $institutions = Join-Spanish @(
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("AH" + $row)),
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("AI" + $row)),
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("AJ" + $row))
    )

    $urls = @(Join-NonEmpty @(
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("AU" + $row)),
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("AV" + $row)),
      (Get-CellText -SheetXml $sheetXml -Ns $ns -Ref ("AW" + $row))
    ) | Where-Object { $_ -match '^https?://' } | Sort-Object { Get-UrlScore $_ } -Descending)

    $sourceSentences = New-Object System.Collections.Generic.List[string]
    foreach ($url in $urls) {
      if (@($sourceSentences).Count -ge 2) { break }
      $score = Get-UrlScore $url
      if ($score -le -25) { continue }

      $sourceText = ""
      if ($cache.ContainsKey($url)) {
        $sourceText = [string]$cache[$url]
      } else {
        $sourceText = Get-ExternalSnippet -Url $url -RequestTimeoutSec $RequestTimeoutSec
        $cache[$url] = $sourceText
      }

      $sentence = Build-SourceSentence `
        -DisplayName $displayName `
        -SourceUrl $url `
        -SourceText $sourceText `
        -ContextTerms @($institutions, $networks, $names, $note, $theme)
      if ($sentence -and -not $sourceSentences.Contains($sentence)) {
        $sourceSentences.Add($sentence) | Out-Null
      }
    }

    $lifeDates = Get-LifeDatesText -Birth $birth -Death $death
    $lead = $displayName
    if ($lifeDates) {
      $lead += " (" + $lifeDates + ")"
    }
    if ($rolesText -and $place) {
      $lead += ", " + $rolesText + ", vinculado a " + $place + "."
    } elseif ($rolesText) {
      $lead += ", " + $rolesText + "."
    } elseif ($place) {
      $lead += ", vinculado a " + $place + "."
    } else {
      $lead += "."
    }

    $parts = New-Object System.Collections.Generic.List[string]
    $parts.Add($lead) | Out-Null

    $relatedSentence = Build-RelatedSentence -Theme $theme -Note $note -Institutions $institutions -Names $names -Networks $networks
    if ($relatedSentence) {
      $parts.Add($relatedSentence) | Out-Null
    }

    foreach ($sentence in $sourceSentences) {
      if ($sentence) {
        $parts.Add($sentence) | Out-Null
      }
    }

    $ba = Trim-To ($parts -join " ") 1200 -SkipRepair
    if ($ba) {
      $updates.Add([pscustomobject]@{
        row = $row
        col = "BA"
        value = $ba
      }) | Out-Null
    }

    if ($birth -and ($birthRaw -ne $birth)) {
      $updates.Add([pscustomobject]@{
        row = $row
        col = "D"
        value = $birth
      }) | Out-Null
    }

    if ($death -and ($deathRaw -ne $death)) {
      $updates.Add([pscustomobject]@{
        row = $row
        col = "E"
        value = $death
      }) | Out-Null
    }
  } catch {
    $lineNumber = $_.InvocationInfo.ScriptLineNumber
    Write-Output ("WARNING: Fila " + $row + " omitida en linea " + $lineNumber + ": " + $_.Exception.Message)
  }
}

Write-Output "Serializando updates..."
$payload = [pscustomobject]@{ updates = $updates }
$json = $payload | ConvertTo-Json -Depth 5
Write-Output "Escribiendo JSON..."
[System.IO.File]::WriteAllText($OutputJsonPath, $json, [System.Text.Encoding]::UTF8)
Write-Output "JSON escrito."

Write-Output ("OK: Generated " + $updates.Count + " updates in " + $OutputJsonPath)
