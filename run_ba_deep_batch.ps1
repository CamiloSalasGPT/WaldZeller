param(
  [string]$Folder = "C:\Users\Windows\Documents\BASES DE DATOS\Zeller Wald",

  [int]$BatchSize = 20,

  [int]$RequestTimeoutSec = 4,

  [int]$MinRow = 4,

  [int]$MaxRow = 464
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$generatorScript = Join-Path $Folder "generate_ba_batch_deep.ps1"
$updateScript = Join-Path $Folder "xlsx_update.ps1"
$progressPath = Join-Path $Folder "ba_deep_progress.json"

if (-not (Test-Path -LiteralPath $generatorScript)) {
  throw "No existe $generatorScript"
}
if (-not (Test-Path -LiteralPath $updateScript)) {
  throw "No existe $updateScript"
}

$latest = Get-ChildItem -LiteralPath $Folder -Filter "Inventario ISAD_G - completado_lote_*.xlsx" |
  Sort-Object {
    $m = [regex]::Match($_.Name, 'lote_(\d+)')
    if ($m.Success) { [int]$m.Groups[1].Value } else { -1 }
  } -Descending |
  Select-Object -First 1

if (-not $latest) {
  throw "No se encontro ningun archivo Inventario ISAD_G - completado_lote_*.xlsx en $Folder"
}

$latestMatch = [regex]::Match($latest.Name, 'lote_(\d+)')
if (-not $latestMatch.Success) {
  throw "No se pudo leer el numero de lote desde $($latest.Name)"
}
$latestLot = [int]$latestMatch.Groups[1].Value

if (Test-Path -LiteralPath $progressPath) {
  $progress = Get-Content -LiteralPath $progressPath -Raw | ConvertFrom-Json
  $startRow = [int]$progress.next_start_row
} else {
  $startRow = $MinRow
}

if ($startRow -lt $MinRow) { $startRow = $MinRow }
if ($startRow -gt $MaxRow) {
  Write-Output ("DONE: no quedan filas pendientes. next_start_row={0}" -f $startRow)
  exit 0
}

$endRow = [Math]::Min(($startRow + $BatchSize - 1), $MaxRow)
$nextLot = $latestLot + 1
$nextFile = Join-Path $Folder ("Inventario ISAD_G - completado_lote_{0}.xlsx" -f $nextLot)
$updatesFile = Join-Path $Folder ("updates_lote_{0}_ba_deep.json" -f $nextLot)

Copy-Item -LiteralPath $latest.FullName -Destination $nextFile -Force

try {
  Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
  & $generatorScript -Path $latest.FullName -OutputJsonPath $updatesFile -RequestTimeoutSec $RequestTimeoutSec -StartRow $startRow -EndRow $endRow
} catch {
  Write-Output ("SCRIPT_WARNING=" + $_.Exception.Message)
}

if (-not (Test-Path -LiteralPath $updatesFile)) {
  throw "No se genero el archivo de updates $updatesFile"
}

$updatesPayload = Get-Content -LiteralPath $updatesFile -Raw | ConvertFrom-Json
$updateCount = @($updatesPayload.updates).Count

Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
& $updateScript -Path $nextFile -SheetEntry "xl/worksheets/sheet3.xml" -UpdatesJsonPath $updatesFile

$progressPayload = [pscustomobject]@{
  next_start_row = ($endRow + 1)
  last_lot = $nextLot
  batch_start_row = $startRow
  batch_end_row = $endRow
  updated_cells = $updateCount
  source_file = $latest.Name
  output_file = [System.IO.Path]::GetFileName($nextFile)
  updated_at = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
}

$progressJson = $progressPayload | ConvertTo-Json -Depth 4
[System.IO.File]::WriteAllText($progressPath, $progressJson, [System.Text.Encoding]::UTF8)

Write-Output ("OK: lote {0} creado desde {1}; filas {2}-{3}; updates={4}; proxima fila={5}" -f $nextLot, $latest.Name, $startRow, $endRow, $updateCount, ($endRow + 1))
