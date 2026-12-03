# Картинки листов для визуальной проверки. Пример: export_sheets.ps1 -Specs '06|Чувствительность|A1:J10','07|Аналитика|A1:H39'
param([string[]]$Specs, [string]$OutDir = (Join-Path $env:TEMP 'eeb_shots'))
. (Join-Path $PSScriptRoot 'lib.ps1')
$books = Get-ModelBooks
New-Item -ItemType Directory -Force $OutDir | Out-Null
$xl = New-Excel
try {
  $n = 0
  foreach ($spec in $Specs) {
    $book, $sheet, $range = $spec -split '\|'
    $wb = $xl.Workbooks.Open($books[$book], 0, $true)
    $ws = $wb.Worksheets.Item($sheet); $ws.Activate()
    $rg = $ws.Range($range)
    $png = Join-Path $OutDir ("{0:d2}_{1}_{2}.png" -f (++$n), $book, ($sheet -replace '\s', '_'))
    $rg.CopyPicture(1, 2) | Out-Null
    $co = $ws.ChartObjects().Add(0, 0, $rg.Width, $rg.Height); $co.Activate()
    $co.Chart.Paste() | Out-Null
    [void]$co.Chart.Export($png)
    $wb.Close($false)
    $png
  }
} finally { Close-Excel $xl }
