# Отладка: по каждой строке листа код, формула первого периода и значения всех периодов.
param([string]$Book, [string]$Sheet, [int]$From = 5, [int]$To = 45, [int[]]$Cols = @(4, 5, 6, 7, 8))
. (Join-Path $PSScriptRoot 'lib.ps1')
$xl = New-Excel
try {
  $wb = $xl.Workbooks.Open((Get-ModelBooks)[$Book], 0, $true); $xl.CalculateFull()
  $ws = $wb.Worksheets.Item($Sheet)
  for ($r = $From; $r -le $To; $r++) {
    $a = [string]$ws.Cells.Item($r, 1).Value2; if (-not $a) { continue }
    $vals = ($Cols | ForEach-Object { $ws.Cells.Item($r, $_).Text }) -join ' ; '
    "$r $a | $vals | $($ws.Cells.Item($r, $Cols[-1]).Formula)"
  }
  $wb.Close($false)
} finally { Close-Excel $xl }
