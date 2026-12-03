# Решение владелицы 2026-12-03: оптимистичный сценарий спроса становится базовым расчётом.
. (Join-Path $PSScriptRoot '..\lib.ps1')
$books = Get-ModelBooks
$backup = Join-Path $env:TEMP 'eeb_backup_opt'; New-Item -ItemType Directory -Force $backup | Out-Null
foreach ($k in '01', '01-1', '01-2', '02') { Copy-Item $books[$k] $backup -Force }
$x = New-Excel
try {
  $wb = $x.Workbooks.Open($books['01-2'])
  $wb.Worksheets.Item('0-2 Входы').Range('D7').Value2 = 'Оптимистичный'
  $x.CalculateFull()
  $o = $wb.Worksheets.Item('0-2 Выходы')
  $subs = @(for ($c = 4; $c -le 23; $c++) { [double]$o.Cells.Item(10, $c).Value2 })
  $end = [double]$o.Cells.Item(11, 23).Value2
  "01-2 средние места по кварталам: " + (($subs | ForEach-Object { [math]::Round($_) }) -join ', ') + "; на конец 2031: $([math]::Round($end))"
  $wb.Save(); $wb.Close($true)

  $wb = $x.Workbooks.Open($books['01']); $d = $wb.Worksheets.Item('Драйверы'); $r = Find-CodeRow $d 'REV.SUBS'
  for ($i = 0; $i -lt 20; $i++) { $d.Cells.Item($r, 4 + $i).Formula = ([math]::Round($subs[$i], 2)).ToString([cultureinfo]::InvariantCulture) }
  $x.CalculateFull(); $wb.Save(); $wb.Close($true)

  $wb = $x.Workbooks.Open($books['01-1']); $s = $wb.Worksheets.Item('Входы')
  $vals = @{ 'STARTUP.TRAFFIC_SHARE_M1' = '0.01'; 'STARTUP.TRAFFIC_SHARE_GROWTH_Q' = '0.15'; 'STARTUP.TRAFFIC_SHARE_MAX' = '0.05'; 'REV.CR_VISIT_PAID' = '0.01'; 'REV.CHURN_M' = '0.02' }
  for ($i = 7; $i -le 20; $i++) { $k = [string]$s.Cells.Item($i, 11).Value2; if ($vals.ContainsKey($k)) { $s.Cells.Item($i, 14).Formula = $vals[$k] } }
  $x.CalculateFull(); $wb.Save(); $wb.Close($true)

  $wb = $x.Workbooks.Open($books['02']); $in = $wb.Worksheets.Item('Входы'); $r = Find-CodeRow $in 'MKT.CHURN_Q'
  $in.Range("D${r}:W${r}").Formula = '=1-(1-0.02)^3'
  $x.CalculateFull(); $wb.Save(); $wb.Close($true)
} finally { Close-Excel $x }
