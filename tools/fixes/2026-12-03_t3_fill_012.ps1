# T3: заполнить 01-2 (рынок и выручка) и перенести REV.SUBS в 01. Сценарии согласованы с владелицей 2026-12-03.
. (Join-Path $PSScriptRoot '..\lib.ps1')
$books = Get-ModelBooks
$backup = Join-Path $env:TEMP 'eeb_backup_t3'; New-Item -ItemType Directory -Force $backup | Out-Null
foreach ($k in '01', '01-2') { Copy-Item $books[$k] $backup -Force }
$geoShare = 0.35   # доля СНГ и ЕС в мировом трафике (ASSUMPTION)
# домен | мировые визиты в месяц | класс сопоставимости
$comp = @(
  @('plantuml.com', 739657, 'A'), @('mermaid.js.org', 442646, 'A'), @('mermaidchart.com', 2535, 'A'), @('d2lang.com', 61003, 'A'),
  @('kroki.io', 33398, 'A'), @('planttext.com', 339451, 'A'), @('dbdiagram.io', 655207, 'A'), @('eraser.io', 727667, 'A'),
  @('staruml.io', 107631, 'B'), @('visual-paradigm.com', 1516000, 'B'), @('sparxsystems.com', 149507, 'B'), @('bpmn.io', 199080, 'B'),
  @('stormbpmn.com', 92936, 'B'), @('drawsql.app', 123677, 'B'), @('app.diagrams.net', 8497000, 'C'), @('lucidchart.com', 703574, 'C'),
  @('creately.com', 784067, 'C'), @('miro.com', 27510000, 'C'), @('excalidraw.com', 4253000, 'C')
)
$season = 90, 100, 115, 115, 110, 80, 60, 65, 100, 120, 125, 120   # учебный год (ASSUMPTION)
# код -> консервативный, базовый, оптимистичный
$scen = [ordered]@{
  'TRAFFIC.MARKET_GROWTH_Y'     = @('0', '0', '0')
  'STARTUP.TRAFFIC_SHARE_M1'    = @('0.002', '0.005', '0.01')
  'STARTUP.TRAFFIC_SHARE_GROWTH' = @('0.08', '0.12', '0.15')
  'STARTUP.TRAFFIC_SHARE_MAX'   = @('0.005', '0.02', '0.05')
  'REV.CR_VISIT_PAID'           = @('0.005', '0.005', '0.01')
  'REV.CHURN_M'                 = @('0.05', '0.03', '0.02')
  'REV.SUBS_OPEN'               = @('0', '0', '0')
  'PRICE.GROWTH_Y'              = @('0', '0', '0')
  'REV.SUB_PRICE_M'             = @('=61/12', '=61/12', '=61/12')
}
$x = New-Excel
try {
  $wb = $x.Workbooks.Open($books['01-2'])
  $s = $wb.Worksheets.Item('0-2 Сезонность')
  for ($i = 0; $i -lt 12; $i++) { $s.Cells.Item(7 + $i, 3).Formula = "$($season[$i])"; $s.Cells.Item(7 + $i, 5).Value2 = 'ASSUMPTION: учебный год' }
  $c = $wb.Worksheets.Item('0-2 Конкуренты')
  if ([string]$c.Range('A17').Value2 -ne '11') {
    for ($i = 0; $i -lt 9; $i++) { [void]$c.Rows(16).Insert() }
    $c.Range('A15:K15').Copy() | Out-Null; [void]$c.Range('A16:K25').PasteSpecial(-4104); $x.CutCopyMode = 0
  }
  for ($i = 0; $i -lt $comp.Count; $i++) {
    $r = 7 + $i
    $c.Cells.Item($r, 1).Formula = "$($i + 1)"
    $c.Cells.Item($r, 2).Value2 = $comp[$i][0]
    $c.Cells.Item($r, 3).Formula = "=ROUND($($comp[$i][1])*$($geoShare.ToString([cultureinfo]::InvariantCulture)),0)"
    $c.Cells.Item($r, 4).Formula = '7'
    $c.Cells.Item($r, 5).Formula = "=AVERAGE('0-2 Сезонность'!`$D`$12:`$D`$14)"
    $c.Cells.Item($r, 6).Formula = "=IF(OR(C$r=`"`",E$r=`"`",E$r=0),`"`",C$r/E$r)"
    $c.Cells.Item($r, 7).Formula = '1'
    $c.Cells.Item($r, 8).Value2 = $comp[$i][2]
    $c.Cells.Item($r, 9).Value2 = "https://www.similarweb.com/website/$($comp[$i][0])/"
    $c.Cells.Item($r, 10).Value2 = '30.09.2026'
    $c.Cells.Item($r, 11).Value2 = "Среднее за июнь–август 2026, весь мир: $($comp[$i][1]); взято $([int]($geoShare * 100))% на СНГ+ЕС (ASSUMPTION)"
  }
  $sc = $wb.Worksheets.Item('0-2 Сценарии')
  foreach ($code in $scen.Keys) {
    $r = Find-CodeRow $sc $code
    if (-not $r) { $r = 6..26 | Where-Object { ([string]$sc.Cells.Item($_, 1).Value2).StartsWith($code) } | Select-Object -First 1 }
    for ($j = 0; $j -lt 3; $j++) { $sc.Cells.Item($r, 4 + $j).Formula = $scen[$code][$j] }
    $sc.Cells.Item($r, 7).Value2 = 'ASSUMPTION, согласовано 2026-12-03'
  }
  foreach ($r in 15..26) { for ($j = 4; $j -le 6; $j++) { if (-not $sc.Cells.Item($r, $j).Formula) { $sc.Cells.Item($r, $j).Formula = '0' } } }
  $in = $wb.Worksheets.Item('0-2 Входы')
  $in.Range('D7').Value2 = 'Базовый'
  $in.Range('D8').Formula = '=DATE(2027,1,1)'; $in.Range('D8').NumberFormat = 'dd.mm.yyyy'
  $in.Range('D9').Value2 = 'USD'
  $in.Range('C15').Formula = '1'; foreach ($r in 16..21) { $in.Cells.Item($r, 3).Formula = '0' }
  $x.CalculateFull()
  $o = $wb.Worksheets.Item('0-2 Выходы')
  $subs = @(for ($col = 4; $col -le 23; $col++) { $o.Cells.Item(10, $col).Value2 })
  "наблюдений=$($c.Range('O7').Value2); медиана=$([math]::Round($c.Range('O9').Value2)); качество=$($c.Range('O13').Text)"
  "REV.SUBS по кварталам: " + (($subs | ForEach-Object { [math]::Round([double]$_) }) -join ', ')
  "годовая выручка: " + ((28..32 | ForEach-Object { $row = $_; ($o.Range("A${row}:K${row}").Cells | ForEach-Object { $_.Text } | Where-Object { $_ }) -join ' / ' }) -join ' ; ')
  $wb.Save(); $wb.Close($true)

  $wb = $x.Workbooks.Open($books['01']); $d = $wb.Worksheets.Item('Драйверы')
  $r = Find-CodeRow $d 'REV.SUBS'
  for ($i = 0; $i -lt 20; $i++) { $d.Cells.Item($r, 4 + $i).Formula = ([math]::Round([double]$subs[$i], 2)).ToString([cultureinfo]::InvariantCulture) }
  $d.Range((Find-CodeRow $d 'REV.AR_RATE').ToString().Insert(0, 'D') + ':' + 'W' + (Find-CodeRow $d 'REV.AR_RATE')).Formula = '0'
  $rd = Find-CodeRow $d 'REV.DEFER_RATE'; $d.Range("D${rd}:W${rd}").Formula = '0.65'
  $x.CalculateFull()
  $out = $wb.Worksheets.Item('Выходы'); $rn = Find-CodeRow $out 'REV.NET'
  "01 выручка по годам, тыс. USD: " + ((0..4 | ForEach-Object { $y = $_; $sum = 0; 0..3 | ForEach-Object { $sum += [double]$out.Cells.Item($rn, 4 + 4 * $y + $_).Value2 }; [math]::Round($sum, 1) }) -join ' / ')
  $wb.Save(); $wb.Close($true)
} finally { Close-Excel $x }
