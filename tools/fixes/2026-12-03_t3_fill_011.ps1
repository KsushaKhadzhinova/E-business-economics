# T3: 01-1 — контрольный расчёт REV.SUBS по восьми сервисам «диаграммы как код» и двум ближайшим (вместо образцовых 1414 визитов).
. (Join-Path $PSScriptRoot '..\lib.ps1')
$book = (Get-ModelBooks)['01-1']
Copy-Item $book (Join-Path $env:TEMP 'eeb_011_before.xlsx') -Force
$comp = @(
  @('plantuml.com', 739657, 'A'), @('mermaid.js.org', 442646, 'A'), @('mermaidchart.com', 2535, 'A'), @('d2lang.com', 61003, 'A'),
  @('kroki.io', 33398, 'A'), @('planttext.com', 339451, 'A'), @('dbdiagram.io', 655207, 'A'), @('eraser.io', 727667, 'A'),
  @('bpmn.io', 199080, 'B'), @('staruml.io', 107631, 'B')
)
$x = New-Excel
try {
  $wb = $x.Workbooks.Open($book); $s = $wb.Worksheets.Item('Входы')
  for ($i = 0; $i -lt 10; $i++) {
    $r = 7 + $i
    $s.Cells.Item($r, 2).Value2 = $comp[$i][0]
    $s.Cells.Item($r, 3).Formula = "=ROUND($($comp[$i][1])*0.35,0)"
    $s.Cells.Item($r, 4).Formula = '7'
    $s.Cells.Item($r, 7).Formula = '1'
    $s.Cells.Item($r, 8).Value2 = $comp[$i][2]
    $s.Cells.Item($r, 9).Value2 = "Similarweb, июнь–август 2026, 35% на СНГ+ЕС (ASSUMPTION): https://www.similarweb.com/website/$($comp[$i][0])/"
  }
  $vals = @{ 'TRAFFIC.MARKET_GROWTH_Y' = '0'; 'STARTUP.TRAFFIC_SHARE_M1' = '0.005'; 'STARTUP.TRAFFIC_SHARE_GROWTH_Q' = '0.12'; 'STARTUP.TRAFFIC_SHARE_MAX' = '0.02'; 'REV.CR_VISIT_PAID' = '0.005'; 'REV.CHURN_M' = '0.03'; 'REV.SUBS_OPEN' = '0' }
  for ($r = 7; $r -le 20; $r++) { $k = [string]$s.Cells.Item($r, 11).Value2; if ($vals.ContainsKey($k)) { $s.Cells.Item($r, 14).Formula = $vals[$k] } }
  $x.CalculateFull()
  $o = $wb.Worksheets.Item('Выход')
  $row = 0; for ($r = 1; $r -le 12; $r++) { if ([string]$o.Cells.Item($r, 1).Value2 -eq 'REV.SUBS') { $row = $r } }
  "базовый трафик=$($s.Range('N7').Text); REV.SUBS: " + ((@(for ($c = 4; $c -le 23; $c++) { $o.Cells.Item($row, $c).Text })) -join ', ')
  $wb.Save(); $wb.Close($true)
} finally { Close-Excel $x }
