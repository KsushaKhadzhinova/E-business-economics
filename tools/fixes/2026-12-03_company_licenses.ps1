# Решение владелицы 2026-12-03: корпоративные лицензии 1 → 5 компаний по 30 мест, 15 USD за место в месяц.
# Ведутся отдельным потоком REV.TXN (место-квартал) по 45 USD, чтобы не смешивать с розничными подписками.
. (Join-Path $PSScriptRoot '..\lib.ps1')
$book = (Get-ModelBooks)['01']
Copy-Item $book (Join-Path $env:TEMP 'eeb_01_before_lic.xlsx') -Force
$x = New-Excel
try {
  $wb = $x.Workbooks.Open($book); $d = $wb.Worksheets.Item('Драйверы')
  $q = Find-CodeRow $d 'REV.TXN'; $p0 = Find-CodeRow $d 'REV.TXN_PRICE0'; $p = Find-CodeRow $d 'REV.TXN_PRICE'
  for ($i = 0; $i -lt 20; $i++) { $d.Cells.Item($q, 4 + $i).Formula = "$(30 * ([math]::Floor($i / 4) + 1))" }
  $d.Range("D${p0}:W${p0}").Formula = '45'
  $d.Range("E${p}:W${p}").Formula = "=IF(E$p0=`"`",`"`",E$p0)"
  $d.Cells.Item($q, 2).Value2 = 'Корпоративные места (лицензии компаний), место-квартал'
  $d.Cells.Item($q, 3).Value2 = 'мест'
  $d.Cells.Item($p0, 2).Value2 = 'Цена корпоративного места за квартал без НДС (15 USD × 3)'
  $d.Cells.Item($p0, 3).Value2 = 'USD/место/кв.'
  $d.Cells.Item($p, 2).Value2 = 'Цена корпоративного места (фиксированная)'
  $d.Cells.Item($p, 3).Value2 = 'USD/место/кв.'
  $x.CalculateFull(); $wb.Save(); $wb.Close($true); 'ok'
} finally { Close-Excel $x }
