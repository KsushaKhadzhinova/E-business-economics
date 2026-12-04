# Решение владелицы: тарифы повышаются каждый год с 2028 г., в среднем около 10 % (Team +1 USD за место в месяц).
. (Join-Path $PSScriptRoot '..\lib.ps1')
$books = Get-ModelBooks
$x = New-Excel
try {
  $wb = $x.Workbooks.Open($books['01'])
  $t = $wb.Worksheets.Item('Тарифы'); $d = $wb.Worksheets.Item('Драйверы')
  if ($x.WorksheetFunction.CountA($t.Range('A14:F19')) -and $t.Range('A14').Text -notlike 'Цены по годам*') { throw 'A14:F19 заняты' }
  $t.Range('A14').Value2 = 'Цены по годам без НДС, USD (повышение с 1 января, в среднем около 10 % в год)'
  $head = 'Тариф', '2027', '2028', '2029', '2030', '2031'
  for ($i = 0; $i -lt 6; $i++) { $t.Cells.Item(15, 1 + $i).NumberFormat = '@'; $t.Cells.Item(15, 1 + $i).Value2 = $head[$i] }
  $t.Range('A16').Value2 = 'Pro, за год'; $t.Range('A17').Value2 = 'Team, место в месяц'; $t.Range('A18').Value2 = 'Enterprise и корпоративное место, в месяц'
  $t.Range('A19').Value2 = 'Средневзвешенная, USD/аккаунт/квартал'
  $t.Range('B16').Formula = '=$D$5'; $t.Range('B17').Formula = '=$C$6'; $t.Range('B18').Formula = '=$C$7'
  $vals = @{ 16 = 44, 48, 53, 59; 17 = 9, 10, 11, 12; 18 = 16.5, 18, 20, 22 }
  foreach ($r in 16, 17, 18) { for ($i = 0; $i -lt 4; $i++) { $c = $t.Cells.Item($r, 3 + $i); $c.Formula = ([double]$vals[$r][$i]).ToString([Globalization.CultureInfo]::InvariantCulture); $c.Interior.Color = 0x99FFFF } }
  foreach ($c in 'B', 'C', 'D', 'E', 'F') { $t.Range("${c}19").Formula = "=${c}16/4*`$F`$5+${c}17*3*`$F`$6+${c}18*3*`$F`$7" }
  $t.Range('B16:F19').NumberFormat = '0.00'
  $t.Range('A15:F19').Borders.LineStyle = 1; $t.Range('A15:F15').Font.Bold = $true; $t.Range('A14').Font.Bold = $true
  for ($col = 4; $col -le 23; $col++) {
    $y = [math]::Floor(($col - 4) / 4) + 1
    $d.Cells.Item(8, $col).Formula = "=INDEX(Тарифы!`$B`$19:`$F`$19,$y)"
    $d.Cells.Item(13, $col).Formula = "=INDEX(Тарифы!`$B`$18:`$F`$18,$y)*3"
  }
  $d.Range('B13').Value2 = 'Цена корпоративного места за квартал без НДС (тариф Enterprise × 3)'
  $d.Range('B14').Value2 = 'Расчётная цена корпоративного места'
  $d.Range('B4').Value2 = 'Двухпродуктовая модель: объём × цена без НДС. Для подписки используется среднее число платных аккаунтов за квартал; второй продукт — корпоративные места. Цены повышаются раз в год по таблице листа «Тарифы».'
  $p = $wb.Worksheets.Item('Пояснения')
  $p.Range('D10').Value2 = 'Цена берётся из таблицы цен по годам на листе «Тарифы».'
  $x.CalculateFull()
  "цены кв.: " + ((4, 8, 12, 16, 20 | ForEach-Object { "$($d.Cells.Item(9, $_).Value2) / $($d.Cells.Item(14, $_).Value2)" }) -join ' ; ')
  $wb.Save(); $wb.Close($true)

  $wb = $x.Workbooks.Open($books['01-2']); $s = $wb.Worksheets.Item('0-2 Расчёт 60м')
  "01-2 D32=$($wb.Worksheets.Item('0-2 Входы').Range('D32').Value2); O12=$($s.Range('O12').Formula)"
  if ($s.Range('O12').Formula -notlike '*CHOOSE*') {
    for ($r = 6; $r -le 65; $r++) {
      $f = $s.Cells.Item($r, 15).Formula
      $s.Cells.Item($r, 15).Formula = $f -replace "\^\(\(B$r-1\)/12\)\)$", "^((B$r-1)/12)*CHOOSE(INT((B$r-1)/12)+1,1,16.925/15.25,18.6/15.25,20.525/15.25,22.625/15.25))"
    }
  }
  $x.CalculateFull(); "01-2 O: " + ((6, 18, 30, 42, 54 | ForEach-Object { [math]::Round($s.Cells.Item($_, 15).Value2, 4) }) -join ' / ')
  $wb.Save(); $wb.Close($true)
} finally { Close-Excel $x }
