# Решение владелицы: стартовые тарифы ниже (Team 5 вместо 8, Pro 36 вместо 40, Enterprise 12 вместо 15); повышение около 10 % в год сохраняется.
param([string]$variant = 'main')
. (Join-Path $PSScriptRoot '..\lib.ps1')
$books = Get-ModelBooks
$inv = [Globalization.CultureInfo]::InvariantCulture
$sets = @{
  main = @(@(36,40,44,48,53), @(5,5.5,6,6.5,7), @(12,13,14.5,16,17.5))
  p0   = @(@(36,36,36,36,36), @(5,5,5,5,5), @(12,12,12,12,12))
  p5   = @(@(36,38,40,42,44), @(5,5.25,5.5,5.75,6), @(12,12.5,13,14,14.5))
  p15  = @(@(36,41,48,55,63), @(5,5.75,6.5,7.5,8.5), @(12,14,16,18,21))
}
$v = $sets[$variant]
$q = 0..4 | ForEach-Object { $v[0][$_] / 4 * 0.7 + $v[1][$_] * 3 * 0.25 + $v[2][$_] * 3 * 0.05 }
$x = New-Excel
try {
  $wb = $x.Workbooks.Open($books['01']); $t = $wb.Worksheets.Item('Тарифы')
  $t.Range('D5').Formula = ([double]$v[0][0]).ToString($inv)
  $t.Range('C6').Formula = ([double]$v[1][0]).ToString($inv)
  $t.Range('C7').Formula = ([double]$v[2][0]).ToString($inv)
  for ($r = 0; $r -lt 3; $r++) { for ($i = 1; $i -lt 5; $i++) { $t.Cells.Item(16 + $r, 2 + $i).Formula = ([double]$v[$r][$i]).ToString($inv) } }
  $t.Range('A2').Value2 = 'Цены без НДС, USD. Жёлтые ячейки — ввод. Pro — 36 USD/год (3 USD в месяц); Team 5 и Enterprise 12 USD за место в месяц (решение владелицы, ниже аналогов конкурентов). Доли платящих 70/25/5 — ASSUMPTION, подтвердить пилотами с ПВТ-компаниями. Free в REV.SUBS не входит.'
  $t.Range('G5').Value2 = 'Цена — решение владелицы; доля — ASSUMPTION'
  $t.Range('G6').Value2 = 'Цена — решение владелицы; доля — ASSUMPTION'
  $t.Range('G7').Value2 = 'Цена — решение владелицы; доля — ASSUMPTION; договорная, уточнить по пилотам'
  $x.CalculateFull(); $wb.Save(); $wb.Close($true)

  $wb = $x.Workbooks.Open($books['01-2'])
  $wb.Worksheets.Item('0-2 Сценарии').Range('B14').Formula = '=' + ($q[0] * 4).ToString($inv) + '/12'
  $s = $wb.Worksheets.Item('0-2 Расчёт 60м')
  $list = 'CHOOSE(INT((B{0}-1)/12)+1,1,' + ((1..4 | ForEach-Object { $q[$_].ToString($inv) + '/' + $q[0].ToString($inv) }) -join ',') + ')'
  for ($r = 6; $r -le 65; $r++) {
    $c = $s.Cells.Item($r, 15)
    $c.Formula = [regex]::Replace($c.Formula, 'CHOOSE\(INT\(\(B\d+-1\)/12\)\+1,[^)]*\)', ($list -f $r))
  }
  $x.CalculateFull()
  "$variant weighted/q: $($q -join ' / '); 01-2 price: " + ((6, 18, 30, 42, 54 | ForEach-Object { [math]::Round($s.Cells.Item($_, 15).Value2, 4) }) -join ' / ')
  $wb.Save(); $wb.Close($true)
} finally { Close-Excel $x }
