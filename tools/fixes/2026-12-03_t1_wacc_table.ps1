# T1: таблица стоимости бизнеса при трёх ставках дисконтирования (06 «Чувствительность», строки 20–24).
. (Join-Path $PSScriptRoot '..\lib.ps1')
$x = New-Excel
try {
  $wb = $x.Workbooks.Open((Get-ModelBooks)['06']); $s = $wb.Worksheets.Item('Чувствительность')
  $s.Range('B12:D12').Copy() | Out-Null; [void]$s.Range('B21:D21').PasteSpecial(-4122); $x.CutCopyMode = 0
  $s.Range('B20').Value2 = 'Стоимость бизнеса при трёх ставках дисконтирования (те же потоки FCFF, g из базового сценария)'
  $s.Range('B20').Font.Bold = $true
  $s.Range('B21').Value2 = 'Вариант ставки'; $s.Range('C21').Value2 = 'WACC'; $s.Range('D21').Value2 = 'Стоимость, тыс. USD'
  $rows = @(@(22, 'Базовый: build-up с риском РБ', '=$G$7'), @(23, 'Ставка учебного образца', '0.30'), @(24, 'Без страновой премии РБ', '0.101'))
  foreach ($r in $rows) {
    $i = $r[0]
    $s.Range("B$i").Value2 = $r[1]; $s.Range("C$i").Formula = $r[2]
    $s.Range("D$i").Formula = "=SUMPRODUCT(Эффективность!`$D`$16:`$W`$16/(1+C$i)^((COLUMN(Эффективность!`$D`$16:`$W`$16)-3)/4))+SUM(Эффективность!`$T`$16:`$W`$16)*(1+`$H`$7)/(C$i-`$H`$7)/(1+C$i)^5"
  }
  $s.Range('C22:C24').NumberFormat = '0.0%'; $s.Range('D22:D24').NumberFormat = '#,##0.0'
  $x.CalculateFull()
  "базовый в таблице=$($s.Range('D22').Value2); EV модели=$($wb.Worksheets.Item('Эффективность').Range('C31').Value2)"
  "30%=$($s.Range('D23').Value2); без странового риска=$($s.Range('D24').Value2)"
  $wb.Save(); $wb.Close($true)
} finally { Close-Excel $x }
