# T2: в 02-1 номера месяцев (06_ФОТ E4:P4) были ошибочно поделены на курс при переводе в USD; форматы «BYN» заменяются на USD.
. (Join-Path $PSScriptRoot '..\lib.ps1')
$book = (Get-ModelBooks)['02-1']
Copy-Item $book (Join-Path $env:TEMP 'eeb_021_before.xlsx') -Force
$x = New-Excel
try {
  $wb = $x.Workbooks.Open($book)
  $s = $wb.Worksheets.Item('06_ФОТ')
  for ($i = 1; $i -le 12; $i++) { $s.Cells.Item(4, 4 + $i).Formula = "$i" }
  $n = 0
  foreach ($ws in $wb.Worksheets) {
    foreach ($c in $ws.UsedRange.Cells) {
      $f = [string]$c.NumberFormat
      if ($f -match 'BYN') { $c.NumberFormat = $f.Replace('BYN', 'USD'); $n++ }
    }
    foreach ($co in $ws.ChartObjects()) {
      foreach ($ax in 1, 2) { try { $a = $co.Chart.Axes($ax); $tf = [string]$a.TickLabels.NumberFormat; if ($tf -match 'BYN') { $a.TickLabels.NumberFormat = $tf.Replace('BYN', 'USD') } } catch {} }
    }
  }
  $x.CalculateFull()
  "форматов заменено: $n; E5=$($s.Range('E5').Text); ИТОГО ФОТ=$($s.Range('B16').Text)"
  $wb.Save(); $wb.Close($true)
} finally { Close-Excel $x }
