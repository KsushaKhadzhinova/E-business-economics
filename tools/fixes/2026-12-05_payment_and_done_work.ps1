# Приём платежей через bePaid (3,5 % вместо 6,25 %) и учёт готовой части разработки: осталось 30 % работ.
. (Join-Path $PSScriptRoot '..\lib.ps1')
$b = Get-ModelBooks
$x = New-Excel
try {
  $wb = $x.Workbooks.Open($b['02']); $in = $wb.Worksheets.Item('Входы')
  foreach ($c in 4..23) { $in.Cells.Item(16, $c).Value2 = 0.035 }
  $x.CalculateFull(); $wb.Save(); $wb.Close($true)
  $wb = $x.Workbooks.Open($b['03']); $d = $wb.Worksheets.Item('Цифровые активы')
  $d.Range('D6').Formula = '=19.568*0.3'; $d.Range('E6').Formula = '=22.566*0.3'
  $x.CalculateFull(); $wb.Save(); $wb.Close($true)
} finally { Close-Excel $x }
