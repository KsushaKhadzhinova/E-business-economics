# 01-1: расчёт начинается с июля 2027 г., а квартальные заголовки «Выхода» начинались с 1 кв. 2027.
. (Join-Path $PSScriptRoot '..\lib.ps1')
$books = Get-ModelBooks
$x = New-Excel
try {
  $wb = $x.Workbooks.Open($books['01-1']); $ws = $wb.Worksheets.Item('Выход')
  for ($i = 0; $i -lt 20; $i++) {
    $q = 2 + $i
    $ws.Cells.Item(6, 4 + $i).Value2 = "$(($q % 4) + 1) кв. $(2027 + [math]::Floor($q / 4))"
  }
  "D6..W6: $($ws.Range('D6').Text) … $($ws.Range('W6').Text)"
  $wb.Save(); $wb.Close($true)
} finally { Close-Excel $x }
