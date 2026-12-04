# Амортизация платформы начинается с 3 кв. 2027: ввод в эксплуатацию в июле 2027 г.
. (Join-Path $PSScriptRoot '..\lib.ps1')
$books = Get-ModelBooks
$x = New-Excel
try {
  $wb = $x.Workbooks.Open($books['03']); $ws = $wb.Worksheets.Item('Цифровые активы')
  "было E11: $($ws.Range('E11').Formula) = $($ws.Range('E11').Value2)"
  $ws.Range('E11').Formula = '0'
  $x.CalculateFull()
  "стало D11..H11: " + (('D', 'E', 'F', 'G', 'H' | ForEach-Object { [math]::Round($ws.Range("${_}11").Value2, 4) }) -join ' / ')
  $wb.Save(); $wb.Close($true)
} finally { Close-Excel $x }
