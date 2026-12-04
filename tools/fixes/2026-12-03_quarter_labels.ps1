# Квартальные подписи в книгах 04–07 отставали на год («1 кв.26» вместо «1 кв.27»). Меняются только тексты.
. (Join-Path $PSScriptRoot '..\lib.ps1')
$books = Get-ModelBooks
$x = New-Excel
try {
  foreach ($k in '04', '05', '06', '07') {
    $wb = $x.Workbooks.Open($books[$k]); $n = 0
    # защита от повторного запуска: сдвигать только книги, где ещё есть «кв.26»
    $old = $false
    foreach ($ws in $wb.Worksheets) { if ([string]$ws.Range('D5').Formula -eq '1 кв.26') { $old = $true } }
    if (-not $old) { $wb.Close($false); "${k}: уже исправлено"; continue }
    foreach ($ws in $wb.Worksheets) {
      $u = $ws.UsedRange; $f = $u.Formula
      if ($f -isnot [array]) { continue }
      for ($i = 1; $i -le $f.GetLength(0); $i++) {
        for ($j = 1; $j -le $f.GetLength(1); $j++) {
          if ([string]$f[$i, $j] -match '^([1-4]) кв\.(2[6-9]|30)$') {
            $ws.Cells.Item($u.Row + $i - 1, $u.Column + $j - 1).Value2 = "$($Matches[1]) кв.$([int]$Matches[2] + 1)"; $n++
          }
        }
      }
    }
    $x.CalculateFull(); $wb.Save(); $wb.Close($true); "${k}: подписей $n"
  }
} finally { Close-Excel $x }
