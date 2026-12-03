# Отладка: значения и формулы строк по кодам или номерам. Пример: show_rows.ps1 -Book 06 -Sheet Безубыточность -Rows 6,7,8
param([string]$Book, [string]$Sheet, [string[]]$Rows, [int[]]$Cols = @(1, 2, 3, 4, 5, 23))
. (Join-Path $PSScriptRoot 'lib.ps1')
$xl = New-Excel
try {
  $wb = $xl.Workbooks.Open((Get-ModelBooks)[$Book], 0, $true); $xl.CalculateFull()
  $ws = $wb.Worksheets.Item($Sheet)
  foreach ($x in $Rows) {
    $r = if ($x -match '^\d+$') { [int]$x } else { Find-CodeRow $ws $x }
    "--- строка $r"
    foreach ($c in $Cols) {
      $cell = $ws.Cells.Item($r, $c); $f = [string]$cell.Formula
      if ($f) { "  $($cell.Address($false, $false)): $($cell.Text)$(if ($f.StartsWith('=')) { "   $f" })" }
    }
  }
  $wb.Close($false)
} finally { Close-Excel $xl }
