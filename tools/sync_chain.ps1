# Перенос значений по техническим кодам из листов «Выходы» верхних блоков во «Входы» нижних (00 → 07).
# Без -Apply только показывает рассинхронизацию (код выхода 1, если есть). Строки с формулами не трогает.
param([switch]$Apply)
. (Join-Path $PSScriptRoot 'lib.ps1')
$books = Get-ModelBooks
$order = '00', '01', '02', '03', '04', '05', '06', '07'
$inSheets = 'Входы', 'Квартальные данные', 'Инвестиционные входы'
$xl = New-Excel
$wbs = @{}; $src = @{}; $mism = [System.Collections.Generic.List[string]]::new(); $moved = 0
try {
  foreach ($k in $order) { $wbs[$k] = $xl.Workbooks.Open($books[$k], 0, (-not $Apply)) }
  $xl.CalculateFull()
  foreach ($k in $order) {
    $wb = $wbs[$k]
    foreach ($ws in $wb.Worksheets) {
      if ($inSheets -notcontains $ws.Name) { continue }
      $last = $ws.UsedRange.Row + $ws.UsedRange.Rows.Count - 1
      for ($r = 1; $r -le $last; $r++) {
        $code = [string]$ws.Cells.Item($r, 1).Value2
        if (-not $code -or -not $src.ContainsKey($code)) { continue }
        $dst = $ws.Range("D${r}:W${r}")
        if ($dst.HasFormula -ne $false) { continue }
        $a = @(foreach ($x in $src[$code].Value2) { $x }); $b = @(foreach ($x in $dst.Value2) { $x })
        $diff = $false
        for ($i = 0; $i -lt 20; $i++) {
          if ($a[$i] -is [double] -and $b[$i] -is [double]) { if ([math]::Abs($a[$i] - $b[$i]) -gt 1e-6) { $diff = $true; break } }
          elseif ([string]$a[$i] -ne [string]$b[$i] -and -not ([string]$a[$i] -eq "0" -and [string]$b[$i] -eq "") -and -not ([string]$a[$i] -eq "" -and [string]$b[$i] -eq "0")) { $diff = $true; break }
        }
        if ($diff) {
          $mism.Add("$k $($ws.Name) строка $r $code")
          if ($Apply) {
            # Буфер обмена может быть занят другой программой: повторяем копирование.
            for ($try = 1; ; $try++) {
              try { $src[$code].Copy() | Out-Null; [void]$dst.PasteSpecial(-4163); break }
              catch { if ($try -ge 10) { throw }; Start-Sleep -Milliseconds 500 }
            }
            $moved++
          }
        }
      }
    }
    $xl.CutCopyMode = 0; $xl.CalculateFull()
    foreach ($sn in 'Выходы', 'Выходы квартальные') {
      $ws = $null; foreach ($s in $wb.Worksheets) { if ($s.Name -eq $sn) { $ws = $s } }
      if (-not $ws) { continue }
      $last = $ws.UsedRange.Row + $ws.UsedRange.Rows.Count - 1
      for ($r = 1; $r -le $last; $r++) {
        $code = [string]$ws.Cells.Item($r, 1).Value2
        if ($code -cmatch '^[A-Z][A-Z0-9_]*\.[A-Z0-9_]+') { $src[$code] = $ws.Range("D${r}:W${r}") }
      }
    }
  }
  foreach ($k in $order) { if ($Apply) { $wbs[$k].Save() }; $wbs[$k].Close($false) }
} finally { Close-Excel $xl }
"Расхождений: $($mism.Count); перенесено: $moved"
$mism
exit ([int]((-not $Apply) -and $mism.Count -gt 0))
