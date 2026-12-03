# Проверка всех книг: открытие, пересчёт, ошибки, листы «Контроль», баланс, деньги, WACC > g, курсы.
# Книги открываются только на чтение. Код выхода 1 — есть ошибки значений, неоткрывающаяся книга или проваленный тождественный тест.
param([string]$Report = (Join-Path $PSScriptRoot 'reports\check.md'))
. (Join-Path $PSScriptRoot 'lib.ps1')

$books = Get-ModelBooks
$xl = New-Excel
$fail = 0
$L = [System.Collections.Generic.List[string]]::new()
$flags = [System.Collections.Generic.List[string]]::new()
$tests = [System.Collections.Generic.List[string]]::new()
$fx = [ordered]@{}
$L.Add("# Отчёт проверки книг`n"); $L.Add("| Книга | Открылась | Листов | Ошибок значений |"); $L.Add("|---|---|---|---|")

function Add-Test([string]$name, [bool]$ok, [string]$detail, [switch]$Info) {
  $tests.Add("| $name | $(if ($ok) { 'OK' } elseif ($Info) { 'ПРЕДУПРЕЖДЕНИЕ' } else { 'ПРОВАЛ' }) | $detail |")
  if (-not $ok -and -not $Info) { $script:fail++ }
}

foreach ($k in $books.Keys) {
  $p = $books[$k]
  if (-not $p) { $L.Add("| $k | НЕТ ФАЙЛА | | |"); $fail++; continue }
  $wb = $null
  try { $wb = $xl.Workbooks.Open($p, 0, $true) } catch { $L.Add("| $k | НЕТ | | |"); $fail++; continue }
  try {
    $xl.CalculateFull()
    $errs = @()
    foreach ($ws in $wb.Worksheets) {
      foreach ($type in @(-4123, 2)) {
        try { foreach ($c in $ws.UsedRange.SpecialCells($type, 16).Cells) { $errs += "$($ws.Name)!$($c.Address($false, $false)) $($c.Text)" } } catch {}
      }
      if ($ws.Name -match 'Контроль') {
        $v = $ws.UsedRange.Value2
        if ($v -is [array]) {
          $r0 = $ws.UsedRange.Row
          for ($i = 1; $i -le $v.GetLength(0); $i++) {
            for ($j = 1; $j -le $v.GetLength(1); $j++) {
              if ($v[$i, $j] -is [string] -and $v[$i, $j] -cmatch '^(ОШИБКА|ВНИМАНИЕ|НЕ ПРОЙДЕН|ПРОВЕРИТЬ)$') {
                $flags.Add("| $k | $($ws.Name) | $($r0 + $i - 1) | $($v[$i, $j]) | $($v[$i, 1]) $($v[$i, 2]) |")
              }
            }
          }
        }
      }
    }
    $L.Add("| $k | да | $($wb.Worksheets.Count) | $($errs.Count) |")
    if ($errs.Count) { $fail++; foreach ($e in ($errs | Select-Object -First 10)) { $L.Add("| ↳ $e | | | |") } }

    if ($k -eq '00') {
      $ws = $wb.Worksheets.Item('Расчет')
      $rw = Find-CodeRow $ws 'VAL.WACC_A'; $rc = Find-CodeRow $ws 'VAL.COE_A'; $rg = Find-CodeRow $ws 'VAL.TERMINAL_G'
      $w = Get-Series $ws $rw; $c = Get-Series $ws $rc; $g = Get-Series $ws $rg
      $bad = 0; for ($i = 0; $i -lt 20; $i++) { if (-not ($w[$i] -gt $g[$i] -and $c[$i] -gt $g[$i])) { $bad++ } }
      Add-Test 'WACC > g и CoE > g (00)' ($bad -eq 0 -and $rw -and $rg) "WACC=$($w[0]); CoE=$($c[0]); g=$($g[0]); нарушений $bad"
      $a = $wb.Worksheets.Item('Допущения'); $fx['00'] = @($a.Range('F21').Value2, $a.Range('F22').Value2)
    }
    if ($k -eq '05') {
      $bal = $wb.Worksheets.Item('Баланс'); $cf = $wb.Worksheets.Item('ОДДС')
      $rb = 0; $checkSheet = $null
      foreach ($ws in $wb.Worksheets) { $r = Find-CodeRow $ws 'CHECK.BALANCE'; if ($r) { $rb = $r; $checkSheet = $ws; break } }
      if ($rb) {
        $max = (Get-Series $checkSheet $rb | ForEach-Object { [math]::Abs([double]$_) } | Measure-Object -Maximum).Maximum
        Add-Test 'CHECK.BALANCE = 0 (05)' ($max -lt 0.01) "максимум |отклонения| = $max"
      } else { Add-Test 'CHECK.BALANCE = 0 (05)' $false 'строка не найдена' }
      $r1 = Find-CodeRow $cf 'CF.CASH'; $r2 = Find-CodeRow $bal 'BS.CASH'
      if ($r1 -and $r2) {
        $x = Get-Series $cf $r1; $y = Get-Series $bal $r2; $d = 0.0
        for ($i = 0; $i -lt 20; $i++) { $d = [math]::Max($d, [math]::Abs([double]$x[$i] - [double]$y[$i])) }
        Add-Test 'Деньги ОДДС = деньги баланса (05)' ($d -lt 0.01) "максимум расхождения = $d"
        Add-Test 'Денежный остаток не отрицателен (05)' ((($y | Measure-Object -Minimum).Minimum) -ge 0) "минимум = $(($y | Measure-Object -Minimum).Minimum) тыс. USD (экономический тест)" -Info
      } else { Add-Test 'Деньги ОДДС = деньги баланса (05)' $false 'строки не найдены' }
    }
    if ($k -eq '07') { $a = $wb.Worksheets.Item('Итоги'); $fx['07'] = @($a.Range('D54').Value2, $a.Range('D55').Value2) }
    if ($k -like 'dash*') { $a = $wb.Worksheets.Item('Дашборд'); $fx[$k] = @($a.Range('C31').Value2, $a.Range('C32').Value2) }
  } finally { $wb.Close($false) }
}
Close-Excel $xl

if ($fx.Contains('00')) {
  $base = $fx['00']; $diff = @($fx.Keys | Where-Object { $fx[$_][0] -ne $base[0] -or $fx[$_][1] -ne $base[1] })
  Add-Test 'Курсы совпадают во всех книгах' ($diff.Count -eq 0) "00: USD/BYN=$($base[0]), EUR/USD=$($base[1]); расходятся: $($diff -join ', ')"
}

$L.Add("`n## Тождественные и логические тесты`n"); $L.Add('| Тест | Итог | Подробности |'); $L.Add('|---|---|---|'); $L.AddRange($tests)
$L.Add("`n## Флаги листов «Контроль» ($($flags.Count))`n"); $L.Add('| Книга | Лист | Строка | Статус | Что проверяется |'); $L.Add('|---|---|---|---|---|'); $L.AddRange($flags)
New-Item -ItemType Directory -Force (Split-Path $Report) | Out-Null
$L -join "`n" | Set-Content $Report -Encoding utf8
$L -join "`n"
exit ([int]($fail -gt 0))
