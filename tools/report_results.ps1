# Собрать «md инструкции/13_Результаты_модели.md» прямо из книг: единственный источник чисел для записки.
. (Join-Path $PSScriptRoot 'lib.ps1')
$books = Get-ModelBooks
$ru = [cultureinfo]::GetCultureInfo('ru-RU')
function F($v, [int]$d = 1) { if ($v -is [double]) { return $v.ToString("N$d", $ru).Replace('-', '−') }; return [string]$v }
$x = New-Excel
try {
  $wb = @{}; foreach ($k in '00', '01', '02', '02-1', '03', '04', '05', '06', '07') { $wb[$k] = $x.Workbooks.Open($books[$k], 0, $true) }
  $x.CalculateFull()
  function Val($k, $sheet, $code, [int]$col = 4) { $ws = $wb[$k].Worksheets.Item($sheet); $r = Find-CodeRow $ws $code; if (-not $r) { return 'нет строки' }; $ws.Cells.Item($r, $col).Value2 }
  function Years($k, $sheet, $code, [switch]$End) {
    $ws = $wb[$k].Worksheets.Item($sheet); $r = Find-CodeRow $ws $code
    @(0..4 | ForEach-Object { $y = $_; if ($End) { $ws.Cells.Item($r, 7 + 4 * $y).Value2 } else { $s = 0.0; 0..3 | ForEach-Object { $s += [double]$ws.Cells.Item($r, 4 + 4 * $y + $_).Value2 }; $s } })
  }
  function Row($name, $vals, [int]$d = 1) { "| $name | " + (($vals | ForEach-Object { F $_ $d }) -join ' | ') + ' |' }
  $L = [System.Collections.Generic.List[string]]::new()
  $L.Add("# Результаты модели`n")
  $L.Add("> Создано ``tools/report_results.ps1`` из книг Excel $(Get-Date -Format 'dd.MM.yyyy HH:mm'). Не править руками: числа записки берутся только отсюда. Деньги — тыс. USD (в записке «у.е.»), курс $(F (Val '00' 'Допущения' 'FX.USD_BYN' 6) 4) BYN за 1 USD.`n")
  $L.Add("## По годам`n"); $L.Add('| Показатель | 2027 | 2028 | 2029 | 2030 | 2031 |'); $L.Add('|---|---|---|---|---|---|')
  $L.Add((Row 'Платящие места по подписке, среднее за IV квартал' (Years '01' 'Драйверы' 'REV.SUBS' -End) 0))
  $L.Add((Row 'Корпоративные места, в IV квартале' (Years '01' 'Драйверы' 'REV.TXN' -End) 0))
  foreach ($p in @(@('Выручка', 'ОПУ', 'FS.REVENUE'), @('Себестоимость', 'ОПУ', 'FS.COGS'), @('Операционные расходы', 'ОПУ', 'FS.OPEX'), @('EBITDA', 'ОПУ', 'FS.EBITDA'), @('Амортизация', 'ОПУ', 'FS.AMORT'), @('Чистая прибыль', 'ОПУ', 'FS.NET_INCOME'), @('Операционный денежный поток', 'ОДДС', 'CF.CFO'), @('Инвестиционный поток', 'ОДДС', 'CF.CFI'), @('Финансовый поток', 'ОДДС', 'CF.CFF'))) { $L.Add((Row $p[0] (Years '05' $p[1] $p[2]))) }
  $L.Add((Row 'Деньги на конец года' (Years '05' 'Баланс' 'BS.CASH' -End)))
  $L.Add((Row 'Активы на конец года' (Years '05' 'Баланс' 'BS.ASSETS' -End)))
  $L.Add((Row 'Собственный капитал на конец года' (Years '05' 'Баланс' 'BS.EQUITY_TOTAL' -End)))
  $L.Add((Row 'Маркетинг' (Years '02' 'OPEX' 'COST.MARKETING')))
  $L.Add((Row 'Оплата труда без начислений' (Years '02' 'Команда' 'HR.PAYROLL')))
  $L.Add((Row 'Капитальные вложения' (Years '03' 'Цифровые активы' 'ASSET.CAPEX')))
  $L.Add("`n## Эффективность и финансирование`n"); $L.Add('| Показатель | Значение |'); $L.Add('|---|---|')
  $pct = { param($v) if ($v -is [double]) { (F ($v * 100) 1) + '%' } else { [string]$v } }
  $cash = Years '05' 'Баланс' 'BS.CASH' -End
  $wsCash = $wb['05'].Worksheets.Item('Баланс'); $rc = Find-CodeRow $wsCash 'BS.CASH'
  $min = (4..23 | ForEach-Object { [double]$wsCash.Cells.Item($rc, $_).Value2 } | Measure-Object -Minimum).Minimum
  $L.Add("| WACC | $(& $pct (Val '00' 'Допущения' 'VAL.WACC_A' 6)) |")
  $L.Add("| Стоимость бизнеса (EV), тыс. USD | $(F (Val '06' 'Выходы' 'VAL.ENTERPRISE_VALUE')) |")
  $L.Add("| IRR | $(& $pct (Val '06' 'Выходы' 'VAL.IRR')) |")
  $L.Add("| Срок окупаемости / дисконтированный | $(F (Val '06' 'Выходы' 'VAL.PP')) / $(F (Val '06' 'Выходы' 'VAL.DPP')) |")
  $L.Add("| Негативный / позитивный сценарий EV, тыс. USD | $(F (Val '06' 'Выходы' 'SCEN.DOWNSIDE_EV')) / $(F (Val '06' 'Выходы' 'SCEN.UPSIDE_EV')) |")
  $L.Add("| Ожидаемый ущерб от рисков / EV с учётом риска | $(F (Val '06' 'Выходы' 'RISK.EXPECTED_LOSS')) / $(F (Val '06' 'Выходы' 'RISK.ADJ_EV')) |")
  $L.Add("| Выручка точки безубыточности в 4 кв. 2031, тыс. USD / запас прочности | $(F (Val '06' 'Выходы' 'BE.REVENUE_END')) / $(& $pct (Val '06' 'Выходы' 'BE.SAFETY_END')) |")
  $L.Add("| Вклад основателя, тыс. USD | $(F (Val '04' 'Финансирование' 'FIN.FOUNDER')) |")
  $L.Add("| Минимальный остаток денег, тыс. USD (непокрытая потребность) | $(F $min) |")
  $L.Add("| Трудоёмкость разработки, ч / фонд оплаты, USD | $(F $wb['02-1'].Worksheets.Item('07_Дашборд').Range('C5').Value2 0) / $(F $wb['02-1'].Worksheets.Item('06_ФОТ').Range('B16').Value2 0) |")
  foreach ($k in $wb.Keys) { $wb[$k].Close($false) }
  $out = Join-Path $script:Repo 'md инструкции\13_Результаты_модели.md'
  $L -join "`n" | Set-Content $out -Encoding utf8
  $L -join "`n"
} finally { Close-Excel $x }
