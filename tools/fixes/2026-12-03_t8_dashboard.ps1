# T8: дашборд 08 за 12 месяцев 2027 по данным модели 00–07 и 01-2. USD = тыс. USD × 1000.
# Модельные книги открываются только на чтение; пишутся только ячейки ввода шаблона дашборда
# и две исправленные формулы (06!F3, Контроль!B7).
. (Join-Path $PSScriptRoot '..\lib.ps1')
$books = Get-ModelBooks
$backup = Join-Path $env:TEMP 'eeb_backup_t8'; New-Item -ItemType Directory -Force $backup | Out-Null
$copy = Join-Path $backup ('dash_{0:yyyyMMdd_HHmmss}.xlsx' -f (Get-Date))
Copy-Item $books['dash'] $copy

# Значения четырёх кварталов 2027 (D:G) по техническому коду.
function Get-Q($wb, [string]$sheet, [string]$code, [double]$k = 1000) {
  $ws = $wb.Worksheets.Item($sheet); $r = Find-CodeRow $ws $code
  if (-not $r) { throw "нет строки $code на листе $sheet" }
  , [double[]](4..7 | ForEach-Object { [double]$ws.Cells.Item($r, $_).Value2 * $k })
}
function Num($v) { ([double]$v).ToString('R', [Globalization.CultureInfo]::InvariantCulture) }
function Put($ws, [string]$col, [double[]]$v) { for ($m = 0; $m -lt 12; $m++) { $ws.Range("$col$($m + 5)").Formula = Num $v[$m] } }
function Note($ws, [string]$col, [string]$text) { $r = $ws.Range("${col}5:${col}16"); $r.Formula = $text; $r.WrapText = $false }
# Поквартальная сумма: равными долями или пропорционально помесячному драйверу внутри квартала.
function Spread([double[]]$q, [double[]]$w = $null) {
  , [double[]](0..11 | ForEach-Object {
    $i = [math]::Floor($_ / 3)
    $s = 0; if ($w) { $s = $w[3 * $i] + $w[3 * $i + 1] + $w[3 * $i + 2] }; if ($s -ne 0) { $q[$i] * $w[$_] / $s } else { $q[$i] / 3 }
  })
}
# Остаток на конец месяца: линейно между остатками на концы кварталов.
function Interp([double[]]$q, [double]$open = 0) {
  , [double[]](0..11 | ForEach-Object {
    $i = [math]::Floor($_ / 3); $prev = if ($i) { $q[$i - 1] } else { $open }
    $prev + ($q[$i] - $prev) * (($_ % 3) + 1) / 3
  })
}
function Const([double]$v) { , [double[]](@($v) * 12) }

$x = New-Excel
try {
  $m = @{}
  foreach ($k in '01', '02', '03', '04', '05', '01-2') { $m[$k] = $x.Workbooks.Open($books[$k], 0, $true) }
  $x.CalculateFull()

  # ---------- помесячный спрос из 01-2 (строки 6–17 = янв–дек 2027) ----------
  $s = $m['01-2'].Worksheets.Item('0-2 Расчёт 60м')
  $col = { param($c) , [double[]](@(0, 0, 0, 0, 0, 0) + (6..11 | ForEach-Object { [double]$s.Range("$c$_").Value2 })) }   # продажи с июля 2027
  $traffic = & $col 'G'; $new = & $col 'I'; $avg = & $col 'N'; $subRev = & $col 'P'; $churn = & $col 'K'
  $seats = (Get-Q $m['01'] 'Драйверы' 'REV.TXN' 1)
  $corpQ = Get-Q $m['01'] 'Расчет' 'REV.TXN_NET'
  $corp = Spread $corpQ
  # квартальная сумма подписки берётся из 01 (там аккаунты округлены до 0,1), помесячный профиль — из 01-2
  $sub = Spread (Get-Q $m['01'] 'Расчет' 'REV.SUB_NET') $subRev
  $rev = [double[]](0..11 | ForEach-Object { $sub[$_] + $corp[$_] })
  $active = [double[]](0..11 | ForEach-Object { $avg[$_] + $seats[[math]::Floor($_ / 3)] })

  # ---------- расходы ----------
  $payroll = Get-Q $m['02'] 'Команда' 'HR.PAYROLL'; $contrib = Get-Q $m['02'] 'Команда' 'HR.CONTRIB'
  $pay = Spread ([double[]](0..3 | ForEach-Object { $payroll[$_] + $contrib[$_] }))
  $mktQ = Get-Q $m['02'] 'OPEX' 'COST.MARKETING'
  $baseQ = Get-Q $m['02'] 'Входы' 'MKT.BASE_Q'
  $acq = Spread ([double[]](0..3 | ForEach-Object { $mktQ[$_] - $baseQ[$_] })) $new
  $base = Spread $baseQ
  $mkt = [double[]](0..11 | ForEach-Object { $base[$_] + $acq[$_] })
  $it = [double[]](@(0..11) | ForEach-Object { 0 })
  foreach ($code in 'COST.CLOUD', 'COST.API', 'COST.CONTENT', 'COST.SOFTWARE', 'COST.SECURITY') {
    $v = Spread (Get-Q $m['02'] 'OPEX' $code); for ($i = 0; $i -lt 12; $i++) { $it[$i] += $v[$i] }
  }
  $fee = Spread (Get-Q $m['02'] 'OPEX' 'COST.PAYMENT') $rev
  # административные = постоянная часть равными долями + взнос администрации ПВТ пропорционально выручке
  $admQ = Get-Q $m['02'] 'OPEX' 'COST.ADMIN'; $admFixQ = Get-Q $m['02'] 'Входы' 'COST.ADMIN_Q'
  $admFix = Spread $admFixQ
  $levy = Spread ([double[]](0..3 | ForEach-Object { $admQ[$_] - $admFixQ[$_] })) $rev
  $adm = [double[]](0..11 | ForEach-Object { $admFix[$_] + $levy[$_] })

  # ---------- активы, оборотный капитал, финансирование ----------
  $capexQ = Get-Q $m['03'] 'Цифровые активы' 'ASSET.CAPEX'
  $amort = Spread (Get-Q $m['03'] 'Цифровые активы' 'ASSET.AMORT')
  $netFix = Interp (Get-Q $m['03'] 'Цифровые активы' 'ASSET.NET') $capexQ[0]
  $capex = [double[]](@($capexQ[0], 0, 0, $capexQ[1], 0, 0, $capexQ[2], 0, 0, $capexQ[3], 0, 0))
  $prepaid = Interp (Get-Q $m['02'] 'OPEX' 'WC.PREPAID')
  $ap = Interp (Get-Q $m['02'] 'OPEX' 'WC.AP')
  $staff = Get-Q $m['02'] 'OPEX' 'WC.STAFF_PAY'; $defer = Get-Q $m['01'] 'Расчет' 'REV.DEFERRED'
  $otherLiab = Interp ([double[]](0..3 | ForEach-Object { $staff[$_] + $defer[$_] }))
  $ar = Interp (Get-Q $m['01'] 'Расчет' 'REV.AR')
  $founderQ = Get-Q $m['04'] 'Финансирование' 'FIN.FOUNDER'
  $founder = [double[]](@($founderQ[0], 0, 0, $founderQ[1], 0, 0, $founderQ[2], 0, 0, $founderQ[3], 0, 0))
  $zero = Const 0
  foreach ($k in $m.Keys) { $m[$k].Close($false) }

  # ---------- запись в дашборд ----------
  $wb = $x.Workbooks.Open($books['dash'])

  $w = $wb.Worksheets.Item('01_Выручка')
  Put $w 'B' $traffic; Put $w 'D' $new; Put $w 'E' $active; Put $w 'G' $rev; Put $w 'H' $zero; Put $w 'M' $churn; Put $w 'N' $mkt
  Note $w 'P' '01-2 помесячно (трафик, новые аккаунты, средние аккаунты + 30 корп. мест; продажи с июля); выручка: квартал 01, подписка по профилю 01-2, лицензии / 3. Лиды и заказы в модели не считаются. ASSUMPTION'

  $w = $wb.Worksheets.Item('02_OPEX')
  Put $w 'B' ([double[]](0..11 | ForEach-Object { if ($_ -lt 6) { 0 } else { 1 } })); Put $w 'C' $pay; Put $w 'D' $mkt; Put $w 'E' $it; Put $w 'F' $fee; Put $w 'G' $zero; Put $w 'H' $adm; Put $w 'I' $zero
  Note $w 'O' '02, квартал: ФОТ и IT / 3; маркетинг: база / 3 + привлечение по новым аккаунтам; комиссии и взнос ПВТ по выручке. FTE: 2 человека по 0,5. С себестоимостью'

  $w = $wb.Worksheets.Item('03_Активы_ОК')
  $w.Range('H3').Formula = '0'
  Put $w 'B' $capex; Put $w 'C' $netFix; Put $w 'D' $zero; Put $w 'E' $ar; Put $w 'F' $ap; Put $w 'G' $prepaid; Put $w 'H' $otherLiab
  Note $w 'N' '03/02/01: CAPEX в первый месяц квартала; остатки на конец квартала из модели, внутри квартала линейно. H = предоплата клиентов + начисленная зарплата'

  $w = $wb.Worksheets.Item('04_Финансирование')
  $w.Range('J3').Formula = '0'; $w.Range('B5').Formula = '0'
  Put $w 'C' $founder
  foreach ($c in 'D', 'E', 'F', 'G', 'H') { Put $w $c $zero }
  Note $w 'N' '04: только вклад основателя 20 тыс. USD в январе; долга и гранта нет. Отрицательные деньги = непокрытая потребность в финансировании'

  $w = $wb.Worksheets.Item('05_Финрез_налоги')
  Put $w 'C' $amort; Put $w 'G' $zero; Put $w 'P' $zero; Put $w 'Q' $zero
  Note $w 'R' '03/05: амортизация квартала / 3 (после ввода разработки); налог на прибыль и НДС = 0 (ПВТ, убыток); взнос ПВТ уже в OPEX'

  $w = $wb.Worksheets.Item('06_Инвест_риски')
  $w.Range('B3').Formula = '0'; $w.Range('D3').Formula = '0.368'
  $w.Range('F3').Formula = '=IF(B3="","",SUM(D6:D18))'
  $r = $w.Range('J7:J18'); $r.Formula = 'CAPEX внутри года, поэтому B3 = 0; WACC 36,8% из 00. Риск-оценка 1–25 в модели 06 не задана'; $r.WrapText = $false

  $wb.Worksheets.Item('Контроль').Range('B7').Formula = '=IF(''06_Инвест_риски''!B3="","ЗАПОЛНИТЬ","OK")'

  # отрицательные столбцы на графиках рисовались белыми (InvertIfNegative)
  foreach ($co in $wb.Worksheets.Item('Дашборд').ChartObjects()) {
    foreach ($se in $co.Chart.SeriesCollection()) {
      if ($se.ChartType -in 51, 52, 57, 58) {
        $se.InvertIfNegative = $false
        "chart '$($co.Chart.ChartTitle.Text)' series '$($se.Name)': InvertIfNegative=False"
      }
    }
  }

  $x.CalculateFull(); $wb.Save(); $wb.Close($true)

  # ---------- повторное открытие и сверка ----------
  $wb = $x.Workbooks.Open($books['dash'], 0, $true); $x.CalculateFull()
  $sum = { param($sh, $a) $x.WorksheetFunction.Sum($wb.Worksheets.Item($sh).Range($a)) }
  "backup: $copy"
  "revenue $(& $sum '01_Выручка' 'I5:I16')"
  "opex    $(& $sum '02_OPEX' 'J5:J16')"
  "ebitda  $(& $sum '02_OPEX' 'L5:L16')"
  "amort   $(& $sum '05_Финрез_налоги' 'C5:C16')"
  "net     $(& $sum '05_Финрез_налоги' 'H5:H16')"
  "cfo     $(& $sum '05_Финрез_налоги' 'K5:K16')"
  "capex   $(& $sum '05_Финрез_налоги' 'L5:L16')"
  "cff     $(& $sum '05_Финрез_налоги' 'M5:M16')"
  $f = $wb.Worksheets.Item('05_Финрез_налоги')
  "cash Q  $(('O7','O10','O13','O16' | ForEach-Object { [math]::Round($f.Range($_).Value2, 2) }) -join ' ; ')"
  "nwc dec $($wb.Worksheets.Item('03_Активы_ОК').Range('I16').Value2); fixed $($wb.Worksheets.Item('03_Активы_ОК').Range('C16').Value2)"
  $i = $wb.Worksheets.Item('06_Инвест_риски'); "npv $($i.Range('F3').Text) | irr [$($i.Range('H3').Text)] | payback [$($i.Range('J3').Text)]"
  $c = $wb.Worksheets.Item('Контроль'); 5..12 | ForEach-Object { "$($c.Range("A$_").Text): $($c.Range("B$_").Text)" }
  $wb.Close($false)
} finally { Close-Excel $x }


