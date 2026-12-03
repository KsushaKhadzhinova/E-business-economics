# Исправления по независимой проверке логики 2026-12-03 (пункты 1, 2, 4, 7, 8, 9) и #ДЕЛ/0! при отсутствии инвестора.
. (Join-Path $PSScriptRoot '..\lib.ps1')
$books = Get-ModelBooks
$backup = Join-Path $env:TEMP 'eeb_backup_review'; New-Item -ItemType Directory -Force $backup | Out-Null
foreach ($k in '00', '01', '02', '06') { Copy-Item $books[$k] $backup -Force }
$x = New-Excel
try {
  # 06: сумма R3 осталась в BYN; инвестор не может получить меньше нуля; без инвестора показатели не определены
  $wb = $x.Workbooks.Open($books['06'])
  $r = $wb.Worksheets.Item('Риски'); if ([double]$r.Range('H8').Value2 -eq 1000) { $r.Range('H8').Formula = '=1000/2.9943' }
  $d = $wb.Worksheets.Item('Доходность инвестора')
  $d.Range('C19').Formula = '=MAX(0,W9)*W8'
  $d.Range('C21').Formula = '=IF(N(C17)=0,"н/д",C19/C17)'; $d.Range('C21').HorizontalAlignment = -4152
  $c = $wb.Worksheets.Item('Контроль')
  $c.Range('C20').Formula = '=IF(''Доходность инвестора''!C18>0,"ВНИМАНИЕ",IF(SUM(''Доходность инвестора''!D7:W7)=0,"ОК","ОШИБКА"))'
  $x.CalculateFull(); $wb.Save(); $wb.Close($true)

  # 01: выручка 1 кв. 2027 не считалась; цена фиксирована по решению владелицы
  $wb = $x.Workbooks.Open($books['01'])
  $wb.Worksheets.Item('Расчет').Range('D6').Formula = '=Драйверы!D7*Драйверы!D9/1000'
  $wb.Worksheets.Item('Драйверы').Range('E9:W9').Formula = '=IF(E8="","",E8)'
  $x.CalculateFull(); $wb.Save(); $wb.Close($true)

  # 02: взнос администрации ПВТ — переменный расход, не база НДС
  $wb = $x.Workbooks.Open($books['02'])
  $fee = Find-CodeRow $wb.Worksheets.Item('Входы') 'TAX.PVT_FEE_RATE'
  $op = $wb.Worksheets.Item('OPEX')
  $v = Find-CodeRow $op 'BE.VARIABLE_COST'; $b = Find-CodeRow $op 'TAX.VAT_BASE_OPEX'
  $op.Range("D${v}:W${v}").Formula = "=D7+D8+D9+D10-Входы!D12-Входы!D18+Входы!D8*Входы!D$fee"
  $op.Range("D${b}:W${b}").Formula = "=SUM(D16:D19)-Входы!D8*Входы!D$fee"
  $x.CalculateFull(); $wb.Save(); $wb.Close($true)

  # 00: листы «Итоги» и «Источники» описывали прежние значения
  $wb = $x.Workbooks.Open($books['00'])
  $i = $wb.Worksheets.Item('Итоги')
  foreach ($cell in $i.UsedRange.Cells) { if ([string]$cell.Value2 -eq 'Белорусский рубль') { $cell.Value2 = 'Доллар США (расчётная валюта)' } }
  $s = $wb.Worksheets.Item('Источники')
  $rows = @{
    'ENV.INFLATION_A' = @('CBO, Budget and Economic Outlook, февраль 2026 (инфляция США)', 'https://www.americanactionforum.org/insight/highlights-of-cbos-february-2026-budget-and-economic-outlook/', '2026-02', '2027: 2,5%; 2028: 2,4%; 2029–2031: 2,3% (допущение)')
    'TAX.VAT_RATE' = @('Минэкономики РБ: льготы резидентов ПВТ; Декрет № 8 от 21.12.2017', 'https://economy.gov.by/ru/pvt-ru/', 'проверено 2026-12-03', '0% по оборотам в РБ')
    'TAX.PROFIT_RATE' = @('Минэкономики РБ: льготы резидентов ПВТ', 'https://economy.gov.by/ru/pvt-ru/', 'проверено 2026-12-03', '0%')
    'TAX.PAYROLL_RATE' = @('Взносы ФСЗН, осторожная оценка от фактической оплаты', 'https://ssf.gov.by/', 'подтвердить', '34%')
    'VAL.WACC_A' = @('Build-up: UST 10 лет + бета ПО × ERP + страновая премия РБ (Damodaran, 01.2026)', 'https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html', '2026-12-03', '36,8%')
    'VAL.COE_A' = @('То же (долга нет)', 'https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/Betas.html', '2026-12-03', '36,8%')
    'VAL.TERMINAL_G' = @('Долгосрочная инфляция USD, допущение', 'https://www.americanactionforum.org/insight/highlights-of-cbos-february-2026-budget-and-economic-outlook/', '2026-12-03', '2,3%')
    'MODEL.BASE_DATE' = @('Начало горизонта модели', '—', '2027-01-01', 'Совпадает с началом дисконтирования в 06')
  }
  foreach ($code in $rows.Keys) {
    $n = Find-CodeRow $s $code
    if ($n) { $s.Cells.Item($n, 4).Value2 = $rows[$code][0]; $s.Cells.Item($n, 5).Value2 = $rows[$code][1]; $s.Cells.Item($n, 6).NumberFormat = '@'; $s.Cells.Item($n, 6).Value2 = $rows[$code][2]; $s.Cells.Item($n, 7).Value2 = $rows[$code][3] }
  }
  $x.CalculateFull(); $wb.Save(); $wb.Close($true)
  'ok'
} finally { Close-Excel $x }
