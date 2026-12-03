# T1: режим ПВТ, долларовая инфляция, ставка build-up. Значения согласованы с владелицей 2026-12-03.
. (Join-Path $PSScriptRoot '..\lib.ps1')
$books = Get-ModelBooks
$backup = Join-Path $env:TEMP 'eeb_backup_t1'; New-Item -ItemType Directory -Force $backup | Out-Null
foreach ($k in '00', '02', '06') { Copy-Item $books[$k] $backup -Force }
$xl = New-Excel
try {
  # ---------- 00: допущения ----------
  $wb = $xl.Workbooks.Open($books['00']); $a = $wb.Worksheets.Item('Допущения')
  $set = {
    param($row, [string[]]$vals, [string]$src)
    for ($i = 0; $i -lt 5; $i++) { $a.Cells.Item($row, 6 + $i).Formula = $vals[$i] }
    if ($src) { $a.Cells.Item($row, 5).Value2 = $src }
  }
  & $set 7  @('0.025', '0.024', '0.023', '0.023', '0.023') 'Инфляция США (USD): CBO, февраль 2026 — 2027 и 2028; 2029–2031 — допущение (уровень долгосрочного прогноза CBO)'
  & $set 9  @('0', '0', '0', '0', '0') 'Резидент ПВТ: освобождение от НДС по оборотам в РБ (economy.gov.by/ru/pvt-ru); экспорт услуг и НДС в ЕС ведёт платёжный провайдер — допущение'
  & $set 10 @('0.34', '0.34', '0.34', '0.34', '0.34') 'ФСЗН 34% от фактической оплаты (осторожно): у резидента ПВТ база может быть средней зарплатой по стране, льгота не учтена'
  & $set 11 @('0', '0', '0', '0', '0') 'Резидент ПВТ: налог на прибыль 0% (economy.gov.by/ru/pvt-ru; Декрет № 8)'
  & $set 13 @('0.368', '0.368', '0.368', '0.368', '0.368') 'WACC = CoE (долга нет): 4,92% (UST 10 лет, 30.11.2026) + 1,23 × 4,23% (бета ПО и ERP, Damodaran 01.2026) + 26,66% (страновая премия РБ, там же) = 36,8%'
  & $set 14 @('0.368', '0.368', '0.368', '0.368', '0.368') 'Build-up: см. строку WACC'
  & $set 15 @('0.023', '0.023', '0.023', '0.023', '0.023') 'Долгосрочный рост на уровне инфляции USD (CBO), допущение; меньше WACC'
  $xl.CalculateFull(); $wb.Save(); $wb.Close($true)

  # ---------- 02: взнос администрации ПВТ 1% выручки ----------
  $wb = $xl.Workbooks.Open($books['02']); $in = $wb.Worksheets.Item('Входы'); $op = $wb.Worksheets.Item('OPEX')
  $row = $in.UsedRange.Row + $in.UsedRange.Rows.Count + 1
  if (-not (Find-CodeRow $in 'TAX.PVT_FEE_RATE')) {
    $in.Range('A26:W26').Copy() | Out-Null; [void]$in.Range("A${row}:W${row}").PasteSpecial(-4122); $xl.CutCopyMode = 0
    $in.Cells.Item($row, 1).Value2 = 'TAX.PVT_FEE_RATE'
    $in.Cells.Item($row, 2).Value2 = 'Взнос администрации ПВТ, доля выручки (подтвердить по Декрету № 8)'
    $in.Cells.Item($row, 3).Value2 = '%'
    $in.Range("D${row}:W${row}").Formula = '0.01'
    $in.Range("D${row}:W${row}").NumberFormat = '0.0%'
    $op.Range('D19:W19').Formula = "=Входы!D26+Входы!D8*Входы!D$row"
    $op.Range('B19').Value2 = 'Административные расходы, включая взнос администрации ПВТ'
  }
  $xl.CalculateFull(); $wb.Save(); $wb.Close($true)
  'ok'
} finally { Close-Excel $xl }
