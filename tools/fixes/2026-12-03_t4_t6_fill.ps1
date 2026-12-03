# T4–T6: команда и OPEX (02), CAPEX (03), финансирование (04). Решения владелицы 2026-12-03.
. (Join-Path $PSScriptRoot '..\lib.ps1')
$books = Get-ModelBooks
$backup = Join-Path $env:TEMP 'eeb_backup_t4'; New-Item -ItemType Directory -Force $backup | Out-Null
foreach ($k in '02', '03', '04') { Copy-Item $books[$k] $backup -Force }

function Set-Row($ws, [string]$code, [string]$value, [string]$cols = 'D:W') {
  $r = Find-CodeRow $ws $code
  if (-not $r) { throw "нет строки $code на листе $($ws.Name)" }
  $a, $b = $cols -split ':'
  $ws.Range("$a${r}:$b$r").Formula = $value
}

$x = New-Excel
try {
  # ---------- 02: команда после запуска и расходы ----------
  $wb = $x.Workbooks.Open($books['02'])
  $t = $wb.Worksheets.Item('Команда'); $in = $wb.Worksheets.Item('Входы')
  # разработчик и поддержка/маркетинг на половину ставки (по одному человеку, оклад уже половинный)
  Set-Row $t 'HR.DEV_HC' '1';     Set-Row $t 'HR.DEV_SAL0' '1.35'
  Set-Row $t 'HR.SUPPORT_HC' '1'; Set-Row $t 'HR.SUPPORT_SAL0' '1.05'
  Set-Row $t 'HR.INFRA_HC' '0'    # DevOps совмещает разработчик
  Set-Row $t 'HR.ADMIN_HC' '0'    # основатель без зарплаты до положительной EBITDA
  Set-Row $t 'HR.SALES_HC' '0'    # продажи не выделяются
  # базовые значения первого квартала (дальше индексируются формулами листа)
  $first = @{
    'COST.CLOUD_FIXED_Q' = '0.36'; 'COST.CLOUD_PER_ACCOUNT' = '0'; 'COST.CLOUD_PER_TXN' = '0'; 'COST.API_PER_TXN' = '0'
    'COST.CONTENT_FIXED_Q' = '0'; 'COST.CONTENT_PER_ACCOUNT' = '0'
    'MKT.CAC' = '60'; 'MKT.BASE_Q' = '0.5'; 'COST.SOFTWARE_Q' = '0.21'; 'COST.SECURITY_Q' = '0'; 'COST.ADMIN_Q' = '0.6'
  }
  foreach ($code in $first.Keys) { Set-Row $in $code $first[$code] 'D:D' }
  Set-Row $in 'COST.PAYMENT_SHARE' '1'
  Set-Row $in 'COST.PAYMENT_RATE' '0.0625'   # Paddle 5% + 0,50 USD при среднем платеже около 40 USD
  Set-Row $in 'MKT.CHURN_Q' '=1-(1-0.03)^3'  # 3% в месяц
  $x.CalculateFull()
  $op = $wb.Worksheets.Item('OPEX')
  foreach ($code in 'COST.COGS', 'COST.OPEX', 'COST.MARKETING') { $r = Find-CodeRow $op $code; "02 $code Q1:27=$($op.Cells.Item($r,4).Text) Q4:31=$($op.Cells.Item($r,23).Text)" }
  $wb.Save(); $wb.Close($true)

  # ---------- 03: CAPEX платформы = разработка 2026 года, отражается в 1 кв. 2027 ----------
  $wb = $x.Workbooks.Open($books['03']); $a = $wb.Worksheets.Item('Цифровые активы')
  Set-Row $a 'ASSET.PLATFORM_CAPEX' '0'; Set-Row $a 'ASSET.PLATFORM_CAPEX' '42.134' 'D:D'
  Set-Row $a 'ASSET.HARDWARE_CAPEX' '0'      # команда работает на своём оборудовании
  Set-Row $a 'ASSET.PLATFORM_LIFE' '20'      # 5 лет
  Set-Row $a 'ASSET.HARDWARE_LIFE' '12'
  $x.CalculateFull(); $wb.Save(); $wb.Close($true)

  # ---------- 04: только собственные 20 тыс. USD; разрыв показывается ----------
  $wb = $x.Workbooks.Open($books['04']); $f = $wb.Worksheets.Item('Финансирование')
  foreach ($code in 'FIN.FOUNDER', 'FIN.INVESTOR', 'FIN.GRANT', 'FIN.LONG_IN', 'FIN.LONG_REPAY', 'FIN.SHORT_IN', 'FIN.SHORT_REPAY') { Set-Row $f $code '0' }
  Set-Row $f 'FIN.FOUNDER' '20' 'D:D'
  $x.CalculateFull(); $wb.Save(); $wb.Close($true)
  'ok'
} finally { Close-Excel $x }
