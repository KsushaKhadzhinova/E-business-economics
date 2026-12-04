# Решение владелицы 2026-12-03: разработка январь–июнь 2027, продажи с июля 2027 (стадия проекта — прототип).
. (Join-Path $PSScriptRoot '..\lib.ps1')
$books = Get-ModelBooks
$backup = Join-Path $env:TEMP 'eeb_backup_shift'; New-Item -ItemType Directory -Force $backup | Out-Null
foreach ($k in '01', '01-1', '01-2', '02', '02-1', '03') { Copy-Item $books[$k] $backup -Force }
function Num($v) { ([double]$v).ToString('R', [cultureinfo]::InvariantCulture) }
$x = New-Excel
try {
  # 02-1: старт разработки; помесячный ФОТ нужен для распределения CAPEX по кварталам
  $wb = $x.Workbooks.Open($books['02-1']); $wb.Worksheets.Item('01_Параметры').Range('B14').Formula = '=DATE(2027,1,1)'
  $x.CalculateFull(); $z = $wb.Worksheets.Item('06_ФОТ')
  $q1 = 0.0; $q2 = 0.0
  foreach ($c in 5, 6, 7) { $q1 += [double]$z.Cells.Item(14, $c).Value2 }
  foreach ($c in 8, 9, 10) { $q2 += [double]$z.Cells.Item(14, $c).Value2 }
  "ФОТ разработки: 1 кв. $([math]::Round($q1)), 2 кв. $([math]::Round($q2)), всего $($z.Range('B16').Text)"
  $wb.Save(); $wb.Close($true)

  # 01-2: расчёт спроса начинается с июля 2027
  $wb = $x.Workbooks.Open($books['01-2']); $wb.Worksheets.Item('0-2 Входы').Range('D8').Formula = '=DATE(2027,7,1)'
  $x.CalculateFull(); $o = $wb.Worksheets.Item('0-2 Выходы')
  $subs = @(for ($c = 4; $c -le 23; $c++) { [double]$o.Cells.Item(10, $c).Value2 })
  $wb.Save(); $wb.Close($true)

  # 01: 1–2 кварталы 2027 без продаж; дальше 18 кварталов спроса и корпоративные места
  $wb = $x.Workbooks.Open($books['01']); $d = $wb.Worksheets.Item('Драйверы')
  $rs = Find-CodeRow $d 'REV.SUBS'; $rt = Find-CodeRow $d 'REV.TXN'
  for ($i = 0; $i -lt 20; $i++) {
    $v = if ($i -lt 2) { 0 } else { [math]::Round($subs[$i - 2], 2) }
    $d.Cells.Item($rs, 4 + $i).Formula = Num $v
    $seats = if ($i -lt 2) { 0 } else { 30 * ([math]::Floor($i / 4) + 1) }
    $d.Cells.Item($rt, 4 + $i).Formula = Num $seats
  }
  $x.CalculateFull(); $wb.Save(); $wb.Close($true)

  # 01-1: та же дата начала
  $wb = $x.Workbooks.Open($books['01-1']); $s = $wb.Worksheets.Item('Входы'); $s.Range('N16').Formula = '=DATE(2027,7,1)'
  $x.CalculateFull(); $wb.Save(); $wb.Close($true)

  # 02: операционная команда и маркетинг с 3-го квартала
  $wb = $x.Workbooks.Open($books['02']); $t = $wb.Worksheets.Item('Команда'); $in = $wb.Worksheets.Item('Входы')
  foreach ($code in 'HR.DEV_HC', 'HR.SUPPORT_HC') { $r = Find-CodeRow $t $code; $t.Range("D${r}:E$r").Formula = '0'; $t.Range("F${r}:W$r").Formula = '1' }
  $r = Find-CodeRow $in 'MKT.BASE_Q'; $in.Range("D${r}:E$r").Formula = '0'; $in.Range("F$r").Formula = '0.5'
  $x.CalculateFull(); $wb.Save(); $wb.Close($true)

  # 03: разработка капитализируется по кварталам, когда она ведётся
  $wb = $x.Workbooks.Open($books['03']); $a = $wb.Worksheets.Item('Цифровые активы'); $r = Find-CodeRow $a 'ASSET.PLATFORM_CAPEX'
  $a.Range("D${r}:W$r").Formula = '0'
  $a.Range("D$r").Formula = Num ([math]::Round($q1 / 1000, 3)); $a.Range("E$r").Formula = Num ([math]::Round($q2 / 1000, 3))
  $x.CalculateFull()
  $am = Find-CodeRow $a 'ASSET.AMORT'; "амортизация по кварталам: " + (($(4..7 | ForEach-Object { $a.Cells.Item($am, $_).Text })) -join ' / ')
  $wb.Save(); $wb.Close($true)
} finally { Close-Excel $x }
