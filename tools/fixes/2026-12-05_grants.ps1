# Решение владелицы: непокрытая потребность закрывается грантами компаний ПВТ (90 тыс. USD) и вузов (20 тыс. USD). План, соглашений нет.
# Грант в каждом квартале равен новой нехватке денег, чтобы остаток не уходил в минус.
. (Join-Path $PSScriptRoot '..\lib.ps1')
$b = Get-ModelBooks
$x = New-Excel
try {
  $cash = $x.Workbooks.Open($b['05'], 0, $true)
  $wb = $x.Workbooks.Open($b['04']); $f = $wb.Worksheets.Item('Финансирование')
  $x.CalculateFull()
  $bs = $cash.Worksheets.Item('Баланс'); $r = Find-CodeRow $bs 'BS.CASH'
  # Остаток без грантов: из остатка баланса вычитаются уже внесённые гранты.
  $had = 0.0; $given = 0.0; $plan = @()
  foreach ($c in 4..23) {
    $had += [double]$f.Cells.Item(9, $c).Value2
    $base = [double]$bs.Cells.Item($r, $c).Value2 - $had
    $g = [math]::Max(0, [math]::Ceiling((-$base - $given) * 10 - 1e-6) / 10)
    if ($c -eq 6) { $g += 12 }   # запас сверх нехватки в III квартале 2027 г.
    $given += $g; $plan += $g
  }
  $cash.Close($false)
  for ($i = 0; $i -lt 20; $i++) { $f.Cells.Item(9, 4 + $i).Value2 = [double]$plan[$i] }
  $x.CalculateFull(); $wb.Save(); $wb.Close($true)
  "гранты по кварталам: " + ($plan -join '; ')
  "всего: " + [math]::Round($given, 1)
} finally { Close-Excel $x }

