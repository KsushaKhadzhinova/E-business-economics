# Исправления по независимой сверке: показатель «выручка / безубыточность», годы в подписях, подпись NPV дашборда.
. (Join-Path $PSScriptRoot '..\lib.ps1')
$books = Get-ModelBooks
$x = New-Excel
try {
  $wb = $x.Workbooks.Open($books['07']); $a = $wb.Worksheets.Item('Аналитика')
  $q4 = 'G', 'K', 'O', 'S', 'W'; $col = 'D', 'E', 'F', 'G', 'H'
  for ($i = 0; $i -lt 5; $i++) {
    $c = $col[$i]
    $a.Range("${c}45").Formula = "=IF(Входы!${c}56=0,`"н/д`",'Квартальные данные'!$($q4[$i])6/Входы!${c}56)"
  }
  $label = [string]$a.Range('B45').Value2
  if ($label -notmatch 'IV кв') { $a.Range('B45').Value2 = "$label (IV квартал)" }
  $iv = $wb.Worksheets.Item('Инвестиционные входы')
  foreach ($c in 'B19', 'B20') { $iv.Range($c).Value2 = ([string]$iv.Range($c).Value2).Replace('в 4 кв.30', 'в 4 кв. 2031') }
  $x.CalculateFull(); "07 AN.REVENUE_TO_BE: " + (($col | ForEach-Object { $a.Range("${_}45").Text }) -join ' / ')
  $wb.Save(); $wb.Close($true)

  $wb = $x.Workbooks.Open($books['06']); $o = $wb.Worksheets.Item('Выходы')
  foreach ($c in 'B17', 'B18') { $o.Range($c).Value2 = ([string]$o.Range($c).Value2).Replace('в 4 кв.30', 'в 4 кв. 2031'); $o.Range($c).Text }
  $x.CalculateFull(); $wb.Save(); $wb.Close($true)

  foreach ($k in 'dash', 'dash-ex') {
    $wb = $x.Workbooks.Open($books[$k]); $d = $wb.Worksheets.Item('Дашборд')
    if ([string]$d.Range('G8').Value2 -like 'NPV*') {
      $d.Range('G8').Value2 = 'NPV 12 мес. без TV'; "${k} G8: $($d.Range('G8').Text)"
      $x.CalculateFull(); $wb.Save(); $wb.Close($true)
    } else { $wb.Close($false) }
  }
} finally { Close-Excel $x }
