# Разовая правка T0: формулы 06 и 07, дающие неверный результат при отрицательных знаменателях.
. (Join-Path $PSScriptRoot '..\lib.ps1')
$books = Get-ModelBooks
$backup = Join-Path $env:TEMP "eeb_backup_t0"; New-Item -ItemType Directory -Force $backup | Out-Null
foreach ($k in '06', '07') { Copy-Item $books[$k] $backup -Force }
$xl = New-Excel
try {
  $wb = $xl.Workbooks.Open($books['06'])
  $s = $wb.Worksheets.Item('Чувствительность')
  $s.Range('J7:J9').Formula = '=IF($I$7=0,"н/д",(I7-$I$7)/ABS($I$7))'
  $c = $wb.Worksheets.Item('Контроль')
  $c.Range('C19').Formula = '=IF(COUNTIFS(Безубыточность!D6:W6,">0")=0,"ВНИМАНИЕ",IF(COUNTIFS(Безубыточность!D6:W6,">0",Безубыточность!D8:W8,"<=0")=0,"ОК","ОШИБКА"))'
  $c.Range('E19').Formula = '=COUNTIFS(Безубыточность!D6:W6,">0",Безубыточность!D8:W8,"<=0")'
  $c.Range('E19').NumberFormat = '0'
  $c.Range('D19').Value2 = 'Кварталов с выручкой и CM ≤ 0: нет'
  $c.Range('C17').Formula = '=IF(Эффективность!C31<=0,"ВНИМАНИЕ",IF(AND(Риски!K12>=0,Риски!K12<=Эффективность!C31),"ОК","ОШИБКА"))'
  $c.Range('D17').Value2 = '0 ≤ expected loss ≤ EV; при EV ≤ 0 тест неприменим'
  $xl.CalculateFull(); $wb.Save(); $wb.Close($true)

  $wb = $xl.Workbooks.Open($books['07'])
  $a = $wb.Worksheets.Item('Аналитика')
  $f = @{
    'E8:H8'   = '=IF(Входы!D11<=0,"н/д",Входы!E11/Входы!D11-1)'
    'E9:H9'   = '=IF(Входы!D32<=0,"н/д",Входы!E32/Входы!D32-1)'
    'D10:H10' = '=IF(Входы!D32<=0,"н/д",Входы!D39/Входы!D32)'
    'D22:H22' = '=IF(OR(Входы!D44<=0,Входы!D43<0),"н/д",Входы!D43/Входы!D44)'
    'D23:H23' = '=IF(OR(Входы!D44<=0,Входы!D31<0),"н/д",Входы!D31/Входы!D44)'
    'D24:H24' = '=IF(Входы!D32<=0,"н/д",Входы!D42/Входы!D32)'
    'D25:H25' = '=IF(Входы!D42<=0,"н/д",Входы!D39/Входы!D42)'
    'D26:H26' = '=IF(Входы!D11<=0,"н/д",Входы!D45/Входы!D11)'
    'D29:H29' = '=IF(OR(Входы!D32<=0,Входы!D31<0),"н/д",Входы!D31/Входы!D32)'
    'D34:H34' = '=IF(Входы!D11<=0,"н/д",Входы!D20/Входы!D11)'
    'D36:H36' = '=IF(Входы!D49<=0,"н/д",Входы!D7/Входы!D49)'
  }
  foreach ($k in $f.Keys) { $a.Range($k).Formula = $f[$k]; $a.Range($k).HorizontalAlignment = -4152 }
  $xl.CalculateFull(); $wb.Save(); $wb.Close($true)
  'ok'
} finally { Close-Excel $xl }
