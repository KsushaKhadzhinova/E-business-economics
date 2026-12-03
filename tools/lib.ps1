# Общие функции для работы с книгами модели через Excel COM.
$script:Repo = Split-Path -Parent $PSScriptRoot

function Get-ModelBooks {
  $w = Join-Path $script:Repo 'работы'
  $one = { param($dir, $mask) Get-ChildItem (Join-Path $w "$dir\excel") -Filter $mask -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty FullName }
  [ordered]@{
    '00'      = & $one 'Работа_00_Контур_и_предпосылки' '00_*.xlsx'
    '01'      = & $one 'Работа_01_Выручка_и_клиенты' '01_*.xlsx'
    '02'      = & $one 'Работа_02_Команда_и_OPEX' '02_*.xlsx'
    '03'      = & $one 'Работа_03_Активы_и_оборотный_капитал' '03_*.xlsx'
    '04'      = & $one 'Работа_04_Финансирование' '04_*.xlsx'
    '05'      = & $one 'Работа_05_Три_финансовых_отчета' '05_*.xlsx'
    '06'      = & $one 'Работа_06_Инвестиционный_анализ_и_риски' '06_*.xlsx'
    '07'      = & $one 'Работа_07_Финансовая_аналитика' '07_*.xlsx'
    '01-1'    = & $one 'Работа_01_Выручка_и_клиенты' '01-1_*.xlsx'
    '01-2'    = & $one 'Работа_01_Выручка_и_клиенты' '01-2_*.xlsx'
    '02-1'    = & $one 'Работа_02_Команда_и_OPEX' '02-1_*.xlsx'
    'dash'    = & $one 'Работа_08_Дашборд_01-07' '*ШАБЛОН*.xlsx'
    'dash-ex' = & $one 'Работа_08_Дашборд_01-07' '*ПРИМЕР*.xlsx'
  }
}

function New-Excel {
  $xl = New-Object -ComObject Excel.Application
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AskToUpdateLinks = $false
  return $xl
}

function Close-Excel($xl) {
  if ($xl) { try { $xl.Quit() } catch {}; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# Номер строки листа по техническому коду в колонке A (0, если нет).
function Find-CodeRow($ws, [string]$code) {
  $last = $ws.UsedRange.Row + $ws.UsedRange.Rows.Count - 1
  for ($r = 1; $r -le $last; $r++) { if ([string]$ws.Cells.Item($r, 1).Value2 -eq $code) { return $r } }
  return 0
}

# Числа строки D:W как массив.
function Get-Series($ws, [int]$row, [int]$from = 4, [int]$to = 23) {
  $out = @()
  for ($c = $from; $c -le $to; $c++) { $out += $ws.Cells.Item($row, $c).Value2 }
  return $out
}
