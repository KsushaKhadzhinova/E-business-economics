# Подписи, не соответствующие расчёту: цена фиксированная, а не индексируемая; опечатка в списке валют; дата версии.
. (Join-Path $PSScriptRoot '..\lib.ps1')
$books = Get-ModelBooks
$x = New-Excel
try {
  $wb = $x.Workbooks.Open($books['01'])
  $d = $wb.Worksheets.Item('Драйверы')
  $d.Range('B4').Value2 = 'Двухпродуктовая модель: объём × цена без НДС. Для подписки используется среднее число платных аккаунтов за квартал; второй продукт — корпоративные места. Цены в расчёте фиксированы и на инфляцию не индексируются.'
  $d.Range('B9').Value2 = 'Расчётная цена подписки без НДС'
  $p = $wb.Worksheets.Item('Пояснения')
  $p.Range('B10').Value2 = 'Расчётная цена подписки'
  $p.Range('D10').Value2 = 'Цена берётся из тарифа и на инфляцию не индексируется (допущение модели).'
  $wb.Save(); $wb.Close($true)

  $wb = $x.Workbooks.Open($books['01-2']); $wb.Worksheets.Item('0-2 Входы').Range('F9').Value2 = 'Например, USD, EUR, BYN.'
  $wb.Save(); $wb.Close($true)

  $wb = $x.Workbooks.Open($books['00']); $c = $wb.Worksheets.Item('Итоги').Range('C17')
  $c.NumberFormat = '@'; $c.Value2 = '04.12.2026'
  $wb.Save(); $wb.Close($true)
} finally { Close-Excel $x }
