# Обновляет содержание и поля в Word, сохраняет docx и PDF для визуальной проверки.
param([Parameter(Mandatory)][string]$PdfPath)
$docx = (Get-ChildItem (Join-Path $PSScriptRoot '..\..\работы\Работа_09_Курсовая_Бизнес-план\Курсовая_*.docx') | Select-Object -First 1).FullName
$w = New-Object -ComObject Word.Application
try {
  $w.Visible = $false; $w.DisplayAlerts = 0
  $d = $w.Documents.Open($docx)
  $d.TablesOfContents.Item(1).Update()
  $d.Fields.Update() | Out-Null
  $d.TablesOfContents.Item(1).Update()
  $d.Save()
  $d.ExportAsFixedFormat($PdfPath, 17)
  "страниц: " + $d.ComputeStatistics(2)
  foreach ($p in $d.Paragraphs) {
    if ($p.OutlineLevel -eq 1) { "{0,3}  {1}" -f $p.Range.Information(3), ($p.Range.Text -replace '[\r\n\v]', ' ').Trim() }
  }
  $d.Close($false)
} finally { $w.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($w) }
python (Join-Path $PSScriptRoot 'set_props.py')
