# Обновить Markdown-версии книг («…_(структура_и_формулы).md» в папках работ) из самих Excel.
. (Join-Path $PSScriptRoot 'lib.ps1')
$books = Get-ModelBooks
function Cell-Text($v) { if ($null -eq $v) { return '' }; if ($v -is [double]) { return ([math]::Round($v, 4)).ToString([cultureinfo]::InvariantCulture) }; return ([string]$v).Replace('|', '\|').Replace("`r", ' ').Replace("`n", ' ') }
function Col-Name([int]$n) { $s = ''; while ($n -gt 0) { $m = ($n - 1) % 26; $s = [char](65 + $m) + $s; $n = [math]::Floor(($n - 1) / 26) }; $s }
$x = New-Excel
try {
  foreach ($k in $books.Keys) {
    $path = $books[$k]
    $mdDir = Join-Path (Split-Path (Split-Path $path)) 'md'
    $name = [IO.Path]::GetFileNameWithoutExtension($path)
    $out = Join-Path $mdDir "${name}_(структура_и_формулы).md"
    $wb = $x.Workbooks.Open($path, 0, $true); $x.CalculateFull()
    $L = [System.Collections.Generic.List[string]]::new()
    $L.Add("# $name`n`n> Создано ``tools/export_md.ps1`` из книги Excel: значения и по одной формуле на строку.`n")
    foreach ($ws in $wb.Worksheets) {
      $u = $ws.UsedRange; $v = $u.Value2; $f = $u.Formula
      $L.Add("## Лист «$($ws.Name)»`n")
      if ($v -isnot [array]) { $L.Add("_пусто_`n"); continue }
      $rows = $v.GetLength(0); $cols = [math]::Min(40, $v.GetLength(1)); $r0 = $u.Row; $c0 = $u.Column
      $data = @(); $width = 0; $forms = @()
      for ($i = 1; $i -le $rows; $i++) {
        $line = @(for ($j = 1; $j -le $cols; $j++) { Cell-Text $v[$i, $j] })
        $last = -1; for ($j = $line.Count - 1; $j -ge 0; $j--) { if ($line[$j] -ne '') { $last = $j; break } }
        if ($last -lt 0) { continue }
        $data += , @(($r0 + $i - 1), $line[0..$last]); $width = [math]::Max($width, $last + 1)
        for ($j = 1; $j -le $cols; $j++) { if ([string]$f[$i, $j] -like '=*') { $forms += "- ``$(Col-Name ($c0 + $j - 1))$($r0 + $i - 1)``: ``$($f[$i, $j])``"; break } }
      }
      if (-not $data.Count) { $L.Add("_пусто_`n"); continue }
      $L.Add('| # | ' + ((0..($width - 1) | ForEach-Object { Col-Name ($c0 + $_) }) -join ' | ') + ' |')
      $L.Add('|' + ('---|' * ($width + 1)))
      foreach ($d in $data) { $cells = @($d[1]); while ($cells.Count -lt $width) { $cells += '' }; $L.Add("| $($d[0]) | " + ($cells -join ' | ') + ' |') }
      if ($forms.Count) { $L.Add("`n**Формулы (первая в строке):**`n"); foreach ($line in ($forms | Select-Object -First 150)) { if ($line.Length -gt 400) { $line = $line.Substring(0, 400) + '…`' }; $L.Add($line) } }
      $L.Add('')
    }
    $wb.Close($false)
    $L -join "`n" | Set-Content $out -Encoding utf8
    $k
  }
} finally { Close-Excel $x }

