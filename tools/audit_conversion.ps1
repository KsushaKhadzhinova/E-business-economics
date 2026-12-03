# Сравнить числовые константы с версией до перевода в USD: что было поделено на курс.
# -Detail <часть имени книги> печатает все такие строки, иначе только счётчики.
param([string]$Detail = '', [string]$Base = '2abde04', [double]$Rate = 2.9943)
. (Join-Path $PSScriptRoot 'lib.ps1')
$repo = $script:Repo
$tmp = Join-Path $env:TEMP 'eeb_base'; New-Item -ItemType Directory -Force $tmp | Out-Null
$files = git -C $repo -c core.quotepath=off ls-files 'работы/*.xlsx'
$books = Get-ModelBooks
$xl = New-Excel
try {
  $n = 0
  foreach ($k in $books.Keys) {
    $cur = $books[$k]
    $rel = $cur.Substring($repo.Length + 1).Replace('\', '/')
    $oid = git -C $repo -c core.quotepath=off rev-parse "${Base}:$rel" 2>$null
    if (-not $oid) { continue }
    $old = Join-Path $tmp ("base_{0}.xlsx" -f (++$n))
    cmd /c "git -C `"$repo`" cat-file blob $oid > `"$old`""
    $a = $xl.Workbooks.Open($old, 0, $true)
    $vals = @{}
    foreach ($ws in $a.Worksheets) {
      $u = $ws.UsedRange
      $vals[$ws.Name] = @{ v = $u.Value2; f = $u.Formula; r = $u.Row; c = $u.Column }
    }
    $a.Close($false)
    $b = $xl.Workbooks.Open($cur, 0, $true)
    $hits = [ordered]@{}
    foreach ($ws in $b.Worksheets) {
      if (-not $vals.ContainsKey($ws.Name)) { continue }
      $o = $vals[$ws.Name]
      if ($o.v -isnot [array]) { continue }
      for ($i = 1; $i -le $o.v.GetLength(0); $i++) {
        for ($j = 1; $j -le $o.v.GetLength(1); $j++) {
          $v = $o.v[$i, $j]
          if ($v -isnot [double] -or $v -eq 0) { continue }
          if ([string]$o.f[$i, $j] -like '=*') { continue }
          $r = $o.r + $i - 1; $c = $o.c + $j - 1
          $now = $ws.Cells.Item($r, $c).Value2
          if ($now -is [double] -and [math]::Abs($now - $v / $Rate) -lt 1e-6 * [math]::Max(1, [math]::Abs($v))) {
            $key = "$($ws.Name) r$r"
            if (-not $hits.Contains($key)) {
              $label = (1..3 | ForEach-Object { [string]$ws.Cells.Item($r, $_).Text }) -join ' | '
              $hits[$key] = @{ label = $label; cells = [System.Collections.Generic.List[string]]::new() }
            }
            $hits[$key].cells.Add("$($ws.Cells.Item($r, $c).Address($false, $false))=$v")
          }
        }
      }
    }
    $b.Close($false)
    "=== $k : строк с пересчётом $($hits.Count)"
    if ($Detail -and ($k -eq $Detail -or $Detail -eq 'all')) {
      foreach ($key in $hits.Keys) { $h = $hits[$key]; "   $key [$($h.label)] $($h.cells.Count): $($h.cells[0]) … $($h.cells[$h.cells.Count - 1])" }
    }
  }
} finally { Close-Excel $xl }
