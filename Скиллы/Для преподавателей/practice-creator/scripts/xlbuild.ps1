# Сборка книги Excel по JSON-спецификации (через COM)
param([string]$spec, [string]$out)
$ErrorActionPreference = "Stop"
$j = Get-Content -Raw -Encoding UTF8 $spec | ConvertFrom-Json
$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
$wb = $xl.Workbooks.Add()
while ($wb.Worksheets.Count -lt $j.sheets.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
for ($i = 0; $i -lt $j.sheets.Count; $i++) {
  $s = $j.sheets[$i]; $ws = $wb.Worksheets.Item($i + 1); $ws.Name = $s.name
  $ws.Cells.Font.Name = "Times New Roman"; $ws.Cells.Font.Size = 11
  foreach ($c in $s.cells) {
    $r = $ws.Range($c.a)
    if ($null -ne $c.f) { $r.Formula = $c.f } elseif ($null -ne $c.v) { if ($c.v -is [string]) { $r.Value2 = [string]$c.v } else { $r.Value2 = [double]$c.v } }
    if ($c.b) { $r.Font.Bold = $true }
    if ($c.i) { $r.Font.Italic = $true }
    if ($c.n) { if ($c.n -eq "General") { $r.NumberFormatLocal = "Основной" } else { $r.NumberFormatLocal = $c.n.Replace(".", ",") } }
    if ($c.fill) { $r.Interior.Color = [int]$c.fill }
    if ($c.wrap) { $r.WrapText = $true }
    if ($c.border) { $r.Borders.LineStyle = 1 }
    if ($c.merge) { $r.Merge() }
    if ($c.center) { $r.HorizontalAlignment = -4108 }
    if ($c.size) { $r.Font.Size = $c.size }
  }
  foreach ($w in $s.widths) { $ws.Columns.Item($w.c).ColumnWidth = $w.w }
  foreach ($v in $s.valid) {
    $rg = $ws.Range($v.a); $rg.Validation.Delete()
    $rg.Validation.Add(1, 1, 1, [string]$v.min, [string]$v.max) | Out-Null
  }
  foreach ($ch in $s.charts) {
    $co = $ws.ChartObjects().Add($ch.left, $ch.top, $ch.width, $ch.height)
    $co.Chart.ChartType = $ch.type
    foreach ($sr in $ch.series) { $ns = $co.Chart.SeriesCollection().NewSeries(); $ns.Values = $ws.Range($sr.vals); $ns.XValues = $ws.Range($sr.cats); $ns.Name = [string]$sr.name }
    if ($ch.byrows) { $co.Chart.PlotBy = 1 }
    $co.Chart.HasTitle = $true; $co.Chart.ChartTitle.Text = $ch.title
  }
}
$wb.Worksheets.Item(1).Activate()
$wb.SaveAs($out, 51)
# Проверка: значения контрольных ячеек по всем вариантам
if ($j.check) {
  $ws = $wb.Worksheets.Item($j.check.sheet)
  $res = @()
  for ($v = 0; $v -le 9; $v++) {
    $ws.Range($j.check.var).Value2 = [double]$v
    $xl.Calculate()
    $row = @($v)
    foreach ($a in $j.check.cells) { $row += $ws.Range($a).Value2 }
    $res += ($row -join ";")
  }
  $ws.Range($j.check.var).Value2 = [double]0
  $xl.Calculate()
  $wb.Save()
  $res | Out-File -Encoding utf8 ($out + ".check.txt")
}
$wb.Close($true)
} finally { $xl.Quit(); Start-Sleep 1; Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | Stop-Process -Force }
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null
"done"
