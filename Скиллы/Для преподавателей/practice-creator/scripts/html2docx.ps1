# HTML -> DOCX (и при необходимости PDF) через Word COM; номера страниц внизу по центру, без номера на титуле
param([string]$Src, [string]$Out, [string]$Pdf = "")
$ErrorActionPreference = "Stop"
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$w = New-Object -ComObject Word.Application; $w.Visible = $false
try {
  $d = $w.Documents.Open($Src)
  $d.ActiveWindow.View.Type = 3
  $sec = $d.Sections.Item(1)
  $sec.PageSetup.DifferentFirstPageHeaderFooter = -1
  [void]$sec.Footers.Item(1).PageNumbers.Add(1, $false)
  $sec.Footers.Item(1).Range.Font.Name = "Times New Roman"; $sec.Footers.Item(1).Range.Font.Size = 12
  $d.SaveAs2($Out, 16)
  if ($Pdf) { $d.SaveAs2($Pdf, 17) }
  "PAGES=" + $d.ComputeStatistics(2)
  $d.Close($false)
} finally {
  $w.Quit(); Start-Sleep 1
  Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | Stop-Process -Force
}
