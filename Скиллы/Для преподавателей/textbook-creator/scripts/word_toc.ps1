# Вставить автоматическое оглавление Word вместо метки [[TOC]], сохранить .docx и PDF,
# при необходимости выгрузить отдельные страницы в PDF для просмотра (Read читает одностраничные PDF).
#   powershell -NoProfile -ExecutionPolicy Bypass -File word_toc.ps1 -Src in.docx -Out out.docx [-Pdf out.pdf] [-Pages 3,8,18 -PageDir папка]
param(
    [Parameter(Mandatory=$true)][string]$Src,
    [Parameter(Mandatory=$true)][string]$Out,
    [string]$Pdf = "",
    [int[]]$Pages = @(),
    [string]$PageDir = ""
)
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
try {
    $d = $w.Documents.Open($Src, $false, $false)
    $r = $d.Content
    if ($r.Find.Execute("[[TOC]]")) {
        $r.Text = ""
        $toc = $d.TablesOfContents.Add($r, $true, 1, 2)   # уровни 1–2: темы и пункты РП
        $toc.Update()
    }
    $d.Repaginate()
    if ($d.TablesOfContents.Count -gt 0) { $d.TablesOfContents(1).Update() }
    $d.SaveAs2($Out, 16)
    "pages: " + $d.ComputeStatistics(2)
    if ($Pdf -ne "") { $d.ExportAsFixedFormat($Pdf, 17) }
    foreach ($pg in $Pages) {
        $d.ExportAsFixedFormat((Join-Path $PageDir "page$pg.pdf"), 17, $false, 0, 3, $pg, $pg)
    }
    $d.Close(0)
} finally {
    $w.Quit()
}
