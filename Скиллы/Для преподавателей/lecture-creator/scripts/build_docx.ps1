# Сборка лекции в Word через COM. Скрипт намеренно без кириллицы в коде (PowerShell 5.1 и UTF-8 без BOM).
param([string]$Src, [string]$Out)

$lines = Get-Content -LiteralPath $Src -Encoding UTF8
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$doc = $word.Documents.Add()

# Параметры страницы (см): поля как в образцах
$ps = $doc.PageSetup
$ps.TopMargin = $word.CentimetersToPoints(2); $ps.BottomMargin = $word.CentimetersToPoints(2)
$ps.LeftMargin = $word.CentimetersToPoints(3); $ps.RightMargin = $word.CentimetersToPoints(1.5)

# Базовые стили через встроенные константы (не зависят от языка Word)
$sN = $doc.Styles.Item(-1)
$sN.Font.Name = 'Times New Roman'; $sN.Font.Size = 14
$sN.ParagraphFormat.SpaceBefore = 0; $sN.ParagraphFormat.SpaceAfter = 0
$sN.ParagraphFormat.LineSpacingRule = 0  # одинарный
$sN.ParagraphFormat.Alignment = 3
$sN.ParagraphFormat.FirstLineIndent = $word.CentimetersToPoints(1.25)
foreach ($id in -2, -3) {
  $h = $doc.Styles.Item($id)
  $h.Font.Name = 'Times New Roman'; $h.Font.Size = 14; $h.Font.Bold = $true
  $h.Font.Color = 0; $h.Font.Italic = $false
  $h.ParagraphFormat.SpaceBefore = 12; $h.ParagraphFormat.SpaceAfter = 6
  $h.ParagraphFormat.FirstLineIndent = 0
  $h.ParagraphFormat.KeepWithNext = $true
}
$doc.Styles.Item(-2).ParagraphFormat.Alignment = 1
$doc.Styles.Item(-3).ParagraphFormat.Alignment = 0
$doc.Styles.Item(-3).ParagraphFormat.LeftIndent = $word.CentimetersToPoints(1.25)

$sel = $word.Selection

function Reset-Para {
  $sel.Range.ListFormat.RemoveNumbers()
  $sel.Style = $doc.Styles.Item(-1)
  $sel.Font.Bold = $false; $sel.Font.Italic = $false; $sel.Font.Size = 14
}

# Печать текста с поддержкой **жирного** фрагмента
function Write-Rich([string]$t) {
  $parts = $t -split '\*\*'
  for ($i = 0; $i -lt $parts.Count; $i++) {
    if ($parts[$i].Length -eq 0) { continue }
    $sel.Font.Bold = (($i % 2) -eq 1)
    $sel.TypeText($parts[$i])
  }
  $sel.Font.Bold = $false
}

$table = New-Object System.Collections.ArrayList
$renum = $false; $n = 0
$emDash = [string][char]0x2014

function Flush-Table {
  if ($script:table.Count -eq 0) { return }
  $rows = $script:table.Count; $cols = $script:table[0].Count
  Reset-Para
  $sel.ParagraphFormat.FirstLineIndent = 0
  $t = $doc.Tables.Add($sel.Range, $rows, $cols)
  $t.Borders.Enable = 1
  $t.Range.Font.Size = 12
  $t.Range.ParagraphFormat.FirstLineIndent = 0
  $t.Range.ParagraphFormat.Alignment = 0
  $t.TopPadding = 1; $t.BottomPadding = 1
  for ($r = 1; $r -le $rows; $r++) {
    for ($c = 1; $c -le $cols; $c++) {
      $v = ''
      if ($c - 1 -lt $script:table[$r - 1].Count) { $v = $script:table[$r - 1][$c - 1] }
      $t.Cell($r, $c).Range.Text = $v
    }
  }
  $t.Rows.Item(1).Range.Font.Bold = $true
  $t.Rows.Item(1).Shading.BackgroundPatternColor = 0xD3EAD9  # светло-зелёный (BGR)
  $t.Rows.Item(1).HeadingFormat = $true
  $t.Rows.AllowBreakAcrossPages = $false
  $t.AutoFitBehavior(1); $t.AutoFitBehavior(2)
  # объединение пустых ячеек первого столбца с верхней
  for ($r = $rows; $r -ge 2; $r--) {
    if ($script:table[$r - 1][0] -eq '') { $t.Cell($r - 1, 1).Merge($t.Cell($r, 1)) }
  }
  $sel.EndKey(6) | Out-Null
  $script:table.Clear()
  $script:afterTable = $true
}
$afterTable = $false

foreach ($raw in $lines) {
  $line = $raw.TrimEnd()
  if ($line -eq '') { continue }
  if ($line.StartsWith('|')) {
    [void]$table.Add(@($line.Substring(1) -split '\|'))
    continue
  }
  Flush-Table
  Reset-Para
  # отступ после таблицы
  if ($afterTable) { $sel.ParagraphFormat.SpaceBefore = 8; $afterTable = $false }
  if ($line -eq '[PB]') { $sel.InsertBreak(7); continue }
  if ($line -eq '#renum') { $renum = $true; continue }
  if ($line -eq '#sp') { $sel.TypeParagraph(); continue }
  if ($line.StartsWith('[IMG ')) {
    # рисунок: [IMG путь|ширина_см]; относительный путь — от папки файла разметки
    $spec = $line.Substring(5).TrimEnd(']') -split '\|'
    $img = $spec[0].Trim()
    if (-not [System.IO.Path]::IsPathRooted($img)) { $img = Join-Path (Split-Path -Parent $Src) $img }
    $wcm = 16; if ($spec.Count -gt 1) { $wcm = [double]($spec[1].Trim() -replace ',', '.') }
    $sel.ParagraphFormat.Alignment = 1; $sel.ParagraphFormat.FirstLineIndent = 0
    $sel.ParagraphFormat.SpaceBefore = 6; $sel.ParagraphFormat.KeepWithNext = $true
    $pic = $sel.InlineShapes.AddPicture($img, $false, $true)
    $pic.LockAspectRatio = -1
    $pic.Width = [single]$word.CentimetersToPoints($wcm)
    $sel.TypeParagraph(); continue
  }
  if ($line.StartsWith('#C ') -or $line.StartsWith('#c ')) {
    $sel.ParagraphFormat.Alignment = 1; $sel.ParagraphFormat.FirstLineIndent = 0
    $sel.ParagraphFormat.SpaceAfter = 6
    $sel.Font.Bold = $line.StartsWith('#C ')
    $sel.TypeText($line.Substring(3)); $sel.Font.Bold = $false
    $sel.TypeParagraph(); continue
  }
  if ($line.StartsWith('#l ')) {
    $sel.ParagraphFormat.Alignment = 0; $sel.ParagraphFormat.FirstLineIndent = 0
    $sel.TypeText($line.Substring(3)); $sel.TypeParagraph(); continue
  }
  if ($line.StartsWith('## ')) { $sel.Style = $doc.Styles.Item(-3); $sel.TypeText($line.Substring(3)); $sel.TypeParagraph(); continue }
  if ($line.StartsWith('# ')) { $sel.Style = $doc.Styles.Item(-2); $sel.TypeText($line.Substring(2).ToUpper()); $sel.TypeParagraph(); continue }
  if ($line.StartsWith('!')) {
    $sel.ParagraphFormat.FirstLineIndent = 0; $sel.ParagraphFormat.SpaceAfter = 6
    $sel.Font.Italic = $true; $sel.Font.Size = 12
    $sel.TypeText($line.Substring(1)); $sel.TypeParagraph(); continue
  }
  if ($line.StartsWith('**') -and ($line.IndexOf('**', 2) -lt 0)) {
    $sel.ParagraphFormat.SpaceBefore = 6; $sel.ParagraphFormat.KeepWithNext = $true
    $sel.ParagraphFormat.Alignment = 0
    $sel.Font.Bold = $true; $sel.TypeText($line.Substring(2)); $sel.TypeParagraph(); continue
  }
  if ($line.StartsWith('=')) {
    # определение: термин до тире выделяется жирным
    $body = $line.Substring(1); $k = $body.IndexOf(' ' + $emDash + ' ')
    $colon = $body.IndexOf(': ')
    if ($colon -ge 0 -and ($k -lt 0 -or $colon -lt $k)) { $k = $colon }
    if ($k -gt 0) { Write-Rich ('**' + $body.Substring(0, $k) + '**' + $body.Substring($k)) } else { $sel.TypeText($body) }
    $sel.TypeParagraph(); continue
  }
  if ($line.StartsWith('- ')) {
    $sel.Range.ListFormat.ApplyBulletDefault()
    Write-Rich $line.Substring(2); $sel.TypeParagraph(); continue
  }
  if ($renum -and ($line -match '^\d+[^\s]*\.\s')) {
    $n++; $line = ($line -replace '^\d+[^\s]*\.', "$n.")
    $sel.ParagraphFormat.FirstLineIndent = 0
  }
  if ($renum) { $sel.ParagraphFormat.Alignment = 0 }
  Write-Rich $line
  $sel.TypeParagraph()
}
Flush-Table

# Номера страниц внизу по центру
$ftr = $doc.Sections.Item(1).Footers.Item(1)
$ftr.PageNumbers.Add(1, $false) | Out-Null
$ftr.Range.Font.Name = 'Times New Roman'; $ftr.Range.Font.Size = 12

$doc.SaveAs2($Out, 16)
$pdf = [System.IO.Path]::ChangeExtension($Out, '.pdf')
$doc.ExportAsFixedFormat($pdf, 17)
'PAGES=' + $doc.ComputeStatistics(2)
$doc.Close(); $word.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
'OK'
