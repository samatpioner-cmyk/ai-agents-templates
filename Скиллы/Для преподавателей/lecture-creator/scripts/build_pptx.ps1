param([string]$Spec, [string]$Out, [string]$ImgDir)
# Сборка презентации через PowerPoint COM. Код без кириллицы: весь текст берётся из JSON.
$ErrorActionPreference = 'Stop'
trap { try { $pres.Close() } catch {}; try { $pp.Quit() } catch {}; throw $_ }
$S = Get-Content -LiteralPath $Spec -Encoding UTF8 -Raw | ConvertFrom-Json

function C([string]$hex) { $r = [Convert]::ToInt32($hex.Substring(0,2),16); $g = [Convert]::ToInt32($hex.Substring(2,2),16); $b = [Convert]::ToInt32($hex.Substring(4,2),16); return $r + 256*$g + 65536*$b }
$DG = C '1E5E3B'; $GR = C '2E8B57'; $LG = C 'EAF4EE'; $GOLD = C 'C9A13B'; $TXT = C '1F2A24'; $GREY = C '5F6B65'; $WH = C 'FFFFFF'; $RED = C 'A8432F'; $LRED = C 'F8ECE8'; $LGOLD = C 'FBF5E6'
$FH = 'Cambria'; $FB = 'Calibri'
$SW = 960; $SH = 540; $M = 40

$pp = New-Object -ComObject PowerPoint.Application
$pres = $pp.Presentations.Add(0)
$pres.PageSetup.SlideWidth = $SW; $pres.PageSetup.SlideHeight = $SH
$warn = New-Object System.Collections.ArrayList

function New-Slide([int]$bg) {
  $sl = $pres.Slides.Add($pres.Slides.Count + 1, 12)
  $sl.FollowMasterBackground = 0
  $sl.Background.Fill.Solid(); $sl.Background.Fill.ForeColor.RGB = $bg
  return $sl
}

# Текст с поддержкой **жирных** фрагментов; абзацы разделяются символом CR
function Set-Rich($tr, [string]$text) {
  $plain = ''; $bold = @(); $parts = $text -split '\*\*'
  for ($i = 0; $i -lt $parts.Count; $i++) {
    if (($i % 2) -eq 1 -and $parts[$i].Length -gt 0) { $bold += ,@(($plain.Length + 1), $parts[$i].Length) }
    $plain += $parts[$i]
  }
  $tr.Text = $plain
  foreach ($b in $bold) { $tr.Characters($b[0], $b[1]).Font.Bold = -1 }
}

function Add-Text($sl, [string]$text, $l, $t, $w, $h, $size, $color, [bool]$bold = $false, [int]$align = 1, [string]$font = $FB, [int]$anchor = 1) {
  $s = $sl.Shapes.AddTextbox(1, $l, $t, $w, $h)
  $tf = $s.TextFrame; $tf.WordWrap = -1; $tf.AutoSize = 0
  $tf.MarginLeft = 0; $tf.MarginRight = 0; $tf.MarginTop = 2; $tf.MarginBottom = 2
  $tf.VerticalAnchor = $anchor
  $s.Height = [single]$h
  $tr = $tf.TextRange
  Set-Rich $tr $text
  $tr.Font.Name = $font; $tr.Font.Size = $size; $tr.Font.Color.RGB = $color
  if ($bold) { $tr.Font.Bold = -1 }
  $tr.ParagraphFormat.Alignment = $align
  return $s
}

function Add-Box($sl, [int]$type, $l, $t, $w, $h, $fill, $line = $null) {
  $s = $sl.Shapes.AddShape($type, $l, $t, $w, $h)
  $s.Fill.Solid(); $s.Fill.ForeColor.RGB = $fill
  if ($line -eq $null) { $s.Line.Visible = 0 } else { $s.Line.ForeColor.RGB = $line; $s.Line.Weight = 1 }
  $s.Shadow.Visible = 0
  if ($type -eq 5) { $s.Adjustments.Item(1) = 0.08 }
  $s.TextFrame.TextRange.Text = ''
  return $s
}

function Box-Text($s, [string]$text, $size, $color, [bool]$bold = $false, [int]$align = 1, [int]$anchor = 3, [string]$font = $FB) {
  $tf = $s.TextFrame; $tf.WordWrap = -1; $tf.AutoSize = 0
  $tf.MarginLeft = 10; $tf.MarginRight = 10; $tf.MarginTop = 6; $tf.MarginBottom = 6
  $tf.VerticalAnchor = $anchor
  $tr = $tf.TextRange; Set-Rich $tr $text
  $tr.Font.Name = $font; $tr.Font.Size = $size; $tr.Font.Color.RGB = $color
  if ($bold) { $tr.Font.Bold = -1 }
  $tr.ParagraphFormat.Alignment = $align
}

function Bulletize($tr, $color, [int]$after = 6) {
  $tr.ParagraphFormat.Bullet.Visible = -1
  $tr.ParagraphFormat.Bullet.Character = 8226
  $tr.ParagraphFormat.Bullet.Font.Color.RGB = $color
  $tr.ParagraphFormat.SpaceAfter = $after
  $tr.IndentLevel = 1
  $tr.Parent.Ruler.Levels.Item(1).FirstMargin = 0
  $tr.Parent.Ruler.Levels.Item(1).LeftMargin = 16
}

function Add-Title($sl, [string]$t) {
  [void](Add-Text $sl $t $M 22 ($SW - 2*$M) 56 28 $DG $true 1 $FH 3)
}
function Add-Num($sl) {
  [void](Add-Text $sl ([string]$sl.SlideIndex) ($SW - $M - 40) ($SH - 30) 40 20 11 $GREY $false 3)
}
function Add-Source($sl, $src) {
  if ($src) { [void](Add-Text $sl $src $M ($SH - 30) ($SW - 2*$M - 60) 20 11 $GREY $false 1) }
}
function Add-Note($sl, $note, $top, $h = 46) {
  if (-not $note) { return }
  $b = Add-Box $sl 5 $M $top ($SW - 2*$M) $h $LGOLD
  Box-Text $b $note 15 $TXT $false 1 3
}
function J($arr) { return ($arr -join [string][char]13) }

$totalQ = @($S | Where-Object { $_.type -eq 'divider' }).Count
$idx = 0
foreach ($d in $S) {
  $idx++
  switch ($d.type) {
    'title' {
      $sl = New-Slide $DG
      [void](Add-Box $sl 9 640 -60 420 420 $GR)
      [void](Add-Box $sl 9 760 300 260 260 $GOLD)
      [void](Add-Text $sl $d.title $M 110 620 100 36 $WH $true 1 $FH 4)
      $st = Add-Text $sl $d.subtitle $M 220 600 110 20 (C 'F3E3B5') $false 1 $FB 1
      [void](Add-Text $sl (J $d.info) $M 390 600 90 14 $WH $false 1)
    }
    'quote' {
      $sl = New-Slide $WH
      [void](Add-Text $sl ([string][char]0x201C) 90 30 160 200 160 $GOLD $true 1 $FH 1)
      [void](Add-Text $sl $d.text 140 140 680 150 34 $DG $false 1 $FH 3)
      $sl.Shapes.Item($sl.Shapes.Count).TextFrame.TextRange.Font.Italic = -1
      [void](Add-Text $sl $d.author 140 300 680 60 16 $GREY $false 1)
      Add-Num $sl
    }
    'divider' {
      $sl = New-Slide $DG
      $c = Add-Box $sl 9 $M 150 200 200 $GOLD
      Box-Text $c $d.num 96 $WH $true 2 3 $FH
      [void](Add-Text $sl (('{0:D2} / {1:D2}') -f [int]$d.num, $totalQ) 280 150 400 30 16 (C 'F3E3B5') $true 1)
      [void](Add-Text $sl $d.title 280 185 620 170 30 $WH $true 1 $FH 3)
      Add-Num $sl
    }
    'bullets' {
      $sl = New-Slide $WH; Add-Title $sl $d.title
      $lead = Add-Box $sl 5 $M 92 ($SW - 2*$M) 62 $LG
      Box-Text $lead $d.lead 17 $TXT $false 1 3
      $tb = Add-Text $sl (J $d.items) $M 176 590 300 20 $TXT
      Bulletize $tb.TextFrame.TextRange $GR 16
      $sd = Add-Box $sl 5 660 176 260 230 $DG
      Box-Text $sd ('**' + $d.side.h + '**' + [char]13 + $d.side.t) 16 $WH $false 1 1
      Add-Num $sl
    }
    'agenda' {
      $sl = New-Slide $WH; Add-Title $sl $d.title
      $n = $d.items.Count; $top = 96; $gap = 10
      $hh = [math]::Floor((400 - $gap*($n-1)) / $n)
      $fs = 20; if ($d.small) { $fs = 18 }
      for ($i = 0; $i -lt $n; $i++) {
        $y = $top + $i*($hh + $gap)
        $num = Add-Box $sl 5 $M $y 64 $hh $DG
        Box-Text $num ([string]($i+1)) 24 $WH $true 2 3 $FH
        $b = Add-Box $sl 5 ($M + 74) $y ($SW - 2*$M - 74) $hh $LG
        Box-Text $b $d.items[$i] $fs $TXT $false 1 3
      }
      Add-Num $sl
    }
    'stats' {
      $sl = New-Slide $WH; Add-Title $sl $d.title
      $n = $d.tiles.Count; $gap = 16; $tw = ($SW - 2*$M - $gap*($n-1)) / $n
      $th = 210; if ($d.timeline) { $th = 170 }
      for ($i = 0; $i -lt $n; $i++) {
        $t = $d.tiles[$i]; $x = $M + $i*($tw + $gap)
        $fill = $LG; if ($i -eq 0) { $fill = $DG }
        $fc = $DG; $lc = $TXT; if ($i -eq 0) { $fc = $WH; $lc = $WH }
        [void](Add-Box $sl 5 $x 100 $tw $th $fill)
        [void](Add-Text $sl $t.v ($x + 14) 110 ($tw - 28) 60 44 $fc $true 1 $FH 3)
        [void](Add-Text $sl $t.u ($x + 14) 168 ($tw - 28) 22 14 $fc $false 1)
        [void](Add-Text $sl $t.l ($x + 14) 192 ($tw - 28) 50 17 $lc $true 1)
        if ($t.d) { [void](Add-Text $sl $t.d ($x + 14) ($th + 60) ($tw - 28) 26 16 $(if ($i -eq 0) { (C 'F3E3B5') } else { $RED }) $true 1) }
      }
      if ($d.timeline) {
        $k = $d.timeline.Count; $y = 310; $tw2 = ($SW - 2*$M - 16*($k-1)) / $k
        [void](Add-Text $sl '' $M $y 10 10 10 $TXT)
        for ($i = 0; $i -lt $k; $i++) {
          $x = $M + $i*($tw2 + 16)
          $c = Add-Box $sl 51 $x $y $tw2 44 $GOLD
          Box-Text $c $d.timeline[$i].d 16 $WH $true 1 3
          [void](Add-Text $sl $d.timeline[$i].t ($x + 4) ($y + 56) ($tw2 - 10) 70 18 $TXT $false 1)
        }
      }
      if ($d.note) { Add-Note $sl $d.note 340 80 }
      Add-Source $sl $d.source; Add-Num $sl
    }
    'defs' {
      $sl = New-Slide $WH; Add-Title $sl $d.title
      $k = $d.defs.Count; $gap = 20; $bw = ($SW - 2*$M - $gap*($k-1)) / $k
      for ($i = 0; $i -lt $k; $i++) {
        $x = $M + $i*($bw + $gap)
        $hd = Add-Box $sl 5 $x 96 $bw 58 $DG
        Box-Text $hd $d.defs[$i].term 18 $WH $true 1 3 $FH
        $bd = Add-Box $sl 5 $x 160 $bw 200 $LG
        Box-Text $bd $d.defs[$i].text 19 $TXT $false 1 1
      }
      Add-Note $sl $d.note 380 70
      Add-Num $sl
    }
    'table' {
      $sl = New-Slide $WH; Add-Title $sl $d.title
      $rows = $d.rows.Count; $cols = $d.rows[0].Count
      $tw = $SW - 2*$M; $avail = 380; if ($d.note) { $avail = 320 }
      $shp = $sl.Shapes.AddTable($rows, $cols, $M, 96, $tw, $avail)
      $tb = $shp.Table
      $tb.ApplyStyle('{5940675A-B579-460E-94D1-54222C63F5DA}', $false)
      $sum = 0; foreach ($x in $d.widths) { $sum += $x }
      for ($c = 1; $c -le $cols; $c++) { $tb.Columns.Item($c).Width = [single]($tw * $d.widths[$c-1] / $sum) }
      for ($r = 1; $r -le $rows; $r++) {
        for ($c = 1; $c -le $cols; $c++) {
          $cell = $tb.Cell($r, $c); $tr = $cell.Shape.TextFrame.TextRange
          $tr.Text = $d.rows[$r-1][$c-1]
          $tr.Font.Name = $FB; $tr.Font.Size = 17; $tr.Font.Color.RGB = $TXT
          $cell.Shape.TextFrame.MarginLeft = 8; $cell.Shape.TextFrame.MarginTop = 5; $cell.Shape.TextFrame.MarginBottom = 5
          $cell.Shape.Fill.Solid()
          if ($r -eq 1) { $cell.Shape.Fill.ForeColor.RGB = $DG; $tr.Font.Color.RGB = $WH; $tr.Font.Bold = -1; $tr.Font.Size = 18 }
          elseif ($c -eq 1) { $cell.Shape.Fill.ForeColor.RGB = $LG; $tr.Font.Bold = -1 }
          else { $cell.Shape.Fill.ForeColor.RGB = $WH }
          foreach ($bi in 1,2,3,4) { $cell.Borders.Item($bi).ForeColor.RGB = (C 'B9D3C3'); $cell.Borders.Item($bi).Weight = 1 }
        }
      }
      for ($r = 1; $r -le $rows; $r++) { $tb.Rows.Item($r).Height = 20 }
      $bottom = $shp.Top + $shp.Height
      if ($bottom -gt 430 -and $d.note) { [void]$warn.Add("slide $idx table bottom $bottom") }
      if ($bottom -gt 495) { [void]$warn.Add("slide $idx table bottom $bottom") }
      if ($d.note) { Add-Note $sl $d.note ($bottom + 20) 56 }
      Add-Num $sl
    }
    'cards' {
      $sl = New-Slide $WH; Add-Title $sl $d.title
      $n = $d.cards.Count; $cols = [int]$d.cols; $rowsN = [math]::Ceiling($n / $cols)
      $gap = 16; $cw = ($SW - 2*$M - $gap*($cols-1)) / $cols
      $areaH = 330; if (-not $d.note) { $areaH = 390 }
      $ch = ($areaH - $gap*($rowsN-1)) / $rowsN
      for ($i = 0; $i -lt $n; $i++) {
        $r = [math]::Floor($i / $cols); $c = $i % $cols
        $x = $M + $c*($cw + $gap); $y = 96 + $r*($ch + $gap)
        [void](Add-Box $sl 5 $x $y $cw $ch $LG)
        $ci = Add-Box $sl 9 ($x + 12) ($y + 12) 34 34 $GR
        Box-Text $ci ([string]($i+1)) 15 $WH $true 2 3
        $ci.TextFrame.MarginLeft = 0; $ci.TextFrame.MarginRight = 0
        [void](Add-Text $sl $d.cards[$i].h ($x + 56) ($y + 10) ($cw - 66) 40 17 $DG $true 1 $FB 3)
        [void](Add-Text $sl $d.cards[$i].t ($x + 14) ($y + 54) ($cw - 28) ($ch - 60) 17 $TXT $false 1)
      }
      if ($d.note) { Add-Note $sl $d.note 440 50 }
      Add-Num $sl
    }
    'two' {
      $sl = New-Slide $WH; Add-Title $sl $d.title
      $gap = 24; $cw = ($SW - 2*$M - $gap) / 2
      $ch = 370; if ($d.note) { $ch = 310 }
      $hc1 = $DG; $hc2 = $GOLD; $bc1 = $LG; $bc2 = $LGOLD
      if ($d.color -eq 'threat') { $hc1 = $RED; $bc1 = $LRED; $hc2 = $DG; $bc2 = $LG }
      if ($d.color -eq 'pair') { $hc1 = $RED; $bc1 = $LRED; $hc2 = $GR; $bc2 = $LG }
      $sides = @(@($d.left, $hc1, $bc1), @($d.right, $hc2, $bc2))
      for ($i = 0; $i -lt 2; $i++) {
        $x = $M + $i*($cw + $gap); $p = $sides[$i]
        $hd = Add-Box $sl 5 $x 96 $cw 46 $p[1]
        Box-Text $hd $p[0].h 19 $WH $true 1 3 $FH
        [void](Add-Box $sl 5 $x 148 $cw ($ch - 52) $p[2])
        $tb = Add-Text $sl (J $p[0].items) ($x + 14) 160 ($cw - 28) ($ch - 74) 18 $TXT
        Bulletize $tb.TextFrame.TextRange $p[1] 8
      }
      if ($d.note) { Add-Note $sl $d.note 420 64 }
      Add-Num $sl
    }
    'levels' {
      $sl = New-Slide $WH; Add-Title $sl $d.title
      $cx = 210; $cy = 280
      $sizes = @(340, 240, 140); $fills = @($LG, (C 'BFDCCB'), $DG)
      for ($i = 0; $i -lt 3; $i++) { $s = $sizes[$i]; [void](Add-Box $sl 9 ($cx - $s/2) ($cy - $s/2) $s $s $fills[$i]) }
      $lbl = @(@(($cy - 155), $DG), @(($cy - 105), $DG), @(($cy - 12), $WH))
      for ($i = 0; $i -lt 3; $i++) { [void](Add-Text $sl $d.levels[$i].name ($cx - 80) $lbl[$i][0] 160 24 15 $lbl[$i][1] $true 2) }
      for ($i = 0; $i -lt 3; $i++) {
        $y = 104 + $i*112
        $hd = Add-Box $sl 5 420 $y 500 100 $(if ($i -eq 2) { $DG } else { $LG })
        $tc = $TXT; if ($i -eq 2) { $tc = $WH }
        Box-Text $hd ('**' + $d.levels[$i].name + '**' + [char]13 + $d.levels[$i].text) 15 $tc $false 1 3
      }
      if ($d.note) { [void](Add-Text $sl $d.note $M 460 ($SW - 2*$M) 40 14 $GREY $false 1) }
      Add-Num $sl
    }
    'bars' {
      $sl = New-Slide $WH; Add-Title $sl $d.title
      $max = 0; foreach ($b in $d.bars) { if ($b.v -gt $max) { $max = $b.v } }
      $x0 = $M + 110; $bwMax = 400; $n = $d.bars.Count
      for ($i = 0; $i -lt $n; $i++) {
        $b = $d.bars[$i]; $y = 110 + $i*82
        [void](Add-Text $sl $b.l $M $y 100 40 17 $TXT $true 1 $FB 3)
        $len = [math]::Max(4, $bwMax * $b.v / $max)
        [void](Add-Box $sl 1 $x0 ($y + 4) $len 32 $(if ($i -eq 0) { $DG } else { $GR }))
        $vs = ([string]$b.v).Replace('.', ',')
        if ($vs -notmatch ',') { $vs += ',0' }
        if ($b.vs) { $vs = [string]$b.vs }
        [void](Add-Text $sl ($vs + '  (' + $b.d + ')') ($x0 + $len + 8) $y 150 40 16 $TXT $false 1 $FB 3)
      }
      [void](Add-Text $sl $d.axis $M 440 400 22 12 $GREY $false 1)
      $sd = Add-Box $sl 5 680 110 240 240 $LGOLD
      Box-Text $sd ('**' + $d.side.h + '**' + [char]13 + (J $d.side.lines)) 16 $TXT $false 1 1
      $sd.TextFrame.TextRange.Paragraphs(1).Font.Color.RGB = $DG
      $sd.TextFrame.TextRange.ParagraphFormat.SpaceAfter = 10
      Add-Source $sl $d.source; Add-Num $sl
    }
    'statsbars' {
      $sl = New-Slide $WH; Add-Title $sl $d.title
      $tw = 200; $th = 130; $gap = 14
      for ($i = 0; $i -lt 4; $i++) {
        $t = $d.tiles[$i]; $x = $M + ($i % 2)*($tw + $gap); $y = 96 + [math]::Floor($i / 2)*($th + $gap)
        $fill = $LG; $fc = $DG; $lc = $TXT
        if ($i -eq 0) { $fill = $DG; $fc = $WH; $lc = $WH }
        [void](Add-Box $sl 5 $x $y $tw $th $fill)
        [void](Add-Text $sl $t.v ($x + 12) ($y + 8) ($tw - 24) 52 40 $fc $true 1 $FH 3)
        [void](Add-Text $sl $t.u ($x + 12) ($y + 60) ($tw - 24) 20 14 $fc $false 1)
        [void](Add-Text $sl $t.l ($x + 12) ($y + 82) ($tw - 24) 40 14 $lc $true 1)
      }
      $bx = 490; [void](Add-Text $sl $d.barsTitle $bx 96 430 26 18 $DG $true 1 $FH)
      for ($i = 0; $i -lt $d.bars.Count; $i++) {
        $b = $d.bars[$i]; $y = 134 + $i*84
        [void](Add-Text $sl $b.l $bx $y 430 24 16 $TXT $false 1)
        [void](Add-Box $sl 1 $bx ($y + 28) 360 26 $LG)
        [void](Add-Box $sl 1 $bx ($y + 28) (360 * $b.v / 100) 26 $(if ($i -eq 0) { $DG } elseif ($i -eq 1) { $GR } else { $GOLD }))
        [void](Add-Text $sl (([string]$b.v).Replace('.', ',') + ' %') ($bx + 366) ($y + 26) 64 30 16 $TXT $true 1 $FB 3)
      }
      Add-Note $sl $d.note 400 44
      Add-Source $sl $d.source; Add-Num $sl
    }
    'calc' {
      $sl = New-Slide $WH; Add-Title $sl $d.title
      for ($i = 0; $i -lt $d.formulas.Count; $i++) {
        $x = $M + $i*450
        $f = Add-Box $sl 5 $x 96 430 64 $DG
        Box-Text $f ($d.formulas[$i].name + ' = ' + $d.formulas[$i].f) 19 $WH $true 2 3 $FH
      }
      for ($i = 0; $i -lt $d.rows.Count; $i++) {
        $x = $M + $i*450
        $b = Add-Box $sl 5 $x 176 430 190 $LG
        Box-Text $b ('**' + $d.rows[$i].h + '**' + [char]13 + (J $d.rows[$i].lines)) 20 $TXT $false 1 1
        $b.TextFrame.TextRange.Paragraphs(1).Font.Color.RGB = $DG
        $b.TextFrame.TextRange.ParagraphFormat.SpaceAfter = 10
      }
      Add-Note $sl $d.conclusion 396 70
      Add-Num $sl
    }
    'matrix' {
      $sl = New-Slide $WH; Add-Title $sl $d.title
      $x0 = $M + 140; $cw = ($SW - $M - $x0 - 14) / 2; $ch = 140
      for ($c = 0; $c -lt 2; $c++) { $h = Add-Box $sl 5 ($x0 + $c*($cw + 14)) 96 $cw 40 $(if ($c -eq 0) { $DG } else { $GOLD }); Box-Text $h $d.colh[$c] 16 $WH $true 2 3 }
      for ($r = 0; $r -lt 2; $r++) {
        $y = 146 + $r*($ch + 12)
        $h = Add-Box $sl 5 $M $y 130 $ch $(if ($r -eq 0) { $RED } else { $GR }); Box-Text $h $d.rowh[$r] 17 $WH $true 2 3 $FH
        for ($c = 0; $c -lt 2; $c++) {
          $b = Add-Box $sl 5 ($x0 + $c*($cw + 14)) $y $cw $ch $(if ($r -eq 0) { $LRED } else { $LG })
          Box-Text $b $d.cells[$r][$c] 16 $TXT $false 1 3
        }
      }
      Add-Note $sl $d.note 452 44
      Add-Num $sl
    }
    'concentration' {
      $sl = New-Slide $WH; Add-Title $sl $d.title
      $x0 = $M; $bw = 520
      for ($i = 0; $i -lt $d.bars.Count; $i++) {
        $b = $d.bars[$i]; $y = 110 + $i*90
        [void](Add-Text $sl $b.l $x0 $y 400 24 16 $TXT $true 1)
        [void](Add-Box $sl 1 $x0 ($y + 28) $bw 32 $LG)
        $fill = $GR; if ($b.v -gt $d.threshold) { $fill = $RED }
        [void](Add-Box $sl 1 $x0 ($y + 28) ($bw * $b.v / 100) 32 $fill)
        [void](Add-Text $sl ([string]$b.v + ' %') ($x0 + $bw * $b.v / 100 + 8) ($y + 26) 70 34 18 $TXT $true 1 $FB 3)
      }
      $tx = $x0 + $bw * $d.threshold / 100
      $ln = $sl.Shapes.AddLine($tx, 100, $tx, 380); $ln.Line.ForeColor.RGB = $GOLD; $ln.Line.Weight = 2.5; $ln.Line.DashStyle = 4
      [void](Add-Text $sl $d.thresholdLabel ($tx + 6) 384 220 22 14 (C '8A6A1F') $true 1)
      $sd = Add-Box $sl 5 640 110 280 290 $LRED
      Box-Text $sd ('**' + $d.side.h + '**' + [char]13 + (J $d.side.lines)) 16 $TXT $false 1 1
      $sd.TextFrame.TextRange.Paragraphs(1).Font.Color.RGB = $RED
      $sd.TextFrame.TextRange.ParagraphFormat.SpaceAfter = 10
      [void](Add-Text $sl $d.note $M 430 ($SW - 2*$M) 44 14 $GREY $false 1)
      Add-Num $sl
    }
    'process' {
      $sl = New-Slide $WH; Add-Title $sl $d.title
      $n = $d.steps.Count; $gap = 6; $stw = ($SW - 2*$M - $gap*($n-1)) / $n
      for ($i = 0; $i -lt $n; $i++) {
        $x = $M + $i*($stw + $gap)
        $t = 52; if ($i -eq 0) { $t = 51 }
        $s = Add-Box $sl $t $x 150 $stw 120 $(if ($i % 2 -eq 0) { $DG } else { $GR })
        $s.Adjustments.Item(1) = 0.25
        [void](Add-Text $sl ([string]($i+1)) ($x + 10) 108 $stw 34 28 $GOLD $true 1 $FH 3)
        $tb = Add-Text $sl $d.steps[$i] ($x + 20) 158 ($stw - 34) 104 15 $WH $true 2 $FB 3
      }
      Add-Note $sl $d.note 310 90
      Add-Num $sl
    }
    'icom' {
      # Функциональный блок IDEF0 со стрелками: вход слева, управление сверху, выход справа, механизм снизу
      $sl = New-Slide $WH; Add-Title $sl $d.title
      $bx = 360; $by = 220; $bw = 240; $bh = 110
      $blk = Add-Box $sl 1 $bx $by $bw $bh $DG
      Box-Text $blk $d.block 18 $WH $true 2 3 $FH
      $arrows = @(
        @(210, ($by + $bh/2), $bx, ($by + $bh/2)),
        @(($bx + $bw/2), 140, ($bx + $bw/2), $by),
        @(($bx + $bw), ($by + $bh/2), 750, ($by + $bh/2)),
        @(($bx + $bw/2), 410, ($bx + $bw/2), ($by + $bh))
      )
      foreach ($a in $arrows) {
        $ln = $sl.Shapes.AddLine($a[0], $a[1], $a[2], $a[3])
        $ln.Line.ForeColor.RGB = $GOLD; $ln.Line.Weight = 3; $ln.Line.EndArrowheadStyle = 2
      }
      $lb = Add-Box $sl 5 $M 190 165 170 $LG; Box-Text $lb $d.i 14 $TXT $false 1 3
      $lb = Add-Box $sl 5 755 190 165 170 $LG; Box-Text $lb $d.o 14 $TXT $false 1 3
      $lb = Add-Box $sl 5 240 92 480 46 $LGOLD; Box-Text $lb $d.c 14 $TXT $false 2 3
      $lb = Add-Box $sl 5 240 412 480 46 $LGOLD; Box-Text $lb $d.m 14 $TXT $false 2 3
      if ($d.note) { [void](Add-Text $sl $d.note $M 470 ($SW - 2*$M) 40 14 $GREY $false 1) }
      Add-Num $sl
    }
    'selfstudy' {
      # Вопросы для самостоятельного изучения (из РП): до 4 — одна колонка, 5–8 — две
      $sl = New-Slide $WH; Add-Title $sl $d.title
      $top = 92
      if ($d.lead) { $lb = Add-Box $sl 5 $M 92 ($SW - 2*$M) 46 $LG; Box-Text $lb $d.lead 16 $TXT $false 1 3; $top = 150 }
      $n = $d.items.Count; $ncol = 1; if ($n -gt 4) { $ncol = 2 }
      $nrow = [math]::Ceiling($n / $ncol); $gap = 10
      $bottom = 476; if ($d.note) { $bottom = 410 }
      $hh = [math]::Min(96, [math]::Floor(($bottom - $top - $gap*($nrow - 1)) / $nrow))
      $cw = ($SW - 2*$M - 16*($ncol - 1)) / $ncol
      $fs = 18; if ($ncol -eq 2) { $fs = 15 }
      for ($i = 0; $i -lt $n; $i++) {
        $col = [math]::Floor($i / $nrow); $row = $i % $nrow
        $x = $M + $col*($cw + 16); $y = $top + $row*($hh + $gap)
        $num = Add-Box $sl 5 $x $y 48 $hh $GOLD
        Box-Text $num ([string]($i+1)) 20 $WH $true 2 3 $FH
        $b = Add-Box $sl 5 ($x + 56) $y ($cw - 56) $hh $LGOLD
        Box-Text $b $d.items[$i] $fs $TXT $false 1 3
      }
      Add-Note $sl $d.note 422
      Add-Num $sl
    }
    'next' {
      $sl = New-Slide $WH; Add-Title $sl $d.title
      $hd = Add-Box $sl 5 $M 96 ($SW - 2*$M) 52 $DG
      Box-Text $hd $d.h 20 $WH $true 1 3 $FH
      [void](Add-Text $sl $d.t $M 162 ($SW - 2*$M) 120 19 $TXT $false 1)
      $th = Add-Box $sl 5 $M 296 ($SW - 2*$M) 170 $LGOLD
      Box-Text $th ('**' + $d.tasksH + '**' + [char]13 + (J $d.tasks)) 19 $TXT $false 1 1
      $tr = $th.TextFrame.TextRange
      for ($p = 2; $p -le $tr.Paragraphs().Count; $p++) { $pp2 = $tr.Paragraphs($p); $pp2.ParagraphFormat.Bullet.Visible = -1; $pp2.ParagraphFormat.Bullet.Character = 8226 }
      $tr.ParagraphFormat.SpaceAfter = 8
      $tr.Paragraphs(1).Font.Color.RGB = $DG
      Add-Num $sl
    }
  }
}

# Проверка переполнения текстом
foreach ($sl in $pres.Slides) {
  foreach ($q in $sl.Shapes) {
    if ($q.HasTextFrame -and $q.TextFrame.HasText) {
      $bh = $q.TextFrame.TextRange.BoundHeight
      if ($bh -gt $q.Height + 2) { [void]$warn.Add(('slide {0}: overflow {1:N0} > {2:N0} : {3}' -f $sl.SlideIndex, $bh, $q.Height, $q.TextFrame.TextRange.Text.Substring(0, [math]::Min(30, $q.TextFrame.TextRange.Text.Length)))) }
      if ($q.Top + [math]::Max($bh, $q.Height) -gt $SH - 4) { [void]$warn.Add("slide $($sl.SlideIndex): bottom edge") }
    }
  }
}
$pres.SaveAs($Out)
if ($ImgDir) { foreach ($sl in $pres.Slides) { $sl.Export((Join-Path $ImgDir ('slide-{0:D2}.png' -f $sl.SlideIndex)), 'PNG', 1280, 720) } }
'SLIDES=' + $pres.Slides.Count
$warn
$pres.Close(); $pp.Quit()
