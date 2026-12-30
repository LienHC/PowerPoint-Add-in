# 畫出功能區圖示 src\icons\*.png（64x64，圖示內不含文字）
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$dir = Join-Path (Split-Path $PSScriptRoot -Parent) 'src\icons'
New-Item -ItemType Directory -Force $dir | Out-Null

$ink = '#44546A'; $blue = '#2B7CD3'; $sky = '#CFE4F7'; $grey = '#A6ADB8'; $pale = '#ECEFF3'
$orange = '#E8710A'; $green = '#2E9E5B'; $white = '#FFFFFF'
function C($h) { [Drawing.ColorTranslator]::FromHtml($h) }
function Br($h) { New-Object Drawing.SolidBrush (C $h) }
function Pn($h, $w) { $p = New-Object Drawing.Pen (C $h), $w; $p.LineJoin = 'Round'; $p.StartCap = 'Round'; $p.EndCap = 'Round'; $p }
function Pts($a) { $r = @(); for ($i = 0; $i -lt $a.Count; $i += 2) { $r += New-Object Drawing.PointF $a[$i], $a[$i + 1] }; , [Drawing.PointF[]]$r }
function Round([single]$x, [single]$y, [single]$w, [single]$h, [single]$r) {
    $p = New-Object Drawing.Drawing2D.GraphicsPath; [single]$d = 2 * $r
    $p.AddArc($x, $y, $d, $d, 180, 90); $p.AddArc($x + $w - $d, $y, $d, $d, 270, 90)
    $p.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90); $p.AddArc($x, $y + $h - $d, $d, $d, 90, 90)
    $p.CloseFigure(); $p
}
# 一張小圖：外框、太陽、山
function Picture($g, $x, $y, $w, $h, $back, $line, $hill) {
    $p = Round $x $y $w $h 1.5
    $g.FillPath((Br $back), $p)
    $s = $g.Save(); $g.SetClip($p)
    $g.FillPolygon((Br $hill), (Pts @($x, ($y + $h), $x, ($y + $h * .8), ($x + $w * .33), ($y + $h * .45), ($x + $w * .55), ($y + $h * .7), ($x + $w * .72), ($y + $h * .55), ($x + $w), ($y + $h * .85), ($x + $w), ($y + $h))))
    $g.FillEllipse((Br $hill), $x + $w * .66, $y + $h * .16, $h * .2, $h * .2)
    $g.Restore($s)
    $g.DrawPath((Pn $line 1.6), $p)
}
function Handles($g, $x, $y, $w, $h) {
    foreach ($q in @(@($x, $y), @(($x + $w), $y), @($x, ($y + $h)), @(($x + $w), ($y + $h)))) {
        $g.FillRectangle((Br $white), $q[0] - 2, $q[1] - 2, 4, 4); $g.DrawRectangle((Pn $ink 1.4), $q[0] - 2, $q[1] - 2, 4, 4)
    }
}
function Icon($name, [scriptblock]$draw) {
    $big = New-Object Drawing.Bitmap 256, 256
    $g = [Drawing.Graphics]::FromImage($big); $g.SmoothingMode = 'AntiAlias'; $g.ScaleTransform(8, 8)   # 以 32x32 的座標作畫
    & $draw $g; $g.Dispose()
    $bmp = New-Object Drawing.Bitmap 64, 64
    $g = [Drawing.Graphics]::FromImage($bmp); $g.InterpolationMode = 'HighQualityBicubic'; $g.PixelOffsetMode = 'HighQuality'
    $g.DrawImage($big, 0, 0, 64, 64); $g.Dispose()
    $bmp.Save((Join-Path $dir "$name.png"), [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose(); $big.Dispose()
}

Icon 'replace' { param($g)
    Picture $g 2 3 16 12 $pale $grey $grey
    Picture $g 12 16 18 13 $sky $blue $blue
    $g.DrawArc((Pn $orange 2.4), 14, 6, 11, 11, 270, 80)
    $g.FillPolygon((Br $orange), (Pts @(21.3, 9.6, 28.7, 9.6, 25, 14.4)))
}
Icon 'dim' { param($g)
    Picture $g 2 6 28 20 $sky $blue $blue
    $s = $g.Save(); $g.SetClip((Round 2 6 28 20 1.5)); $g.FillRectangle((New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(205, 38, 46, 60))), 16, 5, 15, 22); $g.Restore($s)
    $g.DrawPath((Pn $ink 1.6), (Round 2 6 28 20 1.5))
    $g.DrawLine((Pn $white 1.6), 16, 6.8, 16, 25.2)
}
Icon 'import' { param($g)
    Picture $g 2 2 13 10 $sky $blue $blue; Picture $g 17 2 13 10 $sky $blue $blue; Picture $g 2 14 13 10 $sky $blue $blue
    $g.FillEllipse((Br $green), 16, 14, 15, 15)
    $g.DrawLine((Pn $white 2.4), 23.5, 17.8, 23.5, 25.2); $g.DrawLine((Pn $white 2.4), 19.8, 21.5, 27.2, 21.5)
}
Icon 'unify' { param($g)
    foreach ($q in @(@(6, 6), @(18.5, 6), @(6, 18.5), @(18.5, 18.5))) { $p = Round $q[0] $q[1] 10 10 1.2; $g.FillPath((Br $sky), $p); $g.DrawPath((Pn $blue 1.6), $p) }
    $d = Pn $orange 1.6
    $g.DrawLine($d, 2.6, 2, 2.6, 30); $g.DrawLine($d, 2, 2.6, 30, 2.6)
}
Icon 'spreadh' { param($g)
    foreach ($x in 5, 13, 21) { $p = Round $x 9 6 14 1; $g.FillPath((Br $sky), $p); $g.DrawPath((Pn $blue 1.6), $p) }
    $d = Pn $orange 2; $g.DrawLine($d, 1.5, 4, 1.5, 28); $g.DrawLine($d, 30.5, 4, 30.5, 28)
}
Icon 'spreadv' { param($g)
    foreach ($y in 5, 13, 21) { $p = Round 9 $y 14 6 1; $g.FillPath((Br $sky), $p); $g.DrawPath((Pn $blue 1.6), $p) }
    $d = Pn $orange 2; $g.DrawLine($d, 4, 1.5, 28, 1.5); $g.DrawLine($d, 4, 30.5, 28, 30.5)
}
foreach ($v in @(@('frameblue', '#0070C0'), @('frameblack', '#000000'), @('framered', '#FF0000'))) {
    $script:edge = $v[1]
    Icon $v[0] { param($g)
        Picture $g 6 9 20 14 $pale $grey $grey
        $p = Pn $script:edge 4; $p.LineJoin = 'Miter'; $g.DrawRectangle($p, 3, 6, 26, 20)
    }
}
Icon 'pageno' { param($g)
    $p = Round 9 2 20 24 1.5; $g.FillPath((Br $sky), $p); $g.DrawPath((Pn $blue 1.8), $p)
    $p = Round 3 6 20 24 1.5; $g.FillPath((Br $white), $p); $g.DrawPath((Pn $ink 1.8), $p)
    $g.FillRectangle((Br $orange), 13.5, 21.5, 7, 6)
}
Icon 'fonts' { param($g)
    foreach ($y in 5, 13, 21) { $g.DrawLine((Pn $blue 3.4), 4, $y, $(if ($y -eq 21) { 11 } else { 20 }), $y) }
    $g.DrawLine((Pn $ink 3.2), 28.5, 7, 21, 18)
    $g.FillPolygon((Br $orange), (Pts @(18, 17.5, 23.5, 21, 21.5, 26.5, 13.5, 28.5, 16, 24)))
}
Icon 'batch' { param($g)
    $g.FillPolygon((Br '#F2B84B'), (Pts @(2, 6, 11, 6, 13.5, 9, 26, 9, 26, 25, 2, 25)))
    Picture $g 12 14 18 14 $sky $blue $blue
}
Icon 'crop' { param($g)
    $g.FillRectangle((Br $sky), 9, 9, 14, 14)
    $d = Pn $ink 3; $d.StartCap = 'Flat'; $d.EndCap = 'Flat'
    $g.DrawLines($d, (Pts @(8, 2, 8, 24, 30, 24))); $o = Pn $orange 3; $o.StartCap = 'Flat'; $o.EndCap = 'Flat'
    $g.DrawLines($o, (Pts @(2, 8, 24, 8, 24, 30)))
}
Icon 'check' { param($g)
    $p = Round 5 3 20 26 1.5; $g.FillPath((Br $white), $p); $g.DrawPath((Pn $ink 1.8), $p)
    foreach ($y in 9, 14) { $g.DrawLine((Pn $grey 2), 9.5, $y, 20.5, $y) }
    $g.FillEllipse((Br $green), 14, 14, 17, 17)
    $g.DrawLines((Pn $white 2.6), (Pts @(18.3, 22.8, 21.4, 25.8, 26.8, 19.4)))
}
Icon 'copyplace' { param($g)
    $d = Pn $ink 1.6; $d.DashStyle = 'Dash'; $d.DashCap = 'Flat'
    $g.DrawRectangle($d, 4, 13, 18, 14); Handles $g 4 13 18 14
    $g.DrawLine((Pn $orange 2.6), 14, 19, 24.5, 8.5); $g.FillPolygon((Br $orange), (Pts @(29, 4, 27.6, 12.2, 20.8, 5.4)))
}
Icon 'pasteplace' { param($g)
    $g.FillRectangle((Br $sky), 4, 13, 18, 14); $g.DrawRectangle((Pn $blue 1.6), 4, 13, 18, 14); Handles $g 4 13 18 14
    $g.DrawLine((Pn $orange 2.6), 28, 5, 18.5, 14.5); $g.FillPolygon((Br $orange), (Pts @(13, 20, 14.4, 11.8, 21.2, 18.6)))
}
foreach ($v in @(@('blue', '#002060'), @('red', '#FF0000'))) {
    $script:fill = $v[1]
    Icon $v[0] { param($g)
        $g.FillPath((Br $script:fill), (Round 2 6 28 20 2))
        $g.DrawLine((Pn $white 2.6), 8, 13, 24, 13); $g.DrawLine((Pn $white 2.6), 11.5, 19, 20.5, 19)
    }
}
"完成：$dir"
