# ILLSim brand + ribbon icons
#   pwsh -File tools\make-icons.ps1
# Draws every icon on a 128px canvas and saves downscaled PNGs to assets\icons\
#   <name>.png      32 px  (normal ribbon buttons)
#   <name>_L.png    64 px  (large ribbon buttons)
# plus assets\logo-512.png for the README and releases.
# Same design system as ILLXL: slate strokes + blue accent, mid-tones that read on light AND dark Office themes.
# Logo: "ILL" over "SIM" on the navy-to-blue tile, with a faint bell curve behind.
Add-Type -AssemblyName System.Drawing
$ErrorActionPreference = 'Stop'
$out = Join-Path $PSScriptRoot '..\assets\icons'
New-Item -ItemType Directory -Force $out | Out-Null

function C([string]$hex) { [Drawing.ColorTranslator]::FromHtml($hex) }
$INK = C '#8A94A6'; $BLUE = C '#3B82F6'; $NAVY = C '#0F172A'; $LOGOBLUE = C '#2563EB'; $CYAN = C '#38BDF8'
$GREEN = C '#22C55E'; $RED = C '#EF4444'; $AMBER = C '#F59E0B'; $WHITE = C '#FFFFFF'
$W = 10
$FONT = 'Segoe UI Semibold'

function RoundRect([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $p = New-Object Drawing.Drawing2D.GraphicsPath
    $p.AddArc($x, $y, 2 * $r, 2 * $r, 180, 90); $p.AddArc($x + $w - 2 * $r, $y, 2 * $r, 2 * $r, 270, 90)
    $p.AddArc($x + $w - 2 * $r, $y + $h - 2 * $r, 2 * $r, 2 * $r, 0, 90); $p.AddArc($x, $y + $h - 2 * $r, 2 * $r, 2 * $r, 90, 90)
    $p.CloseFigure(); $p
}
function Brush($color, [int]$alpha = 255) { New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb($alpha, $color)) }
function NewPen($color, [float]$w = $W, [int]$alpha = 255) {
    $p = New-Object Drawing.Pen ([Drawing.Color]::FromArgb($alpha, $color)), $w
    $p.StartCap = 'Round'; $p.EndCap = 'Round'; $p.LineJoin = 'Round'; $p
}
function Fill($cv, $color, [float]$x, [float]$y, [float]$w, [float]$h, [float]$r = 10, [int]$alpha = 255) {
    $cv.FillPath((Brush $color $alpha), (RoundRect $x $y $w $h $r))
}
function Stroke($cv, $color, [float]$width, [float]$x, [float]$y, [float]$w, [float]$h, [float]$r = 10) {
    $cv.DrawPath((NewPen $color $width), (RoundRect $x $y $w $h $r))
}
function Txt($cv, [string]$t, [float]$size, $color, [float]$cx, [float]$cy, [string]$font = $FONT, [string]$style = 'Regular') {
    $f = New-Object Drawing.Font $font, $size, ([Drawing.FontStyle]$style), ([Drawing.GraphicsUnit]::Pixel)
    $sf = New-Object Drawing.StringFormat; $sf.Alignment = 'Center'; $sf.LineAlignment = 'Center'
    $cv.DrawString($t, $f, (Brush $color), ([Drawing.RectangleF]::new($cx - 200, $cy - 200, 400, 400)), $sf)
}
function Line($cv, $color, [float]$w, [float[]]$pts, [switch]$Arrow, [int]$alpha = 255) {
    $pen = NewPen $color $w $alpha
    if ($Arrow) { $pen.CustomEndCap = New-Object Drawing.Drawing2D.AdjustableArrowCap 2.6, 2.6 }
    $p = for ($i = 0; $i -lt $pts.Count; $i += 2) { [Drawing.PointF]::new($pts[$i], $pts[$i + 1]) }
    $cv.DrawLines($pen, [Drawing.PointF[]]$p)
}
function Poly($cv, $color, [float[]]$pts, [int]$alpha = 255) {
    $p = for ($i = 0; $i -lt $pts.Count; $i += 2) { [Drawing.PointF]::new($pts[$i], $pts[$i + 1]) }
    $cv.FillPolygon((Brush $color $alpha), [Drawing.PointF[]]$p)
}
function Dot($cv, $color, [float]$cx, [float]$cy, [float]$r, [int]$alpha = 255) { $cv.FillEllipse((Brush $color $alpha), $cx - $r, $cy - $r, 2 * $r, 2 * $r) }
function Ring($cv, $color, [float]$cx, [float]$cy, [float]$r, [float]$w = $W) { $cv.DrawEllipse((NewPen $color $w), $cx - $r, $cy - $r, 2 * $r, 2 * $r) }
function LogoTile($cv) {
    $b = New-Object Drawing.Drawing2D.LinearGradientBrush ([Drawing.PointF]::new(0, 0)), ([Drawing.PointF]::new(128, 128)), $NAVY, $LOGOBLUE
    $cv.FillPath($b, (RoundRect 0 0 128 128 28))
}
function Tile($cv, [string]$light, [string]$dark) {
    $b = New-Object Drawing.Drawing2D.LinearGradientBrush ([Drawing.PointF]::new(0, 0)), ([Drawing.PointF]::new(128, 128)), (C $light), (C $dark)
    $cv.FillPath($b, (RoundRect 4 4 120 120 28))
}
function Bars($cv, $color, [float[]]$heights, [float]$x0, [float]$base, [float]$bw, [float]$gap) {
    for ($i = 0; $i -lt $heights.Count; $i++) {
        Fill $cv $color ($x0 + $i * ($bw + $gap)) ($base - $heights[$i]) $bw $heights[$i] 4
    }
}

$icons = [ordered]@{
    logo      = { param($cv) LogoTile $cv
                  $pts = @(); foreach ($x in 8..120) { $t = ($x - 64) / 26.0; $pts += [float]$x; $pts += [float](112 - 58 * [math]::Exp(-0.5 * $t * $t)) }
                  Line $cv $CYAN 5 $pts -alpha 90
                  Txt $cv 'ILL' 46 $WHITE 64 40 'Bahnschrift' 'Bold'; Txt $cv 'SIM' 46 $CYAN 64 86 'Bahnschrift' 'Bold' }
    addin     = { param($cv) Stroke $cv $INK $W 12 36 76 66 12; Line $cv $INK 7 @(12, 62, 88, 62); Line $cv $INK 7 @(50, 36, 50, 102)
                  Dot $cv $BLUE 100 30 24; Line $cv $WHITE 8 @(100, 20, 100, 40); Line $cv $WHITE 8 @(90, 30, 110, 30) }
    addout    = { param($cv) Stroke $cv $INK $W 12 36 76 66 12; Line $cv $INK 7 @(12, 62, 88, 62); Line $cv $INK 7 @(50, 36, 50, 102)
                  Line $cv $GREEN 10 @(78, 20, 116, 20) -Arrow }
    guide     = { param($cv) $pts = @(); foreach ($x in 12..116) { $t = ($x - 64) / 24.0; $pts += [float]$x; $pts += [float](100 - 70 * [math]::Exp(-0.5 * $t * $t)) }
                  Line $cv $BLUE 9 $pts; Line $cv $INK 7 @(10, 108, 118, 108); Dot $cv $AMBER 100 24 14; Txt $cv '?' 24 $NAVY 100 25 }
    markers   = { param($cv) Fill $cv (C '#A78BFA') 14 22 66 40 10; Fill $cv (C '#4ADE80') 48 66 66 40 10; Line $cv $WHITE 7 @(30, 42, 64, 42); Line $cv $WHITE 7 @(64, 86, 98, 86) }
    mgr       = { param($cv) foreach ($y in 30, 64, 98) { Line $cv $INK $W @(40, $y, 116, $y); Dot $cv $BLUE 20 $y 8 } }
    clear     = { param($cv) Stroke $cv $INK $W 16 30 96 76 12; Line $cv $RED 11 @(42, 50, 90, 90); Line $cv $RED 11 @(90, 50, 42, 90) }
    run       = { param($cv) Poly $cv $BLUE @(34, 18, 34, 110, 108, 64); Dot $cv $WHITE 56 64 5; Dot $cv $WHITE 72 52 5; Dot $cv $WHITE 72 76 5 }
    quick     = { param($cv) Poly $cv $AMBER @(76, 8, 28, 72, 60, 72, 50, 120, 100, 52, 68, 52, 84, 8) }
    results   = { param($cv) Line $cv $INK 8 @(10, 108, 118, 108); Bars $cv $BLUE @(26, 52, 84, 62, 34) 14 108 16 6 }
    restore   = { param($cv) $pen = NewPen $INK 10; $cv.DrawArc($pen, 24, 24, 80, 80, 200, 290)
                  Poly $cv $BLUE @(14, 40, 48, 30, 40, 62) }
    attrition = { param($cv) Dot $cv $INK 52 34 18; Fill $cv $INK 22 62 60 50 24; Line $cv $RED 11 @(100, 50, 100, 100) -Arrow }
    corr      = { param($cv) Line $cv $INK 7 @(14, 108, 118, 108); Line $cv $INK 7 @(14, 108, 14, 14)
                  Line $cv $BLUE 6 @(24, 96, 108, 26) -alpha 160
                  foreach ($p in @(@(30,88), @(44,72), @(52,82), @(66,56), @(80,60), @(92,38), @(100,30))) { Dot $cv $BLUE $p[0] $p[1] 8 } }
    settings  = { param($cv) Ring $cv $INK 64 64 30 12; foreach ($a in 0..7) { $r = $a * [math]::PI / 4; Line $cv $INK 12 @((64 + 36 * [math]::Cos($r)), (64 + 36 * [math]::Sin($r)), (64 + 50 * [math]::Cos($r)), (64 + 50 * [math]::Sin($r))) }
                  Dot $cv $BLUE 64 64 10 }
    help      = { param($cv) Ring $cv $INK 64 64 48 10; Txt $cv '?' 80 $BLUE 64 66 }
    grp_setup   = { param($cv) Tile $cv '#60A5FA' '#1D4ED8'; Line $cv $WHITE 12 @(64, 28, 64, 100); Line $cv $WHITE 12 @(28, 64, 100, 64) }
    grp_run     = { param($cv) Tile $cv '#34D399' '#047857'; Poly $cv $WHITE @(48, 30, 48, 98, 100, 64) }
    grp_results = { param($cv) Tile $cv '#A78BFA' '#5B21B6'; Bars $cv $WHITE @(24, 44, 68, 48, 28) 22 100 14 5 }
    grp_tools   = { param($cv) Tile $cv '#94A3B8' '#334155'; Ring $cv $WHITE 64 64 22 10; Dot $cv $WHITE 64 64 7 }
}

foreach ($name in $icons.Keys) {
    $big = New-Object Drawing.Bitmap 128, 128
    $cv = [Drawing.Graphics]::FromImage($big)
    $cv.SmoothingMode = 'AntiAlias'; $cv.TextRenderingHint = 'AntiAlias'; $cv.Clear([Drawing.Color]::Transparent)
    & $icons[$name] $cv
    $cv.Dispose()
    foreach ($spec in @(@{ s = 32; suffix = '' }, @{ s = 64; suffix = '_L' })) {
        $bmp = New-Object Drawing.Bitmap $spec.s, $spec.s
        $g = [Drawing.Graphics]::FromImage($bmp)
        $g.InterpolationMode = 'HighQualityBicubic'; $g.SmoothingMode = 'AntiAlias'; $g.PixelOffsetMode = 'HighQuality'
        $g.Clear([Drawing.Color]::Transparent)
        $g.DrawImage($big, 0, 0, $spec.s, $spec.s)
        $g.Dispose()
        $bmp.Save((Join-Path $out ($name + $spec.suffix + '.png')), [Drawing.Imaging.ImageFormat]::Png)
        $bmp.Dispose()
    }
    if ($name -eq 'logo') {
        $b5 = New-Object Drawing.Bitmap 512, 512; $g = [Drawing.Graphics]::FromImage($b5)
        $g.InterpolationMode = 'HighQualityBicubic'; $g.DrawImage($big, 0, 0, 512, 512); $g.Dispose()
        $b5.Save((Join-Path $out '..\logo-512.png'), [Drawing.Imaging.ImageFormat]::Png); $b5.Dispose()
    }
    $big.Dispose()
}
"Icons written to $out"
