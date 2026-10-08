<#
    アプリのアイコン (.ico) を生成する。図柄は「スクリプト(波括弧)の書類と歯車(自動化)」。
    Microsoft 等の公式アイコンは使わず自前で描く。

        powershell -ExecutionPolicy Bypass -File build\make-icon.ps1 [-OutPath src\OsPadViewer.App\app.ico]
#>
[CmdletBinding()]
param([string] $OutPath)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

$root = Split-Path -Parent $PSScriptRoot
if (-not $OutPath) { $OutPath = Join-Path $root 'src\OsPadViewer.App\app.ico' }

function New-IconBitmap([int] $size) {
    $bmp = New-Object System.Drawing.Bitmap $size, $size, ([System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAlias
    $g.Clear([System.Drawing.Color]::Transparent)
    $s = $size / 256.0

    # 下地: 成果物 HTML と同じ青→緑のグラデーション、角丸
    $rect = New-Object System.Drawing.RectangleF 0, 0, $size, $size
    $bg = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
        $rect,
        [System.Drawing.Color]::FromArgb(255, 11, 93, 138),
        [System.Drawing.Color]::FromArgb(255, 11, 122, 92),
        45.0)
    $r = [Math]::Max(4, [int](54 * $s))
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $path.AddArc(0, 0, $r, $r, 180, 90)
    $path.AddArc($size - $r, 0, $r, $r, 270, 90)
    $path.AddArc($size - $r, $size - $r, $r, $r, 0, 90)
    $path.AddArc(0, $size - $r, $r, $r, 90, 90)
    $path.CloseFigure()
    $g.FillPath($bg, $path)

    # 書類(白いページ)
    $white = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
    $pageX = 40 * $s; $pageY = 34 * $s; $pageW = 130 * $s; $pageH = 170 * $s
    $pr = [Math]::Max(2, [int](12 * $s))
    $page = New-Object System.Drawing.Drawing2D.GraphicsPath
    $page.AddArc($pageX, $pageY, $pr, $pr, 180, 90)
    $page.AddArc($pageX + $pageW - $pr, $pageY, $pr, $pr, 270, 90)
    $page.AddArc($pageX + $pageW - $pr, $pageY + $pageH - $pr, $pr, $pr, 0, 90)
    $page.AddArc($pageX, $pageY + $pageH - $pr, $pr, $pr, 90, 90)
    $page.CloseFigure()
    $g.FillPath($white, $page)

    # ページの中の波括弧(スクリプト)と行
    if ($size -ge 24) {
        $fontSize = [float](84 * $s)
        $font = New-Object System.Drawing.Font 'Consolas', $fontSize, ([System.Drawing.FontStyle]::Bold), ([System.Drawing.GraphicsUnit]::Pixel)
        $ink = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 11, 93, 138))
        $g.DrawString('{ }', $font, $ink, [float]($pageX + 10 * $s), [float]($pageY + 18 * $s))
        $font.Dispose(); $ink.Dispose()
    }
    $lineBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 189, 200, 214))
    $lh = [Math]::Max(1.0, 12 * $s)
    foreach ($row in @(120, 146)) {
        $g.FillRectangle($lineBrush, [float]($pageX + 16 * $s), [float]($pageY + $row * $s), [float](86 * $s), [float]$lh)
    }

    # 歯車(自動化) 右下
    $cx = 178 * $s; $cy = 176 * $s; $rad = 46 * $s
    $gear = New-Object System.Drawing.Drawing2D.GraphicsPath
    $teeth = 8
    for ($i = 0; $i -lt $teeth; $i++) {
        $a0 = ($i * 2 * [Math]::PI / $teeth)
        $a1 = $a0 + [Math]::PI / $teeth
        $outer = $rad; $inner = $rad * 0.74
        $pts = @(
            (New-Object System.Drawing.PointF ([float]($cx + $inner * [Math]::Cos($a0 - 0.12)), [float]($cy + $inner * [Math]::Sin($a0 - 0.12)))),
            (New-Object System.Drawing.PointF ([float]($cx + $outer * [Math]::Cos($a0 + 0.05)), [float]($cy + $outer * [Math]::Sin($a0 + 0.05)))),
            (New-Object System.Drawing.PointF ([float]($cx + $outer * [Math]::Cos($a1 - 0.05)), [float]($cy + $outer * [Math]::Sin($a1 - 0.05)))),
            (New-Object System.Drawing.PointF ([float]($cx + $inner * [Math]::Cos($a1 + 0.12)), [float]($cy + $inner * [Math]::Sin($a1 + 0.12))))
        )
        $gear.AddPolygon($pts)
    }
    $gearBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 255, 243, 224))
    $g.FillEllipse($gearBrush, [float]($cx - $rad * 0.8), [float]($cy - $rad * 0.8), [float]($rad * 1.6), [float]($rad * 1.6))
    $g.FillPath($gearBrush, $gear)
    $hole = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 11, 122, 92))
    $g.FillEllipse($hole, [float]($cx - $rad * 0.32), [float]($cy - $rad * 0.32), [float]($rad * 0.64), [float]($rad * 0.64))

    $hole.Dispose(); $gearBrush.Dispose(); $gear.Dispose(); $lineBrush.Dispose()
    $white.Dispose(); $page.Dispose(); $path.Dispose(); $bg.Dispose(); $g.Dispose()
    return $bmp
}

# ICO は PNG を並べたコンテナとして組み立てる(Windows Vista 以降が対応)。
$sizes = @(16, 24, 32, 48, 64, 128, 256)
$pngs = @()
foreach ($size in $sizes) {
    $bmp = New-IconBitmap $size
    $ms = New-Object System.IO.MemoryStream
    $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    $pngs += , $ms.ToArray()
    $ms.Dispose(); $bmp.Dispose()
}
$out = New-Object System.IO.MemoryStream
$w = New-Object System.IO.BinaryWriter $out
$w.Write([uint16]0); $w.Write([uint16]1); $w.Write([uint16]$sizes.Count)
$offset = 6 + 16 * $sizes.Count
for ($i = 0; $i -lt $sizes.Count; $i++) {
    $size = $sizes[$i]
    $w.Write([byte]$(if ($size -ge 256) { 0 } else { $size }))
    $w.Write([byte]$(if ($size -ge 256) { 0 } else { $size }))
    $w.Write([byte]0); $w.Write([byte]0)
    $w.Write([uint16]1); $w.Write([uint16]32)
    $w.Write([uint32]$pngs[$i].Length); $w.Write([uint32]$offset)
    $offset += $pngs[$i].Length
}
foreach ($png in $pngs) { $w.Write($png) }
$w.Flush()
$dir = Split-Path -Parent $OutPath
if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Force $dir | Out-Null }
[System.IO.File]::WriteAllBytes($OutPath, $out.ToArray())
$w.Dispose(); $out.Dispose()

$preview = Join-Path (Split-Path -Parent $OutPath) 'app-icon-preview.png'
$bmp = New-IconBitmap 256
$bmp.Save($preview, [System.Drawing.Imaging.ImageFormat]::Png)
$bmp.Dispose()
Write-Host "icon written: $OutPath ($((Get-Item $OutPath).Length) bytes, $($sizes.Count) sizes)"
Write-Host "preview     : $preview"
