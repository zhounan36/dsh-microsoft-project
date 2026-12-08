# 生成商店卡片用的位图图标（180x180 PNG），与 icon.svg 同一套视觉。
# 市场卡片只收 png/jpg/jpeg/webp 且必须托管在 GitHub，所以单独出一张 raster。
Add-Type -AssemblyName System.Drawing

$size = 180
$bmp = New-Object System.Drawing.Bitmap($size, $size)
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g.Clear([System.Drawing.Color]::Transparent)

function New-RoundedPath([single]$x, [single]$y, [single]$w, [single]$h, [single]$r) {
  $p = New-Object System.Drawing.Drawing2D.GraphicsPath
  $d = $r * 2
  $p.AddArc($x, $y, $d, $d, 180, 90)
  $p.AddArc($x + $w - $d, $y, $d, $d, 270, 90)
  $p.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90)
  $p.AddArc($x, $y + $h - $d, $d, $d, 90, 90)
  $p.CloseFigure()
  return $p
}

$blue = [System.Drawing.Color]::FromArgb(255, 49, 120, 198)
$green = [System.Drawing.Color]::FromArgb(255, 33, 115, 70)
$amber = [System.Drawing.Color]::FromArgb(255, 242, 169, 0)
$grid = [System.Drawing.Color]::FromArgb(255, 201, 211, 224)

# 外框（白底 + 渐变描边）
$outer = New-RoundedPath 12 8 156 164 18
$white = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
$g.FillPath($white, $outer)
$borderBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush ([System.Drawing.PointF]::new(12, 8)), ([System.Drawing.PointF]::new(168, 172)), $blue, $green
$borderPen = New-Object System.Drawing.Pen($borderBrush, 9)
$g.DrawPath($borderPen, $outer)

# 顶部标题条
$headPath = New-Object System.Drawing.Drawing2D.GraphicsPath
$headPath.AddArc(16.5, 12.5, 30, 30, 180, 90)
$headPath.AddArc(110.5, 12.5, 30, 30, 270, 90)
$headPath.AddLine(140.5, 42, 16.5, 42)
$headPath.CloseFigure()
$headBrush = New-Object System.Drawing.Drawing2D.LinearGradientBrush ([System.Drawing.PointF]::new(16, 12)), ([System.Drawing.PointF]::new(141, 42)), $blue, $green
$g.FillPath($headBrush, $headPath)

# 纵向参考线
$dashPen = New-Object System.Drawing.Pen($grid, 2)
$dashPen.DashStyle = [System.Drawing.Drawing2D.DashStyle]::Dash
$g.DrawLine($dashPen, 78, 50, 78, 152)
$g.DrawLine($dashPen, 118, 50, 118, 152)

# 三条甘特条
$blueBrush = New-Object System.Drawing.SolidBrush $blue
$amberBrush = New-Object System.Drawing.SolidBrush $amber
$greenBrush = New-Object System.Drawing.SolidBrush $green
$g.FillRectangle($blueBrush, 34, 62, 50, 16)
$g.FillRectangle($amberBrush, 64, 92, 66, 16)
$g.FillRectangle($greenBrush, 48, 122, 42, 16)

# 里程碑圆点
$dotPen = New-Object System.Drawing.Pen($blue, 4)
$g.DrawEllipse($dotPen, 126, 50, 22, 22)

$out = Join-Path (Split-Path -Parent $PSScriptRoot) 'assets'
New-Item -ItemType Directory -Force -Path $out | Out-Null
$path = Join-Path $out 'icon-180.png'
$bmp.Save($path, [System.Drawing.Imaging.ImageFormat]::Png)
$g.Dispose(); $bmp.Dispose()
Write-Output ("written: " + $path + " (" + (Get-Item $path).Length + " bytes)")
