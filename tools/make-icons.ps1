# Draws the checkOut door icons as PNG files in ..\assets (Windows PowerShell, no other tools needed).
# Run again only if the logo changes:  powershell -ExecutionPolicy Bypass -File .\tools\make-icons.ps1
Add-Type -AssemblyName System.Drawing
$assets = Join-Path $PSScriptRoot "..\assets"
New-Item -ItemType Directory -Force $assets | Out-Null
$navy = [System.Drawing.Color]::FromArgb(255, 0x3D, 0x5A, 0x78)

# The door: an outline frame (rect 1.2,1.2 23.8x31.6) and a filled panel (polygon), in a 27 x 44 box.
function Draw-Door($g, [single]$scale, [single]$ox, [single]$oy, [single]$stroke) {
  $pen = New-Object System.Drawing.Pen($navy, [single]($stroke * $scale))
  $pen.LineJoin = [System.Drawing.Drawing2D.LineJoin]::Miter
  $g.DrawRectangle($pen, [single]($ox + 1.2 * $scale), [single]($oy + 1.2 * $scale), [single](23.8 * $scale), [single](31.6 * $scale))
  $pts = @(
    (New-Object System.Drawing.PointF([single]($ox + 7.8 * $scale), [single]($oy + 10.5 * $scale))),
    (New-Object System.Drawing.PointF([single]($ox + 25 * $scale), [single]($oy + 1.8 * $scale))),
    (New-Object System.Drawing.PointF([single]($ox + 25 * $scale), [single]($oy + 33.5 * $scale))),
    (New-Object System.Drawing.PointF([single]($ox + 7.8 * $scale), [single]($oy + 42.2 * $scale))))
  $brush = New-Object System.Drawing.SolidBrush($navy)
  $g.FillPolygon($brush, $pts)
  $pen.Dispose(); $brush.Dispose()
}

# Square ribbon and store icons: the door centred, transparent background
foreach ($size in 16, 32, 64, 80, 128) {
  $bmp = New-Object System.Drawing.Bitmap($size, $size)
  $g = [System.Drawing.Graphics]::FromImage($bmp)
  $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
  $g.Clear([System.Drawing.Color]::Transparent)
  $scale = [single](($size * 0.9) / 44)
  $ox = [single](($size - 27 * $scale) / 2); $oy = [single](($size - 44 * $scale) / 2)
  $stroke = if ($size -le 16) { 3.4 } elseif ($size -le 32) { 3.0 } else { 2.6 }
  Draw-Door $g $scale $ox $oy $stroke
  $bmp.Save((Join-Path $assets "icon-$size.png"), [System.Drawing.Imaging.ImageFormat]::Png)
  $g.Dispose(); $bmp.Dispose()
}

# The door for the email button, drawn at 3x so it stays sharp (shown at 14 x 23)
$bmp = New-Object System.Drawing.Bitmap(42, 69)
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g.Clear([System.Drawing.Color]::Transparent)
Draw-Door $g ([single](69 / 44)) ([single]((42 - 27 * 69 / 44) / 2)) 0 2.6
$bmp.Save((Join-Path $assets "email-door.png"), [System.Drawing.Imaging.ImageFormat]::Png)
$g.Dispose(); $bmp.Dispose()
Write-Output "Icons written to $assets"
