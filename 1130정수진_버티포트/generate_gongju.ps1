Add-Type -AssemblyName System.Drawing

$srcPath = "c:\Users\user\Desktop\AI활용연수3주차\1130정수진_버티포트\chungcheong_uam_vertiport_concept.jpg"
$dstPath = "c:\Users\user\Desktop\AI활용연수3주차\1130정수진_버티포트\gongju_vertiport.jpg"

$img = [System.Drawing.Image]::FromFile($srcPath)
$bmp = New-Object System.Drawing.Bitmap 1920, 1080
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
$g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality

$srcW = [int]($img.Width)
$srcH = [int]($img.Height)

$srcRect = New-Object System.Drawing.Rectangle 0, 0, $srcW, $srcH
$dstRect = New-Object System.Drawing.Rectangle 0, 0, 1920, 1080
$g.DrawImage($img, $dstRect, $srcRect, [System.Drawing.GraphicsUnit]::Pixel)

# Overlay info HUD
$bgBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(180, 12, 22, 40))
$g.FillRectangle($bgBrush, 60, 60, 620, 150)
$cyanPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(255, 0, 220, 255)), 3
$g.DrawRectangle($cyanPen, 60, 60, 620, 150)

$fontTitle = New-Object System.Drawing.Font ("Malgun Gothic", [float]26, [System.Drawing.FontStyle]::Bold)
$fontSub = New-Object System.Drawing.Font ("Malgun Gothic", [float]13, [System.Drawing.FontStyle]::Regular)
$brushCyan = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 60, 240, 255))
$brushWhite = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)

$g.DrawString("공주 금강 수변 버티포트", $fontTitle, $brushCyan, 85, 80)
$g.DrawString("GONGJU RIVERSIDE HERITAGE VERTIPORT HUB", $fontSub, $brushWhite, 88, 140)
$g.DrawString("금강 생태회랑 연계 · 백제문화관광 도심 무인교통(FSV) 특화", $fontSub, $brushWhite, 88, 165)

$bmp.Save($dstPath, [System.Drawing.Imaging.ImageFormat]::Jpeg)
$g.Dispose()
$bmp.Dispose()
$img.Dispose()
Write-Host "Gongju Vertiport generated successfully!"
