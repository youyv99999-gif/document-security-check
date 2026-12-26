# 生成文档安全扫描工具的多尺寸 Windows 图标。
# 使用 Windows 自带 GDI+，无需第三方依赖。
param(
    [string]$OutputPath = (Join-Path $PSScriptRoot "app.ico")
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

function New-RoundedRectanglePath {
    param([float]$X, [float]$Y, [float]$Width, [float]$Height, [float]$Radius)

    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $diameter = $Radius * 2

    $path.AddArc($X, $Y, $diameter, $diameter, 180, 90)
    $path.AddArc($X + $Width - $diameter, $Y, $diameter, $diameter, 270, 90)
    $path.AddArc($X + $Width - $diameter, $Y + $Height - $diameter, $diameter, $diameter, 0, 90)
    $path.AddArc($X, $Y + $Height - $diameter, $diameter, $diameter, 90, 90)
    $path.CloseFigure()
    return $path
}

function New-IconPngBytes {
    param([int]$Size)

    $bitmap = New-Object System.Drawing.Bitmap($Size, $Size)
    $bitmap.SetResolution(96, 96)
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $graphics.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $graphics.ScaleTransform($Size / 256.0, $Size / 256.0)

    $accent = [System.Drawing.ColorTranslator]::FromHtml("#2563EB")
    $foldColor = [System.Drawing.ColorTranslator]::FromHtml("#D8E4F8")
    $accentBrush = New-Object System.Drawing.SolidBrush($accent)
    $whiteBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
    $foldBrush = New-Object System.Drawing.SolidBrush($foldColor)

    # 蓝色圆角底。
    $backgroundPath = New-RoundedRectanglePath -X 8 -Y 8 -Width 240 -Height 240 -Radius 52
    $graphics.FillPath($accentBrush, $backgroundPath)

    # 白色文档主体和折角。
    $documentPath = New-RoundedRectanglePath -X 62 -Y 42 -Width 120 -Height 168 -Radius 14
    $graphics.FillPath($whiteBrush, $documentPath)
    $foldPoints = [System.Drawing.PointF[]]@(
        (New-Object System.Drawing.PointF(154, 42)),
        (New-Object System.Drawing.PointF(182, 70)),
        (New-Object System.Drawing.PointF(154, 70))
    )
    $graphics.FillPolygon($foldBrush, $foldPoints)

    # 文档上的完成对勾。
    $checkPen = New-Object System.Drawing.Pen($accent, 17)
    $checkPen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
    $checkPen.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
    $checkPen.LineJoin = [System.Drawing.Drawing2D.LineJoin]::Round
    $checkPoints = [System.Drawing.PointF[]]@(
        (New-Object System.Drawing.PointF(91, 128)),
        (New-Object System.Drawing.PointF(112, 149)),
        (New-Object System.Drawing.PointF(153, 106))
    )
    $graphics.DrawLines($checkPen, $checkPoints)

    # 较大尺寸再显示扫描放大镜徽标；16/24 像素下保留文档和对勾更清晰。
    if ($Size -ge 40) {
        $graphics.FillEllipse($whiteBrush, 140, 140, 72, 72)
        $graphics.FillEllipse($accentBrush, 147, 147, 58, 58)

        $lensPen = New-Object System.Drawing.Pen([System.Drawing.Color]::White, 7)
        $lensPen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
        $lensPen.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
        $graphics.DrawEllipse($lensPen, 163, 163, 26, 26)
        $graphics.DrawLine($lensPen, 184, 184, 195, 195)
        $lensPen.Dispose()
    }

    $stream = New-Object System.IO.MemoryStream
    $bitmap.Save($stream, [System.Drawing.Imaging.ImageFormat]::Png)
    $bytes = $stream.ToArray()

    $checkPen.Dispose()
    $foldBrush.Dispose()
    $whiteBrush.Dispose()
    $accentBrush.Dispose()
    $documentPath.Dispose()
    $backgroundPath.Dispose()
    $graphics.Dispose()
    $bitmap.Dispose()
    $stream.Dispose()

    # 逗号阻止 PowerShell 将 byte[] 展开为单个字节。
    return ,$bytes
}

$sizes = @(16, 20, 24, 32, 40, 48, 64, 128, 256)
$images = @()
foreach ($size in $sizes) {
    $images += [PSCustomObject]@{ Size = $size; Bytes = (New-IconPngBytes -Size $size) }
}

$output = [System.IO.File]::Create($OutputPath)
$writer = New-Object System.IO.BinaryWriter($output)
try {
    $writer.Write([UInt16]0)
    $writer.Write([UInt16]1)
    $writer.Write([UInt16]$images.Count)

    $offset = 6 + (16 * $images.Count)
    foreach ($image in $images) {
        $dimension = if ($image.Size -ge 256) { [byte]0 } else { [byte]$image.Size }
        $writer.Write($dimension)
        $writer.Write($dimension)
        $writer.Write([byte]0)
        $writer.Write([byte]0)
        $writer.Write([UInt16]1)
        $writer.Write([UInt16]32)
        $writer.Write([UInt32]$image.Bytes.Length)
        $writer.Write([UInt32]$offset)
        $offset += $image.Bytes.Length
    }

    foreach ($image in $images) {
        $imageBytes = [byte[]]$image.Bytes
        $writer.Write($imageBytes)
    }
}
finally {
    $writer.Close()
    $output.Close()
}

Write-Host "图标已生成：$OutputPath"
