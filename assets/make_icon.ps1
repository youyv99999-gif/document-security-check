# 生成文档安全扫描工具的多尺寸 Windows 图标。
# 极简线性风格：透明底、文档轮廓和对勾；使用 Windows 自带 GDI+。
# 所有帧使用 32bpp BMP/DIB，避免部分 Tk/Win32 图标路径对 PNG 压缩帧缩放发虚。
param(
    [string]$OutputPath = (Join-Path $PSScriptRoot "app.ico"),
    [string]$LineColor = "#111827"
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

function New-DocumentOutlinePath {
    param(
        [float]$Left,
        [float]$Top,
        [float]$Right,
        [float]$Bottom,
        [float]$Radius,
        [float]$FoldX,
        [float]$FoldY
    )

    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $diameter = $Radius * 2

    # 从左上角圆角结束处开始，右上角改为折角斜线。
    $path.AddLine($Left + $Radius, $Top, $FoldX, $Top)
    $path.AddLine($FoldX, $Top, $Right, $FoldY)
    $path.AddLine($Right, $FoldY, $Right, $Bottom - $Radius)
    $path.AddArc($Right - $diameter, $Bottom - $diameter, $diameter, $diameter, 0, 90)
    $path.AddLine($Right - $Radius, $Bottom, $Left + $Radius, $Bottom)
    $path.AddArc($Left, $Bottom - $diameter, $diameter, $diameter, 90, 90)
    $path.AddLine($Left, $Bottom - $Radius, $Left, $Top + $Radius)
    $path.AddArc($Left, $Top, $diameter, $diameter, 180, 90)
    $path.CloseFigure()

    return $path
}

function New-IconDibBytes {
    param([int]$Size)

    $bitmap = New-Object System.Drawing.Bitmap($Size, $Size, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $bitmap.SetResolution(96, 96)
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $graphics.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $graphics.ScaleTransform($Size / 256.0, $Size / 256.0)

    $lineColor = [System.Drawing.ColorTranslator]::FromHtml($LineColor)
    # 小尺寸略加粗，避免高 DPI 缩放下线条发灰；大尺寸使用细线。
    $penWidth = if ($Size -le 16) {
        18.0
    } elseif ($Size -le 24) {
        20.0
    } else {
        13.0
    }
    $pen = New-Object System.Drawing.Pen($lineColor, $penWidth)
    $pen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
    $pen.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
    $pen.LineJoin = [System.Drawing.Drawing2D.LineJoin]::Round

    # 文档外轮廓（带折角）。
    $documentPath = New-DocumentOutlinePath `
        -Left 70 -Top 40 -Right 186 -Bottom 218 `
        -Radius 14 -FoldX 150 -FoldY 76
    $graphics.DrawPath($pen, $documentPath)

    # 折页内部折线。
    $graphics.DrawLine($pen, 150, 40, 150, 76)
    $graphics.DrawLine($pen, 150, 76, 186, 76)

    # 文档中的对勾。
    $checkPoints = [System.Drawing.PointF[]]@(
        (New-Object System.Drawing.PointF(94, 134)),
        (New-Object System.Drawing.PointF(114, 154)),
        (New-Object System.Drawing.PointF(161, 106))
    )
    $graphics.DrawLines($pen, $checkPoints)

    $graphics.Flush()
    $graphics.Dispose()
    $pen.Dispose()
    $documentPath.Dispose()

    # 读取 GDI+ 位图像素（LockBits 得到自上而下的 BGRA）。
    $rect = New-Object System.Drawing.Rectangle(0, 0, $Size, $Size)
    $data = $bitmap.LockBits(
        $rect,
        [System.Drawing.Imaging.ImageLockMode]::ReadOnly,
        [System.Drawing.Imaging.PixelFormat]::Format32bppArgb
    )
    $stride = [Math]::Abs($data.Stride)
    $rawByteCount = $stride * $Size
    $raw = New-Object byte[] $rawByteCount
    [System.Runtime.InteropServices.Marshal]::Copy($data.Scan0, $raw, 0, $rawByteCount)
    $bitmap.UnlockBits($data)
    $bitmap.Dispose()

    $rowBytes = $Size * 4
    $pixelBytes = New-Object byte[] ($rowBytes * $Size)

    # ICO 颜色位为自下而上的 DIB，需要翻转行顺序。
    for ($y = 0; $y -lt $Size; $y++) {
        [Array]::Copy(
            $raw,
            $y * $stride,
            $pixelBytes,
            ($Size - 1 - $y) * $rowBytes,
            $rowBytes
        )
    }

    # 1bpp AND 掩码，每行按 4 字节对齐；透明像素对应位为 1。
    $maskRowBytes = [int]([Math]::Ceiling($Size / 32.0) * 4)
    $maskBytes = New-Object byte[] ($maskRowBytes * $Size)
    for ($topY = 0; $topY -lt $Size; $topY++) {
        $dibY = $Size - 1 - $topY
        for ($x = 0; $x -lt $Size; $x++) {
            $alphaIndex = $topY * $stride + $x * 4 + 3
            if ($raw[$alphaIndex] -eq 0) {
                $maskByteIndex = [int][Math]::Floor($x / 8.0)
                $maskIndex = $dibY * $maskRowBytes + $maskByteIndex
                $maskBytes[$maskIndex] = [byte](
                    $maskBytes[$maskIndex] -bor (0x80 -shr ($x % 8))
                )
            }
        }
    }

    # BITMAPINFOHEADER；ICO 中 biHeight 是 XOR + AND 两层的总高度。
    $header = New-Object byte[] 40
    [BitConverter]::GetBytes([UInt32]40).CopyTo($header, 0)
    [BitConverter]::GetBytes([Int32]$Size).CopyTo($header, 4)
    [BitConverter]::GetBytes([Int32]($Size * 2)).CopyTo($header, 8)
    [BitConverter]::GetBytes([UInt16]1).CopyTo($header, 12)
    [BitConverter]::GetBytes([UInt16]32).CopyTo($header, 14)
    [BitConverter]::GetBytes([UInt32]0).CopyTo($header, 16)
    [BitConverter]::GetBytes([UInt32]$pixelBytes.Length).CopyTo($header, 20)

    $stream = New-Object System.IO.MemoryStream
    $stream.Write($header, 0, $header.Length)
    $stream.Write($pixelBytes, 0, $pixelBytes.Length)
    $stream.Write($maskBytes, 0, $maskBytes.Length)
    $result = $stream.ToArray()
    $stream.Dispose()

    # 逗号阻止 PowerShell 将 byte[] 展开为单个字节。
    return ,$result
}

$sizes = @(16, 20, 24, 32, 40, 48, 64, 128, 256)
$images = @()
foreach ($size in $sizes) {
    $images += [PSCustomObject]@{ Size = $size; Bytes = (New-IconDibBytes -Size $size) }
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
