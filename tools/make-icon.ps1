Add-Type -AssemblyName System.Drawing

function New-PrinterBitmap([int]$size) {
    $bmp = New-Object System.Drawing.Bitmap $size, $size
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.Clear([System.Drawing.Color]::Transparent)

    $s = $size / 256.0
    function S([double]$v) { [single]($v * $s) }

    $bodyBrush   = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 74, 104, 148))
    $paperBrush  = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
    $linePen     = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(255, 40, 60, 88)), ([single][Math]::Max(1, 6 * $s))
    $slotBrush   = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 30, 45, 66))
    $dotBrush    = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 120, 200, 140))

    # 上方待打印的纸（藏在机身后面）
    $g.FillRectangle($paperBrush, (S 74), (S 30), (S 108), (S 90))
    $g.DrawRectangle($linePen, (S 74), (S 30), (S 108), (S 90))

    # 机身
    $body = New-Object System.Drawing.RectangleF (S 26), (S 96), (S 204), (S 96)
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $r = S 18
    $path.AddArc($body.X, $body.Y, $r, $r, 180, 90)
    $path.AddArc($body.Right - $r, $body.Y, $r, $r, 270, 90)
    $path.AddArc($body.Right - $r, $body.Bottom - $r, $r, $r, 0, 90)
    $path.AddArc($body.X, $body.Bottom - $r, $r, $r, 90, 90)
    $path.CloseFigure()
    $g.FillPath($bodyBrush, $path)

    # 出纸口
    $g.FillRectangle($slotBrush, (S 60), (S 150), (S 136), (S 20))

    # 下方打出来的纸
    $g.FillRectangle($paperBrush, (S 66), (S 168), (S 124), (S 60))
    $g.DrawRectangle($linePen, (S 66), (S 168), (S 124), (S 60))

    # 状态灯
    $g.FillEllipse($dotBrush, (S 190), (S 116), (S 18), (S 18))

    $g.Dispose()
    $bodyBrush.Dispose(); $paperBrush.Dispose(); $linePen.Dispose(); $slotBrush.Dispose(); $dotBrush.Dispose(); $path.Dispose()
    return $bmp
}

$root = 'D:\Project\DocxPrint'
$sizes = @(16, 24, 32, 48, 64, 128, 256)
$pngs = @()
foreach ($s in $sizes) {
    $bmp = New-PrinterBitmap $s
    $ms = New-Object System.IO.MemoryStream
    $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    $pngs += , $ms.ToArray()
    if ($s -eq 256) { $bmp.Save("$root\docs-icon-preview.png", [System.Drawing.Imaging.ImageFormat]::Png) }
    $ms.Dispose(); $bmp.Dispose()
}

$ico = New-Object System.IO.MemoryStream
$w = New-Object System.IO.BinaryWriter($ico)
$w.Write([UInt16]0); $w.Write([UInt16]1); $w.Write([UInt16]$sizes.Count)
$offset = 6 + 16 * $sizes.Count
for ($i = 0; $i -lt $sizes.Count; $i++) {
    $dim = if ($sizes[$i] -ge 256) { 0 } else { $sizes[$i] }
    $w.Write([byte]$dim); $w.Write([byte]$dim); $w.Write([byte]0); $w.Write([byte]0)
    $w.Write([UInt16]1); $w.Write([UInt16]32)
    $w.Write([UInt32]$pngs[$i].Length)
    $w.Write([UInt32]$offset)
    $offset += $pngs[$i].Length
}
foreach ($p in $pngs) { $w.Write($p) }
$w.Flush()
[IO.File]::WriteAllBytes("$root\src\app.ico", $ico.ToArray())
$w.Dispose(); $ico.Dispose()
"app.ico: " + (Get-Item "$root\src\app.ico").Length + " bytes"
