<#
.SYNOPSIS
    Draws the MTKM launcher icon and writes it as a multi-size .ico file.

.DESCRIPTION
    The executable needs an icon for the window, the taskbar and the folder it
    sits in. The project has no binary assets and this script exists so that it
    never needs one: the icon is drawn from code with the same navy and blue
    that New-MtkmPalette in scripts\lib\Mtkm.Common.ps1 gives every screen.

    Every size is written as an uncompressed 32-bit DIB. PNG-compressed entries
    are legal in an .ico since Vista, but csc.exe validates the icon it embeds
    and System.Drawing.Icon (which reads it) historically handled only the DIB
    form. DIB everywhere is the boring choice that works.

    Sizes: 16, 32, 48, 64, 128 and 256 pixels. Six, because Explorer picks a
    different one for the desktop, the details view, the large-icon view and
    the taskbar, and letting Windows scale one bitmap down to 16 px is how an
    icon ends up looking like a smudge.

.PARAMETER OutputPath
    Full path of the .ico file to write. Parent folders are created.

.EXAMPLE
    .\scripts\New-MtkmIcon.ps1 -OutputPath build\launcher\mtkm.ico

.NOTES
    Windows PowerShell 5.1. Uses System.Drawing, which ships with Windows.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$OutputPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Drawing

# The two colours that carry the identity in every MTKM screen: the navy of the
# navigation sidebar and the blue of the accent. Hard-coded rather than read
# from Mtkm.Common.ps1 because an icon is branding, not build configuration.
$NavyHex = '#102A43'
$BlueHex = '#1769AA'

$Sizes = @(16, 32, 48, 64, 128, 256)

function New-RoundedRectanglePath {
    param(
        [Parameter(Mandatory)][System.Drawing.RectangleF]$Rectangle,
        [Parameter(Mandatory)][single]$Radius
    )

    $diameter = $Radius * 2
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $path.AddArc($Rectangle.X, $Rectangle.Y, $diameter, $diameter, 180, 90)
    $path.AddArc($Rectangle.Right - $diameter, $Rectangle.Y, $diameter, $diameter, 270, 90)
    $path.AddArc($Rectangle.Right - $diameter, $Rectangle.Bottom - $diameter, $diameter, $diameter, 0, 90)
    $path.AddArc($Rectangle.X, $Rectangle.Bottom - $diameter, $diameter, $diameter, 90, 90)
    $path.CloseFigure()
    return $path
}

function New-IconBitmap {
    <#
    .SYNOPSIS
        Draws the icon at one size: a navy rounded square, a blue band along
        the bottom, and a white M above the band.
    #>
    param([Parameter(Mandatory)][int]$Size)

    $bitmap = New-Object System.Drawing.Bitmap($Size, $Size, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    try {
        $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $graphics.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
        $graphics.Clear([System.Drawing.Color]::Transparent)

        $padding = [single]($Size * 0.03)
        $rect = New-Object System.Drawing.RectangleF($padding, $padding, [single]($Size - (2 * $padding)), [single]($Size - (2 * $padding)))
        $radius = [single]($Size * 0.19)

        $background = New-RoundedRectanglePath -Rectangle $rect -Radius $radius
        try {
            $navyBrush = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml($NavyHex))
            try {
                $graphics.FillPath($navyBrush, $background)
            } finally {
                $navyBrush.Dispose()
            }

            # The band is clipped to the rounded shape so that it follows the
            # corners instead of squaring them off.
            $graphics.SetClip($background)
            try {
                $band = New-Object System.Drawing.RectangleF(
                    $rect.X,
                    [single]($rect.Y + ($rect.Height * 0.78)),
                    $rect.Width,
                    [single]($rect.Height * 0.22))
                $blueBrush = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml($BlueHex))
                try {
                    $graphics.FillRectangle($blueBrush, $band)
                } finally {
                    $blueBrush.Dispose()
                }
            } finally {
                $graphics.ResetClip()
            }
        } finally {
            $background.Dispose()
        }

        # The letter. Drawn as a path rather than DrawString so that the glyph's
        # real bounds can be measured and centred exactly, which DrawString does
        # not do at 16 px.
        $family = New-Object System.Drawing.FontFamily('Segoe UI')
        $format = New-Object System.Drawing.StringFormat
        $textPath = New-Object System.Drawing.Drawing2D.GraphicsPath
        try {
            $format.Alignment = [System.Drawing.StringAlignment]::Center
            $format.LineAlignment = [System.Drawing.StringAlignment]::Center
            $emSize = [single]($Size * 0.62)
            $layout = New-Object System.Drawing.RectangleF(0, 0, [single]$Size, [single]$Size)
            $textPath.AddString('M', $family, [int][System.Drawing.FontStyle]::Bold, $emSize, $layout, $format)

            $bounds = $textPath.GetBounds()
            $areaHeight = [single]($rect.Height * 0.78)
            $offsetX = [single](($Size / 2) - ($bounds.X + ($bounds.Width / 2)))
            $offsetY = [single](($rect.Y + ($areaHeight / 2)) - ($bounds.Y + ($bounds.Height / 2)))

            $matrix = New-Object System.Drawing.Drawing2D.Matrix
            try {
                $matrix.Translate($offsetX, $offsetY)
                $textPath.Transform($matrix)
            } finally {
                $matrix.Dispose()
            }

            $whiteBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
            try {
                $graphics.FillPath($whiteBrush, $textPath)
            } finally {
                $whiteBrush.Dispose()
            }
        } finally {
            $textPath.Dispose()
            $format.Dispose()
            $family.Dispose()
        }
    } finally {
        $graphics.Dispose()
    }

    return $bitmap
}

function ConvertTo-IconDib {
    <#
    .SYNOPSIS
        Converts a 32-bit ARGB bitmap to the DIB an .ico entry carries:
        BITMAPINFOHEADER, bottom-up BGRA pixels, then the 1-bit AND mask.
    #>
    param([Parameter(Mandatory)][System.Drawing.Bitmap]$Bitmap)

    $width = $Bitmap.Width
    $height = $Bitmap.Height
    $rect = New-Object System.Drawing.Rectangle(0, 0, $width, $height)
    $locked = $Bitmap.LockBits($rect, [System.Drawing.Imaging.ImageLockMode]::ReadOnly, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    try {
        $stride = $locked.Stride
        $pixels = New-Object byte[] ($stride * $height)
        [System.Runtime.InteropServices.Marshal]::Copy($locked.Scan0, $pixels, 0, $pixels.Length)
    } finally {
        $Bitmap.UnlockBits($locked)
    }

    # The AND mask row is padded to a 32-bit boundary: ((width + 31) div 32) * 4.
    $maskStride = [int]([math]::Floor(($width + 31) / 32) * 4)
    $maskBytes = $maskStride * $height
    $pixelBytes = $width * $height * 4

    $stream = New-Object System.IO.MemoryStream
    $writer = New-Object System.IO.BinaryWriter($stream)
    try {
        # BITMAPINFOHEADER (40 bytes). biHeight is doubled: the DIB covers both
        # the XOR (colour) and the AND (mask) halves.
        $writer.Write([int32]40)
        $writer.Write([int32]$width)
        $writer.Write([int32]($height * 2))
        $writer.Write([int16]1)
        $writer.Write([int16]32)
        $writer.Write([int32]0)
        $writer.Write([int32]$pixelBytes)
        $writer.Write([int32]0)
        $writer.Write([int32]0)
        $writer.Write([int32]0)
        $writer.Write([int32]0)

        # Rows bottom-up; the LockBits copy is top-down and already BGRA.
        for ($row = $height - 1; $row -ge 0; $row--) {
            $writer.Write($pixels, $row * $stride, $width * 4)
        }

        # The mask is all zero: transparency comes from the alpha channel.
        $zeros = New-Object byte[] $maskBytes
        $writer.Write($zeros, 0, $maskBytes)
        $writer.Flush()
        return $stream.ToArray()
    } finally {
        $writer.Dispose()
        $stream.Dispose()
    }
}

function Write-Int16 {
    param([System.IO.BinaryWriter]$Writer, [int]$Value)
    $Writer.Write([int16]$Value)
}

function Write-Byte {
    param([System.IO.BinaryWriter]$Writer, [int]$Value)
    $Writer.Write([byte[]]@([byte]$Value), 0, 1)
}

# ---------------------------------------------------------------------------
# Draw and assemble
# ---------------------------------------------------------------------------

$images = New-Object System.Collections.Generic.List[byte[]]
foreach ($size in $Sizes) {
    $bitmap = New-IconBitmap -Size $size
    try {
        $images.Add((ConvertTo-IconDib -Bitmap $bitmap))
    } finally {
        $bitmap.Dispose()
    }
}

$fullOutput = [System.IO.Path]::GetFullPath($OutputPath)
$parent = Split-Path -Parent $fullOutput
if ($parent -and -not (Test-Path -LiteralPath $parent)) {
    New-Item -ItemType Directory -Path $parent -Force | Out-Null
}

$fileStream = New-Object System.IO.FileStream($fullOutput, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
$writer = New-Object System.IO.BinaryWriter($fileStream)
try {
    # ICONDIR
    Write-Int16 -Writer $writer -Value 0
    Write-Int16 -Writer $writer -Value 1
    Write-Int16 -Writer $writer -Value $Sizes.Count

    # ICONDIRENTRY per image
    $offset = 6 + (16 * $Sizes.Count)
    for ($index = 0; $index -lt $Sizes.Count; $index++) {
        $size = $Sizes[$index]
        $payload = $images[$index]
        # 256 is stored as 0: the field is one byte wide.
        $dimension = if ($size -ge 256) { 0 } else { $size }
        Write-Byte -Writer $writer -Value $dimension
        Write-Byte -Writer $writer -Value $dimension
        Write-Byte -Writer $writer -Value 0
        Write-Byte -Writer $writer -Value 0
        Write-Int16 -Writer $writer -Value 1
        Write-Int16 -Writer $writer -Value 32
        $writer.Write([int32]$payload.Length)
        $writer.Write([int32]$offset)
        $offset += $payload.Length
    }

    foreach ($payload in $images) {
        $writer.Write($payload, 0, $payload.Length)
    }
    $writer.Flush()
} finally {
    $writer.Dispose()
    $fileStream.Dispose()
}

$bytes = (Get-Item -LiteralPath $fullOutput).Length
Write-Host ("Icon written: {0} ({1} sizes, {2:N0} bytes)" -f $fullOutput, $Sizes.Count, $bytes)

[pscustomobject]@{
    Path  = $fullOutput
    Sizes = $Sizes
    Bytes = $bytes
}
