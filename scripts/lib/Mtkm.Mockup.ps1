<#
.SYNOPSIS
    Canvas and text primitives for the MTKM screen renderings.

.DESCRIPTION
    The delivered application has one real screen, frmDashboard, and screenshots/01-frmDashboard.png
    is a capture of it. The remaining screens have no form, so they have no capture. This library
    draws them instead: the same background, the same typography, the same borders as the screen
    that does exist, so the set reads as one product rather than as two documents.

    This file holds only the primitives that do not depend on what is being drawn - the canvas, its
    fonts and brushes, a rectangle, a run of text, the window band and the title. Controls (tables,
    buttons, pills, fields, KPI cards) are in Mtkm.MockupControls.ps1 and screen composition is in
    Mtkm.MockupScreens*.ps1, so adding a screen never means touching the drawing code.

    These are renderings of the specification. They are not captures of a running form and must not
    be presented as such.
#>

Set-StrictMode -Version Latest

# The palette is taken from screenshots/01-frmDashboard.png, not chosen here.
$script:MockupPalette = [ordered]@{
    Background  = '#F7F8FA'
    Surface     = '#FFFFFF'
    Border      = '#D6DCE3'
    BorderSoft  = '#E4E9EE'
    HeaderBand  = '#EDF1F5'
    TitleBar    = '#FBFCFD'
    ChromeBar   = '#EFF2F5'
    TextPrimary = '#102A43'
    TextBody    = '#22303C'
    TextMuted   = '#5A6773'
    TextFaint   = '#8A97A3'
    Accent      = '#1769AA'
    AccentSoft  = '#E7F0F8'
    AccentEdge  = '#12558A'
    Success     = '#21875B'
    SuccessSoft = '#E8F3EE'
    SuccessEdge = '#BFDCCB'
    Warning     = '#B45309'
    WarningSoft = '#FBF0E1'
    WarningEdge = '#EBD5B4'
    Error       = '#B42318'
    ErrorSoft   = '#FBEAE8'
    ErrorEdge   = '#E7C5C1'
    FieldEdge   = '#C4CCD4'
    InputEdge   = '#B9C2CB'
}

function Get-MtkmMockupColor {
    <#
    .SYNOPSIS
        Resolves a palette name or a #RRGGBB literal to a GDI+ colour.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Name)

    if ($script:MockupPalette.Contains($Name)) {
        return [System.Drawing.ColorTranslator]::FromHtml($script:MockupPalette[$Name])
    }
    if ($Name.StartsWith('#')) {
        return [System.Drawing.ColorTranslator]::FromHtml($Name)
    }
    throw ("Unknown mockup colour: {0}" -f $Name)
}

function New-MtkmMockupCanvas {
    <#
    .SYNOPSIS
        Creates the bitmap and the graphics context every primitive draws into.
    #>
    [CmdletBinding()]
    param(
        [int]$Width = 1200,
        [int]$Height = 760
    )

    Add-Type -AssemblyName System.Drawing

    $bitmap = New-Object System.Drawing.Bitmap $Width, $Height
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $graphics.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::ClearTypeGridFit
    $graphics.Clear((Get-MtkmMockupColor -Name 'Background'))

    return [pscustomobject]@{
        Bitmap   = $bitmap
        Graphics = $graphics
        Width    = $Width
        Height   = $Height
        Fonts    = (New-Object System.Collections.Generic.List[System.Drawing.Font])
        Brushes  = (New-Object System.Collections.Generic.List[System.Drawing.SolidBrush])
        Pens     = (New-Object System.Collections.Generic.List[System.Drawing.Pen])
    }
}

function Get-MtkmMockupFont {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][single]$Size,
        [System.Drawing.FontStyle]$Style = [System.Drawing.FontStyle]::Regular
    )

    foreach ($existing in $Canvas.Fonts) {
        if ([Math]::Abs($existing.Size - $Size) -lt 0.01 -and $existing.Style -eq $Style) {
            return $existing
        }
    }

    $font = New-Object System.Drawing.Font 'Segoe UI', $Size, $Style, ([System.Drawing.GraphicsUnit]::Point)
    $Canvas.Fonts.Add($font)
    return $font
}

function Get-MtkmMockupBrush {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][string]$Color
    )

    $brush = New-Object System.Drawing.SolidBrush (Get-MtkmMockupColor -Name $Color)
    $Canvas.Brushes.Add($brush)
    return $brush
}

function Get-MtkmMockupPen {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][string]$Color,
        [single]$Width = 1
    )

    $pen = New-Object System.Drawing.Pen (Get-MtkmMockupColor -Name $Color), $Width
    $Canvas.Pens.Add($pen)
    return $pen
}

function Save-MtkmMockupCanvas {
    <#
    .SYNOPSIS
        Writes the PNG and releases every GDI+ handle it accumulated.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][string]$Path
    )

    $directory = Split-Path -Parent $Path
    if ($directory -and -not (Test-Path -LiteralPath $directory)) {
        New-Item -ItemType Directory -Path $directory -Force | Out-Null
    }

    $Canvas.Bitmap.Save($Path, [System.Drawing.Imaging.ImageFormat]::Png)

    foreach ($font in $Canvas.Fonts) { $font.Dispose() }
    foreach ($brush in $Canvas.Brushes) { $brush.Dispose() }
    foreach ($pen in $Canvas.Pens) { $pen.Dispose() }
    $Canvas.Graphics.Dispose()
    $Canvas.Bitmap.Dispose()
}

function Add-MtkmMockupRectangle {
    <#
    .SYNOPSIS
        Fills and/or outlines a rectangle.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][single]$X,
        [Parameter(Mandatory)][single]$Y,
        [Parameter(Mandatory)][single]$Width,
        [Parameter(Mandatory)][single]$Height,
        [string]$Fill,
        [string]$Line,
        [single]$LineWidth = 1
    )

    if ($Fill) {
        $brush = Get-MtkmMockupBrush -Canvas $Canvas -Color $Fill
        $Canvas.Graphics.FillRectangle($brush, $X, $Y, $Width, $Height)
    }
    if ($Line) {
        $pen = Get-MtkmMockupPen -Canvas $Canvas -Color $Line -Width $LineWidth
        $Canvas.Graphics.DrawRectangle($pen, $X, $Y, $Width - 1, $Height - 1)
    }
}

function Add-MtkmMockupLine {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][single]$X,
        [Parameter(Mandatory)][single]$Y,
        [Parameter(Mandatory)][single]$Width,
        [string]$Color = 'BorderSoft'
    )

    $pen = Get-MtkmMockupPen -Canvas $Canvas -Color $Color
    $Canvas.Graphics.DrawLine($pen, $X, $Y, $X + $Width, $Y)
}

function Add-MtkmMockupText {
    <#
    .SYNOPSIS
        Draws one run of text, clipped to a box and trimmed with an ellipsis.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][AllowEmptyString()][string]$Text,
        [Parameter(Mandatory)][single]$X,
        [Parameter(Mandatory)][single]$Y,
        [Parameter(Mandatory)][single]$Width,
        [Parameter(Mandatory)][single]$Height,
        [single]$Size = 9,
        [System.Drawing.FontStyle]$Style = [System.Drawing.FontStyle]::Regular,
        [string]$Color = 'TextBody',
        [ValidateSet('Near', 'Center', 'Far')][string]$Align = 'Near',
        [ValidateSet('Top', 'Middle', 'Bottom')][string]$VerticalAlign = 'Middle'
    )

    $font = Get-MtkmMockupFont -Canvas $Canvas -Size $Size -Style $Style
    $brush = Get-MtkmMockupBrush -Canvas $Canvas -Color $Color

    $format = New-Object System.Drawing.StringFormat
    $format.Trimming = [System.Drawing.StringTrimming]::EllipsisCharacter
    $format.FormatFlags = [System.Drawing.StringFormatFlags]::NoWrap

    switch ($Align) {
        'Center' { $format.Alignment = [System.Drawing.StringAlignment]::Center }
        'Far'    { $format.Alignment = [System.Drawing.StringAlignment]::Far }
        default  { $format.Alignment = [System.Drawing.StringAlignment]::Near }
    }
    switch ($VerticalAlign) {
        'Top'    { $format.LineAlignment = [System.Drawing.StringAlignment]::Near }
        'Bottom' { $format.LineAlignment = [System.Drawing.StringAlignment]::Far }
        default  { $format.LineAlignment = [System.Drawing.StringAlignment]::Center }
    }

    $rectangle = New-Object System.Drawing.RectangleF $X, $Y, $Width, $Height
    $Canvas.Graphics.DrawString($Text, $font, $brush, $rectangle, $format)
    $format.Dispose()
}

function Add-MtkmMockupWindow {
    <#
    .SYNOPSIS
        The band Access draws above a form, so the image reads as a window and not as a page.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][string]$Caption,
        [string]$TabCaption
    )

    # The title bar carries the window title Access shows, the tab strip carries the open object.
    # Printing the same caption in both reads as a duplication, which is what it was.
    Add-MtkmMockupRectangle -Canvas $Canvas -X 0 -Y 0 -Width $Canvas.Width -Height 30 -Fill 'TitleBar' -Line 'Border'
    Add-MtkmMockupText -Canvas $Canvas -Text 'MomentumTechnicalKnowledgeManager : Database - Microsoft Access' `
        -X 12 -Y 0 -Width ($Canvas.Width - 190) -Height 30 -Size 8.5 -Color 'TextMuted'
    Add-MtkmMockupText -Canvas $Canvas -Text '_    []    X' -X ($Canvas.Width - 120) -Y 0 -Width 106 -Height 30 -Size 8 -Color 'TextFaint' -Align 'Far'

    Add-MtkmMockupRectangle -Canvas $Canvas -X 0 -Y 30 -Width $Canvas.Width -Height 26 -Fill 'ChromeBar' -Line 'BorderSoft'
    if (-not $TabCaption) { $TabCaption = $Caption }
    Add-MtkmMockupText -Canvas $Canvas -Text $TabCaption -X 14 -Y 30 -Width 460 -Height 26 -Size 8.5 -Style Bold -Color 'TextPrimary'

    return 56
}

function Add-MtkmMockupHeader {
    <#
    .SYNOPSIS
        Title and subtitle, placed as the dashboard places them.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][string]$Title,
        [string]$Subtitle,
        [single]$X = 28,
        [single]$Y = 24,
        [single]$Width = 1140
    )

    Add-MtkmMockupText -Canvas $Canvas -Text $Title -X $X -Y $Y -Width $Width -Height 32 -Size 18 -Style Bold -Color 'TextPrimary'
    if ($Subtitle) {
        Add-MtkmMockupText -Canvas $Canvas -Text $Subtitle -X ($X + 1) -Y ($Y + 32) -Width $Width -Height 20 -Size 9.5 -Color 'TextMuted'
    }
    return ($Y + 58)
}

function Add-MtkmMockupSection {
    <#
    .SYNOPSIS
        A section caption with the hairline the tables sit under.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][string]$Title,
        [Parameter(Mandatory)][single]$X,
        [Parameter(Mandatory)][single]$Y,
        [Parameter(Mandatory)][single]$Width,
        [string]$Hint
    )

    Add-MtkmMockupText -Canvas $Canvas -Text $Title -X $X -Y $Y -Width ($Width * 0.6) -Height 20 -Size 9.5 -Style Bold -Color 'TextPrimary'
    if ($Hint) {
        Add-MtkmMockupText -Canvas $Canvas -Text $Hint -X ($X + $Width * 0.6) -Y $Y -Width ($Width * 0.4) -Height 20 -Size 8.5 -Color 'TextFaint' -Align 'Far'
    }
    return ($Y + 24)
}

function Add-MtkmMockupStatusBar {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][string]$Text,
        [string]$Right
    )

    # The navigation panel owns the left edge, so the bar starts where that panel ends. The frame
    # records the boundary on the canvas; a canvas with no panel leaves it at zero.
    $left = 0
    if ($Canvas.PSObject.Properties.Name -contains 'ContentLeft') { $left = [single]$Canvas.ContentLeft }

    $y = $Canvas.Height - 26
    Add-MtkmMockupRectangle -Canvas $Canvas -X $left -Y $y -Width ($Canvas.Width - $left) -Height 26 -Fill 'ChromeBar' -Line 'BorderSoft'
    Add-MtkmMockupText -Canvas $Canvas -Text $Text -X ($left + 14) -Y $y -Width ($Canvas.Width - $left - 260) -Height 26 -Size 8 -Color 'TextMuted'
    if ($Right) {
        Add-MtkmMockupText -Canvas $Canvas -Text $Right -X ($Canvas.Width - 280) -Y $y -Width 266 -Height 26 -Size 8 -Color 'TextFaint' -Align 'Far'
    }
}
