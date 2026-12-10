<#
.SYNOPSIS
    The controls the MTKM screens are composed from: inputs, buttons, pills, tables, fields, cards.

.DESCRIPTION
    Split from Mtkm.Mockup.ps1, which owns the canvas and the text primitives. Every control here
    draws in the same visual language as the running dashboard: square corners, one-pixel borders,
    white surfaces on the #F7F8FA form background, Segoe UI, and colour used only to carry meaning
    (a status pill, a primary action).

    Dot-source both files before composing a screen.
#>

Set-StrictMode -Version Latest

function Add-MtkmMockupInput {
    <#
    .SYNOPSIS
        A text box, a combo box or a check box, drawn as Access draws them.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][single]$X,
        [Parameter(Mandatory)][single]$Y,
        [Parameter(Mandatory)][single]$Width,
        [AllowEmptyString()][string]$Text = '',
        [ValidateSet('TextBox', 'Combo', 'Check', 'Search')][string]$Kind = 'TextBox',
        [single]$Height = 26,
        [string]$Label
    )

    if ($Label) {
        Add-MtkmMockupText -Canvas $Canvas -Text $Label -X $X -Y ($Y - 18) -Width $Width -Height 15 -Size 8 -Color 'TextMuted' -VerticalAlign 'Bottom'
    }

    if ($Kind -eq 'Check') {
        Add-MtkmMockupRectangle -Canvas $Canvas -X $X -Y ($Y + 4) -Width 14 -Height 14 -Fill 'Surface' -Line 'TextFaint'
        Add-MtkmMockupText -Canvas $Canvas -Text $Text -X ($X + 20) -Y $Y -Width ($Width - 20) -Height $Height -Size 8.5 -Color 'TextBody'
        return
    }

    Add-MtkmMockupRectangle -Canvas $Canvas -X $X -Y $Y -Width $Width -Height $Height -Fill 'Surface' -Line 'InputEdge'

    if ($Kind -eq 'Combo') {
        Add-MtkmMockupRectangle -Canvas $Canvas -X ($X + $Width - 21) -Y ($Y + 1) -Width 20 -Height ($Height - 2) -Fill 'ChromeBar' -Line 'InputEdge'
        Add-MtkmMockupText -Canvas $Canvas -Text 'v' -X ($X + $Width - 21) -Y $Y -Width 20 -Height $Height -Size 7.5 -Color 'TextMuted' -Align 'Center'
    }
    if ($Kind -eq 'Search') {
        # The magnifier is drawn, not typed: U+2315 has no glyph in Segoe UI and rendered as a bar.
        Add-MtkmMockupRectangle -Canvas $Canvas -X ($X + 8) -Y ($Y + 6) -Width 9 -Height 9 -Line 'TextFaint'
        Add-MtkmMockupRectangle -Canvas $Canvas -X ($X + 17) -Y ($Y + 14) -Width 4 -Height 1 -Fill 'TextFaint'
        Add-MtkmMockupRectangle -Canvas $Canvas -X ($X + 19) -Y ($Y + 15) -Width 1 -Height 3 -Fill 'TextFaint'
        Add-MtkmMockupText -Canvas $Canvas -Text $Text -X ($X + 28) -Y $Y -Width ($Width - 34) -Height $Height -Size 8.5 -Color 'TextBody'
        return
    }

    Add-MtkmMockupText -Canvas $Canvas -Text $Text -X ($X + 8) -Y $Y -Width ($Width - 32) -Height $Height -Size 8.5 -Color 'TextBody'
}

function Add-MtkmMockupButton {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][single]$X,
        [Parameter(Mandatory)][single]$Y,
        [Parameter(Mandatory)][single]$Width,
        [Parameter(Mandatory)][string]$Text,
        [ValidateSet('Primary', 'Secondary', 'Quiet')][string]$Kind = 'Secondary',
        [single]$Height = 27
    )

    switch ($Kind) {
        'Primary' {
            Add-MtkmMockupRectangle -Canvas $Canvas -X $X -Y $Y -Width $Width -Height $Height -Fill 'Accent' -Line 'AccentEdge'
            $colour = 'Surface'
        }
        'Quiet' {
            Add-MtkmMockupRectangle -Canvas $Canvas -X $X -Y $Y -Width $Width -Height $Height -Fill 'Background' -Line 'Border'
            $colour = 'TextBody'
        }
        default {
            Add-MtkmMockupRectangle -Canvas $Canvas -X $X -Y $Y -Width $Width -Height $Height -Fill 'ChromeBar' -Line 'InputEdge'
            $colour = 'TextBody'
        }
    }

    Add-MtkmMockupText -Canvas $Canvas -Text $Text -X ($X + 3) -Y $Y -Width ($Width - 6) -Height $Height -Size 8.5 -Color $colour -Align 'Center'
}

function Get-MtkmMockupPillKind {
    <#
    .SYNOPSIS
        Maps a stored status to a pill colour, so the same word is the same colour everywhere.
    #>
    [CmdletBinding()]
    param([AllowEmptyString()][string]$Status)

    switch -Regex ($Status) {
        '^(Published|Approved|Active|Closed|Imported|Completed|Success|Current)$' { return 'Success' }
        '^(Draft|InReview|In Review|PendingReview|Pending|Open|Staging|Review)$' { return 'Warning' }
        '^(Obsolete|Archived|Rejected|Failed|Inactive|Superseded)$' { return 'Error' }
        '^(Reviewed)$' { return 'Info' }
        default { return 'Neutral' }
    }
}

function Add-MtkmMockupPill {
    <#
    .SYNOPSIS
        A status chip: Published, Draft, Obsolete, and so on.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][single]$X,
        [Parameter(Mandatory)][single]$Y,
        [Parameter(Mandatory)][string]$Text,
        [ValidateSet('Neutral', 'Success', 'Warning', 'Error', 'Info')][string]$Kind = 'Neutral',
        [single]$Width = 0,
        [single]$Height = 17
    )

    if ($Width -le 0) {
        $Width = [Math]::Min(96, [Math]::Max(52, ($Text.Length * 5.6 + 16)))
    }

    # Centred text wider than its box paints outside it on both sides, which is what a long saved
    # query name did inside a report card. The chip never draws past its own box.
    $maxChars = [int][Math]::Floor(($Width - 10) / 5.2)
    if ($maxChars -lt 6) { $maxChars = 6 }
    if ($Text.Length -gt $maxChars) { $Text = $Text.Substring(0, $maxChars - 3) + '...' }

    switch ($Kind) {
        'Success' { $fill = 'SuccessSoft'; $edge = 'SuccessEdge'; $colour = 'Success' }
        'Warning' { $fill = 'WarningSoft'; $edge = 'WarningEdge'; $colour = 'Warning' }
        'Error'   { $fill = 'ErrorSoft';   $edge = 'ErrorEdge';   $colour = 'Error' }
        'Info'    { $fill = 'AccentSoft';  $edge = '#C3D8EA';    $colour = 'Accent' }
        default   { $fill = 'ChromeBar';   $edge = '#D2DAE2';    $colour = 'TextMuted' }
    }

    Add-MtkmMockupRectangle -Canvas $Canvas -X $X -Y $Y -Width $Width -Height $Height -Fill $fill -Line $edge
    Add-MtkmMockupText -Canvas $Canvas -Text $Text -X $X -Y $Y -Width $Width -Height $Height -Size 7.5 -Color $colour -Align 'Center'
}

function Add-MtkmMockupField {
    <#
    .SYNOPSIS
        A label above a boxed value, the way the detail screens are laid out.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][single]$X,
        [Parameter(Mandatory)][single]$Y,
        [Parameter(Mandatory)][single]$Width,
        [Parameter(Mandatory)][string]$Label,
        [AllowEmptyString()][string]$Value = '',
        [single]$Height = 26,
        [ValidateSet('Value', 'ReadOnly', 'Input')][string]$Kind = 'Value'
    )

    # A DAO date arrives as a DateTime, and string interpolation renders it in the machine's date
    # format with a clock time the screen never displays. Anything carrying a time is a date here.
    if ($Value -match '\d{1,2}:\d{2}') {
        $parsed = [datetime]::MinValue
        if ([datetime]::TryParse($Value, [ref]$parsed)) { $Value = $parsed.ToString('yyyy-MM-dd') }
    }

    # An empty read-only field is a fact the screen states, not a gap: say so with a dash.
    if ([string]::IsNullOrWhiteSpace($Value)) { $Value = '-' }

    Add-MtkmMockupText -Canvas $Canvas -Text $Label -X $X -Y ($Y - 17) -Width $Width -Height 14 -Size 8 -Color 'TextMuted' -VerticalAlign 'Bottom'

    switch ($Kind) {
        'ReadOnly' {
            Add-MtkmMockupRectangle -Canvas $Canvas -X $X -Y $Y -Width $Width -Height $Height -Fill 'ChromeBar' -Line 'Border'
            $colour = 'TextMuted'
        }
        'Input' {
            Add-MtkmMockupRectangle -Canvas $Canvas -X $X -Y $Y -Width $Width -Height $Height -Fill 'Surface' -Line 'InputEdge'
            $colour = 'TextBody'
        }
        default {
            Add-MtkmMockupRectangle -Canvas $Canvas -X $X -Y $Y -Width $Width -Height $Height -Fill 'Surface' -Line 'FieldEdge'
            $colour = 'TextBody'
        }
    }

    Add-MtkmMockupText -Canvas $Canvas -Text $Value -X ($X + 8) -Y $Y -Width ($Width - 14) -Height $Height -Size 8.5 -Color $colour
}

function Add-MtkmMockupKpi {
    <#
    .SYNOPSIS
        One indicator card, matching the dashboard's cards dimension for dimension.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][single]$X,
        [Parameter(Mandatory)][single]$Y,
        [Parameter(Mandatory)][string]$Caption,
        [Parameter(Mandatory)][string]$Value,
        [single]$Width = 244,
        [single]$Height = 74
    )

    Add-MtkmMockupRectangle -Canvas $Canvas -X $X -Y $Y -Width $Width -Height $Height -Fill 'Surface' -Line 'Border'
    Add-MtkmMockupText -Canvas $Canvas -Text $Caption -X ($X + 12) -Y ($Y + 9) -Width ($Width - 24) -Height 17 -Size 8.5 -Color 'TextMuted'
    Add-MtkmMockupText -Canvas $Canvas -Text $Value -X ($X + 10) -Y ($Y + 28) -Width ($Width - 20) -Height 38 -Size 19 -Style Bold -Color 'TextPrimary'
}

function Add-MtkmMockupTable {
    <#
    .SYNOPSIS
        A continuous-form grid: banded header, one line per record, thin separators.

    .PARAMETER Columns
        Ordered array of @{ Header = 'Code'; Field = 'DocumentCode'; Width = 120 }. A column without
        Width shares the remaining space in proportion to its header length.

    .PARAMETER Format
        Optional map of field name to a script block, so a screen can reshape a value (a date, a
        joined name) without changing the row objects.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][single]$X,
        [Parameter(Mandatory)][single]$Y,
        [Parameter(Mandatory)][single]$Width,
        [Parameter(Mandatory)][object[]]$Columns,
        [object[]]$Rows = @(),
        [single]$RowHeight = 25,
        [single]$HeaderHeight = 27,
        [switch]$PillStatus,
        [string]$StatusField = 'Status',
        [int]$MaxRows = 100,
        [hashtable]$Format
    )

    $layout = Get-MtkmMockupColumnLayout -Columns $Columns -Width $Width

    Add-MtkmMockupRectangle -Canvas $Canvas -X $X -Y $Y -Width $Width -Height $HeaderHeight -Fill 'HeaderBand' -Line 'Border'
    $cursor = $X
    foreach ($entry in $layout) {
        Add-MtkmMockupText -Canvas $Canvas -Text $entry.Header -X ($cursor + 9) -Y $Y -Width ($entry.Width - 13) -Height $HeaderHeight -Size 8 -Style Bold -Color '#33414E'
        $cursor += $entry.Width
    }

    $rowTop = $Y + $HeaderHeight
    $count = 0
    foreach ($row in $Rows) {
        if ($count -ge $MaxRows) { break }

        $fill = if ($count % 2 -eq 1) { '#FCFDFE' } else { 'Surface' }
        Add-MtkmMockupRectangle -Canvas $Canvas -X $X -Y $rowTop -Width $Width -Height $RowHeight -Fill $fill
        Add-MtkmMockupRectangle -Canvas $Canvas -X $X -Y ($rowTop + $RowHeight - 1) -Width $Width -Height 1 -Fill 'BorderSoft'

        $cursor = $X
        foreach ($entry in $layout) {
            $value = Get-MtkmMockupCellValue -Row $row -Field $entry.Field -Format $Format

            # An empty cell means the record has no value there; a blank reads as a rendering fault.
            if ([string]::IsNullOrWhiteSpace($value) -and $entry.Field -ne $layout[0].Field) { $value = '-' }

            if ($PillStatus -and $entry.Field -eq $StatusField -and $value -ne '-') {
                $kind = Get-MtkmMockupPillKind -Status $value
                # The chip has to stay inside its own column, or it paints over the next one.
                $pillWidth = [single][Math]::Min(($entry.Width - 14), [Math]::Max(52, ($value.Length * 6.1 + 18)))
                Add-MtkmMockupPill -Canvas $Canvas -X ($cursor + 7) -Y ($rowTop + ($RowHeight - 17) / 2) -Text $value -Kind $kind -Width $pillWidth
            } else {
                $colour = if ($entry.Field -eq $layout[0].Field) { 'TextPrimary' } else { 'TextBody' }
                $style = if ($entry.Field -eq $layout[0].Field) { [System.Drawing.FontStyle]::Bold } else { [System.Drawing.FontStyle]::Regular }
                Add-MtkmMockupText -Canvas $Canvas -Text $value -X ($cursor + 9) -Y $rowTop -Width ($entry.Width - 13) -Height $RowHeight -Size 8.5 -Style $style -Color $colour
            }
            $cursor += $entry.Width
        }

        $rowTop += $RowHeight
        $count++
    }

    if ($count -eq 0) {
        Add-MtkmMockupRectangle -Canvas $Canvas -X $X -Y $rowTop -Width $Width -Height $RowHeight -Fill 'Surface'
        Add-MtkmMockupText -Canvas $Canvas -Text 'No records match the current filters.' -X ($X + 10) -Y $rowTop -Width ($Width - 20) -Height $RowHeight -Size 8.5 -Color 'TextFaint'
        $rowTop += $RowHeight
    }

    Add-MtkmMockupRectangle -Canvas $Canvas -X $X -Y $Y -Width $Width -Height ($rowTop - $Y) -Line 'Border'
    return $rowTop
}

function Get-MtkmMockupColumnLayout {
    <#
    .SYNOPSIS
        Resolves explicit and proportional column widths so the grid closes exactly.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object[]]$Columns,
        [Parameter(Mandatory)][single]$Width
    )

    $fixed = 0
    $weightTotal = 0
    foreach ($column in $Columns) {
        if ($column.ContainsKey('Width') -and $column.Width) { $fixed += [single]$column.Width }
        else { $weightTotal += [Math]::Max(6, $column.Header.Length) }
    }

    $remaining = [Math]::Max(40, ($Width - $fixed))
    $layout = New-Object System.Collections.Generic.List[object]

    foreach ($column in $Columns) {
        if ($column.ContainsKey('Width') -and $column.Width) {
            $layout.Add([pscustomobject]@{ Header = $column.Header; Field = $column.Field; Width = [single]$column.Width })
        } else {
            $share = $remaining * ([Math]::Max(6, $column.Header.Length) / [single][Math]::Max(1, $weightTotal))
            $layout.Add([pscustomobject]@{ Header = $column.Header; Field = $column.Field; Width = [single]$share })
        }
    }

    $assigned = 0
    foreach ($entry in $layout) { $assigned += $entry.Width }
    if ($layout.Count -gt 0) {
        $layout[$layout.Count - 1].Width = $layout[$layout.Count - 1].Width + ($Width - $assigned)
    }
    return $layout
}

function Get-MtkmMockupCellValue {
    <#
    .SYNOPSIS
        Turns whatever the recordset produced into the string a cell shows.
    #>
    [CmdletBinding(DefaultParameterSetName = 'Row')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'Row')][AllowNull()][object]$Row,
        [Parameter(Mandatory)][string]$Field,
        [hashtable]$Format
    )

    if ($Format -and $Format.ContainsKey($Field)) {
        $formatted = & $Format[$Field] $Row
        if ($null -ne $formatted) { return [string]$formatted }
        return ''
    }

    if ($null -eq $Row) { return '' }
    $names = $Row.PSObject.Properties.Name
    if ($names -notcontains $Field) { return '' }

    $raw = $Row.$Field
    if ($null -eq $raw) { return '' }
    if ($raw -is [datetime]) { return $raw.ToString('yyyy-MM-dd') }
    if ($raw -is [bool]) { return $(if ($raw) { 'Yes' } else { 'No' }) }

    $text = [string]$raw
    if ($text -match '^\d{4}-\d{2}-\d{2}T') { return $text.Substring(0, 10) }
    return $text
}
# The navigation the application shell carries, in the order the specification lists it.
$script:MockupNavigation = @(
    'Dashboard'
    'Documents'
    'Procedures'
    'Knowledge base'
    'Versions'
    'Reference cases'
    'Import'
    'Reports'
    'Settings'
    'Categories'
)

function Add-MtkmMockupSidebar {
    <#
    .SYNOPSIS
        The left navigation band: navy panel, one entry per module, the current one highlighted.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Canvas,
        [Parameter(Mandatory)][single]$Top,
        [Parameter(Mandatory)][single]$Bottom,
        [string]$Active = 'Dashboard',
        [single]$Width = 212
    )

    Add-MtkmMockupRectangle -Canvas $Canvas -X 0 -Y $Top -Width $Width -Height ($Bottom - $Top) -Fill '#102A43'

    Add-MtkmMockupText -Canvas $Canvas -Text 'MTKM' -X 20 -Y ($Top + 16) -Width ($Width - 40) -Height 24 -Size 13 -Style Bold -Color 'Surface'
    Add-MtkmMockupText -Canvas $Canvas -Text 'Technical knowledge' -X 20 -Y ($Top + 40) -Width ($Width - 40) -Height 18 -Size 7.5 -Color '#9FB3C8'
    Add-MtkmMockupRectangle -Canvas $Canvas -X 20 -Y ($Top + 66) -Width ($Width - 40) -Height 1 -Fill '#1C3D5A'

    $itemTop = $Top + 80
    foreach ($item in $script:MockupNavigation) {
        $isActive = ($item -eq $Active)
        if ($isActive) {
            Add-MtkmMockupRectangle -Canvas $Canvas -X 0 -Y $itemTop -Width $Width -Height 32 -Fill '#1C3D5A'
            Add-MtkmMockupRectangle -Canvas $Canvas -X 0 -Y $itemTop -Width 3 -Height 32 -Fill '#2684C7'
            Add-MtkmMockupText -Canvas $Canvas -Text $item -X 22 -Y $itemTop -Width ($Width - 34) -Height 32 -Size 9 -Style Bold -Color 'Surface'
        } else {
            Add-MtkmMockupText -Canvas $Canvas -Text $item -X 22 -Y $itemTop -Width ($Width - 34) -Height 32 -Size 9 -Color '#B7C5D3'
        }
        $itemTop += 34
    }

    # Version of the application, bottom of the panel, as the specification places it.
    Add-MtkmMockupText -Canvas $Canvas -Text 'v1.0 - ACE database' -X 20 -Y ($Bottom - 30) -Width ($Width - 40) -Height 20 -Size 7.5 -Color '#7C93A8'
}

function New-MtkmMockupFrame {
    <#
    .SYNOPSIS
        Starts a screen: window band, navigation panel, header with the refresh command, content area.

    .DESCRIPTION
        The shell is the one the delivered application uses: a navy navigation panel down the left,
        a header band carrying the screen title, its subtitle and the Refresh command, and the
        content to the right of both. Returns X, Y and ContentWidth so a screen never hard-codes
        where the shell ends.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Title,
        [string]$Subtitle,
        [Parameter(Mandatory)][string]$Caption,
        [Parameter(Mandatory)][string]$Active,
        [int]$Width = 1200,
        [int]$Height = 760,
        [string]$RefreshText = 'Refresh'
    )

    $canvas = New-MtkmMockupCanvas -Width $Width -Height $Height
    $windowBottom = Add-MtkmMockupWindow -Canvas $canvas -Caption $Caption

    $sidebarWidth = 212
    $headerHeight = 78
    $statusHeight = 26
    $sidebarBottom = $Height - $statusHeight

    Add-MtkmMockupSidebar -Canvas $canvas -Top $windowBottom -Bottom $sidebarBottom -Active $Active -Width $sidebarWidth

    # Header band, to the right of the panel and separated from the content by a hairline.
    Add-MtkmMockupRectangle -Canvas $canvas -X $sidebarWidth -Y $windowBottom -Width ($Width - $sidebarWidth) -Height $headerHeight -Fill 'Surface'
    Add-MtkmMockupLine -Canvas $canvas -X $sidebarWidth -Y ($windowBottom + $headerHeight) -Width ($Width - $sidebarWidth) -Color 'Border'
    Add-MtkmMockupRectangle -Canvas $canvas -X $sidebarWidth -Y $windowBottom -Width 1 -Height $headerHeight -Fill 'Border'

    $textLeft = $sidebarWidth + 26
    Add-MtkmMockupText -Canvas $canvas -Text $Title -X $textLeft -Y ($windowBottom + 16) -Width ($Width - $textLeft - 160) -Height 26 -Size 13 -Style Bold -Color 'TextPrimary'
    Add-MtkmMockupText -Canvas $canvas -Text $Subtitle -X ($textLeft + 1) -Y ($windowBottom + 43) -Width ($Width - $textLeft - 160) -Height 20 -Size 8.5 -Color 'TextMuted'

    $refreshWidth = 96
    $refreshX = $Width - 26 - $refreshWidth
    Add-MtkmMockupRectangle -Canvas $canvas -X $refreshX -Y ($windowBottom + 24) -Width $refreshWidth -Height 28 -Fill 'AccentSoft' -Line '#A8C6DE'
    Add-MtkmMockupText -Canvas $canvas -Text $RefreshText -X $refreshX -Y ($windowBottom + 24) -Width $refreshWidth -Height 28 -Size 8.5 -Color 'Accent' -Align 'Center'

    # The status bar must start where the panel ends; it reads ContentLeft off the canvas.
    $canvas | Add-Member -NotePropertyName 'ContentLeft' -NotePropertyValue $sidebarWidth -Force
    $canvas | Add-Member -NotePropertyName 'HeaderBottom' -NotePropertyValue ($windowBottom + $headerHeight) -Force

    return [pscustomobject]@{
        Canvas       = $canvas
        X            = $sidebarWidth + 26
        Y            = $windowBottom + $headerHeight + 20
        ContentWidth = $Width - $sidebarWidth - 52
    }
}
