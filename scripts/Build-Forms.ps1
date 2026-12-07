<#
.SYNOPSIS
    Creates the application forms from source, starting with frmDashboard.

.DESCRIPTION
    Forms are built programmatically rather than stored as binary objects, for the
    same reason the tables are: an .accdb cannot be diffed or reviewed, and a form
    whose layout lives only inside a binary file cannot be reconstructed from the
    repository.

    The geometry and palette constants come from Mtkm.Common.ps1, so every screen
    in the application shares one visual language instead of drifting screen by
    screen.

    Each form is rebuilt from scratch on every run. An existing form of the same
    name is deleted first, which means a control removed from this script really
    does disappear from the built application.

.PARAMETER DatabasePath
    Full path to the ACCDB. Defaults to the database recorded by the most recent
    Build-Database.ps1 run.

.PARAMETER WhatIf
    List the forms that would be created without touching the database.

.EXAMPLE
    .\scripts\Build-Forms.ps1
#>
[CmdletBinding()]
param(
    [string]$DatabasePath,
    [switch]$WhatIf
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'build-forms' | Out-Null
$config = Get-MtkmConfig

function Get-MtkmTargetDatabase {
    param(
        [string]$Explicit,
        [Parameter(Mandatory)][string]$BaseRelative
    )

    if (-not [string]::IsNullOrWhiteSpace($Explicit)) {
        if (-not (Test-Path -LiteralPath $Explicit)) { throw "Database not found: $Explicit" }
        return $Explicit
    }

    $pointer = Get-MtkmPath -RelativePath (Join-Path $BaseRelative 'latest-build.json')
    if (-not (Test-Path -LiteralPath $pointer)) {
        throw "No build state at $pointer. Run scripts\Build-Database.ps1 first."
    }
    $state = Get-Content -LiteralPath $pointer -Raw | ConvertFrom-Json
    $resolved = Get-MtkmPath -RelativePath $state.DatabasePath
    if (-not (Test-Path -LiteralPath $resolved)) { throw "Database from build state not found: $resolved" }
    return $resolved
}

function Add-MtkmLabel {
    <#
    .SYNOPSIS
        Adds a label to a form section and returns the control.

    .DESCRIPTION
        Access measures form controls in twips: 1440 twips to the inch. Every
        coordinate in this script is expressed in twips so the layout is
        resolution independent.
    #>
    param(
        [Parameter(Mandatory)][object]$Form,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$Caption,
        [int]$Left,
        [int]$Top,
        [int]$Width = 2400,
        [int]$Height = 300,
        [double]$FontSize = 10,
        [bool]$Bold = $false,
        [string]$ForeColour = '',
        [string]$Align = 'Left'
    )

    # acLabel = 100
    $label = $Form.CreateControl(100, $Name, 1)
    $label.Caption = $Caption
    $label.Left = $Left
    $label.Top = $Top
    $label.Width = $Width
    $label.Height = $Height
    $label.FontName = 'Segoe UI'
    $label.FontSize = $FontSize
    $label.FontBold = $Bold

    switch ($Align) {
        'Right'  { $label.TextAlign = 3 }   # right align
        'Center' { $label.TextAlign = 2 }   # centre
        default  { $label.TextAlign = 1 }   # left
    }

    if (-not [string]::IsNullOrWhiteSpace($ForeColour)) {
        $label.ForeColor = ConvertTo-AccessColor -Hex $ForeColour
    }

    return $label
}

Write-MtkmStep -Number 1 -Title 'Resolve the target database'

if ($WhatIf) {
    Write-Host '  frmDashboard'
    Write-MtkmLog -Level 'Info' -Message 'WhatIf: no database change was made.'
    return
}

$DatabasePath = Get-MtkmTargetDatabase -Explicit $DatabasePath -BaseRelative $config.BuildDirectory
Write-MtkmLog -Level 'Info' -Message ("Target database: {0}" -f $DatabasePath)

$access = Test-MtkmAccessAvailability
if (-not $access.Available) {
    Write-MtkmLog -Level 'Error' -Message $access.Reason
    throw 'Cannot build forms: Microsoft Access is not installed.'
}
function New-MtkmDashboardForm {
    <#
    .SYNOPSIS
        Creates frmDashboard and returns the new form object.

    .DESCRIPTION
        Nine indicators in a 3x3 grid of cards. Each card is a caption label and
        a value label; the value labels are the ones the code-behind writes to, so
        their names are part of the form's contract with modDashboard.

        The layout is computed from one column width and one row height rather
        than typed as thirty coordinates, so adding a tenth indicator is a
        one-line change instead of a re-layout.
    #>
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$FormName
    )

    $margin = 480
    $cardWidth = 3200
    $cardHeight = 1500
    $gap = 240

    # acForm = 0
    $form = $Application.CreateForm()
    $form.Name = $FormName
    $form.Caption = 'MTKM - Dashboard'
    $form.Width = ($margin * 2) + ($cardWidth * 3) + ($gap * 2)
    $form.RecordSelectors = $false
    $form.NavigationButtons = $false
    $form.DividingLines = $false
    $form.BorderStyle = 1                 # thin border
    $form.ScrollBars = 0                  # none
    $form.Detail.BackColor = (ConvertTo-AccessColor -Hex '#F7F8FA')

    [void](Add-MtkmLabel -Form $form -Name 'lblTitle' -Caption 'Technical Knowledge Manager' `
        -Left $margin -Top 360 -Width 8000 -Height 420 -FontSize 18 -Bold $true -ForeColour '#1F2933')

    [void](Add-MtkmLabel -Form $form -Name 'lblSubtitle' -Caption 'Document and procedure control panel' `
        -Left $margin -Top 780 -Width 8000 -Height 300 -FontSize 10 -ForeColour '#52606D')

    $indicators = @(
        @{ Caption = 'Documents';           ValueLabel = 'lblTotalDocuments' },
        @{ Caption = 'Published';           ValueLabel = 'lblPublishedDocuments' },
        @{ Caption = 'Drafts';              ValueLabel = 'lblDraftDocuments' },
        @{ Caption = 'Awaiting review';     ValueLabel = 'lblPendingReview' },
        @{ Caption = 'Approved SOPs';       ValueLabel = 'lblApprovedProcedures' },
        @{ Caption = 'Reference cases';     ValueLabel = 'lblReferenceCases' },
        @{ Caption = 'Linked cases';        ValueLabel = 'lblLinkedCases' },
        @{ Caption = 'Reviews due (30d)';   ValueLabel = 'lblUpcomingReviews' },
        @{ Caption = 'Archived excluded';   ValueLabel = 'lblArchivePolicy' }
    )

    $gridTop = 1320
    for ($index = 0; $index -lt $indicators.Count; $index++) {
        $column = $index % 3
        $row = [math]::Floor($index / 3)
        $left = $margin + ($column * ($cardWidth + $gap))
        $top = $gridTop + ($row * ($cardHeight + $gap))

        $cardLeft = $left
        $cardTop = $top

        # acRectangle = 105: a flat card behind the two labels.
        $card = $form.CreateControl(105, ("card{0}" -f $index), 1)
        $card.Left = $cardLeft
        $card.Top = $cardTop
        $card.Width = $cardWidth
        $card.Height = $cardHeight
        $card.BackColor = (ConvertTo-AccessColor -Hex '#FFFFFF')
        $card.BorderColor = (ConvertTo-AccessColor -Hex '#D9E2EC')
        $card.BorderWidth = 1

        [void](Add-MtkmLabel -Form $form -Name ("lblCaption{0}" -f $index) -Caption $indicators[$index].Caption `
            -Left ($cardLeft + 240) -Top ($cardTop + 200) -Width ($cardWidth - 480) -Height 300 `
            -FontSize 10 -ForeColour '#52606D')

        [void](Add-MtkmLabel -Form $form -Name $indicators[$index].ValueLabel -Caption '0' `
            -Left ($cardLeft + 240) -Top ($cardTop + 600) -Width ($cardWidth - 480) -Height 720 `
            -FontSize 32 -Bold $true -ForeColour '#1F2933')
    }

    $footerTop = $gridTop + (3 * ($cardHeight + $gap)) + 120

    [void](Add-MtkmLabel -Form $form -Name 'lblLastImport' -Caption 'No import has been recorded yet.' `
        -Left $margin -Top $footerTop -Width 7200 -Height 300 -FontSize 9 -ForeColour '#7B8794')

    [void](Add-MtkmLabel -Form $form -Name 'lblStatus' -Caption '' `
        -Left $margin -Top ($footerTop + 360) -Width 7200 -Height 300 -FontSize 9 -ForeColour '#B44D12')

    # acCommandButton = 104
    $refresh = $form.CreateControl(104, 'cmdRefresh', 1)
    $refresh.Caption = 'Refresh'
    $refresh.Left = $margin
    $refresh.Top = ($footerTop + 780)
    $refresh.Width = 1800
    $refresh.Height = 480
    $refresh.OnClick = '[Event Procedure]'
    $refresh.FontName = 'Segoe UI'
    $refresh.FontSize = 10

    return $form
}
function Set-MtkmFormCode {
    <#
    .SYNOPSIS
        Replaces the code-behind of a form with the supplied source.

    .DESCRIPTION
        Access keeps a form's module as a VBComponent. Adding from a string rather
        than importing a .formexport means the code lives in this script next to
        the controls it references, so a renamed control and its handler cannot
        drift apart.

        The existing code is cleared first: appending on every build would
        duplicate every procedure and fail to compile on the second run.
    #>
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$FormName,
        [Parameter(Mandatory)][string]$Source
    )

    $component = $Application.VBE.VBProject.VBComponents($FormName)
    $module = $component.CodeModule

    if ($module.CountOfLines -gt 0) {
        $module.DeleteLines(1, $module.CountOfLines)
    }
    $module.AddFromString($Source)
}

$dashboardCode = @'
Option Compare Database
Option Explicit

'==============================================================================
' frmDashboard
'
' The application's opening screen. It reports the state of the repository and
' nothing else: no editing happens here, so a technician cannot damage data by
' mistyping in a control they did not mean to open.
'
' All numbers come from one query through modDashboard. The screen therefore has
' exactly one thing that can fail, and when it fails it says so instead of
' showing zeros that would be read as "the repository is empty".
'==============================================================================

Private mLoaded As Boolean

Private Sub Form_Load()
    RefreshDashboard
    RecordDashboardView
End Sub

Private Sub cmdRefresh_Click()
    RefreshDashboard
End Sub

Private Sub RefreshDashboard()

    Dim counters As DashboardCounters
    Dim loaded As Boolean

    On Error GoTo Failed

    ' Keep the previous values visible if the refresh fails, but say so.
    loaded = LoadCounters(counters)

    If Not loaded Then
        Me!lblStatus.Caption = "The dashboard could not be refreshed. The values shown are from the last successful load."
        Exit Sub
    End If

    Me!lblTotalDocuments.Caption = Format$(counters.TotalDocuments, "#,##0")
    Me!lblPublishedDocuments.Caption = Format$(counters.PublishedDocuments, "#,##0")
    Me!lblDraftDocuments.Caption = Format$(counters.DraftDocuments, "#,##0")
    Me!lblPendingReview.Caption = Format$(counters.PendingReviewDocuments, "#,##0")
    Me!lblApprovedProcedures.Caption = Format$(counters.ApprovedProcedures, "#,##0")
    Me!lblReferenceCases.Caption = Format$(counters.ReferenceCases, "#,##0")
    Me!lblLinkedCases.Caption = Format$(counters.LinkedCases, "#,##0")
    Me!lblUpcomingReviews.Caption = Format$(counters.UpcomingReviews, "#,##0")

    ' BR-18 is a policy, not a count. The card states the policy so a reader of
    ' the screen knows archived documents are deliberately absent from the totals.
    Me!lblArchivePolicy.Caption = "Yes - BR-18"

    Me!lblLastImport.Caption = FormatLastImport(counters.LastImportAt)
    Me!lblStatus.Caption = ""

    mLoaded = True
    Exit Sub

Failed:
    Me!lblStatus.Caption = "Unexpected error while loading the dashboard: " & Err.Description
End Sub
'@

Write-MtkmStep -Number 2 -Title 'Create frmDashboard'

$session = $null
$formNames = @('frmDashboard')

try {
    $session = New-MtkmAccessSession
    $session.Application.OpenCurrentDatabase($DatabasePath)
    $session.IsOpenDatabase = $true
    $session.DatabasePath = $DatabasePath

    # Remove the previous build of each form so a deleted control really goes.
    foreach ($formName in $formNames) {
        $exists = $false
        try {
            $null = $session.Application.CurrentProject.AllForms($formName).Name
            $exists = $true
        } catch {
            $exists = $false
        }
        if ($exists) {
            $session.Application.DoCmd.DeleteObject(2, $formName)   # acForm = 2
            Write-MtkmLog -Level 'Info' -Message ("Removed the previous {0}" -f $formName)
        }
    }

    $form = New-MtkmDashboardForm -Application $session.Application -FormName 'frmDashboard'
    $session.Application.DoCmd.Save(2, 'frmDashboard')
    Write-MtkmLog -Level 'Success' -Message 'frmDashboard created with nine indicator cards.'

    Write-MtkmStep -Number 3 -Title 'Attach the code-behind'

    Set-MtkmFormCode -Application $session.Application -FormName 'frmDashboard' -Source $dashboardCode
    $session.Application.DoCmd.Save(2, 'frmDashboard')
    Write-MtkmLog -Level 'Success' -Message 'Event handlers attached to frmDashboard.'

    Write-MtkmStep -Number 4 -Title 'Verify the form exists'

    $verified = $false
    try {
        $name = $session.Application.CurrentProject.AllForms('frmDashboard').Name
        $verified = ($name -eq 'frmDashboard')
    } catch {
        $verified = $false
    }
    if (-not $verified) {
        throw 'frmDashboard was not found after the build.'
    }
    Write-MtkmLog -Level 'Success' -Message 'frmDashboard is present in the database.'

    Write-MtkmStep -Number 5 -Title 'Save and close'

    $session.Application.CloseCurrentDatabase()
    $session.IsOpenDatabase = $false

} finally {
    if ($session) { Close-MtkmAccessSession -Session $session -DatabaseAction 'Save' }
}

Write-MtkmLog -Level 'Success' -Message 'Build-Forms.ps1 completed.'

[pscustomobject]@{
    DatabasePath = $DatabasePath
    Forms        = $formNames.Count
    Created      = $formNames
}
