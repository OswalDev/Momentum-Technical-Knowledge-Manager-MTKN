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

    Four Access automation constraints shape the code below. Each one was
    established by probing the object model, not assumed:

      1. Form.Name is read-only. A form created by CreateForm() is called
         "Form1" and the only way to give it another name is DoCmd.Rename after
         it has been saved and closed.
      2. Form.CreateControl does not exist. Controls are added with
         Application.CreateControl(FormName, ControlType, Section, Parent,
         ControlName, Left, Top, Width, Height), and the section for a form's
         body is acDetail = 0, not 1.
      3. The VBA component behind a form is named "Form_<formname>", not
         "<formname>". Looking it up by the form name raises "Subscript out of
         range".
      4. StartupForm and friends do not exist on a fresh ACCDB; they are created
         on first use, which is what Set-MtkmStartupProperty handles.
      5. CreateControl's ControlName argument is accepted and ignored. Access
         names the new control Label0, Command1, Box2 and so on, so the name has
         to be assigned to the control afterwards. Skipping that leaves a form
         whose controls the code-behind cannot address.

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

# Access enumerations used below. Named rather than written as bare numbers,
# because acRectangle = 101 and acOptionButton = 105 are one digit apart and the
# wrong one produces a control that looks plausible and has no BackColor.
$script:AcLabel = 100
$script:AcRectangle = 101
$script:AcCommandButton = 104
$script:AcForm = 2
$script:AcReport = 3
$script:AcDetail = 0
$script:AcDesign = 1
$script:AcSaveNo = 2
$script:AcCmdCompileAllModules = 126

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

function Add-MtkmControl {
    <#
    .SYNOPSIS
        Adds one control to an open form in design view.

    .DESCRIPTION
        Application.CreateControl is the only API that adds a control; the Form
        object has no CreateControl method. The signature is
            (FormName, ControlType, Section, Parent, ControlName, Left, Top, Width, Height)
        and Section must be acDetail (0) for a control on the form body.
    #>
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$FormName,
        [Parameter(Mandatory)][int]$ControlType,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][int]$Left,
        [Parameter(Mandatory)][int]$Top,
        [Parameter(Mandatory)][int]$Width,
        [Parameter(Mandatory)][int]$Height
    )

    $control = $Application.CreateControl(
        $FormName, $ControlType, $script:AcDetail, '', $Name, $Left, $Top, $Width, $Height)

    # The ControlName argument above is accepted and ignored: Access names the
    # new control itself (Label0, Command1, Box2) and the name has to be assigned
    # afterwards. Without this the code-behind could not reference any control,
    # because none of them would be called what the script asked for.
    $control.Name = $Name

    return $control
}

function Add-MtkmLabel {
    <#
    .SYNOPSIS
        Adds a label to a form and returns the control.

    .DESCRIPTION
        Access measures form controls in twips: 1440 twips to the inch. Every
        coordinate in this script is expressed in twips so the layout is
        resolution independent.
    #>
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$FormName,
        [Parameter(Mandatory)][string]$Name,
        # AllowEmptyString because lblStatus exists precisely to be blank until
        # the dashboard fails; a Mandatory string parameter rejects '' otherwise.
        [Parameter(Mandatory)][AllowEmptyString()][string]$Caption,
        [int]$Left,
        [int]$Top,
        [int]$Width = 2400,
        [int]$Height = 300,
        [double]$FontSize = 10,
        [bool]$Bold = $false,
        [string]$ForeColour = '',
        [string]$Align = 'Left'
    )

    $label = Add-MtkmControl -Application $Application -FormName $FormName `
        -ControlType $script:AcLabel -Name $Name -Left $Left -Top $Top -Width $Width -Height $Height

    $label.Caption = $Caption

    # Geometry is re-applied after the caption because Access auto-sizes a label
    # to its text: a 3000-twip-wide label created empty and then given a caption
    # comes back 795 twips wide, which silently destroys the layout.
    $label.Width = $Width
    $label.Height = $Height

    $label.FontName = 'Segoe UI'
    $label.FontSize = $FontSize
    $label.FontBold = $Bold

    switch ($Align) {
        'Right'  { $label.TextAlign = 3 }
        'Center' { $label.TextAlign = 2 }
        default  { $label.TextAlign = 1 }
    }

    if (-not [string]::IsNullOrWhiteSpace($ForeColour)) {
        $label.ForeColor = ConvertTo-AccessColor -Hex $ForeColour
    }

    return $label
}

function Set-MtkmStartupProperty {
    <#
    .SYNOPSIS
        Writes one of the database properties Access reads when it opens the file.

    .DESCRIPTION
        StartupForm, StartupShowDBWindow and StartupShowStatusBar are not created with
        a new database: Access adds them only after the Options dialog has been used
        once. Setting one therefore means creating the property first, and the first
        attempt on a fresh ACCDB throws because the property genuinely does not exist.

        Without these three the file opens the way it did before this function
        existed — Navigation Pane in front, a list of tables behind — which is a
        database, not the application.
    #>
    param(
        [Parameter(Mandatory)][object]$Database,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][object]$Value,
        [Parameter(Mandatory)][int]$Type   # DAO DataTypeEnum: 1 = dbBoolean, 10 = dbText
    )

    $typedValue = $Value
    if ($Type -eq 1) { $typedValue = [bool]$Value }
    if ($Type -eq 10) { $typedValue = [string]$Value }

    # The property is removed and recreated rather than reassigned. An earlier
    # build left StartupShowDBWindow holding the *text* "false" inside a
    # Boolean-typed property, and such a value accepts neither an Int32 nor a
    # Boolean - "Unable to cast object of type 'System.Boolean' to type
    # 'System.String'". Recreating costs one line and always ends in a property
    # of the type Access expects.
    $property = $null
    try { $property = $Database.Properties($Name) } catch { $property = $null }
    if ($null -ne $property) { $Database.Properties.Delete($Name) }

    $property = $Database.CreateProperty($Name, $Type, $typedValue)
    $Database.Properties.Append($property)
    Write-MtkmLog -Level 'Info' -Message ("Startup property {0} set to {1}." -f $Name, $typedValue)
}
function New-MtkmDashboardForm {
    <#
    .SYNOPSIS
        Creates the dashboard form and returns the new form object.

    .DESCRIPTION
        Nine indicators in a 3x3 grid of cards. Each card is a caption label and
        a value label; the value labels are the ones the code-behind writes to, so
        their names are part of the form's contract with modDashboard.

        Returns nothing. The caller reads the name of the new form from
        Screen.ActiveForm, because reading Name back from the form object after
        controls have been added returned every control name concatenated.

        The layout is computed from one column width and one row height rather
        than typed as thirty coordinates, so adding a tenth indicator is a
        one-line change instead of a re-layout.

        The form arrives named "Form1" and Name is read-only, so the caller
        renames it after saving. Nothing here depends on the final name.
    #>
    param(
        [Parameter(Mandatory)][object]$Application
    )

    $margin = 480
    $cardWidth = 3200
    $cardHeight = 1500
    $gap = 240

    $form = $Application.CreateForm()
    $form.HasModule = $true
    $form.Caption = 'MTKM - Dashboard'
    $form.Width = ($margin * 2) + ($cardWidth * 3) + ($gap * 2)

    # The detail section has to be tall enough for three card rows, the footer,
    # the status line and the button. Left to its default a form keeps the
    # section height it was created with, which put the Refresh button on the
    # window's bottom edge where only its top half was visible.
    $form.Detail.Height = 8400
    $form.RecordSelectors = $false
    $form.NavigationButtons = $false
    $form.DividingLines = $false
    $form.BorderStyle = 1                 # thin border
    $form.ScrollBars = 0                  # none
    $form.Detail.BackColor = (ConvertTo-AccessColor -Hex '#F7F8FA')

    $formName = [string]$form.Name

    [void](Add-MtkmLabel -Application $Application -FormName $formName -Name 'lblTitle' `
        -Caption 'Technical Knowledge Manager' -Left $margin -Top 360 -Width 8000 -Height 420 `
        -FontSize 18 -Bold $true -ForeColour '#1F2933')

    [void](Add-MtkmLabel -Application $Application -FormName $formName -Name 'lblSubtitle' `
        -Caption 'Document and procedure control panel' -Left $margin -Top 780 -Width 8000 -Height 300 `
        -FontSize 10 -ForeColour '#52606D')

    $indicators = @(
        @{ Caption = 'Documents';           ValueLabel = 'lblTotalDocuments' },
        @{ Caption = 'Published';           ValueLabel = 'lblPublishedDocuments' },
        @{ Caption = 'Drafts';              ValueLabel = 'lblDraftDocuments' },
        @{ Caption = 'Awaiting review';     ValueLabel = 'lblPendingReview' },
        @{ Caption = 'Approved SOPs';       ValueLabel = 'lblApprovedProcedures' },
        @{ Caption = 'Reference cases';     ValueLabel = 'lblReferenceCases' },
        @{ Caption = 'Linked cases';        ValueLabel = 'lblLinkedCases' },
        @{ Caption = 'Reviews due (30d)';   ValueLabel = 'lblUpcomingReviews' },
        # The policy code belongs in the caption, not the value: the value label
        # is 32 pt in a 2720-twip column, and "Yes - BR-18" does not fit there -
        # it was rendered clipped to "Yes - BR-".
        @{ Caption = 'Archived excluded (BR-18)'; ValueLabel = 'lblArchivePolicy' }
    )

    $gridTop = 1320
    for ($index = 0; $index -lt $indicators.Count; $index++) {
        $column = $index % 3
        $row = [math]::Floor($index / 3)
        $cardLeft = $margin + ($column * ($cardWidth + $gap))
        $cardTop = $gridTop + ($row * ($cardHeight + $gap))

        # A flat card behind the two labels: acRectangle, which is 101. It is not
        # 105 - that is acOptionButton, and a form built with 105 produces radio
        # buttons where the cards should be.
        $card = Add-MtkmControl -Application $Application -FormName $formName `
            -ControlType $script:AcRectangle -Name ("card{0}" -f $index) `
            -Left $cardLeft -Top $cardTop -Width $cardWidth -Height $cardHeight
        $card.BackColor = (ConvertTo-AccessColor -Hex '#FFFFFF')
        $card.BorderColor = (ConvertTo-AccessColor -Hex '#D9E2EC')
        $card.BorderWidth = 1

        [void](Add-MtkmLabel -Application $Application -FormName $formName `
            -Name ("lblCaption{0}" -f $index) -Caption $indicators[$index].Caption `
            -Left ($cardLeft + 240) -Top ($cardTop + 200) -Width ($cardWidth - 480) -Height 300 `
            -FontSize 10 -ForeColour '#52606D')

        [void](Add-MtkmLabel -Application $Application -FormName $formName `
            -Name $indicators[$index].ValueLabel -Caption '0' `
            -Left ($cardLeft + 240) -Top ($cardTop + 600) -Width ($cardWidth - 480) -Height 720 `
            -FontSize 32 -Bold $true -ForeColour '#1F2933')
    }

    $footerTop = $gridTop + (3 * ($cardHeight + $gap)) + 120

    [void](Add-MtkmLabel -Application $Application -FormName $formName -Name 'lblLastImport' `
        -Caption 'No import has been recorded yet.' -Left $margin -Top $footerTop -Width 7200 -Height 300 `
        -FontSize 9 -ForeColour '#7B8794')

    [void](Add-MtkmLabel -Application $Application -FormName $formName -Name 'lblStatus' `
        -Caption '' -Left $margin -Top ($footerTop + 360) -Width 7200 -Height 300 `
        -FontSize 9 -ForeColour '#B44D12')

    $refresh = Add-MtkmControl -Application $Application -FormName $formName `
        -ControlType $script:AcCommandButton -Name 'cmdRefresh' `
        -Left $margin -Top ($footerTop + 780) -Width 1800 -Height 480
    $refresh.Caption = 'Refresh'
    $refresh.OnClick = '[Event Procedure]'
    $refresh.FontName = 'Segoe UI'
    $refresh.FontSize = 10

    # Navigation row. The dashboard is the entry point of the application, so
    # every screen must be reachable from here with one click.
    # Each button is as wide as its own caption needs. A single shared width
    # clipped "Knowledge base" to "Knowledge" and wrapped the rest onto a second
    # line that the 360-twip button height then cut in half.
    $navItems = @(
        @{ Name = 'cmdDashboard'; Caption = 'Dashboard'; Width = 1200 },
        @{ Name = 'cmdDocuments'; Caption = 'Documents'; Width = 1250 },
        @{ Name = 'cmdProcedures'; Caption = 'Procedures'; Width = 1300 },
        @{ Name = 'cmdKnowledgeBase'; Caption = 'Knowledge base'; Width = 1650 },
        @{ Name = 'cmdCases'; Caption = 'Cases'; Width = 950 },
        @{ Name = 'cmdVersions'; Caption = 'Versions'; Width = 1150 },
        @{ Name = 'cmdReports'; Caption = 'Reports'; Width = 1120 },
        @{ Name = 'cmdSettings'; Caption = 'Settings'; Width = 1120 }
    )

    $navTop = $footerTop + 1380
    $navLeft = $margin
    foreach ($item in $navItems) {
        $button = Add-MtkmControl -Application $Application -FormName $formName `
            -ControlType $script:AcCommandButton -Name $item.Name `
            -Left $navLeft -Top $navTop -Width $item.Width -Height 360
        $button.Caption = $item.Caption
        $button.OnClick = '[Event Procedure]'
        $button.FontName = 'Segoe UI'
        $button.FontSize = 9
        if ($item.Name -eq 'cmdDashboard') {
            $button.BackColor = (ConvertTo-AccessColor -Hex '#1F2933')
            $button.ForeColor = (ConvertTo-AccessColor -Hex '#FFFFFF')
        }
        $navLeft += ($item.Width + 70)
    }

    # The caller reads the name from Screen.ActiveForm, not from this object:
    # reading Name back from a form that has had controls added to it returned
    # the concatenation of every control name, which is not a name at all.
    [void]$formName
}

function Set-MtkmFormCode {
    <#
    .SYNOPSIS
        Replaces the code-behind of a form with the supplied source.

    .DESCRIPTION
        Access keeps a form's module as a VBComponent named "Form_<formname>".
        Asking the project for "<formname>" raises "Subscript out of range" even
        when the form exists, because the component and the form are different
        objects that merely share a suffix.

        The existing code is cleared first: appending on every build would
        duplicate every procedure and fail to compile on the second run.
    #>
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$FormName,
        [Parameter(Mandatory)][string]$Source
    )

    $componentName = 'Form_' + $FormName
    $component = $Application.VBE.ActiveVBProject.VBComponents($componentName)
    $module = $component.CodeModule

    if ($module.CountOfLines -gt 0) {
        $module.DeleteLines(1, $module.CountOfLines)
    }
    $module.AddFromString($Source)
    return [int]$module.CountOfLines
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

Private Sub cmdDocuments_Click()
    OpenDocuments
End Sub

Private Sub cmdProcedures_Click()
    OpenProcedures
End Sub

Private Sub cmdKnowledgeBase_Click()
    OpenKnowledgeBase
End Sub

Private Sub cmdCases_Click()
    OpenReferenceCases
End Sub

Private Sub cmdVersions_Click()
    OpenVersionControl
End Sub

Private Sub cmdReports_Click()
    OpenReports
End Sub

Private Sub cmdSettings_Click()
    OpenSettings
End Sub

Private Sub RefreshDashboard()

    Dim counters As DashboardCounters
    Dim loaded As Boolean

    On Error GoTo Failed

    ' Keep the previous values visible if the refresh fails, but say so.
    loaded = LoadCounters(counters)

    If Not loaded Then
        ' modDashboard records why. Saying only "could not be refreshed" would
        ' leave the reader with a number-shaped hole and no next step.
        Me!lblStatus.Caption = "The dashboard could not be refreshed. " & LastDashboardError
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
    Me!lblArchivePolicy.Caption = "Yes"

    Me!lblLastImport.Caption = FormatLastImport(counters.LastImportAt)
    Me!lblStatus.Caption = ""

    mLoaded = True
    Exit Sub

Failed:
    Me!lblStatus.Caption = "Unexpected error while loading the dashboard: " & Err.Description
End Sub
'@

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

Write-MtkmStep -Number 2 -Title 'Create frmDashboard'

$session = $null
$formNames = @('frmDashboard')

try {
    $session = New-MtkmAccessSession
    $session.Application.OpenCurrentDatabase($DatabasePath)
    $session.IsOpenDatabase = $true
    $session.DatabasePath = $DatabasePath

    # Opening the database runs its StartupForm, so frmDashboard is already
    # open at this point. It has to be closed before it can be deleted.
    foreach ($formName in $formNames) {
        $openForm = $false
        try {
            $openForm = ($session.Application.CurrentProject.AllForms($formName).IsLoaded -eq $true)
        } catch {
            $openForm = $false
        }
        if ($openForm) {
            $session.Application.DoCmd.Close($script:AcForm, $formName, $script:AcSaveNo)
            Write-MtkmLog -Level 'Info' -Message ("Closed the open {0} before rebuilding it." -f $formName)
        }
    }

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
            $session.Application.DoCmd.DeleteObject($script:AcForm, $formName)
            Write-MtkmLog -Level 'Info' -Message ("Removed the previous {0}" -f $formName)
        }
    }

    New-MtkmDashboardForm -Application $session.Application
    $defaultName = [string]$session.Application.Screen.ActiveForm.Name
    Write-MtkmLog -Level 'Debug' -Message ("Access named the new form {0}; renaming it to frmDashboard." -f $defaultName)

    # Save under the name Access chose, close it, then rename. Name is read-only,
    # so this is the only route to a form that is called what the rest of the
    # application expects.
    $session.Application.DoCmd.Save($script:AcForm, $defaultName)
    $session.Application.DoCmd.Close($script:AcForm, $defaultName, $script:AcSaveNo)
    $session.Application.DoCmd.Rename('frmDashboard', $script:AcForm, $defaultName)
    Write-MtkmLog -Level 'Success' -Message 'frmDashboard created with nine indicator cards.'

    Write-MtkmStep -Number 3 -Title 'Attach the code-behind'

    $session.Application.DoCmd.OpenForm('frmDashboard', $script:AcDesign)
    $lineCount = Set-MtkmFormCode -Application $session.Application -FormName 'frmDashboard' -Source $dashboardCode
    Write-MtkmLog -Level 'Debug' -Message ("Code-behind holds {0} line(s)." -f $lineCount)

    $session.Application.RunCommand($script:AcCmdCompileAllModules)
    $session.Application.DoCmd.Save($script:AcForm, 'frmDashboard')
    $session.Application.DoCmd.Close($script:AcForm, 'frmDashboard', $script:AcSaveNo)
    Write-MtkmLog -Level 'Success' -Message 'Event handlers attached to frmDashboard, project compiled.'

    Write-MtkmStep -Number 4 -Title 'Make the database open as an application'

    $startupDb = $session.Application.CurrentDb()
    Set-MtkmStartupProperty -Database $startupDb -Name 'StartupForm' -Value 'frmDashboard' -Type 10
    Set-MtkmStartupProperty -Database $startupDb -Name 'StartupShowDBWindow' -Value $false -Type 1
    Set-MtkmStartupProperty -Database $startupDb -Name 'StartupShowStatusBar' -Value $false -Type 1
    Write-MtkmLog -Level 'Success' -Message 'Double-clicking the ACCDB now opens frmDashboard, without the Navigation Pane.'

    Write-MtkmStep -Number 5 -Title 'Verify the form exists'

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

    # Reopen in design view only to count the controls: a form that saved but
    # lost its controls would still pass the name check above.
    $controlCount = 0
    try {
        $session.Application.DoCmd.OpenForm('frmDashboard', $script:AcDesign)
        $controlCount = [int]$session.Application.Screen.ActiveForm.Controls.Count
        $session.Application.DoCmd.Close($script:AcForm, 'frmDashboard', $script:AcSaveNo)
    } catch {
        Write-MtkmLog -Level 'Warn' -Message ("Could not count the controls: {0}" -f $_.Exception.Message)
    }
    Write-MtkmLog -Level 'Success' -Message ("frmDashboard is present in the database with {0} control(s)." -f $controlCount)

    Write-MtkmStep -Number 6 -Title 'Save and close'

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
