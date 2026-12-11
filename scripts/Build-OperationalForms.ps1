<#
.SYNOPSIS
    Builds the seven operational screens and their two detail forms.

.DESCRIPTION
    Companion to Build-Forms.ps1, which owns frmDashboard. Keeping the dashboard
    builder untouched is deliberate: it has passed end-to-end verification, and
    this script owns frmDocuments, frmDocumentDetails, frmProcedures,
    frmProcedureDetails, frmKnowledgeBase, frmReferenceCases,
    frmVersionControl, frmReports and frmSettings.

    Every screen is rebuilt from scratch on each run, so removing a control or a
    field from this file removes it from the application. Code-behind comes from
    src\forms\<name>.bas; shared UI helpers come from modUi.

    The forms are unbound. A value-list list box is filled from saved QueryDefs
    by modUi, so a filter is a parameter binding, not assembled SQL.

.PARAMETER DatabasePath
    Full path to the ACCDB. Defaults to the database recorded by the latest
    Build-Database.ps1 run.

.PARAMETER WhatIf
    List the forms that would be generated without touching the database.

.EXAMPLE
    .\scripts\Build-OperationalForms.ps1
#>
[CmdletBinding()]
param(
    [string]$DatabasePath,
    [switch]$WhatIf
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')
. (Join-Path $PSScriptRoot 'lib\Mtkm.FormBuilder.ps1')

Initialize-MtkmLog -Name 'build-operational-forms' | Out-Null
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

function Add-MtkmList {
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$FormName,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][int]$Left,
        [Parameter(Mandatory)][int]$Top,
        [Parameter(Mandatory)][int]$Width,
        [Parameter(Mandatory)][int]$Height
    )

    # A value list cannot render ColumnHeads, so the caption band is a row of
    # labels above the grid. The list gives up 300 twips at the top to make room
    # for it and keeps its bottom edge where the layout put it. modUi.UiListHeaders
    # fills in the captions and the widths from the list's own ColumnWidths, so a
    # column change never has to be repeated here.
    $bandHeight = 300
    $control = Add-MtkmFormBox -Application $Application -FormName $FormName `
        -ControlType $script:AcListBox -Name $Name -Left $Left -Top ($Top + $bandHeight) `
        -Width $Width -Height ($Height - $bandHeight) `
        -BackColour '#FFFFFF' -BorderColour '#D9E2EC'
    $control.FontName = 'Segoe UI'
    $control.FontSize = 9
    $control.ColumnHeads = $false

    for ($index = 1; $index -le 12; $index++) {
        Add-MtkmCaption -Application $Application -FormName $FormName `
            -Name ($Name + 'Head' + $index) -Caption '' `
            -Left $Left -Top $Top -Width 1 -Height $bandHeight `
            -FontSize 8 -Bold $true -ForeColour '#7B8794' | Out-Null
    }

    return $control
}

function Add-MtkmCombo {
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$FormName,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][int]$Left,
        [Parameter(Mandatory)][int]$Top,
        [Parameter(Mandatory)][int]$Width
    )

    $control = Add-MtkmFormBox -Application $Application -FormName $FormName `
        -ControlType $script:AcComboBox -Name $Name -Left $Left -Top $Top -Width $Width -Height 320 `
        -BackColour '#FFFFFF' -BorderColour '#D9E2EC'
    $control.FontName = 'Segoe UI'
    $control.FontSize = 9
    $control.LimitToList = $true
    return $control
}

function Add-MtkmText {
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$FormName,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][int]$Left,
        [Parameter(Mandatory)][int]$Top,
        [Parameter(Mandatory)][int]$Width,
        [int]$Height = 320,
        [bool]$Multiline = $false,
        [bool]$ReadOnly = $false
    )

    $control = Add-MtkmFormBox -Application $Application -FormName $FormName `
        -ControlType $script:AcTextBox -Name $Name -Left $Left -Top $Top -Width $Width -Height $Height `
        -BackColour '#FFFFFF' -BorderColour '#D9E2EC'
    $control.FontName = 'Segoe UI'
    $control.FontSize = 9
    if ($Multiline) {
        $control.EnterKeyBehavior = $true
        $control.ScrollBars = 2
    }
    if ($ReadOnly) {
        $control.Locked = $true
        $control.TabStop = $false
    }
    return $control
}

function Add-MtkmCheck {
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$FormName,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$Caption,
        [Parameter(Mandatory)][int]$Left,
        [Parameter(Mandatory)][int]$Top
    )

    # acCheckBox is a bare check box: no Caption and no font properties. The
    # visible caption is a separate label, placed to the right.
    $box = Add-MtkmFormBox -Application $Application -FormName $FormName `
        -ControlType $script:AcCheckBox -Name $Name `
        -Left $Left -Top $Top -Width 260 -Height 260
    [void](Add-MtkmCaption -Application $Application -FormName $FormName `
        -Name ($Name + 'Caption') -Caption $Caption `
        -Left ($Left + 340) -Top ($Top + 30) -Width 2300 -Height 280)
    return $box
}

function Add-MtkmCaption {
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$FormName,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][AllowEmptyString()][string]$Caption,
        [Parameter(Mandatory)][int]$Left,
        [Parameter(Mandatory)][int]$Top,
        [int]$Width = 2400,
        [int]$Height = 300,
        [double]$FontSize = 9,
        [bool]$Bold = $false,
        [string]$ForeColour = '#52606D'
    )

    return Add-MtkmFormBox -Application $Application -FormName $FormName `
        -ControlType $script:AcLabel -Name $Name -Caption $Caption `
        -Left $Left -Top $Top -Width $Width -Height $Height `
        -FontSize $FontSize -Bold $Bold -ForeColour $ForeColour
}

function Add-MtkmButton {
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$FormName,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$Caption,
        [Parameter(Mandatory)][int]$Left,
        [Parameter(Mandatory)][int]$Top,
        [int]$Width = 1800
    )

    return Add-MtkmFormBox -Application $Application -FormName $FormName `
        -ControlType $script:AcCommandButton -Name $Name -Caption $Caption `
        -Left $Left -Top $Top -Width $Width -Height 360 -FontSize 9
}

function Build-MtkmDocumentsForm {
    param([Parameter(Mandatory)][object]$Application)

    $name = New-MtkmBaseForm -Application $Application -FormName 'frmDocuments' `
        -Title 'Document register' -Subtitle 'Identity, classification and current publication' `
        -Width 15000 -Height 9300 -ActiveNav 'Documents'

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblSearchCaption' `
        -Caption 'Search' -Left 480 -Top 1180 -Width 900 | Out-Null
    Add-MtkmText -Application $Application -FormName $name -Name 'txtSearch' `
        -Left 1440 -Top 1120 -Width 3900 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdSearch' `
        -Caption 'Search' -Left 5460 -Top 1100 -Width 1100 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblCategory' `
        -Caption 'Category' -Left 6800 -Top 1180 -Width 1000 | Out-Null
    Add-MtkmCombo -Application $Application -FormName $name -Name 'cboCategory' `
        -Left 7840 -Top 1120 -Width 2400 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblStatusCaption' `
        -Caption 'Status' -Left 10400 -Top 1180 -Width 700 | Out-Null
    Add-MtkmCombo -Application $Application -FormName $name -Name 'cboStatus' `
        -Left 11140 -Top 1120 -Width 1900 | Out-Null
    Add-MtkmCheck -Application $Application -FormName $name -Name 'chkIncludeArchived' `
        -Caption 'Include archived' -Left 13200 -Top 1120 | Out-Null

    Add-MtkmList -Application $Application -FormName $name -Name 'lstDocuments' `
        -Left 480 -Top 1660 -Width 14000 -Height 5800 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblCount' `
        -Caption '0 document(s)' -Left 480 -Top 7540 -Width 2500 | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblStatus' `
        -Caption '' -Left 3000 -Top 7540 -Width 8000 -ForeColour '#B44D12' | Out-Null

    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdOpen' `
        -Caption 'Open selected' -Left 480 -Top 7960 -Width 1900 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdNew' `
        -Caption 'New document' -Left 2460 -Top 7960 -Width 1900 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdRefresh' `
        -Caption 'Refresh' -Left 4440 -Top 7960 -Width 1400 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdRead' `
        -Caption 'Read content' -Left 5960 -Top 7960 -Width 1900 | Out-Null

    return $name
}

function Build-MtkmDocumentDetailsForm {
    param([Parameter(Mandatory)][object]$Application)

    $name = New-MtkmBaseForm -Application $Application -FormName 'frmDocumentDetails' `
        -Title 'Document details' -Subtitle 'Classification, current revision and version history' `
        -Width 11200 -Height 7400 -ActiveNav 'Documents'

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblHeader' `
        -Caption '' -Left 480 -Top 1120 -Width 9000 -Height 420 -FontSize 13 -Bold $true `
        -ForeColour '#1F2933' | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblCodeCaption' `
        -Caption 'Code' -Left 480 -Top 1720 -Width 1100 | Out-Null
    Add-MtkmText -Application $Application -FormName $name -Name 'txtCode' `
        -Left 1620 -Top 1660 -Width 2400 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblTitleCaption' `
        -Caption 'Title' -Left 4320 -Top 1720 -Width 900 | Out-Null
    Add-MtkmText -Application $Application -FormName $name -Name 'txtTitle' `
        -Left 5280 -Top 1660 -Width 5400 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblCategory' `
        -Caption 'Category' -Left 480 -Top 2180 -Width 1100 | Out-Null
    Add-MtkmCombo -Application $Application -FormName $name -Name 'cboCategory' `
        -Left 1620 -Top 2120 -Width 3400 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblReviewCaption' `
        -Caption 'Review due' -Left 5400 -Top 2180 -Width 1200 | Out-Null
    Add-MtkmText -Application $Application -FormName $name -Name 'txtReviewDue' `
        -Left 6660 -Top 2120 -Width 2100 | Out-Null
    Add-MtkmCheck -Application $Application -FormName $name -Name 'chkArchived' `
        -Caption 'Archived' -Left 9000 -Top 2120 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblKeywordsCaption' `
        -Caption 'Keywords' -Left 480 -Top 2640 -Width 1100 | Out-Null
    Add-MtkmText -Application $Application -FormName $name -Name 'txtKeywords' `
        -Left 1620 -Top 2580 -Width 8900 -Height 600 -Multiline $true | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblVersionCaption' `
        -Caption 'Current version' -Left 480 -Top 3400 -Width 1700 | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblVersion' `
        -Caption '-' -Left 2200 -Top 3400 -Width 1400 -ForeColour '#1F2933' | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblVersionStatus' `
        -Caption 'Draft' -Left 3700 -Top 3400 -Width 2200 -ForeColour '#1F2933' | Out-Null

    Add-MtkmList -Application $Application -FormName $name -Name 'lstVersions' `
        -Left 480 -Top 3900 -Width 10200 -Height 2200 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblStatus' `
        -Caption '' -Left 480 -Top 6220 -Width 10200 -ForeColour '#B44D12' | Out-Null

    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdSave' `
        -Caption 'Save' -Left 480 -Top 6600 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdNewVersion' `
        -Caption 'New version' -Left 2360 -Top 6600 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdPromote' `
        -Caption 'Promote selected' -Left 4240 -Top 6600 -Width 2100 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdBack' `
        -Caption 'Back' -Left 6440 -Top 6600 -Width 1200 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdReadContent' `
        -Caption 'Read content' -Left 7760 -Top 6600 -Width 1900 | Out-Null

    return $name
}

function Build-MtkmDocumentReaderForm {
    param([Parameter(Mandatory)][object]$Application)

    # The whole screen must fit inside a 900px window: at 12000 twips the header
    # band fell above the visible area and the document title was never shown.
    $name = New-MtkmBaseForm -Application $Application -FormName 'frmDocumentReader' `
        -Title 'Document reader' -Subtitle 'Organised, read-only view of the selected document version' `
        -Width 13200 -Height 9800 -ActiveNav 'Documents'

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblHeader' `
        -Caption '' -Left 480 -Top 1120 -Width 12200 -Height 400 -FontSize 13 -Bold $true `
        -ForeColour '#1F2933' | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblVersion' `
        -Caption '' -Left 480 -Top 1560 -Width 12200 -Height 300 -FontSize 10 -Bold $true `
        -ForeColour '#2F80A8' | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblIdentity' `
        -Caption '' -Left 480 -Top 1900 -Width 12200 -Height 280 -FontSize 9 `
        -ForeColour '#1F2933' | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblPeople' `
        -Caption '' -Left 480 -Top 2200 -Width 12200 -Height 280 `
        -ForeColour '#1F2933' | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblDates' `
        -Caption '' -Left 480 -Top 2500 -Width 12200 -Height 280 `
        -ForeColour '#1F2933' | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblDescriptionHeader' `
        -Caption 'Document description' -Left 480 -Top 2860 -Width 3000 -Height 280 -Bold $true `
        -ForeColour '#1F2933' | Out-Null
    Add-MtkmText -Application $Application -FormName $name -Name 'txtDescription' `
        -Left 480 -Top 3160 -Width 12200 -Height 520 -Multiline $true -ReadOnly $true | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblSummaryHeader' `
        -Caption 'Version summary' -Left 480 -Top 3760 -Width 3000 -Height 280 -Bold $true `
        -ForeColour '#1F2933' | Out-Null
    Add-MtkmText -Application $Application -FormName $name -Name 'txtSummary' `
        -Left 480 -Top 4060 -Width 12200 -Height 520 -Multiline $true -ReadOnly $true | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblKeywordsHeader' `
        -Caption 'Keywords' -Left 480 -Top 4660 -Width 3000 -Height 280 -Bold $true `
        -ForeColour '#1F2933' | Out-Null
    Add-MtkmText -Application $Application -FormName $name -Name 'txtKeywords' `
        -Left 480 -Top 4960 -Width 12200 -Height 400 -Multiline $true -ReadOnly $true | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblContentHeader' `
        -Caption 'Document content' -Left 480 -Top 5440 -Width 3000 -Height 280 -Bold $true `
        -ForeColour '#1F2933' | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblStorage' `
        -Caption '' -Left 3500 -Top 5440 -Width 2400 -Height 280 `
        -ForeColour '#52606D' | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblFilePath' `
        -Caption '' -Left 480 -Top 5740 -Width 12200 -Height 280 `
        -ForeColour '#52606D' | Out-Null
    Add-MtkmText -Application $Application -FormName $name -Name 'txtContent' `
        -Left 480 -Top 6040 -Width 12200 -Height 2600 -Multiline $true -ReadOnly $true | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblStatus' `
        -Caption '' -Left 480 -Top 8740 -Width 12200 -Height 280 -ForeColour '#B44D12' | Out-Null

    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdBack' `
        -Caption 'Back' -Left 480 -Top 9060 -Width 1400 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdOpenFile' `
        -Caption 'Open file' -Left 1980 -Top 9060 -Width 1600 | Out-Null

    return $name
}

function Build-MtkmProceduresForm {
    param([Parameter(Mandatory)][object]$Application)

    $name = New-MtkmBaseForm -Application $Application -FormName 'frmProcedures' `
        -Title 'Procedure register' -Subtitle 'Standard operating procedures, coverage and workflow state' `
        -Width 15000 -Height 9300 -ActiveNav 'Procedures'

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblSearchCaption' `
        -Caption 'Search' -Left 480 -Top 1180 -Width 900 | Out-Null
    Add-MtkmText -Application $Application -FormName $name -Name 'txtSearch' `
        -Left 1440 -Top 1120 -Width 3900 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdSearch' `
        -Caption 'Search' -Left 5460 -Top 1100 -Width 1100 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblCategory' `
        -Caption 'Category' -Left 6800 -Top 1180 -Width 1000 | Out-Null
    Add-MtkmCombo -Application $Application -FormName $name -Name 'cboCategory' `
        -Left 7840 -Top 1120 -Width 2400 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblStatusCaption' `
        -Caption 'Status' -Left 10400 -Top 1180 -Width 700 | Out-Null
    Add-MtkmCombo -Application $Application -FormName $name -Name 'cboStatus' `
        -Left 11140 -Top 1120 -Width 1900 | Out-Null
    Add-MtkmCheck -Application $Application -FormName $name -Name 'chkIncludeInactive' `
        -Caption 'Include inactive' -Left 13200 -Top 1120 | Out-Null

    Add-MtkmList -Application $Application -FormName $name -Name 'lstProcedures' `
        -Left 480 -Top 1660 -Width 14000 -Height 5800 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblCount' `
        -Caption '0 procedure(s)' -Left 480 -Top 7540 -Width 2500 | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblStatus' `
        -Caption '' -Left 3000 -Top 7540 -Width 8000 -ForeColour '#B44D12' | Out-Null

    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdOpen' `
        -Caption 'Open selected' -Left 480 -Top 7960 -Width 1900 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdNew' `
        -Caption 'New procedure' -Left 2460 -Top 7960 -Width 1900 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdExport' `
        -Caption 'Open reports' -Left 4440 -Top 7960 -Width 1700 | Out-Null

    return $name
}

function Build-MtkmProcedureDetailsForm {
    param([Parameter(Mandatory)][object]$Application)

    $name = New-MtkmBaseForm -Application $Application -FormName 'frmProcedureDetails' `
        -Title 'Procedure details' -Subtitle 'SOP identity, ordered steps and device coverage' `
        -Width 13200 -Height 9600 -ActiveNav 'Procedures'

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblHeader' `
        -Caption '' -Left 480 -Top 1120 -Width 10000 -Height 420 -FontSize 13 -Bold $true `
        -ForeColour '#1F2933' | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblVersionCaption' `
        -Caption 'Current version' -Left 480 -Top 1700 -Width 1700 | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblVersion' `
        -Caption '-' -Left 2200 -Top 1700 -Width 1400 -ForeColour '#1F2933' | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblStatusText' `
        -Caption 'Draft' -Left 3700 -Top 1700 -Width 2200 -ForeColour '#1F2933' | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblEstimatedCaption' `
        -Caption 'Estimated minutes' -Left 6100 -Top 1700 -Width 1800 | Out-Null
    Add-MtkmText -Application $Application -FormName $name -Name 'txtEstimated' `
        -Left 8000 -Top 1640 -Width 1200 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblObjective' `
        -Caption 'Objective' -Left 480 -Top 2200 -Width 1200 | Out-Null
    Add-MtkmText -Application $Application -FormName $name -Name 'txtObjective' `
        -Left 480 -Top 2520 -Width 12200 -Height 900 -Multiline $true | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblSteps' `
        -Caption '0' -Left 480 -Top 3580 -Width 900 | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblStepsCaption' `
        -Caption 'step(s)' -Left 1400 -Top 3580 -Width 1100 | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblDevices' `
        -Caption '0' -Left 2800 -Top 3580 -Width 900 | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblDevicesCaption' `
        -Caption 'device(s)' -Left 3700 -Top 3580 -Width 1200 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblStepsHeader' `
        -Caption 'Ordered steps' -Left 480 -Top 3980 -Width 2000 -Bold $true | Out-Null
    Add-MtkmList -Application $Application -FormName $name -Name 'lstSteps' `
        -Left 480 -Top 4300 -Width 12200 -Height 2600 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblDevicesHeader' `
        -Caption 'Device coverage' -Left 480 -Top 7040 -Width 2200 -Bold $true | Out-Null
    Add-MtkmList -Application $Application -FormName $name -Name 'lstDevices' `
        -Left 480 -Top 7360 -Width 9000 -Height 1300 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblStatus' `
        -Caption '' -Left 9600 -Top 7360 -Width 3100 -ForeColour '#B44D12' | Out-Null

    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdSave' `
        -Caption 'Save' -Left 480 -Top 8780 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdAddStep' `
        -Caption 'Add step' -Left 2360 -Top 8780 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdPublish' `
        -Caption 'Publish version' -Left 4240 -Top 8780 -Width 2000 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdBack' `
        -Caption 'Back' -Left 6340 -Top 8780 -Width 1200 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdOpenReports' `
        -Caption 'Reports' -Left 7640 -Top 8780 -Width 1300 | Out-Null

    return $name
}

function Build-MtkmKnowledgeBaseForm {
    param([Parameter(Mandatory)][object]$Application)

    $name = New-MtkmBaseForm -Application $Application -FormName 'frmKnowledgeBase' `
        -Title 'Knowledge base' -Subtitle 'Search across published documents and procedures' `
        -Width 15000 -Height 9300 -ActiveNav 'Knowledge base'

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblSearchCaption' `
        -Caption 'Search' -Left 480 -Top 1180 -Width 900 | Out-Null
    Add-MtkmText -Application $Application -FormName $name -Name 'txtSearch' `
        -Left 1440 -Top 1120 -Width 3900 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdSearch' `
        -Caption 'Search' -Left 5460 -Top 1100 -Width 1100 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblKind' `
        -Caption 'Result kind' -Left 6800 -Top 1180 -Width 1200 | Out-Null
    Add-MtkmCombo -Application $Application -FormName $name -Name 'cboKind' `
        -Left 8060 -Top 1120 -Width 1600 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblCategory' `
        -Caption 'Category' -Left 9900 -Top 1180 -Width 1000 | Out-Null
    Add-MtkmCombo -Application $Application -FormName $name -Name 'cboCategory' `
        -Left 10960 -Top 1120 -Width 2700 | Out-Null

    Add-MtkmList -Application $Application -FormName $name -Name 'lstResults' `
        -Left 480 -Top 1660 -Width 14000 -Height 5800 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblCount' `
        -Caption '0 result(s)' -Left 480 -Top 7540 -Width 2500 | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblStatus' `
        -Caption '' -Left 3000 -Top 7540 -Width 8000 -ForeColour '#B44D12' | Out-Null

    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdOpen' `
        -Caption 'Open selected' -Left 480 -Top 7960 -Width 1900 | Out-Null

    return $name
}

function Build-MtkmReferenceCasesForm {
    param([Parameter(Mandatory)][object]$Application)

    $name = New-MtkmBaseForm -Application $Application -FormName 'frmReferenceCases' `
        -Title 'Reference cases' -Subtitle 'Salesforce case projection and SOP associations' `
        -Width 15000 -Height 9500 -ActiveNav 'Cases'

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblSearchCaption' `
        -Caption 'Search' -Left 480 -Top 1180 -Width 900 | Out-Null
    Add-MtkmText -Application $Application -FormName $name -Name 'txtSearch' `
        -Left 1440 -Top 1120 -Width 3400 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdSearch' `
        -Caption 'Search' -Left 4960 -Top 1100 -Width 1100 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblStatusCaption' `
        -Caption 'Status' -Left 6300 -Top 1180 -Width 800 | Out-Null
    Add-MtkmCombo -Application $Application -FormName $name -Name 'cboStatus' `
        -Left 7160 -Top 1120 -Width 2000 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblPriority' `
        -Caption 'Priority' -Left 9400 -Top 1180 -Width 900 | Out-Null
    Add-MtkmCombo -Application $Application -FormName $name -Name 'cboPriority' `
        -Left 10360 -Top 1120 -Width 1800 | Out-Null

    Add-MtkmCheck -Application $Application -FormName $name -Name 'chkIncludeArchived' `
        -Caption 'Archived' -Left 12360 -Top 1120 | Out-Null
    Add-MtkmCheck -Application $Application -FormName $name -Name 'chkLinkedOnly' `
        -Caption 'Linked only' -Left 13600 -Top 1120 | Out-Null

    Add-MtkmList -Application $Application -FormName $name -Name 'lstCases' `
        -Left 480 -Top 1660 -Width 14000 -Height 3900 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblLinkedHeader' `
        -Caption 'Linked procedures' -Left 480 -Top 5700 -Width 2400 -Bold $true | Out-Null
    Add-MtkmList -Application $Application -FormName $name -Name 'lstLinked' `
        -Left 480 -Top 6020 -Width 10500 -Height 1800 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblCount' `
        -Caption '0 case(s)' -Left 480 -Top 7920 -Width 2200 | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblStatus' `
        -Caption '' -Left 2800 -Top 7920 -Width 8500 -ForeColour '#B44D12' | Out-Null

    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdLink' `
        -Caption 'Link SOP to case' -Left 480 -Top 8340 -Width 2100 | Out-Null

    return $name
}

function Build-MtkmVersionControlForm {
    param([Parameter(Mandatory)][object]$Application)

    $name = New-MtkmBaseForm -Application $Application -FormName 'frmVersionControl' `
        -Title 'Version control' -Subtitle 'Revision history, publication state and demotion' `
        -Width 13000 -Height 9600 -ActiveNav 'Versions'

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblDocument' `
        -Caption 'No document selected.' -Left 480 -Top 1120 -Width 11000 -Height 420 `
        -FontSize 12 -Bold $true -ForeColour '#1F2933' | Out-Null

    Add-MtkmList -Application $Application -FormName $name -Name 'lstVersions' `
        -Left 480 -Top 1700 -Width 12000 -Height 3600 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblCount' `
        -Caption '0 version(s)' -Left 480 -Top 5420 -Width 2000 | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblStatus' `
        -Caption '' -Left 2600 -Top 5420 -Width 9000 -ForeColour '#B44D12' | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblVersionNumber' `
        -Caption '-' -Left 480 -Top 5900 -Width 1100 -ForeColour '#1F2933' | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblVersionTitle' `
        -Caption '' -Left 1680 -Top 5900 -Width 6200 -ForeColour '#1F2933' | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblStorage' `
        -Caption '' -Left 8000 -Top 5900 -Width 1800 | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblLocation' `
        -Caption '' -Left 9900 -Top 5900 -Width 2800 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblCreatedCaption' `
        -Caption 'Created' -Left 480 -Top 6300 -Width 1000 | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblCreated' `
        -Caption '' -Left 1500 -Top 6300 -Width 2200 | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblReviewedCaption' `
        -Caption 'Reviewed' -Left 4000 -Top 6300 -Width 1000 | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblReviewed' `
        -Caption '' -Left 5020 -Top 6300 -Width 2200 | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblApprovedCaption' `
        -Caption 'Approved' -Left 7500 -Top 6300 -Width 1000 | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblApproved' `
        -Caption '' -Left 8520 -Top 6300 -Width 2200 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblSummaryCaption' `
        -Caption 'Change summary' -Left 480 -Top 6720 -Width 1600 | Out-Null
    Add-MtkmText -Application $Application -FormName $name -Name 'txtChangeSummary' `
        -Left 480 -Top 7040 -Width 11800 -Height 1100 -Multiline $true | Out-Null

    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdPromote' `
        -Caption 'Promote selected' -Left 480 -Top 8400 -Width 2000 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdDemote' `
        -Caption 'Demote selected' -Left 2560 -Top 8400 -Width 2000 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdNewVersion' `
        -Caption 'Open document' -Left 4640 -Top 8400 -Width 1900 | Out-Null

    return $name
}

function Build-MtkmReportsForm {
    param([Parameter(Mandatory)][object]$Application)

    $name = New-MtkmBaseForm -Application $Application -FormName 'frmReports' `
        -Title 'Reports' -Subtitle 'Native Access reports bound to saved queries' `
        -Width 12000 -Height 8200 -ActiveNav 'Reports'

    Add-MtkmList -Application $Application -FormName $name -Name 'lstReports' `
        -Left 480 -Top 1200 -Width 11200 -Height 4200 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblExport' `
        -Caption '' -Left 480 -Top 5540 -Width 11200 -Height 600 -ForeColour '#52606D' | Out-Null

    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdPreview' `
        -Caption 'Preview' -Left 480 -Top 6380 -Width 1700 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdExport' `
        -Caption 'Export PDF' -Left 2260 -Top 6380 -Width 1700 | Out-Null

    return $name
}

function Build-MtkmSettingsForm {
    param([Parameter(Mandatory)][object]$Application)

    $name = New-MtkmBaseForm -Application $Application -FormName 'frmSettings' `
        -Title 'Settings' -Subtitle 'Runtime configuration stored in tblSettings' `
        -Width 12800 -Height 9000 -ActiveNav 'Settings'

    Add-MtkmList -Application $Application -FormName $name -Name 'lstSettings' `
        -Left 480 -Top 1200 -Width 12000 -Height 3800 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblCount' `
        -Caption '0 setting(s)' -Left 480 -Top 5120 -Width 2200 | Out-Null
    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblStatus' `
        -Caption '' -Left 2800 -Top 5120 -Width 8500 -ForeColour '#B44D12' | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblKeyCaption' `
        -Caption 'Key' -Left 480 -Top 5660 -Width 900 | Out-Null
    Add-MtkmText -Application $Application -FormName $name -Name 'txtSettingKey' `
        -Left 1440 -Top 5600 -Width 4000 | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblValueCaption' `
        -Caption 'Value' -Left 5680 -Top 5660 -Width 900 | Out-Null
    Add-MtkmText -Application $Application -FormName $name -Name 'txtSettingValue' `
        -Left 6640 -Top 5600 -Width 5800 -Height 900 -Multiline $true | Out-Null

    Add-MtkmCaption -Application $Application -FormName $name -Name 'lblDescription' `
        -Caption '' -Left 480 -Top 6640 -Width 12000 -Height 700 -ForeColour '#52606D' | Out-Null

    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdSave' `
        -Caption 'Save setting' -Left 480 -Top 7620 -Width 1800 | Out-Null
    Add-MtkmButton -Application $Application -FormName $name -Name 'cmdRevert' `
        -Caption 'Revert' -Left 2360 -Top 7620 -Width 1500 | Out-Null

    return $name
}

$script:FormDefinitions = @(
    @{ Name = 'frmDocuments';        Source = 'frmDocuments.bas';        Builder = ${function:Build-MtkmDocumentsForm} },
    @{ Name = 'frmDocumentDetails';  Source = 'frmDocumentDetails.bas';  Builder = ${function:Build-MtkmDocumentDetailsForm} },
    @{ Name = 'frmDocumentReader';   Source = 'frmDocumentReader.bas';   Builder = ${function:Build-MtkmDocumentReaderForm} },
    @{ Name = 'frmProcedures';       Source = 'frmProcedures.bas';       Builder = ${function:Build-MtkmProceduresForm} },
    @{ Name = 'frmProcedureDetails'; Source = 'frmProcedureDetails.bas'; Builder = ${function:Build-MtkmProcedureDetailsForm} },
    @{ Name = 'frmKnowledgeBase';    Source = 'frmKnowledgeBase.bas';    Builder = ${function:Build-MtkmKnowledgeBaseForm} },
    @{ Name = 'frmReferenceCases';   Source = 'frmReferenceCases.bas';   Builder = ${function:Build-MtkmReferenceCasesForm} },
    @{ Name = 'frmVersionControl';   Source = 'frmVersionControl.bas';   Builder = ${function:Build-MtkmVersionControlForm} },
    @{ Name = 'frmReports';          Source = 'frmReports.bas';          Builder = ${function:Build-MtkmReportsForm} },
    @{ Name = 'frmSettings';         Source = 'frmSettings.bas';         Builder = ${function:Build-MtkmSettingsForm} }
)

Write-MtkmStep -Number 1 -Title 'Resolve the target database'

if ($WhatIf) {
    foreach ($definition in $script:FormDefinitions) { Write-Host ('  {0}' -f $definition.Name) }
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

$formDirectory = Get-MtkmPath -RelativePath $config.FormDirectory

Write-MtkmStep -Number 2 -Title 'Create the operational forms'

$session = $null
$built = New-Object System.Collections.Generic.List[string]

try {
    $session = New-MtkmAccessSession
    $session.Application.OpenCurrentDatabase($DatabasePath)
    $session.IsOpenDatabase = $true
    $session.DatabasePath = $DatabasePath

    foreach ($definition in $script:FormDefinitions) {
        $temporary = & $definition.Builder -Application $session.Application
        Save-MtkmForm -Application $session.Application -TemporaryName $temporary -FinalName $definition.Name
        Write-MtkmLog -Level 'Success' -Message ("{0} created." -f $definition.Name)
        $built.Add($definition.Name)
    }

    Write-MtkmStep -Number 3 -Title 'Attach the code-behind'

    foreach ($definition in $script:FormDefinitions) {
        $sourcePath = Join-Path $formDirectory $definition.Source
        $session.Application.DoCmd.OpenForm($definition.Name, $script:AcDesign)
        $lines = Set-MtkmFormCodeBehind -Application $session.Application `
            -FormName $definition.Name -SourcePath $sourcePath
        $session.Application.DoCmd.Save($script:AcForm, $definition.Name)
        $session.Application.DoCmd.Close($script:AcForm, $definition.Name, $script:AcSaveNo)
        Write-MtkmLog -Level 'Debug' -Message ("{0}: {1} code line(s)." -f $definition.Name, $lines)
    }

    $session.Application.RunCommand($script:AcCmdCompileAllModules)
    Write-MtkmLog -Level 'Success' -Message 'All form modules compiled.'

    Write-MtkmStep -Number 4 -Title 'Verify the forms exist'

    $missing = New-Object System.Collections.Generic.List[string]
    foreach ($definition in $script:FormDefinitions) {
        $present = $false
        try {
            $present = ($session.Application.CurrentProject.AllForms($definition.Name).Name -eq $definition.Name)
        } catch {
            $present = $false
        }
        if (-not $present) { $missing.Add($definition.Name) }
    }
    if ($missing.Count -gt 0) {
        throw ("Forms missing after the build: {0}" -f ($missing -join ', '))
    }

    $totalControls = 0
    foreach ($definition in $script:FormDefinitions) {
        $session.Application.DoCmd.OpenForm($definition.Name, $script:AcDesign)
        $totalControls += [int]$session.Application.Screen.ActiveForm.Controls.Count
        $session.Application.DoCmd.Close($script:AcForm, $definition.Name, $script:AcSaveNo)
    }

    Write-MtkmLog -Level 'Success' -Message ("{0} operational form(s) present with {1} control(s)." -f $built.Count, $totalControls)

    $session.Application.CloseCurrentDatabase()
    $session.IsOpenDatabase = $false

} finally {
    if ($session) { Close-MtkmAccessSession -Session $session -DatabaseAction 'Save' }
}

Write-MtkmLog -Level 'Success' -Message 'Build-OperationalForms.ps1 completed.'

[pscustomobject]@{
    DatabasePath = $DatabasePath
    Forms        = $built.Count
    Created      = @($built)
}
