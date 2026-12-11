<#
.SYNOPSIS
    Programmatic Access form construction for the seven operational screens.

.DESCRIPTION
    Forms are unbound. Lists are value-list list boxes filled from saved
    QueryDefs by modUi; writes use DAO recordsets. Keeping the layout here makes
    every screen rebuildable from source.

    Access constraints encoded:
      - Form.Name and Report.Name are read-only; save/close/DoCmd.Rename.
      - CreateControl needs the temporary form name until it is renamed.
      - Control captions must be re-applied after geometry because Access
        auto-sizes labels to their text.
      - Form code-behind lives in the VBComponent Form_<formname>.
#>

Set-StrictMode -Version Latest

$script:AcLabel = 100
$script:AcRectangle = 101
$script:AcCommandButton = 104
$script:AcTextBox = 109
$script:AcListBox = 110
$script:AcComboBox = 111
$script:AcCheckBox = 106
$script:AcDetail = 0
$script:AcForm = 2
$script:AcDesign = 1
$script:AcSaveNo = 2
$script:AcCmdCompileAllModules = 126

function Add-MtkmFormBox {
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$FormName,
        [Parameter(Mandatory)][int]$ControlType,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][int]$Left,
        [Parameter(Mandatory)][int]$Top,
        [Parameter(Mandatory)][int]$Width,
        [Parameter(Mandatory)][int]$Height,
        [string]$Caption = '',
        [string]$BackColour = '',
        [string]$BorderColour = '',
        [double]$FontSize = 10,
        [bool]$Bold = $false,
        [string]$ForeColour = ''
    )

    $control = $Application.CreateControl($FormName, $ControlType, $script:AcDetail, '', '', $Left, $Top, $Width, $Height)
    $control.Name = $Name

    if ($ControlType -eq $script:AcCommandButton -or $ControlType -eq $script:AcCheckBox) {
        $control.OnClick = '[Event Procedure]'
    }

    # A checkbox (acCheckBox = 106) has no Caption and no font properties.
    # Its visible text is the caption of the attached label Access creates,
    # which COM does not expose here. Callers that need text next to a
    # checkbox must add a separate label.
    if ($ControlType -eq $script:AcLabel -or $ControlType -eq $script:AcCommandButton) {
        $control.Caption = $Caption
        $control.Width = $Width
        $control.Height = $Height
        $control.FontName = 'Segoe UI'
        $control.FontSize = $FontSize
        $control.FontBold = $Bold
        if ($ForeColour) { $control.ForeColor = ConvertTo-AccessColor -Hex $ForeColour }
    }

    if ($BackColour) { $control.BackColor = ConvertTo-AccessColor -Hex $BackColour }
    if ($BorderColour) { $control.BorderColor = ConvertTo-AccessColor -Hex $BorderColour }
    if ($ControlType -eq $script:AcRectangle) { $control.BorderWidth = 1 }

    return $control
}

function Add-MtkmFormTitle {
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$FormName,
        [Parameter(Mandatory)][string]$Title,
        [Parameter(Mandatory)][string]$Subtitle,
        [Parameter(Mandatory)][int]$Width
    )

    [void](Add-MtkmFormBox -Application $Application -FormName $FormName -ControlType $script:AcLabel `
        -Name 'lblTitle' -Caption $Title -Left 480 -Top 300 -Width ($Width - 960) -Height 420 `
        -FontSize 18 -Bold $true -ForeColour '#1F2933')
    [void](Add-MtkmFormBox -Application $Application -FormName $FormName -ControlType $script:AcLabel `
        -Name 'lblSubtitle' -Caption $Subtitle -Left 480 -Top 760 -Width ($Width - 960) -Height 300 `
        -FontSize 10 -ForeColour '#52606D')
}

function Add-MtkmNavBar {
    <#
    .SYNOPSIS
        Creates the navigation row every operational screen shares.
    #>
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$FormName,
        [Parameter(Mandatory)][int]$Top,
        [int]$Left = 480,
        [string]$Active = ''
    )

    $items = @(
        @{ Name = 'cmdDashboard'; Caption = 'Dashboard' },
        @{ Name = 'cmdDocuments'; Caption = 'Documents' },
        @{ Name = 'cmdProcedures'; Caption = 'Procedures' },
        @{ Name = 'cmdKnowledgeBase'; Caption = 'Knowledge base' },
        @{ Name = 'cmdCases'; Caption = 'Cases' },
        @{ Name = 'cmdVersions'; Caption = 'Versions' },
        @{ Name = 'cmdReports'; Caption = 'Reports' },
        @{ Name = 'cmdSettings'; Caption = 'Settings' }
    )

    $cursor = $Left
    foreach ($item in $items) {
        $width = 1500
        $button = Add-MtkmFormBox -Application $Application -FormName $FormName -ControlType $script:AcCommandButton `
            -Name $item.Name -Caption $item.Caption -Left $cursor -Top $Top -Width $width -Height 360 `
            -FontSize 9
        if ($item.Caption -eq $Active) {
            $button.BackColor = ConvertTo-AccessColor -Hex '#1F2933'
            $button.ForeColor = ConvertTo-AccessColor -Hex '#FFFFFF'
        }
        $cursor += $width + 60
    }
}

function Set-MtkmFormCodeBehind {
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$FormName,
        [Parameter(Mandatory)][string]$SourcePath
    )

    if (-not (Test-Path -LiteralPath $SourcePath)) {
        throw "Form code-behind source not found: $SourcePath"
    }

    $source = Get-Content -LiteralPath $SourcePath -Raw
    $component = $Application.VBE.ActiveVBProject.VBComponents('Form_' + $FormName)
    $module = $component.CodeModule
    if ($module.CountOfLines -gt 0) { $module.DeleteLines(1, $module.CountOfLines) }
    $module.AddFromString($source)
    return [int]$module.CountOfLines
}

function New-MtkmBaseForm {
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$FormName,
        [Parameter(Mandatory)][string]$Title,
        [Parameter(Mandatory)][string]$Subtitle,
        [Parameter(Mandatory)][int]$Width,
        [Parameter(Mandatory)][int]$Height,
        [string]$ActiveNav = ''
    )

    $form = $Application.CreateForm()
    $form.HasModule = $true
    $form.Caption = 'MTKM - ' + $Title
    $form.Width = $Width
    $form.RecordSelectors = $false
    $form.NavigationButtons = $false
    $form.DividingLines = $false
    $form.ScrollBars = 0
    $form.Detail.BackColor = ConvertTo-AccessColor -Hex '#F7F8FA'
    $form.Detail.Height = $Height

    $defaultName = [string]$form.Name
    Add-MtkmFormTitle -Application $Application -FormName $defaultName -Title $Title -Subtitle $Subtitle -Width $Width
    Add-MtkmNavBar -Application $Application -FormName $defaultName -Top ($Height - 460) -Active $ActiveNav

    return $defaultName
}

function Save-MtkmForm {
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$TemporaryName,
        [Parameter(Mandatory)][string]$FinalName
    )

    $existing = $false
    try {
        $null = $Application.CurrentProject.AllForms($FinalName).Name
        $existing = $true
    } catch {
        $existing = $false
    }
    if ($existing) { $Application.DoCmd.DeleteObject($script:AcForm, $FinalName) }

    $Application.DoCmd.Save($script:AcForm, $TemporaryName)
    $Application.DoCmd.Close($script:AcForm, $TemporaryName, $script:AcSaveNo)
    $Application.DoCmd.Rename($FinalName, $script:AcForm, $TemporaryName)
}
