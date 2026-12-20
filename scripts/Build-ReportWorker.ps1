<#
.SYNOPSIS
    Builds exactly one Access report in a fresh process.

.DESCRIPTION
    Called by Build-Reports.ps1, never directly. Access 16 can leave the ACCDB
    locked after CreateReport even when the COM object is released, so each
    report is authored in its own process. The process exits after saving,
    which guarantees the file lock is gone before the next report starts.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$DatabasePath,
    [Parameter(Mandatory)][string]$ReportName,
    [Parameter(Mandatory)][string]$RecordSource,
    [Parameter(Mandatory)][string]$Heading
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

$app = $null
try {
    $app = New-Object -ComObject 'Access.Application'
    $app.Visible = $false
    $app.OpenCurrentDatabase($DatabasePath)
    $db = $app.CurrentDb()
    if ($null -eq $db) { throw 'CurrentDb is null after OpenCurrentDatabase.' }

    $existing = $false
    try {
        $null = $app.CurrentProject.AllReports($ReportName).Name
        $existing = $true
    } catch { $existing = $false }
    if ($existing) { $app.DoCmd.DeleteObject(3, $ReportName) }

    $recordset = $db.QueryDefs($RecordSource).OpenRecordset(4)
    $fieldNames = New-Object System.Collections.Generic.List[string]
    try {
        foreach ($field in $recordset.Fields) { $fieldNames.Add([string]$field.Name) }
    } finally {
        $recordset.Close()
    }
    if ($fieldNames.Count -eq 0) { throw "The record source $RecordSource returns no fields." }

    $report = New-MtkmReport -Application $app -Name $ReportName -RecordSource $RecordSource -Heading $Heading -FieldNames $fieldNames
    $defaultName = [string]$report.Name

    $app.DoCmd.Save(3, $defaultName)
    $app.DoCmd.Close(3, $defaultName, 2)
    $app.DoCmd.Rename($ReportName, 3, $defaultName)
    $app.CloseCurrentDatabase()
    $app.Quit()
    $app = $null

    Write-Output ("OK {0} {1} {2}" -f $ReportName, $fieldNames.Count, $RecordSource)
    exit 0
} catch {
    Write-Output ("FAIL {0}: {1}" -f $ReportName, $_.Exception.Message)
    exit 1
} finally {
    if ($app) {
        try { $app.Quit() } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch {}
    }
}

function New-MtkmReport {
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$RecordSource,
        [Parameter(Mandatory)][string]$Heading,
        [Parameter(Mandatory)][System.Collections.Generic.List[string]]$FieldNames
    )

    $margin = 360
    $rowHeight = 240
    $pageWidth = 15000
    $columnGap = 60
    $columnCount = [Math]::Max(1, $FieldNames.Count)
    $columnWidth = [int][Math]::Floor(($pageWidth - ($margin * 2) - ($columnGap * ($columnCount - 1))) / $columnCount)
    if ($columnWidth -lt 480) { $columnWidth = 480 }
    if ($columnWidth -gt 2400) { $columnWidth = 2400 }

    $report = $Application.CreateReport()
    $reportName = [string]$report.Name
    $report.Caption = $Heading
    $report.RecordSource = $RecordSource
    $report.Width = $pageWidth

    $report.PageHeader = 1
    $report.Section(3).Height = 1260
    $report.Section(0).Height = 360

    $title = Add-MtkmReportControl -Application $Application -ReportName $reportName `
        -ControlType 100 -Section 3 -Name 'lblReportTitle' -Left $margin -Top 120 -Width 9000 -Height 360
    $title.Caption = $Heading
    $title.FontName = 'Segoe UI'
    $title.FontSize = 16
    $title.FontBold = $true

    $note = Add-MtkmReportControl -Application $Application -ReportName $reportName `
        -ControlType 100 -Section 3 -Name 'lblReportNote' -Left $margin -Top 520 -Width 9000 -Height 260
    $note.Caption = 'Source: ' + $RecordSource + '. Business rules are already applied by the query.'
    $note.FontName = 'Segoe UI'
    $note.FontSize = 8
    $note.ForeColor = ConvertTo-AccessColor -Hex '#52606D'

    $left = $margin
    foreach ($fieldName in $FieldNames) {
        $caption = Add-MtkmReportControl -Application $Application -ReportName $reportName `
            -ControlType 100 -Section 3 -Name ("lblHead_{0}" -f $fieldName) `
            -Left $left -Top 900 -Width $columnWidth -Height $rowHeight
        $caption.Caption = $fieldName
        $caption.FontName = 'Segoe UI'
        $caption.FontSize = 8
        $caption.FontBold = $true

        $value = Add-MtkmReportControl -Application $Application -ReportName $reportName `
            -ControlType 109 -Section 0 -Name ("txt_{0}" -f $fieldName) `
            -Left $left -Top 60 -Width $columnWidth -Height $rowHeight
        $value.ControlSource = $fieldName
        $value.FontName = 'Segoe UI'
        $value.FontSize = 9

        $left += $columnWidth + $columnGap
    }

    return [pscustomobject]@{ Report = $report; Name = $reportName }
}

function Add-MtkmReportControl {
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$ReportName,
        [Parameter(Mandatory)][int]$ControlType,
        [Parameter(Mandatory)][int]$Section,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][int]$Left,
        [Parameter(Mandatory)][int]$Top,
        [Parameter(Mandatory)][int]$Width,
        [Parameter(Mandatory)][int]$Height
    )

    try {
        $control = $Application.CreateReportControl($ReportName, $ControlType, $Section, '', $Name, $Left, $Top, $Width, $Height)
        $control.Name = $Name
    } catch {
        throw ("CreateReportControl failed for '{0}' (section {1}, type {2}) on '{3}': {4}" -f $Name, $Section, $ControlType, $ReportName, $_.Exception.Message)
    }
    return $control
}
