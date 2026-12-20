<#
.SYNOPSIS
    Creates the printable reports from source.

.DESCRIPTION
    Reports are built programmatically for the same reason the forms are: a binary
    report object cannot be diffed, and a report whose layout exists only inside
    the .accdb cannot be reconstructed from the repository.

    Each report is bound to a saved QueryDef rather than to a table, so a report
    shows exactly the projection the query defines, including the business rules
    the query already applies. A report bound straight to tblDocuments would show
    archived rows and break BR-18 the moment somebody printed it.

    Field names are not written down here. The script opens the record source,
    reads the fields the query actually returns, and lays out one column per
    field. A report therefore cannot drift out of step with its query: if a
    column is renamed, the report follows it, and if a column disappears the
    report simply loses that column instead of failing to open.

    Reports created:

        rptDocumentCatalogue   document register with current revision
        rptSopRegister         SOP register with workflow state
        rptReviewAgenda        versions awaiting a review decision

.PARAMETER DatabasePath
    Full path to the ACCDB. Defaults to the database recorded by the most recent
    Build-Database.ps1 run.

.PARAMETER WhatIf
    List the reports that would be created without touching the database.

.EXAMPLE
    .\scripts\Build-Reports.ps1
#>
[CmdletBinding()]
param(
    [string]$DatabasePath,
    [switch]$WhatIf,
    [string]$OnlyReport
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'build-reports' | Out-Null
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

# The report catalogue is just the name and the query it prints.
$reportDefinitions = @(
    [pscustomobject]@{ Name = 'rptDocumentCatalogue'; RecordSource = 'qryReportDocumentCatalog';  Heading = 'Document catalogue' }
    [pscustomobject]@{ Name = 'rptSopRegister';       RecordSource = 'qryReportSopRegister';      Heading = 'Standard operating procedures' }
    [pscustomobject]@{ Name = 'rptReviewAgenda';      RecordSource = 'qryReportDocumentsPendingReview'; Heading = 'Review agenda' }
)

Write-MtkmStep -Number 1 -Title 'Confirm every report source is declared'

$manifest = Get-Content -LiteralPath (Get-MtkmPath -RelativePath $config.QueryManifestFile) -Raw | ConvertFrom-Json
$declaredNames = @($manifest.queries | ForEach-Object { $_.name })

$undeclared = @()
foreach ($definition in $reportDefinitions) {
    if ($declaredNames -notcontains $definition.RecordSource) { $undeclared += $definition.RecordSource }
}
if ($undeclared.Count -gt 0) {
    foreach ($name in $undeclared) { Write-MtkmLog -Level 'Error' -Message ("Report source not declared: {0}" -f $name) }
    throw ("{0} report(s) reference a query the manifest does not declare." -f $undeclared.Count)
}
Write-MtkmLog -Level 'Success' -Message ("All {0} report sources are declared." -f $reportDefinitions.Count)

if ($WhatIf) {
    foreach ($definition in $reportDefinitions) {
        Write-Host ("  {0,-26} <- {1}" -f $definition.Name, $definition.RecordSource)
    }
    Write-MtkmLog -Level 'Info' -Message 'WhatIf: no database change was made.'
    return
}

Write-MtkmStep -Number 2 -Title 'Resolve the target database'

$DatabasePath = Get-MtkmTargetDatabase -Explicit $DatabasePath -BaseRelative $config.BuildDirectory
Write-MtkmLog -Level 'Info' -Message ("Target database: {0}" -f $DatabasePath)

$access = Test-MtkmAccessAvailability
if (-not $access.Available) {
    Write-MtkmLog -Level 'Error' -Message $access.Reason
    throw 'Cannot build reports: Microsoft Access is not installed.'
}

function Open-MtkmExclusiveDatabase {
    <#
    .SYNOPSIS
        Opens an ACCDB exclusively for design-time work.
    .DESCRIPTION
        OpenCurrentDatabase defaults to shared mode. A second session can then
        read and lock design objects, which makes CreateReport/DoCmd.Save fail
        with "another user has the file open". Exclusive mode keeps one
        authoring session as the only writer.
    #>
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$DatabasePath
    )

    # DAO OpenDatabase option 1 = exclusive. Access OpenCurrentDatabase has no
    # exclusive switch, so acquire the lock through DAO first and release it
    # before handing the file to Access.
    $engine = New-Object -ComObject 'DAO.DBEngine.120'
    $daoDb = $null
    try {
        $daoDb = $engine.OpenDatabase($DatabasePath, $true)   # True = exclusive
    } finally {
        if ($daoDb) { try { $daoDb.Close() } catch {} }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($engine)
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }

    $Application.OpenCurrentDatabase($DatabasePath)
}

function Get-MtkmQueryFieldNames {
    <#
    .SYNOPSIS
        Returns the column names a QueryDef actually produces.
    #>
    param(
        [Parameter(Mandatory)][object]$Database,
        [Parameter(Mandatory)][string]$QueryName
    )

    $recordset = $Database.QueryDefs($QueryName).OpenRecordset(4)
    $names = New-Object System.Collections.Generic.List[string]
    try {
        foreach ($field in $recordset.Fields) { $names.Add([string]$field.Name) }
    } finally {
        $recordset.Close()
    }
    return ,$names
}

function Add-MtkmReportControl {
    <#
    .SYNOPSIS
        Adds a control to a report band.

    .DESCRIPTION
        Reports do not expose the Form.CreateControl method. Controls are added
        through Application.CreateReportControl(ReportName, ControlType, Section,
        Parent, ControlName, Left, Top, Width, Height), exactly like the form
        equivalent but with the report name. The ControlName argument is accepted
        and ignored, so the real name is assigned afterwards.
    #>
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

function New-MtkmReport {
    <#
    .SYNOPSIS
        Creates one report bound to a query, with one column per returned field.
    #>
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][object]$Definition,
        [Parameter(Mandatory)][System.Collections.Generic.List[string]]$FieldNames
    )

    $Database = $Application.CurrentDb()

    $margin = 360
    $rowHeight = 240
    $pageWidth = 15000
    $columnGap = 60
    $columnCount = [Math]::Max(1, $FieldNames.Count)
    $columnWidth = [int][Math]::Floor(($pageWidth - ($margin * 2) - ($columnGap * ($columnCount - 1))) / $columnCount)
    if ($columnWidth -lt 480) { $columnWidth = 480 }
    if ($columnWidth -gt 2400) { $columnWidth = 2400 }

    # CreateReport() starts a report named "ReportN"; Name is read-only, so the
    # caller saves, closes and renames it afterwards.
    $report = $Application.CreateReport()
    $reportName = [string]$report.Name
    $report.Caption = $Definition.Heading
    $report.RecordSource = $Definition.RecordSource
    $report.Width = $pageWidth

    # acDetail = 0, acPageHeader = 3. A freshly created report has only the
    # detail band; PageHeader = 1 enables the page header section (3), which is
    # then sized and populated. Confusing acPageHeader = 3 with acHeader = 1
    # is what raises "The section number you entered is invalid".
    $report.PageHeader = 1
    $report.Section(3).Height = 1260
    $report.Section(0).Height = 360

    $title = Add-MtkmReportControl -Application $Application -ReportName $reportName `
        -ControlType 100 -Section 3 -Name 'lblReportTitle' -Left $margin -Top 120 -Width 9000 -Height 360
    $title.Caption = $Definition.Heading
    $title.FontName = 'Segoe UI'
    $title.FontSize = 16
    $title.FontBold = $true

    $note = Add-MtkmReportControl -Application $Application -ReportName $reportName `
        -ControlType 100 -Section 3 -Name 'lblReportNote' -Left $margin -Top 520 -Width 9000 -Height 260
    $note.Caption = 'Source: ' + $Definition.RecordSource + '. Business rules are already applied by the query.'
    $note.FontName = 'Segoe UI'
    $note.FontSize = 8
    $note.ForeColor = ConvertTo-AccessColor -Hex '#52606D'

    $left = $margin
    foreach ($fieldName in $FieldNames) {
        $width = $columnWidth

        $caption = Add-MtkmReportControl -Application $Application -ReportName $reportName `
            -ControlType 100 -Section 3 -Name ("lblHead_{0}" -f $fieldName) `
            -Left $left -Top 900 -Width $width -Height $rowHeight
        $caption.Caption = $fieldName
        $caption.FontName = 'Segoe UI'
        $caption.FontSize = 8
        $caption.FontBold = $true

        # acTextBox = 109, bound to the field by ControlSource.
        $value = Add-MtkmReportControl -Application $Application -ReportName $reportName `
            -ControlType 109 -Section 0 -Name ("txt_{0}" -f $fieldName) `
            -Left $left -Top 60 -Width $width -Height $rowHeight
        $value.ControlSource = $fieldName
        $value.FontName = 'Segoe UI'
        $value.FontSize = 9

        $left = $left + $columnWidth + $columnGap
    }

    return [pscustomobject]@{
        Report = $report
        Name   = $reportName
    }
}


Write-MtkmStep -Number 3 -Title 'Create the reports'

$created = New-Object System.Collections.Generic.List[string]
$failures = New-Object System.Collections.Generic.List[object]

# Access 16 (build 20326) crashes inside CreateReport with RPC_E_SERVERFAULT
# when a second report is created in the same process, and it can leave the
# ACCDB locked after the first. The only reliable route is one report per
# process. When -OnlyReport is given this script builds that one report and
# exits; Build-All calls it once per report in a fresh process.
$reportsToBuild = $reportDefinitions
if (-not [string]::IsNullOrWhiteSpace($OnlyReport)) {
    $reportsToBuild = @($reportDefinitions | Where-Object { $_.Name -eq $OnlyReport })
    if ($reportsToBuild.Count -eq 0) { throw "Unknown report: $OnlyReport" }
}

foreach ($definition in $reportsToBuild) {
    $session = $null
    try {
        $session = New-MtkmAccessSession
        $session.Application.OpenCurrentDatabase($DatabasePath)
        $session.IsOpenDatabase = $true
        $session.DatabasePath = $DatabasePath
        $db = $session.Application.CurrentDb()
        if ($null -eq $db) { throw 'CurrentDb is null after OpenCurrentDatabase.' }

        $existing = $false
        try {
            $null = $session.Application.CurrentProject.AllReports($definition.Name).Name
            $existing = $true
        } catch {
            $existing = $false
        }
        if ($existing) {
            $session.Application.DoCmd.DeleteObject(3, $definition.Name)   # acReport = 3
        }

        $fieldNames = Get-MtkmQueryFieldNames -Database $db -QueryName $definition.RecordSource
        if ($fieldNames.Count -eq 0) {
            throw ("The record source {0} returns no fields." -f $definition.RecordSource)
        }

        $report = New-MtkmReport -Application $session.Application -Definition $definition `
            -FieldNames $fieldNames
        $defaultName = [string]$report.Name

        $session.Application.DoCmd.Save(3, $defaultName)
        $session.Application.DoCmd.Close(3, $defaultName, 2)   # acSaveNo = 2
        $session.Application.DoCmd.Rename($definition.Name, 3, $defaultName)

        $created.Add($definition.Name)
        Write-MtkmLog -Level 'Success' -Message ("{0} created with {1} column(s) from {2}." -f $definition.Name, $fieldNames.Count, $definition.RecordSource)

        $session.Application.CloseCurrentDatabase()
        $session.IsOpenDatabase = $false
    } catch {
        $failures.Add([pscustomobject]@{ Name = $definition.Name; Message = $_.Exception.Message })
        Write-MtkmLog -Level 'Error' -Message ("{0}: {1}" -f $definition.Name, $_.Exception.Message)
    } finally {
        if ($session) { Close-MtkmAccessSession -Session $session -DatabaseAction 'Save' }
    }
}

Write-MtkmStep -Number 4 -Title 'Verify the reports exist'

$verified = 0
if ($reportsToBuild.Count -eq 1) {
    # In per-report mode the child process already saved the object; the
    # parent build's final verification reads the completed file.
    Write-MtkmLog -Level 'Info' -Message ('Report stage completed for {0}.' -f $reportsToBuild[0].Name)
} else {
    $verifySession = $null
    try {
        $verifySession = New-MtkmAccessSession
        $verifySession.Application.OpenCurrentDatabase($DatabasePath)
        $verifySession.IsOpenDatabase = $true
        $verifySession.DatabasePath = $DatabasePath
        foreach ($definition in $reportDefinitions) {
            if ($created -notcontains $definition.Name) { continue }
            $null = $verifySession.Application.CurrentProject.AllReports($definition.Name).Name
            $verified++
        }
    } finally {
        if ($verifySession) { Close-MtkmAccessSession -Session $verifySession -DatabaseAction 'Discard' }
    }
    Write-MtkmLog -Level 'Success' -Message ("Reports present: {0}" -f $verified)
}

if ($failures.Count -gt 0) {
    throw ("{0} report(s) failed to build. The first failure was {1}: {2}" -f $failures.Count, $failures[0].Name, $failures[0].Message)
}

Write-MtkmLog -Level 'Success' -Message 'Build-Reports.ps1 completed.'

[pscustomobject]@{
    DatabasePath = $DatabasePath
    Declared     = $reportDefinitions.Count
    Created      = $created.Count
    Failed       = $failures.Count
}
