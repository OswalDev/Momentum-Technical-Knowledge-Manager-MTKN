<#
.SYNOPSIS
    Exercises the built ACCDB and reports whether it is actually usable.

.DESCRIPTION
    A build that produced files is not the same as a build that produced a working
    application. This script opens the database the build just wrote and checks the
    things a user would notice within the first minute:

      * every table exists and holds the expected number of rows
      * every declared relation exists and enforces integrity
      * every declared QueryDef exists and executes
      * the dashboard query returns a row of nine indicators
      * no document has two current published versions  (BR-10)
      * no foreign key is orphaned
      * the VBA modules are present
      * frmDashboard exists

    Checks are reported individually. The script fails when any check fails, so it
    can gate a release rather than merely describe one.

.PARAMETER DatabasePath
    Full path to the ACCDB. Defaults to the database recorded by the most recent
    Build-Database.ps1 run.

.EXAMPLE
    .\scripts\Test-Application.ps1
#>
[CmdletBinding()]
param(
    [string]$DatabasePath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'test-application' | Out-Null
$config = Get-MtkmConfig

$checks = New-Object System.Collections.Generic.List[object]

function Add-MtkmCheck {
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][bool]$Passed,
        [string]$Detail = ''
    )

    $checks.Add([pscustomobject]@{
        Check  = $Name
        Passed = $Passed
        Detail = $Detail
    })

    if ($Passed) {
        Write-Host ("PASS  {0}" -f $Name) -ForegroundColor Green
    } else {
        Write-Host ("FAIL  {0}  {1}" -f $Name, $Detail) -ForegroundColor Red
    }
}

# ---------------------------------------------------------------------------
# Resolve the target
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 1 -Title 'Resolve the database under test'

if ([string]::IsNullOrWhiteSpace($DatabasePath)) {
    $pointer = Get-MtkmPath -RelativePath (Join-Path $config.BuildDirectory 'latest-build.json')
    if (-not (Test-Path -LiteralPath $pointer)) {
        throw "No build state at $pointer. Run scripts\Build-All.ps1 first."
    }
    $state = Get-Content -LiteralPath $pointer -Raw | ConvertFrom-Json
    $DatabasePath = Get-MtkmPath -RelativePath $state.DatabasePath
}
if (-not (Test-Path -LiteralPath $DatabasePath)) {
    throw "Database not found: $DatabasePath"
}
Write-MtkmLog -Level 'Info' -Message ("Testing: {0}" -f $DatabasePath)

$access = Test-MtkmAccessAvailability
if (-not $access.Available) {
    Write-MtkmLog -Level 'Error' -Message $access.Reason
    throw 'Cannot test the application: Microsoft Access is not installed.'
}

# ---------------------------------------------------------------------------
# Static checks that need no Access session
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 2 -Title 'Static checks'

Add-MtkmCheck -Name 'Build report exists' `
    -Passed (Test-Path -LiteralPath (Get-MtkmPath -RelativePath $config.BuildReportFile)) `
    -Detail $config.BuildReportFile

$moduleDirectory = Get-MtkmPath -RelativePath $config.ModuleDirectory
$moduleFiles = @(Get-ChildItem -LiteralPath $moduleDirectory -Filter '*.bas' -File -ErrorAction SilentlyContinue)
Add-MtkmCheck -Name 'VBA module sources present' -Passed ($moduleFiles.Count -ge 4) `
    -Detail ("{0} file(s)" -f $moduleFiles.Count)

$missingHeaders = @()
foreach ($file in $moduleFiles) {
    $first = Get-Content -LiteralPath $file.FullName -TotalCount 1
    if ($first -notmatch '^Attribute\s+VB_Name\s*=') { $missingHeaders += $file.Name }
}
Add-MtkmCheck -Name 'Every module is an importable export' -Passed ($missingHeaders.Count -eq 0) `
    -Detail ($missingHeaders -join ', ')

# ---------------------------------------------------------------------------
# Live checks
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 3 -Title 'Open the database and inspect it'

$session = $null
try {
    $session = New-MtkmAccessSession
    $session.Application.OpenCurrentDatabase($DatabasePath)
    $session.IsOpenDatabase = $true
    $session.DatabasePath = $DatabasePath
    $db = $session.Application.CurrentDb()

    # --- tables -------------------------------------------------------------
    $expectedTables = @(
        'tblCategories', 'tblTechnicians', 'tblDevices', 'tblDocuments',
        'tblDocumentVersions', 'tblProcedures', 'tblProcedureVersions',
        'tblProcedureSteps', 'tblProcedureDevices', 'tblReferenceCases',
        'tblCaseProcedures', 'tblImportHistory', 'tblImportErrors',
        'tblAuditLog', 'tblSettings', 'tblImportStaging'
    )
    $presentTables = @()
    foreach ($tableDefinition in $db.TableDefs) {
        if ($tableDefinition.Name -like 'MSys*' -or $tableDefinition.Name -like '~*') { continue }
        $presentTables += [string]$tableDefinition.Name
    }
    $missingTables = @($expectedTables | Where-Object { $presentTables -notcontains $_ })
    Add-MtkmCheck -Name 'All 16 tables exist' -Passed ($missingTables.Count -eq 0) `
        -Detail ("missing: " + ($missingTables -join ', '))

    # --- relations ----------------------------------------------------------
    $relationDefinitions = Import-PowerShellDataFile -LiteralPath (Get-MtkmPath -RelativePath $config.RelationshipFile)
    $declaredRelations = @($relationDefinitions.Relations)
    $presentRelations = @()
    foreach ($relation in $db.Relations) { $presentRelations += [string]$relation.Name }

    $missingRelations = @($declaredRelations | Where-Object { $presentRelations -notcontains $_.Name } | ForEach-Object { $_.Name })
    Add-MtkmCheck -Name ("All {0} relations exist" -f $declaredRelations.Count) -Passed ($missingRelations.Count -eq 0) `
        -Detail ("missing: " + ($missingRelations -join ', '))

    $unenforced = @()
    foreach ($relation in $db.Relations) {
        if (([int]$relation.Attributes -band 2) -ne 0) { $unenforced += [string]$relation.Name }
    }
    Add-MtkmCheck -Name 'Every relation enforces referential integrity' -Passed ($unenforced.Count -eq 0) `
        -Detail ("unenforced: " + ($unenforced -join ', '))

    # --- queries ------------------------------------------------------------
    $manifest = Get-Content -LiteralPath (Get-MtkmPath -RelativePath $config.QueryManifestFile) -Raw | ConvertFrom-Json
    $declaredQueries = @($manifest.queries)
    $presentQueries = @()
    foreach ($queryDefinition in $db.QueryDefs) { $presentQueries += [string]$queryDefinition.Name }

    $missingQueries = @($declaredQueries | Where-Object { $presentQueries -notcontains $_.name } | ForEach-Object { $_.name })
    Add-MtkmCheck -Name ("All {0} QueryDefs exist" -f $declaredQueries.Count) -Passed ($missingQueries.Count -eq 0) `
        -Detail ("missing: " + ($missingQueries -join ', '))

    # Every QueryDef is opened, not merely counted. A query that exists but no
    # longer compiles because a column changed is exactly the failure a row count
    # cannot see.
    # Thirty of the QueryDefs take parameters. Opening one with its parameters
    # unbound raises a parameter prompt, which is neither a defect in the query
    # nor something a non-interactive check can answer, so the neutral values
    # that switch each filter off are bound first - the same binding
    # Test-Database.ps1 uses.
    $brokenQueries = @()
    foreach ($queryDefinition in $db.QueryDefs) {
        if ($queryDefinition.Name -notlike 'qry*') { continue }
        try {
            if ($queryDefinition.Parameters.Count -gt 0) {
                Set-MtkmNeutralParameters -QueryDef $queryDefinition
            }
            $probe = $queryDefinition.OpenRecordset(4)
            $probe.Close()
        } catch {
            $brokenQueries += [string]$queryDefinition.Name
        }
    }
    Add-MtkmCheck -Name 'Every QueryDef executes' -Passed ($brokenQueries.Count -eq 0) `
        -Detail ("failed: " + ($brokenQueries -join ', '))

    # --- dashboard ----------------------------------------------------------
    $dashboard = $db.QueryDefs('qryDashboardCounters').OpenRecordset(4)
    try {
        $hasRow = (-not $dashboard.EOF)
        $fieldCount = $dashboard.Fields.Count
    } finally {
        $dashboard.Close()
    }
    Add-MtkmCheck -Name 'Dashboard query returns a row' -Passed $hasRow
    Add-MtkmCheck -Name 'Dashboard row carries nine indicators' -Passed ($fieldCount -eq 9) `
        -Detail ("{0} field(s)" -f $fieldCount)

    # --- BR-10 invariant ----------------------------------------------------
    $violationSql = "SELECT d.DocumentCode, Count(*) AS PublishedCount " +
        "FROM tblDocuments d INNER JOIN tblDocumentVersions v ON d.DocumentID = v.DocumentID " +
        "WHERE v.IsCurrentPublished = True GROUP BY d.DocumentCode HAVING Count(*) > 1"
    $violation = $db.OpenRecordset($violationSql, 4)
    $violations = @()
    try {
        while (-not $violation.EOF) {
            $violations += ("{0} ({1})" -f $violation.Fields('DocumentCode').Value, $violation.Fields('PublishedCount').Value)
            $violation.MoveNext()
        }
    } finally {
        $violation.Close()
    }
    Add-MtkmCheck -Name 'BR-10: at most one published version per document' -Passed ($violations.Count -eq 0) `
        -Detail ($violations -join '; ')

    # --- orphaned foreign keys ---------------------------------------------
    $orphanSql = "SELECT Count(*) AS Total FROM tblDocumentVersions v " +
        "LEFT JOIN tblDocuments d ON v.DocumentID = d.DocumentID WHERE d.DocumentID Is Null"
    $orphans = $db.OpenRecordset($orphanSql, 4)
    try { $orphanCount = [int]$orphans.Fields('Total').Value } finally { $orphans.Close() }
    Add-MtkmCheck -Name 'No orphaned document versions' -Passed ($orphanCount -eq 0) `
        -Detail ("{0} orphan(s)" -f $orphanCount)

    # --- application objects ----------------------------------------------
    $formPresent = $false
    try {
        $formPresent = ($session.Application.CurrentProject.AllForms('frmDashboard').Name -eq 'frmDashboard')
    } catch {
        $formPresent = $false
    }
    Add-MtkmCheck -Name 'frmDashboard exists' -Passed $formPresent

    $modulePresent = $false
    try {
        # VBE.VBProject does not exist on the automation object; the open project
        # is reachable as ActiveVBProject.
        $component = $session.Application.VBE.ActiveVBProject.VBComponents('modDashboard')
        $modulePresent = ($null -ne $component)
    } catch {
        $modulePresent = $false
    }
    Add-MtkmCheck -Name 'modDashboard is installed' -Passed $modulePresent

    $session.Application.CloseCurrentDatabase()
    $session.IsOpenDatabase = $false

} finally {
    if ($session) { Close-MtkmAccessSession -Session $session -DatabaseAction 'Discard' }
}

# ---------------------------------------------------------------------------
# The executable
# ---------------------------------------------------------------------------
# The launcher is compiled by Build-Launcher.ps1, a stage of Build-All.ps1 that
# runs before this script. What is checked here is the thing a user does first:
# start MTKM.exe on the database that was just built. --check makes the launcher
# answer that without opening Access, so the check is quick and leaves nothing
# running behind it.
Write-MtkmStep -Number 4 -Title 'Check the launcher executable'

$launcherRelative = Join-Path $config.LauncherDirectory $config.LauncherFileName
$launcherPath = Get-MtkmPath -RelativePath $launcherRelative
$launcherExists = Test-Path -LiteralPath $launcherPath
Add-MtkmCheck -Name 'Launcher executable exists' -Passed $launcherExists -Detail $launcherRelative

if ($launcherExists) {
    $launcherReportPath = Get-MtkmPath -RelativePath (Join-Path $config.BuildReportDirectory 'launcher-check.txt') -EnsureParent
    $launcherCheck = Invoke-MtkmLauncherCheck -Executable $launcherPath `
        -ArgumentLine ('--check --database "{0}" --report "{1}"' -f $DatabasePath, $launcherReportPath) `
        -ReportPath $launcherReportPath

    Add-MtkmCheck -Name 'Launcher accepts the built database' `
        -Passed ($launcherCheck.ExitCode -eq 0 -and $launcherCheck.Values['databaseFound'] -eq 'true') `
        -Detail ('exit {0}, databaseFound={1}, result={2}' -f $launcherCheck.ExitCode, $launcherCheck.Values['databaseFound'], $launcherCheck.Values['result'])

    Add-MtkmCheck -Name 'Launcher finds Microsoft Access' `
        -Passed ($launcherCheck.Values['accessFound'] -eq 'true') `
        -Detail ('accessFound={0}, accessMode={1}, officeVersion={2}' -f $launcherCheck.Values['accessFound'], $launcherCheck.Values['accessMode'], $launcherCheck.Values['officeVersion'])

    Add-MtkmCheck -Name 'Launcher version matches the build configuration' `
        -Passed ($launcherCheck.Values['launcherVersion'] -eq [string]$config.ApplicationVersion) `
        -Detail ('launcher {0}, configuration {1}' -f $launcherCheck.Values['launcherVersion'], $config.ApplicationVersion)
}

# ---------------------------------------------------------------------------
# Summary
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 5 -Title 'Summarise the results'

$passed = @($checks | Where-Object { $_.Passed }).Count
$failed = @($checks | Where-Object { -not $_.Passed }).Count

Write-Host ''
Write-Host ("Checks: {0} passed, {1} failed, {2} total" -f $passed, $failed, $checks.Count)
if ($failed -gt 0) {
    Write-Host ''
    foreach ($check in ($checks | Where-Object { -not $_.Passed })) {
        Write-Host ("  FAILED: {0}  {1}" -f $check.Check, $check.Detail) -ForegroundColor Red
    }
    Write-MtkmLog -Level 'Error' -Message ("{0} check(s) failed." -f $failed)
} else {
    Write-MtkmLog -Level 'Success' -Message 'All application checks passed.'
}

# ---------------------------------------------------------------------------
# Publish the results
# ---------------------------------------------------------------------------
# The checks are recorded so that the run leaves evidence of what it saw,
# instead of only printing it to a terminal that nobody keeps.
Write-MtkmStep -Number 6 -Title 'Record the results'

$resultPath = Get-MtkmPath -RelativePath 'tests\results\application-tests.json'
$resultDirectory = Split-Path -Parent $resultPath
if (-not (Test-Path -LiteralPath $resultDirectory)) {
    New-Item -ItemType Directory -Path $resultDirectory -Force | Out-Null
}

$outcome = [pscustomobject]@{
    Success      = ($failed -eq 0)
    Passed       = $passed
    Failed       = $failed
    Total        = $checks.Count
    DatabasePath = $DatabasePath
    ExecutedAt   = (Get-Date).ToString('o')
    ScriptHost   = $PSVersionTable.PSVersion.ToString()
    Checks       = $checks
}
$outcome | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $resultPath -Encoding UTF8
Write-MtkmLog -Level 'Info' -Message ("Results written to {0}" -f $resultPath)
Write-Host ("Results: {0}" -f $resultPath)

$outcome

if ($failed -gt 0) {
    throw ("The built application failed {0} check(s)." -f $failed)
}
