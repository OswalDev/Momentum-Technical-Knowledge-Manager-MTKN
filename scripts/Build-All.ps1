<#
.SYNOPSIS
    Builds the complete MTKM application from source.

.DESCRIPTION
    Runs every stage in dependency order and stops at the first failure, so a
    partial build is never mistaken for a working one.

    Stage order is not arbitrary:

        1. Build-Database.ps1        creates the ACCDB and the 16 tables
        2. Build-Relationships.ps1   adds referential integrity BEFORE any data
        3. Build-Queries.ps1         installs the saved QueryDefs
        4. Seed-Database.ps1         loads the synthetic demonstration data
        5. Build-Modules.ps1              imports the VBA standard modules
        6. Build-Forms.ps1                creates the dashboard screen
        7. Build-OperationalForms.ps1     creates the nine operational screens
        8. Build-Reports.ps1              creates the native reports
        9. Build-Launcher.ps1             compiles MTKM.exe, the executable
       10. Test-Application.ps1           proves the result actually works

    Relations come before seeding deliberately. Creating a foreign key over data
    that already violates it fails, and a build that only discovers the violation
    at the end wastes the whole run.

    Two build profiles
    ------------------
    The application is split between a data layer, which the ACE database engine
    can create on its own, and a presentation layer - forms, reports and VBA
    standard modules - which consists of design-time objects owned by the Access
    VBE and therefore requires the Microsoft Access automation object model.

    FullAccess  Microsoft Access COM is available. All seven stages run.
    DataOnly    Only the ACE engine is present, as on a machine running the free
                Access Runtime or the standalone Access Database Engine. Stages
                1-4 run and Test-Database.ps1 verifies the result; modules,
                forms, reports and Test-Application are recorded as blocked,
                with the reason, instead of being silently skipped. The launcher
                stage still runs: it compiles C#, not Access objects.

    The profile is detected, never configured, so the same command behaves
    correctly on either machine and the build report states which one ran.

.PARAMETER SkipSeed
    Build the schema without the demonstration data. Useful when checking that
    the DDL itself is valid.

.PARAMETER SkipTests
    Stop after the artefacts are assembled. Used when diagnosing a build, never
    for a release.

.PARAMETER Label
    Short label placed in the build directory name.

.EXAMPLE
    .\scripts\Build-All.ps1

.EXAMPLE
    .\scripts\Build-All.ps1 -SkipSeed -Label schema-only
#>
[CmdletBinding()]
param(
    [switch]$SkipSeed,
    [switch]$SkipTests,
    [string]$Label = 'build'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'build-all' | Out-Null
$config = Get-MtkmConfig

$script:BuildStarted = Get-Date
$script:StageResults = New-Object System.Collections.Generic.List[object]

function Invoke-MtkmStage {
    <#
    .SYNOPSIS
        Runs one build stage and records the outcome.

    .DESCRIPTION
        A stage is invoked as a child process rather than dot-sourced. Each stage
        is a standalone script with its own log, and a failure inside one must not
        leave the orchestrator's variable scope polluted by half-completed state.
    #>
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$ScriptPath,
        [hashtable]$Arguments = @{}
    )

    Write-Host ''
    Write-Host ("=== {0}" -f $Name) -ForegroundColor Cyan
    Write-MtkmLog -Level 'Info' -Message ("Stage starting: {0}" -f $Name)

    $started = Get-Date
    $argumentList = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $ScriptPath)
    foreach ($key in $Arguments.Keys) {
        $argumentList += ("-{0}" -f $key)
        $value = $Arguments[$key]
        if ($value -is [switch] -or $value -is [bool]) {
            if (-not $value) { $argumentList = $argumentList[0..($argumentList.Count - 2)] }
        } else {
            $argumentList += [string]$value
        }
    }

    $output = & powershell.exe @argumentList 2>&1
    $exitCode = $LASTEXITCODE
    $duration = (Get-Date) - $started

    foreach ($line in $output) { Write-Host $line }

    $script:StageResults.Add([pscustomobject]@{
        Stage      = $Name
        Success    = ($exitCode -eq 0)
        ExitCode   = $exitCode
        Seconds    = [math]::Round($duration.TotalSeconds, 1)
    })

    if ($exitCode -ne 0) {
        Write-Host ("=== {0} FAILED after {1:N1}s" -f $Name, $duration.TotalSeconds) -ForegroundColor Red
        throw ("Build stage '{0}' failed with exit code {1}. The build stopped here; nothing after this stage ran." -f $Name, $exitCode)
    }

    Write-Host ("=== {0} OK ({1:N1}s)" -f $Name, $duration.TotalSeconds) -ForegroundColor Green
    Write-MtkmLog -Level 'Success' -Message ("Stage complete: {0} in {1:N1}s" -f $Name, $duration.TotalSeconds)
}

function Write-MtkmBuildReport {
    <#
    .SYNOPSIS
        Writes the build report from the stages completed so far.
    .DESCRIPTION
        Called once before the test stage so Test-Application's "build report
        exists" check can pass on a clean build, and again afterwards so the
        final report includes the test result.
    #>
    $reportPath = Get-MtkmPath -RelativePath $config.BuildReportFile -EnsureParent
    $stageArray = $script:StageResults.ToArray()

    $report = [ordered]@{
        Application     = $config.ApplicationTitle
        Version         = $config.ApplicationVersion
        Label           = $Label
        StartedAt       = $script:BuildStarted.ToString('o')
        FinishedAt      = (Get-Date).ToString('o')
        DurationSeconds = [math]::Round(((Get-Date) - $script:BuildStarted).TotalSeconds, 1)
        BuildMode       = $capability.Mode
        SkipSeed        = [bool]$SkipSeed
        SkipTests       = [bool]$SkipTests
        Stages          = $stageArray
        BlockedStages   = $script:BlockedStages.ToArray()
    }
    $report | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $reportPath -Encoding UTF8
    Write-MtkmLog -Level 'Info' -Message ("Build report written to {0}" -f $config.BuildReportFile)
    return $reportPath
}

# ---------------------------------------------------------------------------
# Preconditions
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 1 -Title 'Check the build environment'

$capability = Get-MtkmBuildCapability
if ($capability.Mode -eq 'None') {
    Write-MtkmLog -Level 'Error' -Message $capability.Reason
    Write-MtkmLog -Level 'Error' -Message 'Nothing has been changed.'
    throw 'Neither Microsoft Access nor the ACE engine is available, so the build cannot start.'
}

# Two profiles, because the design-time objects are owned by the Access VBE:
#   FullAccess  data layer + forms + reports + VBA modules.
#   DataOnly    data layer only (ACE through DAO).
$canBuildPresentation = $capability.CanBuildPresentation

if ($canBuildPresentation) {
    Write-MtkmLog -Level 'Success' -Message ("Microsoft Access {0} automation available: full build." -f $capability.AccessVersion)
} else {
    Write-MtkmLog -Level 'Warn' -Message 'Microsoft Access automation is not available (the Access Runtime and the standalone ACE engine do not expose it).'
    Write-MtkmLog -Level 'Warn' -Message 'This run builds the complete data layer and records the module, form and report stages as BLOCKED.'
    Write-MtkmLog -Level 'Info' -Message ("Data engine: {0} (version {1})." -f $capability.AceProgId, $capability.AceVersion)
}

$required = @(
    'Build-Database.ps1', 'Build-Relationships.ps1', 'Build-Queries.ps1',
    'Seed-Database.ps1', 'Build-Modules.ps1', 'Build-Forms.ps1',
    'Build-OperationalForms.ps1', 'Build-Reports.ps1', 'Build-Launcher.ps1',
    'Test-Database.ps1'
)
foreach ($script in $required) {
    $path = Join-Path $PSScriptRoot $script
    if (-not (Test-Path -LiteralPath $path)) { throw "Build stage script missing: $script" }
}
Write-MtkmLog -Level 'Success' -Message ("All {0} stage scripts are present." -f $required.Count)

# ---------------------------------------------------------------------------
# Stages
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 2 -Title 'Run the build stages'

Invoke-MtkmStage -Name 'Database' -ScriptPath (Join-Path $PSScriptRoot 'Build-Database.ps1') `
    -Arguments @{ Label = $Label }

Invoke-MtkmStage -Name 'Relationships' -ScriptPath (Join-Path $PSScriptRoot 'Build-Relationships.ps1')

Invoke-MtkmStage -Name 'Queries' -ScriptPath (Join-Path $PSScriptRoot 'Build-Queries.ps1')

if ($SkipSeed) {
    Write-MtkmLog -Level 'Warn' -Message 'Seeding was skipped: the database contains schema but no demonstration data.'
} else {
    Invoke-MtkmStage -Name 'Seed' -ScriptPath (Join-Path $PSScriptRoot 'Seed-Database.ps1')
}

# ---------------------------------------------------------------------------
# Design-time objects: only possible with full Microsoft Access
# ---------------------------------------------------------------------------
$script:BlockedStages = New-Object System.Collections.Generic.List[string]

if ($canBuildPresentation) {
    Invoke-MtkmStage -Name 'Modules' -ScriptPath (Join-Path $PSScriptRoot 'Build-Modules.ps1')
    Invoke-MtkmStage -Name 'Dashboard form' -ScriptPath (Join-Path $PSScriptRoot 'Build-Forms.ps1')
    Invoke-MtkmStage -Name 'Operational forms' -ScriptPath (Join-Path $PSScriptRoot 'Build-OperationalForms.ps1')

    # Access 16 (build 20326) crashes inside CreateReport when a second report
    # is created in the same process, and it can leave the ACCDB locked after
    # the first. Each report therefore runs in its own PowerShell process, which
    # exits after saving and releases every lock before the next one starts.
    $reportNames = @('rptDocumentCatalogue', 'rptSopRegister', 'rptReviewAgenda')
    foreach ($reportName in $reportNames) {
        Invoke-MtkmStage -Name ("Report: {0}" -f $reportName) `
            -ScriptPath (Join-Path $PSScriptRoot 'Build-Reports.ps1') `
            -Arguments @{ OnlyReport = $reportName }
    }

    # The executable needs no Access objects: only csc.exe, which ships with
    # Windows. It is built here so Test-Application can run it, and so that
    # New-Release.ps1 always finds it.
    Invoke-MtkmStage -Name 'Launcher' -ScriptPath (Join-Path $PSScriptRoot 'Build-Launcher.ps1')

    if (-not $SkipTests) {
        $testScript = Join-Path $PSScriptRoot 'Test-Application.ps1'
        if (Test-Path -LiteralPath $testScript) {
            # Test-Application checks that the build report exists, so write
            # the report before running tests rather than only after them.
            Write-MtkmBuildReport | Out-Null
            Invoke-MtkmStage -Name 'Tests' -ScriptPath $testScript
        } else {
            Write-MtkmLog -Level 'Warn' -Message 'Test-Application.ps1 is not present, so the built application was not exercised.'
        }
    }
} else {
    Write-MtkmLog -Level 'Warn' -Message '--- BLOCKED: VBA modules, forms and reports ---'
    Write-MtkmLog -Level 'Warn' -Message 'These artefacts are design-time Access objects created through the VBA object model (VBE.ActiveVBProject).'
    Write-MtkmLog -Level 'Warn' -Message 'The Access Runtime and the standalone ACE engine run databases but cannot author them, so this build stops at the data layer.'
    Write-MtkmLog -Level 'Info' -Message 'To complete the build, run it on a machine with Microsoft Access (Microsoft 365 Apps or Access 2016 or later) and the "Trust access to the VBA project object model" setting enabled.'

    $script:BlockedStages.Add('Modules (VBA standard modules)')
    $script:BlockedStages.Add('Forms (presentation layer)')
    $script:BlockedStages.Add('Reports')

    # The launcher is compiled from C#, not authored in Access, so it is built
    # in this profile too. It will start Access on the data layer that exists.
    Invoke-MtkmStage -Name 'Launcher' -ScriptPath (Join-Path $PSScriptRoot 'Build-Launcher.ps1')

    # The data layer still gets verified: Test-Database.ps1 proves the objects,
    # the volumes, the invariants and the executability of every saved query.
    # Only the checks that drive the UI through Access automation are skipped.
    if (-not $SkipTests) {
        Invoke-MtkmStage -Name 'Tests (database)' -ScriptPath (Join-Path $PSScriptRoot 'Test-Database.ps1')
        $script:BlockedStages.Add('Test-Application (drives the screens through Access automation)')
    }
}

# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 3 -Title 'Summarise the build'

$totalSeconds = ((Get-Date) - $script:BuildStarted).TotalSeconds

Write-Host ''
foreach ($result in $script:StageResults) {
    $mark = if ($result.Success) { 'OK  ' } else { 'FAIL' }
    Write-Host ("  {0} {1,-16} {2,7:N1}s" -f $mark, $result.Stage, $result.Seconds)
}
Write-Host ''
Write-Host ("Build finished in {0:N1}s" -f $totalSeconds)

$reportDirectory = Get-MtkmPath -RelativePath $config.BuildReportDirectory -EnsureParent
$reportPath = Get-MtkmPath -RelativePath $config.BuildReportFile -EnsureParent

# ToArray(), not @(...): in Windows PowerShell 5.1 the array subexpression
# operator raises "Argument types do not match" when applied to a
# List[object], which is what the stage accumulator is.
$stageArray = $script:StageResults.ToArray()

$report = [ordered]@{
    Application     = $config.ApplicationTitle
    Version         = $config.ApplicationVersion
    Label           = $Label
    StartedAt       = $script:BuildStarted.ToString('o')
    FinishedAt      = (Get-Date).ToString('o')
    DurationSeconds = [math]::Round($totalSeconds, 1)
    BuildMode       = $capability.Mode
    SkipSeed        = [bool]$SkipSeed
    SkipTests       = [bool]$SkipTests
    Stages          = $stageArray
    BlockedStages   = $script:BlockedStages.ToArray()
}
$report | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $reportPath -Encoding UTF8
Write-MtkmLog -Level 'Info' -Message ("Build report written to {0}" -f $config.BuildReportFile)

Write-MtkmLog -Level 'Success' -Message 'Build-All.ps1 completed.'

[pscustomobject]@{
    Success         = $true
    BuildMode       = $capability.Mode
    DurationSeconds = [math]::Round($totalSeconds, 1)
    Stages          = $stageArray
    BlockedStages   = $script:BlockedStages.ToArray()
    ReportPath      = $reportPath
}
