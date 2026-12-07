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
        5. Build-Modules.ps1         imports the VBA standard modules
        6. Build-Forms.ps1           creates the screens and their code-behind
        7. Test-Application.ps1      proves the result actually works

    Relations come before seeding deliberately. Creating a foreign key over data
    that already violates it fails, and a build that only discovers the violation
    at the end wastes the whole run.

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

# ---------------------------------------------------------------------------
# Preconditions
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 1 -Title 'Check the build environment'

$access = Test-MtkmAccessAvailability
if (-not $access.Available) {
    Write-MtkmLog -Level 'Error' -Message $access.Reason
    Write-MtkmLog -Level 'Error' -Message 'A full build needs Microsoft Access. Nothing has been changed.'
    throw 'Microsoft Access is not available, so the build cannot start.'
}
Write-MtkmLog -Level 'Success' -Message ("Access {0} ({1}-bit)" -f $access.Version, $access.Bitness)

$required = @(
    'Build-Database.ps1', 'Build-Relationships.ps1', 'Build-Queries.ps1',
    'Seed-Database.ps1', 'Build-Modules.ps1', 'Build-Forms.ps1'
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

Invoke-MtkmStage -Name 'Modules' -ScriptPath (Join-Path $PSScriptRoot 'Build-Modules.ps1')

Invoke-MtkmStage -Name 'Forms' -ScriptPath (Join-Path $PSScriptRoot 'Build-Forms.ps1')

if (-not $SkipTests) {
    $testScript = Join-Path $PSScriptRoot 'Test-Application.ps1'
    if (Test-Path -LiteralPath $testScript) {
        Invoke-MtkmStage -Name 'Tests' -ScriptPath $testScript
    } else {
        Write-MtkmLog -Level 'Warn' -Message 'Test-Application.ps1 is not present, so the built application was not exercised.'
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

$report = [ordered]@{
    Application    = $config.ApplicationTitle
    Version        = $config.ApplicationVersion
    Label          = $Label
    StartedAt      = $script:BuildStarted.ToString('o')
    FinishedAt     = (Get-Date).ToString('o')
    DurationSeconds = [math]::Round($totalSeconds, 1)
    SkipSeed       = [bool]$SkipSeed
    SkipTests      = [bool]$SkipTests
    Stages         = @($script:StageResults)
}
$report | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $reportPath -Encoding UTF8
Write-MtkmLog -Level 'Info' -Message ("Build report written to {0}" -f $config.BuildReportFile)

Write-MtkmLog -Level 'Success' -Message 'Build-All.ps1 completed.'

[pscustomobject]@{
    Success        = $true
    DurationSeconds = [math]::Round($totalSeconds, 1)
    Stages         = @($script:StageResults)
    ReportPath     = $reportPath
}
