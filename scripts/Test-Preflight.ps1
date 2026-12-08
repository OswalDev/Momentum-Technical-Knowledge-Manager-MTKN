<#
.SYNOPSIS
    Runs the Access-free pre-flight over the schema, relations, seeds and queries.

.DESCRIPTION
    Wraps tests\preflight in the project's own conventions: one command, project
    logging, and an exit code the build can gate on.

    Two steps:

        1. Export-SeedJson.ps1    parses database\seeds\*.psd1 and
                                  database\relationships\relationships.psd1
                                  into build\preflight\seeds.json
        2. run_preflight.py       builds a SQLite database from the real DDL,
                                  indexes, relations and seed content, then
                                  executes every saved QueryDef

    This does not replace scripts\Build-All.ps1. It proves the SQL is sound
    without Microsoft Access; VBA, forms, reports and field validation rules
    still need a machine with the ACE engine.

    Requires Python 3.8 or later on PATH. Python is used only because its
    standard library ships SQLite; nothing is installed.

.PARAMETER Database
    Keep the generated SQLite database at this path instead of building it in
    memory. Useful when a failing query needs to be inspected by hand.

.PARAMETER Quiet
    Suppress the per-check output and report only the summary.

.EXAMPLE
    .\scripts\Test-Preflight.ps1

.EXAMPLE
    .\scripts\Test-Preflight.ps1 -Database build\preflight\preflight.db
#>
[CmdletBinding()]
param(
    [string]$Database,
    [switch]$Quiet
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'test-preflight' | Out-Null

Write-MtkmStep -Number 1 -Title 'Check the interpreter'

$python = Get-Command -Name 'python' -CommandType Application -ErrorAction SilentlyContinue |
    Select-Object -First 1
if (-not $python) {
    $message = 'Python 3 is required for the pre-flight but was not found on PATH. ' +
               'Install Python 3.8 or later, or run scripts\Build-All.ps1 on a machine with Microsoft Access.'
    Write-MtkmLog -Level 'Error' -Message $message
    throw $message
}

$versionText = & $python.Source --version 2>&1
Write-MtkmLog -Level 'Success' -Message ("Using {0} ({1})" -f $versionText, $python.Source)

$preflightDirectory = Get-MtkmPath -RelativePath 'tests\preflight'
$exportScript = Join-Path $preflightDirectory 'Export-SeedJson.ps1'
$runnerScript = Join-Path $preflightDirectory 'run_preflight.py'

foreach ($required in @($exportScript, $runnerScript)) {
    if (-not (Test-Path -LiteralPath $required)) {
        throw ("Pre-flight file missing: {0}" -f $required)
    }
}

Write-MtkmStep -Number 2 -Title 'Export the seed and relation data'

& $exportScript | Out-Null
if ($LASTEXITCODE -ne 0) {
    throw ("Seed export failed with exit code {0}." -f $LASTEXITCODE)
}
Write-MtkmLog -Level 'Success' -Message 'Seed and relation data exported.'

Write-MtkmStep -Number 3 -Title 'Build the database and run the checks'

$arguments = @($runnerScript)
if (-not [string]::IsNullOrWhiteSpace($Database)) {
    $resolvedDatabase = Get-MtkmPath -RelativePath $Database -EnsureParent
    $arguments += @('--database', $resolvedDatabase)
    Write-MtkmLog -Level 'Info' -Message ("Keeping the database at {0}" -f $resolvedDatabase)
}

if ($Quiet) {
    $output = & $python.Source @arguments 2>&1
    $exitCode = $LASTEXITCODE
    $output | Where-Object { $_ -match 'PASS|FAIL|PRE-FLIGHT|failures|checks run' } |
        ForEach-Object { Write-Host $_ }
} else {
    & $python.Source @arguments
    $exitCode = $LASTEXITCODE
}

Write-MtkmStep -Number 4 -Title 'Report'

if ($exitCode -ne 0) {
    Write-MtkmLog -Level 'Error' -Message ("Pre-flight failed with exit code {0}." -f $exitCode)
    throw 'The pre-flight reported failures; see the output above. Nothing was changed on this machine.'
}

Write-MtkmLog -Level 'Success' -Message 'Pre-flight passed: schema, relations, seeds and every saved query are sound.'
Write-MtkmLog -Level 'Info' -Message 'A full Build-All still requires Microsoft Access for the VBA, form and report artefacts.'

[pscustomobject]@{
    Python        = $python.Source
    Database      = $Database
    ExitCode      = $exitCode
}
