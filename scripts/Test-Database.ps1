<#
.SYNOPSIS
    Verifies a built MTKM database without needing Microsoft Access.

.DESCRIPTION
    The database is the half of this application that the ACE engine can build
    and inspect on its own. This script is its acceptance test: it opens the
    produced ACCDB through DAO and proves four things.

      1. Inventory  - the 16 tables, 67 QueryDefs and 17 relations the source
                      declares are the ones present.
      2. Volumes    - every seeded table holds exactly the number of rows the
                      seed set declares. Expectations are computed from the seed
                      files, never written down twice.
      3. Invariants - BR-10 (one published version per document) holds in the
                      data, and the engine actually enforces BR-31 referential
                      integrity and BR-33 no-cascade, proven by having it reject
                      an orphan insert and a delete of a referenced parent.
      4. Execution  - every saved QueryDef is opened with neutral parameter
                      values bound. Creation is not proof: ACE validates some
                      things only when the query runs, so a query can be stored
                      successfully and still be unusable on screen.

    Why this script exists separately from Test-Application.ps1
    ------------------------------------------------------------
    Test-Application.ps1 drives the built screens through the Access automation
    object model, which the Access Runtime does not expose. This script needs
    only the database engine, so it runs on every machine that can build the
    data layer, and it covers the checks that would otherwise be skipped.

    The script never modifies the database. The two invariant probes are
    expected to be refused by the engine, and a probe that unexpectedly succeeds
    is undone before the script reports.

.PARAMETER DatabasePath
    Full path to the ACCDB. Defaults to the database recorded by the most recent
    Build-Database.ps1 run.

.EXAMPLE
    .\scripts\Test-Database.ps1

.EXAMPLE
    .\scripts\Test-Database.ps1 -DatabasePath 'C:\build\MTKM.accdb'
#>
[CmdletBinding()]
param(
    [string]$DatabasePath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'test-database' | Out-Null
$config = Get-MtkmConfig

function Get-MtkmTargetDatabase {
    <#
    .SYNOPSIS
        Returns the database path from the argument or from the build state.
    #>
    param(
        [string]$Explicit,
        [Parameter(Mandatory)][string]$BaseRelative
    )

    if (-not [string]::IsNullOrWhiteSpace($Explicit)) {
        if (-not (Test-Path -LiteralPath $Explicit)) { throw "Database not found: $Explicit" }
        return (Resolve-Path -LiteralPath $Explicit).Path
    }

    $pointer = Get-MtkmPath -RelativePath (Join-Path $BaseRelative 'latest-build.json')
    if (-not (Test-Path -LiteralPath $pointer)) {
        throw "No build state at $pointer. Run scripts\Build-Database.ps1 first."
    }
    $state = Get-Content -LiteralPath $pointer -Raw | ConvertFrom-Json
    if (-not $state.DatabasePath) {
        throw 'The build state records no database path. Run scripts\Build-Database.ps1 first.'
    }
    $resolved = Get-MtkmPath -RelativePath $state.DatabasePath
    if (-not (Test-Path -LiteralPath $resolved)) { throw "Database from build state not found: $resolved" }
    return $resolved
}

function Get-MtkmDeclaredCounts {
    <#
    .SYNOPSIS
        Counts the objects the source files declare, without opening a database.

    .DESCRIPTION
        Reading the declarations from source is what keeps this script honest:
        the expected numbers cannot drift away from the build inputs, because
        they ARE the build inputs.
    #>
    param(
        [Parameter(Mandatory)][hashtable]$Config
    )

    $schemaPath = Get-MtkmPath -RelativePath $Config.TableScriptFile
    $schemaSql = Get-Content -LiteralPath $schemaPath -Raw
    $tableCount = @(
        Split-MtkmSqlBatch -Content $schemaSql |
            Where-Object { $_ -match '(?im)^\s*CREATE\s+TABLE\b' }
    ).Count

    $manifestPath = Get-MtkmPath -RelativePath $Config.QueryManifestFile
    $manifest = Get-Content -LiteralPath $manifestPath -Raw | ConvertFrom-Json
    $queryCount = @($manifest.queries).Count

    $relationshipPath = Get-MtkmPath -RelativePath $Config.RelationshipFile
    $relationshipData = Import-PowerShellDataFile -LiteralPath $relationshipPath
    $relationCount = @($relationshipData.Relations).Count

    return [pscustomobject]@{
        Tables    = $tableCount
        Queries   = $queryCount
        Relations = $relationCount
    }
}

# ---------------------------------------------------------------------------
# Preconditions
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 1 -Title 'Resolve the target database'

$ace = Test-MtkmAceAvailability
if (-not $ace.Available) {
    Write-MtkmLog -Level 'Error' -Message $ace.Reason
    throw 'Cannot verify a database: no DAO engine is available.'
}

$DatabasePath = Get-MtkmTargetDatabase -Explicit $DatabasePath -BaseRelative $config.BuildDirectory
Write-MtkmLog -Level 'Info' -Message ("Target database: {0}" -f $DatabasePath)
$file = Get-Item -LiteralPath $DatabasePath
Write-MtkmLog -Level 'Info' -Message ("Size: {0:N0} bytes, modified {1:yyyy-MM-dd HH:mm}" -f $file.Length, $file.LastWriteTime)

$declared = Get-MtkmDeclaredCounts -Config $config
Write-MtkmLog -Level 'Info' -Message ("Source declares {0} tables, {1} QueryDefs, {2} relations." -f $declared.Tables, $declared.Queries, $declared.Relations)

# ---------------------------------------------------------------------------
# Verify
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 2 -Title 'Verify the database'

$checks = New-Object System.Collections.Generic.List[object]
$session = $null

try {
    $session = New-MtkmAceSession
    $db = Open-MtkmAceDatabase -Session $session -Path $DatabasePath

    Test-MtkmDatabaseInventory -Database $db -Checks $checks `
        -ExpectedTables $declared.Tables `
        -ExpectedQueries $declared.Queries `
        -ExpectedRelations $declared.Relations

    $seedDirectory = Get-MtkmPath -RelativePath $config.SeedDirectory
    $expectedVolumes = Get-MtkmExpectedVolumes -SeedDirectory $seedDirectory
    Test-MtkmDatabaseVolumes -Database $db -Checks $checks -Expected $expectedVolumes

    Test-MtkmDatabaseInvariants -Database $db -Checks $checks

    # A probe that should have been refused but was not leaves a stray row
    # behind. Removing it keeps repeated runs of this script stable, and the
    # failure itself is still reported.
    try {
        $db.Execute(
            "DELETE FROM tblDocuments WHERE DocumentCode = 'ZZZ-ORPHAN' AND CategoryID = 2147483000",
            128)
    } catch {
        # Nothing to clean up: the insert had been refused as it should be.
    }

    Test-MtkmDatabaseDashboard -Database $db -Checks $checks

    Test-MtkmDatabaseQueries -Database $db -Checks $checks

    Test-MtkmDatabaseFilters -Database $db -Checks $checks

    Close-MtkmAceSession -Session $session
    $session = $null

} finally {
    if ($session) { Close-MtkmAceSession -Session $session }
}

# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 3 -Title 'Summarise'

$failures = @($checks | Where-Object { -not $_.Pass })

Write-MtkmLog -Level 'Info' -Message ("Checks run: {0}   failures: {1}" -f $checks.Count, $failures.Count)

if ($failures.Count -gt 0) {
    foreach ($failure in $failures) {
        Write-MtkmLog -Level 'Error' -Message ("FAILED: {0} {1}" -f $failure.Check, $failure.Detail)
    }
    throw ("{0} of {1} database checks failed." -f $failures.Count, $checks.Count)
}

Write-MtkmLog -Level 'Success' -Message 'Every database check passed.'

[pscustomobject]@{
    DatabasePath = $DatabasePath
    Checks       = $checks.Count
    Failures     = 0
}
