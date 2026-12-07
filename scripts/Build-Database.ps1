<#
.SYNOPSIS
    Creates a new MTKM ACCDB from the versioned DDL and applies the index script.

.DESCRIPTION
    Build-from-source: the ACCDB is never edited by hand and never stored in
    version control. This script assembles it from

        database\schema\001_CreateTables.sql     the 16 tables
        database\indexes\001_CreateIndexes.sql   unique and lookup indexes

    The build always writes to a timestamped directory under build\ so an
    existing database can never be overwritten. The path of the produced
    database is written to build\latest-build.json for the later stages.

    Microsoft Access is required. When it is absent the script stops with an
    actionable message rather than producing a partial artefact.

.PARAMETER Empty
    Create the database with tables and indexes only; skip nothing else because
    this script performs no seeding. Present for symmetry with Build-All.

.PARAMETER Force
    Reuse the existing build directory for this session instead of creating a
    new timestamped one. Used only when Build-All retries a failed stage.

.PARAMETER Label
    Short label placed in the build directory name to identify the purpose of
    the run, for example 'ci' or 'release'.

.EXAMPLE
    .\scripts\Build-Database.ps1

.EXAMPLE
    .\scripts\Build-Database.ps1 -Label release
#>
[CmdletBinding()]
param(
    [switch]$Empty,
    [switch]$Force,
    [string]$Label = 'build'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'build-database' | Out-Null
$config = Get-MtkmConfig

function New-MtkmBuildDirectory {
    <#
    .SYNOPSIS
        Creates and returns the timestamped build directory for this run.
    #>
    param(
        [Parameter(Mandatory)][string]$BaseRelative,
        [Parameter(Mandatory)][string]$Label,
        [switch]$Reuse
    )

    if ($Reuse) {
        $pointer = Get-MtkmPath -RelativePath (Join-Path $BaseRelative 'latest-build.json')
        if (Test-Path -LiteralPath $pointer) {
            $state = Get-Content -LiteralPath $pointer -Raw | ConvertFrom-Json
            if ($state.BuildDirectory) {
                $existing = Get-MtkmPath -RelativePath $state.BuildDirectory
                if (Test-Path -LiteralPath $existing) {
                    Write-MtkmLog -Level 'Info' -Message ("Reusing build directory {0}" -f $state.BuildDirectory)
                    return [pscustomobject]@{ Relative = $state.BuildDirectory; Absolute = $existing }
                }
            }
        }
    }

    $stamp = (Get-Date).ToString('yyyyMMdd-HHmmss')
    $relative = "$BaseRelative\$($stamp)-$Label"
    $absolute = Get-MtkmPath -RelativePath $relative -EnsureParent
    if (-not (Test-Path -LiteralPath $absolute)) {
        New-Item -ItemType Directory -Path $absolute -Force | Out-Null
    }
    Write-MtkmLog -Level 'Info' -Message ("Created build directory {0}" -f $relative)
    return [pscustomobject]@{ Relative = $relative; Absolute = $absolute }
}

function Save-MtkmBuildState {
    <#
    .SYNOPSIS
        Records the location of the current build so later stages can find it.
    #>
    param(
        [Parameter(Mandatory)][string]$BaseRelative,
        [Parameter(Mandatory)][string]$BuildRelative,
        [Parameter(Mandatory)][hashtable]$Extra
    )

    $state = [ordered]@{
        BuildDirectory = $BuildRelative
        CreatedAt      = (Get-Date).ToString('o')
        CreatedBy      = $env:USERNAME
        Config         = 'config\build.config.psd1'
    }
    foreach ($key in $Extra.Keys) { $state[$key] = $Extra[$key] }

    $pointer = Get-MtkmPath -RelativePath (Join-Path $BaseRelative 'latest-build.json') -EnsureParent
    $state | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $pointer -Encoding UTF8
    Write-MtkmLog -Level 'Debug' -Message ("Build state written to {0}" -f $pointer)
}

# ---------------------------------------------------------------------------
# Preconditions
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 1 -Title 'Verify Microsoft Access is available'

$access = Test-MtkmAccessAvailability
if (-not $access.Available) {
    Write-MtkmLog -Level 'Error' -Message 'Microsoft Access is not available on this machine.'
    Write-MtkmLog -Level 'Error' -Message $access.Reason
    Write-MtkmLog -Level 'Info' -Message 'This build step cannot run without Access. Nothing has been produced, and no partial database has been left behind.'
    Write-MtkmLog -Level 'Info' -Message 'Install Microsoft Access (Microsoft 365 Apps or Access 2016 or later), then re-run this script.'
    throw 'Cannot build the database: Microsoft Access is not installed.'
}
Write-MtkmLog -Level 'Success' -Message ("Access {0} available ({1}-bit), executable: {2}" -f $access.Version, $access.Bitness, $access.Executable)

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 2 -Title 'Resolve build paths'

$build = New-MtkmBuildDirectory -BaseRelative $config.BuildDirectory -Label $Label -Reuse:$Force
$databaseRelative = Join-Path $build.Relative $config.DatabaseFileName
$databasePath = Get-MtkmPath -RelativePath $databaseRelative -EnsureParent

$tableScript = Get-MtkmPath -RelativePath $config.TableScriptFile
$indexScript = Get-MtkmPath -RelativePath $config.IndexScriptFile

foreach ($required in @($tableScript, $indexScript)) {
    if (-not (Test-Path -LiteralPath $required)) {
        throw "Required build input not found: $required"
    }
}

Write-MtkmLog -Level 'Info' -Message ("Database target : {0}" -f $databaseRelative)
Write-MtkmLog -Level 'Info' -Message ("Table script    : {0}" -f $config.TableScriptFile)
Write-MtkmLog -Level 'Info' -Message ("Index script    : {0}" -f $config.IndexScriptFile)

# ---------------------------------------------------------------------------
# Create and populate
# ---------------------------------------------------------------------------
$session = $null
$tableCount = 0
$indexCount = 0

try {
    Write-MtkmStep -Number 3 -Title 'Create the empty database'

    if (Test-Path -LiteralPath $databasePath) {
        throw "Refusing to overwrite an existing database: $databasePath"
    }

    $session = New-MtkmAccessSession

    # dbLangGeneral, no password, keep the file in a known format. Access
    # creates the file; the version argument is omitted so the installed
    # engine chooses its native format.
    $session.Application.NewCurrentDatabase($databasePath)
    $session.IsOpenDatabase = $true
    $session.DatabasePath = $databasePath
    Write-MtkmLog -Level 'Success' -Message 'Empty database created.'

    Write-MtkmStep -Number 4 -Title 'Create tables'

    $tableSql = Get-Content -LiteralPath $tableScript -Raw
    $tableFailures = Invoke-MtkmAccessSql -Session $session -Sql $tableSql
    if ($tableFailures.Count -gt 0) {
        throw ("Table creation reported {0} failure(s); the first was: {1}" -f $tableFailures.Count, $tableFailures[0].Message)
    }

    $db = $session.Application.CurrentDb()
    foreach ($tdef in $db.TableDefs) {
        if ($tdef.Name -notlike 'MSys*' -and $tdef.Name -notlike '~*') { $tableCount++ }
    }
    Write-MtkmLog -Level 'Success' -Message ("Tables created: {0}" -f $tableCount)

    Write-MtkmStep -Number 5 -Title 'Create indexes'

    $indexSql = Get-Content -LiteralPath $indexScript -Raw
    $indexFailures = Invoke-MtkmAccessSql -Session $session -Sql $indexSql
    if ($indexFailures.Count -gt 0) {
        throw ("Index creation reported {0} failure(s); the first was: {1}" -f $indexFailures.Count, $indexFailures[0].Message)
    }

    foreach ($tdef in $db.TableDefs) {
        if ($tdef.Name -like 'MSys*' -or $tdef.Name -like '~*') { continue }
        foreach ($idx in $tdef.Indexes) { $indexCount++ }
    }
    Write-MtkmLog -Level 'Success' -Message ("Indexes present: {0}" -f $indexCount)

    Write-MtkmStep -Number 6 -Title 'Record settings from the build configuration'

    # The settings row set is seeded by Seed-Database.ps1, but two values must
    # be correct before the first launch even on an unseeded database.
    $titleLiteral = ConvertTo-MtkmSqlLiteral -Value $config.ApplicationTitle
    $versionLiteral = ConvertTo-MtkmSqlLiteral -Value $config.ApplicationVersion
    $settingsSql = @"
INSERT INTO tblSettings ( SettingKey, SettingValue, DataType, Description )
VALUES ( 'ApplicationTitle', $titleLiteral, 'String', 'Caption used by the application shell.' )
GO
INSERT INTO tblSettings ( SettingKey, SettingValue, DataType, Description )
VALUES ( 'ApplicationVersion', $versionLiteral, 'String', 'Informational version shown on the settings screen.' )
GO
"@
    $settingsFailures = Invoke-MtkmAccessSql -Session $session -Sql $settingsSql -ContinueOnError
    if ($settingsFailures.Count -gt 0) {
        Write-MtkmLog -Level 'Warn' -Message ("Settings baseline partially applied ({0} statement(s) failed). Seed-Database.ps1 will populate the full set." -f $settingsFailures.Count)
    } else {
        Write-MtkmLog -Level 'Success' -Message 'Baseline settings recorded.'
    }

    Write-MtkmStep -Number 7 -Title 'Save and close'

    $session.Application.CloseCurrentDatabase()
    $session.IsOpenDatabase = $false
    Write-MtkmLog -Level 'Success' -Message 'Database saved.'

} finally {
    if ($session) { Close-MtkmAccessSession -Session $session -DatabaseAction 'Save' }
}

# ---------------------------------------------------------------------------
# Verify and record
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 8 -Title 'Verify the artefact'

if (-not (Test-Path -LiteralPath $databasePath)) {
    throw 'The database file was not produced.'
}
$file = Get-Item -LiteralPath $databasePath
Write-MtkmLog -Level 'Success' -Message ("Database written: {0} ({1:N0} bytes)" -f $file.FullName, $file.Length)

if (-not $Empty -and $tableCount -lt 16) {
    throw ("The schema defines 16 tables but only {0} were found in the produced database." -f $tableCount)
}

Save-MtkmBuildState -BaseRelative $config.BuildDirectory -BuildRelative $build.Relative -Extra @{
    DatabasePath  = $databaseRelative
    TableCount    = $tableCount
    IndexCount    = $indexCount
    DatabaseBytes = $file.Length
}

Write-MtkmLog -Level 'Success' -Message 'Build-Database.ps1 completed.'

[pscustomobject]@{
    DatabasePath = $databasePath
    DatabaseRelative = $databaseRelative
    TableCount   = $tableCount
    IndexCount   = $indexCount
    BuildDirectory = $build.Relative
}
