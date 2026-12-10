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
Write-MtkmStep -Number 1 -Title 'Detect the available build capability'

# This stage only needs the data engine, so it accepts two modes:
#   FullAccess  Access COM automation - the original path.
#   DataOnly    ACE through DAO      - Access Runtime machines and machines
#                                     with only the database engine installed.
# Forms, reports and VBA modules are not created here, so the absence of the
# Access automation server does not block this stage.
$capability = Get-MtkmBuildCapability

if ($capability.Mode -eq 'None') {
    Write-MtkmLog -Level 'Error' -Message $capability.Reason
    Write-MtkmLog -Level 'Info' -Message 'Nothing has been produced, and no partial database has been left behind.'
    Write-MtkmLog -Level 'Info' -Message 'Install Microsoft Access, or the Access Database Engine, then re-run this script.'
    throw 'Cannot build the database: neither Microsoft Access COM nor the ACE engine is available.'
}

$useAce = ($capability.Mode -eq 'DataOnly')

if ($useAce) {
    Write-MtkmLog -Level 'Success' -Message ("ACE engine available: {0} (version {1})" -f $capability.AceProgId, $capability.AceVersion)
    Write-MtkmLog -Level 'Info' -Message 'Microsoft Access automation is not available, so the database is built through DAO directly. Tables, indexes, relations, queries and data are equivalent; forms, reports and VBA modules are not part of this stage.'
} else {
    Write-MtkmLog -Level 'Success' -Message ("Microsoft Access {0} available through COM." -f $capability.AccessVersion)
}

# ---------------------------------------------------------------------------
# Engine abstraction
# ---------------------------------------------------------------------------
function Open-MtkmBuildSession {
    <#
    .SYNOPSIS
        Opens the build session and returns it with the DAO database.

    .DESCRIPTION
        Both modes end up holding a DAO Database object, because
        Access.Application.CurrentDb() returns one. Everything downstream is
        therefore written once, against DAO, regardless of how the file was
        created.
    #>
    param(
        [Parameter(Mandatory)][bool]$UseAce,
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][bool]$Create
    )

    if ($UseAce) {
        $aceSession = New-MtkmAceSession
        if ($Create) {
            $database = New-MtkmAceDatabase -Session $aceSession -Path $Path
        } else {
            $database = Open-MtkmAceDatabase -Session $aceSession -Path $Path
        }
        return [pscustomobject]@{ Mode = 'Ace'; Session = $aceSession; Database = $database }
    }

    $comSession = New-MtkmAccessSession
    if ($Create) {
        $comSession.Application.NewCurrentDatabase($Path)
    } else {
        $comSession.Application.OpenCurrentDatabase($Path)
    }
    $comSession.IsOpenDatabase = $true
    $comSession.DatabasePath = $Path
    return [pscustomobject]@{ Mode = 'Com'; Session = $comSession; Database = $comSession.Application.CurrentDb() }
}

function Invoke-MtkmBuildSql {
    <#
    .SYNOPSIS
        Executes SQL through whichever engine the session uses.
    #>
    param(
        [Parameter(Mandatory)][object]$Handle,
        [Parameter(Mandatory)][AllowEmptyString()][string]$Sql,
        [switch]$ContinueOnError
    )

    if ($Handle.Mode -eq 'Ace') {
        return (Invoke-MtkmAceSql -Database $Handle.Database -Sql $Sql -ContinueOnError:$ContinueOnError)
    }
    return (Invoke-MtkmAccessSql -Session $Handle.Session -Sql $Sql -ContinueOnError:$ContinueOnError)
}

function Close-MtkmBuildSession {
    <#
    .SYNOPSIS
        Releases whichever engine the session opened.
    #>
    param([Parameter(Mandatory)][AllowNull()][object]$Handle)

    if (-not $Handle) { return }
    if ($Handle.Mode -eq 'Ace') {
        Close-MtkmAceSession -Session $Handle.Session
    } else {
        try { $Handle.Session.Application.CloseCurrentDatabase() } catch { }
        $Handle.Session.IsOpenDatabase = $false
        Close-MtkmAccessSession -Session $Handle.Session -DatabaseAction 'Save'
    }
}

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
$tableCount = 0
$indexCount = 0

$handle = $null

try {
    Write-MtkmStep -Number 3 -Title 'Create the empty database'

    if (Test-Path -LiteralPath $databasePath) {
        throw "Refusing to overwrite an existing database: $databasePath"
    }

    $handle = Open-MtkmBuildSession -UseAce $useAce -Path $databasePath -Create $true
    $db = $handle.Database
    Write-MtkmLog -Level 'Success' -Message 'Empty database created.'

    Write-MtkmStep -Number 4 -Title 'Create tables'

    $tableSql = Get-Content -LiteralPath $tableScript -Raw
    # @() is required: a function that returns an empty list emits nothing, and
    # under StrictMode reading .Count of $null raises.
    $tableFailures = @(Invoke-MtkmBuildSql -Handle $handle -Sql $tableSql)
    if ($tableFailures.Count -gt 0) {
        throw ("Table creation reported {0} failure(s); the first was: {1}" -f $tableFailures.Count, $tableFailures[0].Message)
    }

    $tableCount = @(Get-MtkmAceTableNames -Database $db).Count
    Write-MtkmLog -Level 'Success' -Message ("Tables created: {0}" -f $tableCount)

    Write-MtkmStep -Number 5 -Title 'Create indexes'

    $indexSql = Get-Content -LiteralPath $indexScript -Raw
    $indexFailures = @(Invoke-MtkmBuildSql -Handle $handle -Sql $indexSql)
    if ($indexFailures.Count -gt 0) {
        throw ("Index creation reported {0} failure(s); the first was: {1}" -f $indexFailures.Count, $indexFailures[0].Message)
    }

    $indexCount = Get-MtkmAceIndexCount -Database $db
    Write-MtkmLog -Level 'Success' -Message ("Indexes present: {0}" -f $indexCount)

    Write-MtkmStep -Number 6 -Title 'Record settings from the build configuration'

    # The settings row set is completed by Seed-Database.ps1, but two values
    # must be correct before the first launch even on an unseeded database.
    # The column names are the schema's: tblSettings has SettingDescription and
    # a NOT NULL UpdatedAt, and only one description column.
    $titleLiteral = ConvertTo-MtkmSqlLiteral -Value $config.ApplicationTitle
    $versionLiteral = ConvertTo-MtkmSqlLiteral -Value $config.ApplicationVersion
    $nowLiteral = ConvertTo-MtkmSqlLiteral -Value (Get-Date)
    $settingsSql = @"
INSERT INTO tblSettings ( SettingKey, SettingValue, SettingDescription, UpdatedAt )
VALUES ( 'ApplicationTitle', $titleLiteral, 'Caption used by the application shell.', $nowLiteral )
GO
INSERT INTO tblSettings ( SettingKey, SettingValue, SettingDescription, UpdatedAt )
VALUES ( 'ApplicationVersion', $versionLiteral, 'Informational version shown on the settings screen.', $nowLiteral )
GO
"@
    $settingsFailures = @(Invoke-MtkmBuildSql -Handle $handle -Sql $settingsSql -ContinueOnError)
    if ($settingsFailures.Count -gt 0) {
        Write-MtkmLog -Level 'Warn' -Message ("Settings baseline partially applied ({0} statement(s) failed). Seed-Database.ps1 will populate the full set." -f $settingsFailures.Count)
    } else {
        Write-MtkmLog -Level 'Success' -Message 'Baseline settings recorded.'
    }

    Write-MtkmStep -Number 7 -Title 'Save and close'

    Close-MtkmBuildSession -Handle $handle
    $handle = $null
    Write-MtkmLog -Level 'Success' -Message 'Database saved.'

} finally {
    if ($handle) { Close-MtkmBuildSession -Handle $handle }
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
