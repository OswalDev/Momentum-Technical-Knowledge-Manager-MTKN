<#
.SYNOPSIS
    Installs every saved QueryDef declared in database\queries\queries.json.

.DESCRIPTION
    The manifest is the single source of truth for the query catalogue. It names
    each QueryDef, the SQL file that defines it, the module it belongs to and the
    parameters the VBA layer binds.

    Two file layouts are supported. Multi-query files begin each query with a
    marker line holding the QueryDef name; single-query files hold exactly one
    query and predate the marker convention.

    Queries are always created from source, and an existing QueryDef of the same
    name is replaced, so this script is idempotent.

    Parameters are declared inside the SQL with a PARAMETERS clause. The build
    system never assembles SQL from strings at runtime; the manifest parameter
    list exists so the VBA layer and the tests can bind neutral values.

.PARAMETER DatabasePath
    Full path to the ACCDB. Defaults to the database recorded by the most recent
    Build-Database.ps1 run.

.PARAMETER WhatIf
    Report what would be installed without touching the database.

.EXAMPLE
    .\scripts\Build-Queries.ps1
#>
[CmdletBinding()]
param(
    [string]$DatabasePath,
    [switch]$WhatIf
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'build-queries' | Out-Null
$config = Get-MtkmConfig

function Get-MtkmBuildState {
    param([Parameter(Mandatory)][string]$BaseRelative)

    $pointer = Get-MtkmPath -RelativePath (Join-Path $BaseRelative 'latest-build.json')
    if (-not (Test-Path -LiteralPath $pointer)) {
        throw "No build state found at $pointer. Run scripts\Build-Database.ps1 first."
    }
    return Get-Content -LiteralPath $pointer -Raw | ConvertFrom-Json
}

function Get-MtkmQuerySections {
    <#
    .SYNOPSIS
        Splits a query file into an ordered name-to-SQL map.
    .DESCRIPTION
        Lines whose whole content is the marker followed by an identifier start a
        new section. Text before the first marker is file commentary and is
        discarded. A file with no marker is returned whole under FallbackName.
    #>
    param(
        [Parameter(Mandatory)][AllowEmptyString()][string]$Content,
        [Parameter(Mandatory)][string]$FallbackName,
        [Parameter(Mandatory)][string]$MarkerPattern
    )

    $escape = [System.Text.RegularExpressions.Regex]::Escape($MarkerPattern)
    $pattern = "^\s*$escape\s+(?<name>[A-Za-z_][A-Za-z0-9_]*)\s*$"
    $markerRegex = New-Object System.Text.RegularExpressions.Regex(
        $pattern,
        [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)

    $sections = [ordered]@{}
    $currentName = $null
    $buffer = New-Object System.Text.StringBuilder
    $sawMarker = $false

    foreach ($line in ($Content -split "`r?`n")) {
        $match = $markerRegex.Match($line)
        if ($match.Success) {
            if ($sawMarker -and $currentName) {
                $sections[$currentName] = $buffer.ToString().Trim()
            }
            [void]$buffer.Clear()
            $currentName = $match.Groups['name'].Value
            $sawMarker = $true
            continue
        }
        if ($sawMarker) { [void]$buffer.AppendLine($line) }
    }

    if ($sawMarker) {
        if ($currentName) { $sections[$currentName] = $buffer.ToString().Trim() }
    } else {
        $sections[$FallbackName] = $Content.Trim()
    }
    return $sections
}
# ---------------------------------------------------------------------------
# Resolve the target database
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 1 -Title 'Resolve the target database'

if ([string]::IsNullOrWhiteSpace($DatabasePath)) {
    $state = Get-MtkmBuildState -BaseRelative $config.BuildDirectory
    if (-not $state.DatabasePath) {
        throw 'The build state does not record a database path. Run scripts\Build-Database.ps1 first.'
    }
    $DatabasePath = Get-MtkmPath -RelativePath $state.DatabasePath
    Write-MtkmLog -Level 'Info' -Message ("Database from build state: {0}" -f $state.DatabasePath)
}

if (-not (Test-Path -LiteralPath $DatabasePath)) {
    throw "Database not found: $DatabasePath"
}
Write-MtkmLog -Level 'Info' -Message ("Target database: {0}" -f $DatabasePath)

# ---------------------------------------------------------------------------
# Load the catalogue
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 2 -Title 'Load the query catalogue'

$manifestPath = Get-MtkmPath -RelativePath $config.QueryManifestFile
if (-not (Test-Path -LiteralPath $manifestPath)) {
    throw "Query manifest not found: $manifestPath"
}

$manifest = Get-Content -LiteralPath $manifestPath -Raw | ConvertFrom-Json
$queryDirectory = Get-MtkmPath -RelativePath $config.QueryDirectory
$marker = [string]$manifest.marker
if ([string]::IsNullOrWhiteSpace($marker)) { $marker = '-- @@QUERY' }

$definitions = @($manifest.queries)
$fileCount = @($definitions | ForEach-Object { $_.file } | Sort-Object -Unique).Count
Write-MtkmLog -Level 'Info' -Message ("Manifest declares {0} QueryDef(s) across {1} file(s)." -f $definitions.Count, $fileCount)

# ---------------------------------------------------------------------------
# Extract SQL per declared query
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 3 -Title 'Extract SQL for each declared query'

$resolved = New-Object System.Collections.Generic.List[object]
$problems = New-Object System.Collections.Generic.List[string]

foreach ($group in ($definitions | Group-Object -Property file)) {
    $filePath = Join-Path $queryDirectory ([string]$group.Name)
    if (-not (Test-Path -LiteralPath $filePath)) {
        $problems.Add("Query file not found: $($group.Name)")
        continue
    }

    $content = Get-Content -LiteralPath $filePath -Raw
    $sections = Get-MtkmQuerySections -Content $content -FallbackName ([string]$group.Group[0].name) -MarkerPattern $marker

    foreach ($entry in $group.Group) {
        $name = [string]$entry.name
        if (-not $sections.Contains($name)) {
            $problems.Add(("{0}: no SQL found in {1}; the marker is missing and the file is not single-query." -f $name, $group.Name))
            continue
        }
        $sql = [string]$sections[$name]
        if ([string]::IsNullOrWhiteSpace($sql)) {
            $problems.Add(("{0}: the section in {1} is empty." -f $name, $group.Name))
            continue
        }
        $resolved.Add([pscustomobject]@{
            Name    = $name
            File    = [string]$group.Name
            Module  = [string]$entry.module
            Kind    = [string]$entry.kind
            Purpose = [string]$entry.purpose
            Sql     = $sql
        })
    }

    # Markers the manifest does not declare would silently rot, so report them.
    foreach ($sectionName in $sections.Keys) {
        if ($group.Group.name -notcontains $sectionName) {
            $problems.Add(("{0}: declared in {1} but absent from the manifest." -f $sectionName, $group.Name))
        }
    }
}

if ($problems.Count -gt 0) {
    foreach ($problem in $problems) { Write-MtkmLog -Level 'Error' -Message $problem }
    throw ("Query extraction failed with {0} problem(s); the catalogue and the SQL files disagree." -f $problems.Count)
}

Write-MtkmLog -Level 'Success' -Message ("Extracted SQL for {0} QueryDef(s)." -f $resolved.Count)

if ($WhatIf) {
    foreach ($definition in $resolved) {
        Write-Host ("  {0,-48} {1,-12} {2}" -f $definition.Name, $definition.Module, $definition.File)
    }
    Write-MtkmLog -Level 'Info' -Message 'WhatIf: no database change was made.'
    return
}
# ---------------------------------------------------------------------------
# Install
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 4 -Title 'Install the QueryDefs'

# QueryDefs are DAO objects: this stage needs the database engine, not the
# Access design surface. It therefore runs with full Access and with the Access
# Runtime / ACE engine.
$capability = Get-MtkmBuildCapability
if ($capability.Mode -eq 'None') {
    Write-MtkmLog -Level 'Error' -Message $capability.Reason
    throw 'Cannot install queries: neither Microsoft Access COM nor the ACE engine is available.'
}

$useAce = ($capability.Mode -eq 'DataOnly')
Write-MtkmLog -Level 'Info' -Message ("Engine: {0}" -f $(if ($useAce) { 'ACE through DAO' } else { 'Microsoft Access COM' }))

$session = $null
$aceSession = $null
$installed = 0
$replaced = 0
$failures = New-Object System.Collections.Generic.List[object]

try {
    if ($useAce) {
        $aceSession = New-MtkmAceSession
        $db = Open-MtkmAceDatabase -Session $aceSession -Path $DatabasePath
    } else {
        $session = New-MtkmAccessSession
        $session.Application.OpenCurrentDatabase($DatabasePath)
        $session.IsOpenDatabase = $true
        $session.DatabasePath = $DatabasePath
        $db = $session.Application.CurrentDb()
    }

    $existingNames = New-Object System.Collections.Generic.List[string]
    foreach ($qdef in $db.QueryDefs) { $existingNames.Add([string]$qdef.Name) }

    foreach ($definition in $resolved) {
        try {
            # The SQL files are heavily commented. DAO's parser rejects a
            # statement whose first token is a comment, so the comments are
            # removed before the text is handed over - the saved QueryDef keeps
            # only executable SQL, which is what Access itself would store.
            $cleanSql = (Remove-MtkmSqlComments -Sql $definition.Sql).Trim()

            if ($existingNames.Contains($definition.Name)) {
                $db.QueryDefs.Delete($definition.Name)
                $existingNames.Remove($definition.Name)
                $replaced++
            }
            $created = $db.CreateQueryDef($definition.Name, $cleanSql)
            $created.Close()
            $existingNames.Add($definition.Name)
            $installed++
        } catch {
            $failures.Add([pscustomobject]@{
                Name    = $definition.Name
                File    = $definition.File
                Message = $_.Exception.Message
            })
            Write-MtkmLog -Level 'Error' -Message ("{0} ({1}): {2}" -f $definition.Name, $definition.File, $_.Exception.Message)
        }
    }

    Write-MtkmLog -Level 'Success' -Message ("QueryDefs installed: {0} ({1} replaced)." -f $installed, $replaced)

    if ($failures.Count -gt 0) {
        throw ("{0} QueryDef(s) failed to install. The first failure was {1}: {2}" -f $failures.Count, $failures[0].Name, $failures[0].Message)
    }

    Write-MtkmStep -Number 5 -Title 'Verify the installation'

    $present = 0
    foreach ($qdef in $db.QueryDefs) {
        if ($qdef.Name -like 'qry*') { $present++ }
    }
    Write-MtkmLog -Level 'Info' -Message ("qry* QueryDefs present in the database: {0}" -f $present)

    if ($present -lt $resolved.Count) {
        throw ("Expected at least {0} qry* QueryDefs but found {1}." -f $resolved.Count, $present)
    }

    if ($useAce) {
        Close-MtkmAceSession -Session $aceSession
        $aceSession = $null
    } else {
        $session.Application.CloseCurrentDatabase()
        $session.IsOpenDatabase = $false
    }

} finally {
    if ($aceSession) { Close-MtkmAceSession -Session $aceSession }
    if ($session) { Close-MtkmAccessSession -Session $session -DatabaseAction 'Save' }
}

Write-MtkmLog -Level 'Success' -Message 'Build-Queries.ps1 completed.'

[pscustomobject]@{
    DatabasePath = $DatabasePath
    Declared     = $definitions.Count
    Installed    = $installed
    Replaced     = $replaced
    Failed       = $failures.Count
}
