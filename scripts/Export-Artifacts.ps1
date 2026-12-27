<#
.SYNOPSIS
    Exports a readable inventory of the built database.

.DESCRIPTION
    The ACCDB is a build output, so there is no point trying to diff it. What is
    worth reviewing is the difference between what the source says the database
    should contain and what the built database actually contains. This script
    dumps that second half into text.

    Output is written under build\artifacts as:

        schema.md        tables, columns, types, nullability, indexes
        relations.md     every relation and whether integrity is enforced
        queries.md       every QueryDef with its full SQL
        inventory.json   the same information in machine-readable form

    Two uses. A reviewer can read a build without opening Access, and a support
    conversation can start from the exported inventory instead of a screenshot.

    The SQL is exported verbatim from the database, not copied from the source
    files. That distinction is the whole point: if the installed QueryDef differs
    from database\queries\*.sql, the export is where it shows.

.PARAMETER DatabasePath
    Full path to the ACCDB. Defaults to the database recorded by the most recent
    Build-Database.ps1 run.

.PARAMETER OutputDirectory
    Directory for the exported files. Defaults to build\artifacts.

.EXAMPLE
    .\scripts\Export-Artifacts.ps1
#>
[CmdletBinding()]
param(
    [string]$DatabasePath,
    [string]$OutputDirectory
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'export-artifacts' | Out-Null
$config = Get-MtkmConfig

function Get-MtkmTargetDatabase {
    param([string]$Explicit, [Parameter(Mandatory)][string]$BaseRelative)

    if (-not [string]::IsNullOrWhiteSpace($Explicit)) {
        if (-not (Test-Path -LiteralPath $Explicit)) { throw "Database not found: $Explicit" }
        return $Explicit
    }

    $pointer = Get-MtkmPath -RelativePath (Join-Path $BaseRelative 'latest-build.json')
    if (-not (Test-Path -LiteralPath $pointer)) {
        throw "No build state at $pointer. Run scripts\Build-Database.ps1 first."
    }
    $state = Get-Content -LiteralPath $pointer -Raw | ConvertFrom-Json
    return (Get-MtkmPath -RelativePath $state.DatabasePath)
}

Write-MtkmStep -Number 1 -Title 'Resolve the target database and output directory'

$DatabasePath = Get-MtkmTargetDatabase -Explicit $DatabasePath -BaseRelative $config.BuildDirectory
Write-MtkmLog -Level 'Info' -Message ("Database: {0}" -f $DatabasePath)

if ([string]::IsNullOrWhiteSpace($OutputDirectory)) {
    $OutputDirectory = Join-Path $config.BuildDirectory 'artifacts'
}
$outputPath = Get-MtkmPath -RelativePath $OutputDirectory -EnsureParent
# -EnsureParent creates the parent of the resolved path, which for a directory
# target is one level up (build\, not build\artifacts\). The output directory
# itself has to be created or the first Set-Content fails with
# DirectoryNotFoundException.
if (-not (Test-Path -LiteralPath $outputPath)) {
    New-Item -ItemType Directory -Path $outputPath -Force | Out-Null
}
Write-MtkmLog -Level 'Info' -Message ("Output:   {0}" -f $OutputDirectory)

$access = Test-MtkmAccessAvailability
if (-not $access.Available) {
    Write-MtkmLog -Level 'Error' -Message $access.Reason
    throw 'Cannot export artefacts: Microsoft Access is not installed.'
}

Write-MtkmStep -Number 2 -Title 'Read the built database'

$session = $null
$tables = New-Object System.Collections.Generic.List[object]
$relations = New-Object System.Collections.Generic.List[object]
$queries = New-Object System.Collections.Generic.List[object]

try {
    $session = New-MtkmAccessSession
    $session.Application.OpenCurrentDatabase($DatabasePath)
    $session.IsOpenDatabase = $true
    $session.DatabasePath = $DatabasePath
    $db = $session.Application.CurrentDb()

    foreach ($tableDefinition in $db.TableDefs) {
        if ($tableDefinition.Name -like 'MSys*' -or $tableDefinition.Name -like '~*') { continue }

        $columns = New-Object System.Collections.Generic.List[object]
        foreach ($field in $tableDefinition.Fields) {
            $columns.Add([pscustomobject]@{
                Name     = [string]$field.Name
                TypeName = [string]$field.Type
                Size     = [int]$field.Size
                Required = [bool]$field.Required
                AllowZeroLength = [bool]$field.AllowZeroLength
            })
        }

        $indexes = New-Object System.Collections.Generic.List[object]
        foreach ($index in $tableDefinition.Indexes) {
            $indexFields = New-Object System.Collections.Generic.List[string]
            foreach ($indexField in $index.Fields) { $indexFields.Add([string]$indexField.Name) }
            $indexes.Add([pscustomobject]@{
                Name    = [string]$index.Name
                Primary = [bool]$index.Primary
                Unique  = [bool]$index.Unique
                Fields  = ($indexFields -join ', ')
            })
        }

        $tables.Add([pscustomobject]@{
            Name    = [string]$tableDefinition.Name
            Columns = $columns
            Indexes = $indexes
        })
    }

    foreach ($relation in $db.Relations) {
        if ($relation.Name -like 'MSys*') { continue }
        $relationFields = New-Object System.Collections.Generic.List[string]
        foreach ($field in $relation.Fields) {
            $relationFields.Add(("{0} -> {1}" -f $field.Name, $field.ForeignName))
        }
        $relations.Add([pscustomobject]@{
            Name       = [string]$relation.Name
            Primary    = [string]$relation.Table
            Foreign    = [string]$relation.ForeignTable
            Enforced   = ((([int]$relation.Attributes) -band 2) -eq 0)
            Attributes = [int]$relation.Attributes
            Fields     = ($relationFields -join '; ')
        })
    }

    foreach ($queryDefinition in $db.QueryDefs) {
        if ($queryDefinition.Name -like '~*') { continue }
        $queries.Add([pscustomobject]@{
            Name = [string]$queryDefinition.Name
            Sql  = [string]$queryDefinition.SQL
        })
    }

    $session.Application.CloseCurrentDatabase()
    $session.IsOpenDatabase = $false

} finally {
    # 'Discard', not 'NoSave': Close-MtkmAccessSession validates the set
    # Save|Discard, and an export changes nothing so the session is discarded.
    if ($session) { Close-MtkmAccessSession -Session $session -DatabaseAction 'Discard' }
}

Write-MtkmLog -Level 'Success' -Message ("Read {0} tables, {1} relations, {2} queries." -f $tables.Count, $relations.Count, $queries.Count)

Write-MtkmStep -Number 3 -Title 'Write the human-readable exports'

$schemaLines = New-Object System.Collections.Generic.List[string]
$schemaLines.Add('# Schema exported from the built database')
$schemaLines.Add('')
$schemaLines.Add(("Generated: {0:yyyy-MM-dd HH:mm}" -f (Get-Date)))
$schemaLines.Add(("Database:  {0}" -f (Split-Path -Leaf $DatabasePath)))
$schemaLines.Add('')
foreach ($table in $tables) {
    $schemaLines.Add(("## {0}" -f $table.Name))
    $schemaLines.Add('')
    $schemaLines.Add('| Column | Type | Size | Required | Zero length |')
    $schemaLines.Add('| --- | --- | --- | --- | --- |')
    foreach ($column in $table.Columns) {
        $schemaLines.Add(("| {0} | {1} | {2} | {3} | {4} |" -f $column.Name, $column.TypeName, $column.Size, $column.Required, $column.AllowZeroLength))
    }
    if ($table.Indexes.Count -gt 0) {
        $schemaLines.Add('')
        $schemaLines.Add('| Index | Primary | Unique | Columns |')
        $schemaLines.Add('| --- | --- | --- | --- |')
        foreach ($index in $table.Indexes) {
            $schemaLines.Add(("| {0} | {1} | {2} | {3} |" -f $index.Name, $index.Primary, $index.Unique, $index.Fields))
        }
    }
    $schemaLines.Add('')
}
Set-Content -LiteralPath (Join-Path $outputPath 'schema.md') -Value $schemaLines -Encoding UTF8

$relationLines = New-Object System.Collections.Generic.List[string]
$relationLines.Add('# Relations exported from the built database')
$relationLines.Add('')
$relationLines.Add('| Relation | Primary table | Foreign table | Enforced | Fields |')
$relationLines.Add('| --- | --- | --- | --- | --- |')
foreach ($relation in $relations) {
    $relationLines.Add(("| {0} | {1} | {2} | {3} | {4} |" -f $relation.Name, $relation.Primary, $relation.Foreign, $relation.Enforced, $relation.Fields))
}
Set-Content -LiteralPath (Join-Path $outputPath 'relations.md') -Value $relationLines -Encoding UTF8

$queryLines = New-Object System.Collections.Generic.List[string]
$queryLines.Add('# QueryDefs exported from the built database')
$queryLines.Add('')
$queryLines.Add('Each SQL block below is what the database actually holds, not what the source file says.')
$queryLines.Add('')
foreach ($query in $queries) {
    $queryLines.Add(("## {0}" -f $query.Name))
    $queryLines.Add('')
    $queryLines.Add('```sql')
    $queryLines.Add($query.Sql)
    $queryLines.Add('```')
    $queryLines.Add('')
}
Set-Content -LiteralPath (Join-Path $outputPath 'queries.md') -Value $queryLines -Encoding UTF8

Write-MtkmStep -Number 4 -Title 'Write the machine-readable inventory'

# ToArray(), not @(...): in Windows PowerShell 5.1 the array subexpression
# operator raises "Argument types do not match" when applied to a List[object],
# which is what these three accumulators are. Build-All.ps1 carries the same
# note for the same reason.
$inventory = [ordered]@{
    GeneratedAt = (Get-Date).ToString('o')
    Database    = (Split-Path -Leaf $DatabasePath)
    TableCount  = $tables.Count
    RelationCount = $relations.Count
    QueryCount  = $queries.Count
    Tables      = $tables.ToArray()
    Relations   = $relations.ToArray()
    Queries     = $queries.ToArray()
}
$inventory | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $outputPath 'inventory.json') -Encoding UTF8

Write-MtkmLog -Level 'Success' -Message ("Artefacts written to {0}" -f $OutputDirectory)

[pscustomobject]@{
    OutputDirectory = $outputPath
    Tables          = $tables.Count
    Relations       = $relations.Count
    Queries         = $queries.Count
}
