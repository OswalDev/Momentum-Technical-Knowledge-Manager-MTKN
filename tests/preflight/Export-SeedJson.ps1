<#
.SYNOPSIS
    Exports the demonstration seed data to JSON for the Access-free pre-flight.

.DESCRIPTION
    The pre-flight runner (tests\preflight\run_preflight.py) exercises the real
    schema, the real relations, the real query catalogue and the real seed
    content without needing Microsoft Access.

    The seed files are PowerShell data files. Rather than re-implement a .psd1
    parser in Python - which would mean the pre-flight tested a second, possibly
    divergent, parser - this script parses them with Import-PowerShellDataFile,
    the same call Seed-Database.ps1 uses, and hands the result over as JSON.

    The output carries the collection names exactly as the seed files declare
    them, so a renamed collection fails here rather than in the loader.

.PARAMETER OutputPath
    Where to write the JSON. Defaults to build\preflight\seeds.json.

.EXAMPLE
    .\tests\preflight\Export-SeedJson.ps1
#>
[CmdletBinding()]
param(
    [string]$OutputPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# tests\preflight -> tests -> repository root
$preflightDirectory = $PSScriptRoot
$testsDirectory = Split-Path -Parent $preflightDirectory
$repoRoot = Split-Path -Parent $testsDirectory

function Resolve-RepoPath {
    param([Parameter(Mandatory)][string]$RelativePath)
    return [System.IO.Path]::GetFullPath((Join-Path $repoRoot $RelativePath))
}

$seedDirectory = Resolve-RepoPath -RelativePath 'database\seeds'

$seedFiles = [ordered]@{
    Reference  = '010-reference.psd1'
    Documents  = '020-documents.psd1'
    Procedures = '030-procedures.psd1'
    Cases      = '040-cases.psd1'
}

$parsed = [ordered]@{}
foreach ($key in $seedFiles.Keys) {
    $path = Join-Path $seedDirectory $seedFiles[$key]
    if (-not (Test-Path -LiteralPath $path)) {
        throw ("Seed file missing: {0}" -f $path)
    }
    $parsed[$key] = Import-PowerShellDataFile -LiteralPath $path
}

function Get-SeedCollection {
    <#
    .SYNOPSIS
        Returns a seed collection as an array, or throws when it is absent.

    .DESCRIPTION
        Wrapping with @() keeps a single-entry collection a JSON array rather
        than collapsing it to an object, which would silently change the shape
        the loader sees.
    #>
    param(
        [Parameter(Mandatory)][object]$Data,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$SourceFile
    )

    if (-not $Data.ContainsKey($Name)) {
        throw ("{0} does not declare a '{1}' collection." -f $SourceFile, $Name)
    }
    return @($Data[$Name])
}

$referenceData = $parsed['Reference']
$documentData = $parsed['Documents']
$procedureData = $parsed['Procedures']
$caseData = $parsed['Cases']

# Relations are exported too. Access applies them through DAO, and SQLite can
# only enforce a foreign key that exists at CREATE TABLE time, so the pre-flight
# needs the definitions in a form it can inject.
$relationshipPath = Resolve-RepoPath -RelativePath 'database\relationships\relationships.psd1'
if (-not (Test-Path -LiteralPath $relationshipPath)) {
    throw ("Relationship file missing: {0}" -f $relationshipPath)
}
$relationshipData = Import-PowerShellDataFile -LiteralPath $relationshipPath

$relations = New-Object System.Collections.Generic.List[object]
foreach ($relation in @($relationshipData.Relations)) {
    $fields = New-Object System.Collections.Generic.List[object]
    foreach ($field in @($relation.Fields)) {
        $fields.Add([ordered]@{
            Name        = [string]$field.Name
            ForeignName = [string]$field.ForeignName
        })
    }
    $relations.Add([ordered]@{
        Name         = [string]$relation.Name
        Table        = [string]$relation.Table
        ForeignTable = [string]$relation.ForeignTable
        Attributes   = [int]$relation.Attributes
        Fields       = $fields.ToArray()
    })
}

$payload = [ordered]@{
    generatedAt = (Get-Date).ToString('o')
    buildDate   = (Get-Date).Date.ToString('yyyy-MM-dd')
    reference   = [ordered]@{
        Categories  = Get-SeedCollection -Data $referenceData -Name 'Categories' -SourceFile $seedFiles['Reference']
        Technicians = Get-SeedCollection -Data $referenceData -Name 'Technicians' -SourceFile $seedFiles['Reference']
        Devices     = Get-SeedCollection -Data $referenceData -Name 'Devices' -SourceFile $seedFiles['Reference']
        Settings    = Get-SeedCollection -Data $referenceData -Name 'Settings' -SourceFile $seedFiles['Reference']
    }
    documents   = [ordered]@{
        Documents = Get-SeedCollection -Data $documentData -Name 'Documents' -SourceFile $seedFiles['Documents']
    }
    procedures  = [ordered]@{
        Procedures = Get-SeedCollection -Data $procedureData -Name 'Procedures' -SourceFile $seedFiles['Procedures']
    }
    cases       = [ordered]@{
        Cases        = Get-SeedCollection -Data $caseData -Name 'Cases' -SourceFile $seedFiles['Cases']
        Associations = Get-SeedCollection -Data $caseData -Name 'Associations' -SourceFile $seedFiles['Cases']
    }
    relations   = $relations.ToArray()
}

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Resolve-RepoPath -RelativePath 'build\preflight\seeds.json'
}

$parentDirectory = Split-Path -Parent $OutputPath
if ($parentDirectory -and -not (Test-Path -LiteralPath $parentDirectory)) {
    New-Item -ItemType Directory -Path $parentDirectory -Force | Out-Null
}

# -Depth 20 covers Documents -> Versions -> field without truncation.
$json = $payload | ConvertTo-Json -Depth 20

# UTF-8 without a BOM: Python's json module rejects a BOM in a text read.
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText($OutputPath, $json, $utf8NoBom)

$summary = [ordered]@{
    OutputPath  = $OutputPath
    Categories  = @($payload.reference.Categories).Count
    Technicians = @($payload.reference.Technicians).Count
    Devices     = @($payload.reference.Devices).Count
    Settings    = @($payload.reference.Settings).Count
    Documents   = @($payload.documents.Documents).Count
    Procedures  = @($payload.procedures.Procedures).Count
    Cases       = @($payload.cases.Cases).Count
    Associations = @($payload.cases.Associations).Count
    Relations   = @($payload.relations).Count
}

Write-Host ("Seed data exported to {0}" -f $OutputPath)
foreach ($key in $summary.Keys) {
    if ($key -eq 'OutputPath') { continue }
    Write-Host ("  {0,-13} {1,4}" -f $key, $summary[$key])
}

[pscustomobject]$summary
