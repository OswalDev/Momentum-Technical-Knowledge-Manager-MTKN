<#
.SYNOPSIS
    Creates the DAO relation objects declared in database\relationships\relationships.psd1.

.DESCRIPTION
    Access SQL cannot express FOREIGN KEY constraints, so referential integrity is
    created through DAO Relation objects. This script reads the declarative
    definition file and installs one relation per entry.

    Field direction
    ---------------
    DAO's CreateRelation(Name, Table, ForeignTable, Attributes) takes the PRIMARY
    table first and the FOREIGN table second. The definition file names the two
    sides from the reader's point of view instead:

        Table        the table that HOLDS the foreign key (the many side)
        ForeignTable the table being REFERENCED        (the one side)
        Fields[]     Name        key column in Table
                     ForeignName key column in ForeignTable

    so the mapping performed here is

        CreateRelation(Name, ForeignTable, Table, Attributes)
        field = rel.CreateField(ForeignName)   ' primary side
        field.ForeignName = Name               ' many side

    This inversion is the single most error-prone part of DAO relation creation, so
    it is done once, here, and the helper is the only place that knows the
    convention.

    No relation uses cascading delete or update. Historical information is
    archived logically, and the engine refuses a physical delete that would orphan
    history (BR-33).

.PARAMETER DatabasePath
    Full path to the ACCDB. Defaults to the database recorded by the most recent
    Build-Database.ps1 run.

.PARAMETER WhatIf
    List the relations that would be created without touching the database.

.EXAMPLE
    .\scripts\Build-Relationships.ps1
#>
[CmdletBinding()]
param(
    [string]$DatabasePath,
    [switch]$WhatIf
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'build-relationships' | Out-Null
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
        return $Explicit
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

function Add-MtkmRelation {
    <#
    .SYNOPSIS
        Creates and appends one DAO relation from a declarative definition.

    .DESCRIPTION
        Applies the side inversion described in the script header, then appends the
        relation to the database. On failure the partially built relation is
        discarded so a retry starts clean.

    .PARAMETER Database
        The DAO Database object.
    #>
    param(
        [Parameter(Mandatory)][object]$Database,
        [Parameter(Mandatory)][object]$Definition
    )

    $name = [string]$Definition.Name
    $manySide = [string]$Definition.Table
    $oneSide = [string]$Definition.ForeignTable
    $attributes = [int]$Definition.Attributes

    $relation = $Database.CreateRelation($name, $oneSide, $manySide, $attributes)
    try {
        foreach ($fieldDefinition in @($Definition.Fields)) {
            $primaryFieldName = [string]$fieldDefinition.ForeignName
            $foreignFieldName = [string]$fieldDefinition.Name

            $field = $relation.CreateField($primaryFieldName)
            $field.ForeignName = $foreignFieldName
            $relation.Fields.Append($field)
        }
        $Database.Relations.Append($relation)
    } catch {
        try { $relation.Fields.Delete($name) } catch { }
        throw
    }
}
# ---------------------------------------------------------------------------
# Load definitions
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 1 -Title 'Load the relation definitions'

$definitionPath = Get-MtkmPath -RelativePath $config.RelationshipFile
if (-not (Test-Path -LiteralPath $definitionPath)) {
    throw "Relationship definition file not found: $definitionPath"
}

$data = Import-PowerShellDataFile -LiteralPath $definitionPath
$relations = @($data.Relations)
$notDeclared = @()
if ($data.ContainsKey('NotDeclared')) { $notDeclared = @($data.NotDeclared) }

Write-MtkmLog -Level 'Info' -Message ("Relation definitions: {0}" -f $relations.Count)
if ($notDeclared.Count -gt 0) {
    Write-MtkmLog -Level 'Info' -Message ("Deliberate omissions recorded in the file: {0}" -f $notDeclared.Count)
    foreach ($omission in $notDeclared) {
        Write-MtkmLog -Level 'Debug' -Message ("  not declared: {0}" -f $omission.Candidate)
    }
}

# Structural pre-flight. These checks catch a malformed definition before the
# COM session opens, which keeps the failure message useful.
$problems = New-Object System.Collections.Generic.List[string]
$seenNames = New-Object System.Collections.Generic.List[string]

foreach ($relation in $relations) {
    $name = [string]$relation.Name
    if ([string]::IsNullOrWhiteSpace($name)) {
        $problems.Add('A relation has no Name.')
        continue
    }
    if ($seenNames.Contains($name)) { $problems.Add("Duplicate relation name: $name") }
    $seenNames.Add($name)

    if ([string]::IsNullOrWhiteSpace([string]$relation.Table)) { $problems.Add("$name has no Table.") }
    if ([string]::IsNullOrWhiteSpace([string]$relation.ForeignTable)) { $problems.Add("$name has no ForeignTable.") }
    if ($null -eq $relation.Attributes) { $problems.Add("$name has no Attributes.") }

    $fields = @($relation.Fields)
    if ($fields.Count -eq 0) { $problems.Add("$name declares no Fields.") }
    foreach ($field in $fields) {
        if ([string]::IsNullOrWhiteSpace([string]$field.Name)) { $problems.Add("$name has a field with no Name.") }
        if ([string]::IsNullOrWhiteSpace([string]$field.ForeignName)) { $problems.Add("$name has a field with no ForeignName.") }
    }

    # POLICY (BR-33): no cascading delete or update anywhere in this schema.
    $attributes = [int]$relation.Attributes
    if (($attributes -band 4096) -ne 0) { $problems.Add("$name sets dbRelationDeleteCascade, which BR-33 forbids.") }
    if (($attributes -band 256) -ne 0) { $problems.Add("$name sets dbRelationUpdateCascade, which BR-33 forbids.") }
}

if ($problems.Count -gt 0) {
    foreach ($problem in $problems) { Write-MtkmLog -Level 'Error' -Message $problem }
    throw ("The relationship definitions are invalid ({0} problem(s))." -f $problems.Count)
}

Write-MtkmLog -Level 'Success' -Message 'Relation definitions are structurally valid.'

if ($WhatIf) {
    foreach ($relation in $relations) {
        Write-Host ("  {0,-40} {1,-26} -> {2}" -f $relation.Name, $relation.Table, $relation.ForeignTable)
    }
    Write-MtkmLog -Level 'Info' -Message 'WhatIf: no database change was made.'
    return
}

# ---------------------------------------------------------------------------
# Install
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 2 -Title 'Resolve the target database'

$DatabasePath = Get-MtkmTargetDatabase -Explicit $DatabasePath -BaseRelative $config.BuildDirectory
Write-MtkmLog -Level 'Info' -Message ("Target database: {0}" -f $DatabasePath)

Write-MtkmStep -Number 3 -Title 'Create the relations'

# Relations are DAO objects, so this stage needs the database engine only.
# It runs unchanged with full Access and with the Access Runtime / ACE engine.
$capability = Get-MtkmBuildCapability
if ($capability.Mode -eq 'None') {
    Write-MtkmLog -Level 'Error' -Message $capability.Reason
    throw 'Cannot create relations: neither Microsoft Access COM nor the ACE engine is available.'
}

$useAce = ($capability.Mode -eq 'DataOnly')
Write-MtkmLog -Level 'Info' -Message ("Engine: {0}" -f $(if ($useAce) { 'ACE through DAO' } else { 'Microsoft Access COM' }))

$session = $null
$aceSession = $null
$created = 0
$skipped = 0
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
    foreach ($existing in $db.Relations) { $existingNames.Add([string]$existing.Name) }

    foreach ($relation in $relations) {
        $name = [string]$relation.Name
        try {
            if ($existingNames.Contains($name)) {
                $db.Relations.Delete($name)
                $existingNames.Remove($name)
                $skipped++
            }
            Add-MtkmRelation -Database $db -Definition $relation
            $existingNames.Add($name)
            $created++
            Write-MtkmLog -Level 'Debug' -Message ("created {0}" -f $name)
        } catch {
            $failures.Add([pscustomobject]@{
                Name    = $name
                Message = $_.Exception.Message
            })
            Write-MtkmLog -Level 'Error' -Message ("{0}: {1}" -f $name, $_.Exception.Message)
        }
    }

    Write-MtkmLog -Level 'Success' -Message ("Relations created: {0} ({1} pre-existing replaced)." -f $created, $skipped)

    if ($failures.Count -gt 0) {
        throw ("{0} relation(s) failed to create. The first failure was {1}: {2}" -f $failures.Count, $failures[0].Name, $failures[0].Message)
    }

    Write-MtkmStep -Number 4 -Title 'Verify referential integrity is enforced'

    $enforced = 0
    $unenforced = 0
    foreach ($existing in $db.Relations) {
        if ($existing.Name -like 'MSys*') { continue }
        # dbRelationDontEnforce = 2
        if (([int]$existing.Attributes -band 2) -eq 0) { $enforced++ } else { $unenforced++ }
    }
    Write-MtkmLog -Level 'Info' -Message ("Relations with referential integrity enforced: {0}" -f $enforced)
    if ($unenforced -gt 0) {
        Write-MtkmLog -Level 'Warn' -Message ("Relations declared without enforcement: {0} (expected 0)." -f $unenforced)
    }

    if ($enforced -lt $relations.Count) {
        throw ("Expected {0} enforced relations but found {1}." -f $relations.Count, $enforced)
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

Write-MtkmLog -Level 'Success' -Message 'Build-Relationships.ps1 completed.'

[pscustomobject]@{
    DatabasePath = $DatabasePath
    Declared     = $relations.Count
    Created      = $created
    Replaced     = $skipped
    Failed       = $failures.Count
}
