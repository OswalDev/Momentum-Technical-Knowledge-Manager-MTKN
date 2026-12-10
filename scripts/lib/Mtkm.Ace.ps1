<#
.SYNOPSIS
    ACE / DAO data-layer primitives for the MTKM build system.

.DESCRIPTION
    The build system originally drove Microsoft Access through its COM
    automation object model (`Access.Application`), which is what lets a build
    create forms, reports and VBA modules. That object model is unavailable in
    two very common situations:

      * Microsoft Access is not installed at all; and
      * the machine has the free **Access Runtime** (`AccessRuntimeRetail`),
        which ships MSACCESS.EXE and the ACE engine but refuses to act as an
        automation server - `New-Object -ComObject Access.Application` answers
        CO_E_SERVER_EXEC_FAILURE (0x80080005) and MK_E_UNAVAILABLE on attach.

    The ACE engine itself, however, is fully usable through DAO
    (`DAO.DBEngine.120`), and DAO is the same interface the original scripts
    already used. Everything below therefore reproduces the data layer -
    database file, tables, indexes, relations, saved QueryDefs, rows - without
    a single `Access.Application` call.

    What ACE/DAO cannot create is the presentation layer: forms, reports and
    VBA standard modules are design-time Access objects owned by the VBE. A
    build running in ACE mode produces a complete, queryable ACCDB; the form,
    report and module stages must still run on a machine with full Access.

.NOTES
    Dot-sourced by scripts/lib/Mtkm.Common.ps1. All functions assume
    Set-StrictMode -Version Latest and $ErrorActionPreference = 'Stop'.
#>

# ============================================================================
# Availability
# ============================================================================

function Get-MtkmDaoProgId {
    <#
    .SYNOPSIS
        Returns the first DAO DBEngine ProgID the machine answers to.

    .DESCRIPTION
        DAO.DBEngine.120 is the ACE engine shipped with Office 2010 and later.
        DAO.DBEngine.36 is the older Jet 4 engine. Both expose CreateDatabase,
        OpenDatabase, CreateRelation and CreateQueryDef with the same shape, so
        the rest of this file is version agnostic.
    #>
    [CmdletBinding()]
    param()

    foreach ($progId in @('DAO.DBEngine.120', 'DAO.DBEngine.36', 'DAO.DBEngine')) {
        try {
            $engine = New-Object -ComObject $progId
            $version = [string]$engine.Version
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($engine)
            return [pscustomobject]@{ ProgId = $progId; Version = $version }
        } catch {
            # Try the next ProgID.
        }
    }
    return $null
}

function Test-MtkmAceAvailability {
    <#
    .SYNOPSIS
        Reports whether the ACE/Jet engine is usable for building a database.

    .DESCRIPTION
        Probes DAO, not Access. A positive result means this machine can create
        an ACCDB, execute its DDL, install relations and save QueryDefs - the
        whole data layer - without Microsoft Access being installed.

    .OUTPUTS
        PSCustomObject with Available, ProgId, Version and Reason.
    #>
    [CmdletBinding()]
    param()

    $result = [pscustomobject]@{
        Available = $false
        ProgId    = $null
        Version   = $null
        Reason    = ''
    }

    $dao = Get-MtkmDaoProgId
    if ($dao) {
        $result.Available = $true
        $result.ProgId = $dao.ProgId
        $result.Version = $dao.Version
        $result.Reason = ("DAO engine {0} (version {1}) is available." -f $dao.ProgId, $dao.Version)
    } else {
        $result.Reason = 'No DAO DBEngine ProgID could be created (DAO.DBEngine.120 / .36 / DAO.DBEngine all failed).'
    }
    return $result
}

function Get-MtkmBuildCapability {
    <#
    .SYNOPSIS
        Reports which build modes this machine supports.

    .DESCRIPTION
        Two capabilities are distinguished because they enable different stages:

          AccessCom  full Microsoft Access automation object model: data layer
                     AND forms, reports, VBA modules.
          AceOnly    ACE engine through DAO only: data layer (database, tables,
                     indexes, relations, QueryDefs, seed rows) but not the
                     design-time objects.

        Mode is 'FullAccess' when both are present, 'DataOnly' when only ACE is,
        and 'None' when neither is.

    .OUTPUTS
        PSCustomObject with Mode, AccessCom, Ace, AccessVersion, AceVersion,
        Reason and CanBuildPresentation.
    #>
    [CmdletBinding()]
    param()

    $accessCom = $false
    $accessVersion = $null
    $app = $null
    try {
        $app = New-Object -ComObject 'Access.Application'
        $accessVersion = [string]$app.Version
        $accessCom = $true
    } catch {
        $accessCom = $false
    } finally {
        if ($app) {
            try { $app.Quit(2) } catch { }
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch { }
            [System.GC]::Collect()
            [System.GC]::WaitForPendingFinalizers()
        }
    }

    $ace = Test-MtkmAceAvailability

    $mode = 'None'
    if ($accessCom -and $ace.Available) { $mode = 'FullAccess' }
    elseif ($ace.Available) { $mode = 'DataOnly' }

    $reason = switch ($mode) {
        'FullAccess' { 'Microsoft Access COM and the ACE engine are both available: every build stage can run.' }
        'DataOnly'   { 'Only the ACE engine is available. The database layer can be built; forms, reports and VBA modules cannot, because those are design-time Access objects.' }
        default      { 'Neither Microsoft Access COM nor the ACE engine is available, so no artifact can be produced.' }
    }

    return [pscustomobject]@{
        Mode                   = $mode
        AccessCom              = $accessCom
        AccessVersion          = $accessVersion
        Ace                    = $ace.Available
        AceProgId              = $ace.ProgId
        AceVersion             = $ace.Version
        CanBuildPresentation   = $accessCom
        Reason                 = $reason
    }
}

# ============================================================================
# Session lifecycle
# ============================================================================

function New-MtkmAceSession {
    <#
    .SYNOPSIS
        Creates a DAO DBEngine and returns it as a session object.

    .DESCRIPTION
        The returned object mirrors the shape used by New-MtkmAccessSession so
        callers can hold either kind without special-casing: it exposes Engine,
        Database, DatabasePath and IsOpenDatabase.
    #>
    [CmdletBinding()]
    param()

    $dao = Get-MtkmDaoProgId
    if (-not $dao) {
        throw 'No DAO DBEngine is registered on this machine, so no database can be created or opened.'
    }

    $engine = New-Object -ComObject $dao.ProgId
    return [pscustomobject]@{
        Engine         = $engine
        Database       = $null
        DatabasePath   = $null
        IsOpenDatabase = $false
        ProgId         = $dao.ProgId
        Version        = $dao.Version
    }
}

function New-MtkmAceDatabase {
    <#
    .SYNOPSIS
        Creates a new, empty ACCDB and attaches it to the session.

    .PARAMETER Session
        Session produced by New-MtkmAceSession.

    .PARAMETER Path
        Absolute path of the file to create. An existing file is never
        overwritten: that is the build system's contract with the user.

    .OUTPUTS
        The DAO Database object (also stored on the session).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Session,
        [Parameter(Mandatory)][string]$Path
    )

    if (Test-Path -LiteralPath $Path) {
        throw ("Refusing to overwrite an existing database: {0}" -f $Path)
    }
    $parent = Split-Path -Parent $Path
    if ($parent -and -not (Test-Path -LiteralPath $parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }

    # LANGID/CP/COUNTRY are the invariant English collation used by every
    # Access build of this project; the engine otherwise inherits the machine
    # locale, which would make index ordering machine dependent.
    $database = $Session.Engine.CreateDatabase($Path, ';LANGID=0x0409;CP=1252;COUNTRY=0')
    $Session.Database = $database
    $Session.DatabasePath = $Path
    $Session.IsOpenDatabase = $true
    return $database
}

function Open-MtkmAceDatabase {
    <#
    .SYNOPSIS
        Opens an existing ACCDB through the session's DAO engine.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Session,
        [Parameter(Mandatory)][string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        throw ("Database not found: {0}" -f $Path)
    }
    $database = $Session.Engine.OpenDatabase($Path)
    $Session.Database = $database
    $Session.DatabasePath = $Path
    $Session.IsOpenDatabase = $true
    return $database
}

function Close-MtkmAceSession {
    <#
    .SYNOPSIS
        Closes the database and releases the DAO engine.

    .DESCRIPTION
        Never throws: the caller is usually already unwinding. A leaked DAO
        engine keeps the ACCDB locked and blocks the next build stage, so the
        release is explicit and the COM object is dropped deterministically.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][AllowNull()][object]$Session
    )

    if (-not $Session) { return }

    try {
        if ($Session.Database) {
            try { $Session.Database.Close() } catch {
                Write-MtkmLog -Level 'Debug' -Message ("DAO database close: {0}" -f $_.Exception.Message)
            }
        }
    } catch { }

    if ($Session.Engine) {
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Session.Engine) } catch { }
    }

    $Session.Database = $null
    $Session.Engine = $null
    $Session.IsOpenDatabase = $false

    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

# ============================================================================
# Execution
# ============================================================================

function Invoke-MtkmAceSql {
    <#
    .SYNOPSIS
        Executes Access SQL statements against an open DAO database.

    .DESCRIPTION
        Same contract as Invoke-MtkmAccessSql: the input is split on `GO`, block
        and line comments are removed before execution (DAO rejects a statement
        whose leading token is a comment), and failures either throw on the
        first statement or are collected.

    .PARAMETER Database
        DAO Database object.

    .PARAMETER Sql
        One statement, or several separated by a line containing GO.

    .PARAMETER ContinueOnError
        Collect failures instead of throwing.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Database,
        [Parameter(Mandatory)][AllowEmptyString()][string]$Sql,
        [switch]$ContinueOnError
    )

    $failures = New-Object System.Collections.Generic.List[object]
    $executed = 0

    foreach ($statement in (Split-MtkmSqlBatch -Content $Sql)) {
        $effective = (Remove-MtkmSqlComments -Sql $statement).Trim()
        if ([string]::IsNullOrWhiteSpace($effective)) { continue }

        try {
            # dbFailOnError = 128: a statement that hits a constraint raises
            # instead of leaving the affected rows silently unwritten.
            $Database.Execute($effective, 128)
            $executed++
        } catch {
            $failure = [pscustomobject]@{
                Statement = ($effective -replace '\s+', ' ')
                Message   = $_.Exception.Message
            }
            if ($ContinueOnError) {
                $failures.Add($failure)
                Write-MtkmLog -Level 'Warn' -Message ("SQL failed: {0}" -f $failure.Message)
            } else {
                throw ("SQL execution failed: {0}`nStatement: {1}" -f $failure.Message, $failure.Statement)
            }
        }
    }

    Write-MtkmLog -Level 'Debug' -Message ("Executed {0} SQL statement(s)." -f $executed)
    return $failures
}

function Get-MtkmAceTableNames {
    <#
    .SYNOPSIS
        Returns the user table names present in a DAO database.

    .DESCRIPTION
        System tables (MSys*) and the temporary ~ tables Access creates for
        multi-value work are excluded, so the count matches the schema contract.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Database)

    $names = New-Object System.Collections.Generic.List[string]
    foreach ($table in $Database.TableDefs) {
        $name = [string]$table.Name
        if ($name -like 'MSys*' -or $name -like '~*') { continue }
        $names.Add($name)
    }
    return $names.ToArray()
}

function Get-MtkmAceIndexCount {
    <#
    .SYNOPSIS
        Counts the indexes present across all user tables.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Database)

    $count = 0
    foreach ($table in $Database.TableDefs) {
        $name = [string]$table.Name
        if ($name -like 'MSys*' -or $name -like '~*') { continue }
        foreach ($index in $table.Indexes) { $count++ }
    }
    return $count
}

function Get-MtkmAceQueryNames {
    <#
    .SYNOPSIS
        Returns the saved QueryDef names in a DAO database.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Database)

    $names = New-Object System.Collections.Generic.List[string]
    foreach ($query in $Database.QueryDefs) { $names.Add([string]$query.Name) }
    return $names.ToArray()
}

function Add-MtkmAceRelation {
    <#
    .SYNOPSIS
        Creates one DAO relation from a declarative definition.

    .DESCRIPTION
        DAO CreateRelation(Name, Table, ForeignTable, Attributes) takes the
        PRIMARY table first. The definition file names both sides from the
        reader's point of view (Table = the many side holding the foreign key,
        ForeignTable = the referenced one side), so the mapping is inverted here
        exactly once.

        Identical semantics to the COM path in Build-Relationships.ps1: the same
        17 relations, the same enforced referential integrity, no cascading
        delete or update (BR-33).
    #>
    [CmdletBinding()]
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

function New-MtkmAceQueryDef {
    <#
    .SYNOPSIS
        Creates (or replaces) one saved QueryDef from Access SQL text.

    .DESCRIPTION
        DAO stores the SQL text and validates it against the same parser Access
        uses, which is what makes ACE mode a real check of the query catalogue
        and not a text copy. An existing QueryDef of the same name is deleted
        first so the build is idempotent and a renamed query cannot leave a
        stale definition behind.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Database,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$Sql
    )

    $existing = $null
    try { $existing = $Database.QueryDefs($Name) } catch { $existing = $null }
    if ($existing) {
        $Database.QueryDefs.Delete($Name)
    }

    $queryDef = $Database.CreateQueryDef($Name, $Sql)
    $queryDef.Close()
}
