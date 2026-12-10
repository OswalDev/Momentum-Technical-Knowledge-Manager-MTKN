<#
.SYNOPSIS
    Post-build verification of a produced MTKM database.

.DESCRIPTION
    Test-Application.ps1 exercises the built application through the Access
    automation object model, so it cannot run where only the ACE engine is
    present. This library covers the part of that verification that does not
    need Access at all: the database itself.

    It answers four questions, each of which the build must be able to answer
    without a human looking at the screen:

      * Is every object present, in the quantity the source declares?
      * Does every table hold exactly the number of rows the seed set declares?
      * Do the business invariants the schema is supposed to enforce actually
        hold in the assembled file?
      * Does every saved QueryDef execute against the data, with its parameters
        bound, rather than merely parse?

    The last point is the one that matters most. A QueryDef can be created
    successfully and still be unusable: ACE validates the text when the query is
    stored but defers some semantic checks - a missing datasource, a VBA-only
    function, a compound join predicate - until the query is opened. Checking
    only creation therefore proves nothing about whether the screens will work.

.NOTES
    Dot-sourced by scripts/lib/Mtkm.Common.ps1. Requires an open DAO Database.
#>

# ============================================================================
# Check recording
# ============================================================================

function Add-MtkmCheck {
    <#
    .SYNOPSIS
        Appends one check outcome to a running list and echoes it to the console.

    .PARAMETER Checks
        List the caller threads through every verification function.

    .PARAMETER Name
        What was verified, phrased so a failure reads as a statement of fact.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Checks,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][bool]$Pass,
        [string]$Detail = ''
    )

    $Checks.Add([pscustomobject]@{
        Check  = $Name
        Pass   = $Pass
        Detail = $Detail
    })

    $mark = if ($Pass) { 'PASS' } else { 'FAIL' }
    Write-Host ("  {0}  {1} {2}" -f $mark, $Name, $Detail)
}

# ============================================================================
# Expected volumes
# ============================================================================

function Get-MtkmExpectedVolumes {
    <#
    .SYNOPSIS
        Computes the row count every seeded table must hold, from the seed files.

    .DESCRIPTION
        The expectation is derived from the seed data rather than from a list of
        numbers somebody has to remember to update. If the seed set grows, the
        verification follows automatically; if the loader drops rows, the
        comparison fails.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SeedDirectory
    )

    $reference = Import-PowerShellDataFile -LiteralPath (Join-Path $SeedDirectory '010-reference.psd1')
    $documents = Import-PowerShellDataFile -LiteralPath (Join-Path $SeedDirectory '020-documents.psd1')
    $procedures = Import-PowerShellDataFile -LiteralPath (Join-Path $SeedDirectory '030-procedures.psd1')
    $cases = Import-PowerShellDataFile -LiteralPath (Join-Path $SeedDirectory '040-cases.psd1')

    $versionCount = 0
    foreach ($document in @($documents.Documents)) { $versionCount += @($document.Versions).Count }

    $stepCount = 0
    $deviceLinkCount = 0
    foreach ($procedure in @($procedures.Procedures)) {
        $stepCount += @($procedure.Steps).Count
        $deviceLinkCount += @($procedure.Devices).Count
    }

    return [ordered]@{
        tblCategories       = @($reference.Categories).Count
        tblTechnicians      = @($reference.Technicians).Count
        tblDevices          = @($reference.Devices).Count
        tblDocuments        = @($documents.Documents).Count
        tblDocumentVersions = $versionCount
        tblProcedures       = @($procedures.Procedures).Count
        tblProcedureSteps   = $stepCount
        tblProcedureDevices = $deviceLinkCount
        tblReferenceCases   = @($cases.Cases).Count
        tblCaseProcedures   = @($cases.Associations).Count
    }
}

# ============================================================================
# Verification stages
# ============================================================================

function Test-MtkmDatabaseInventory {
    <#
    .SYNOPSIS
        Verifies the object counts the source declares are the ones present.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Database,
        [Parameter(Mandatory)][object]$Checks,
        [Parameter(Mandatory)][int]$ExpectedTables,
        [Parameter(Mandatory)][int]$ExpectedQueries,
        [Parameter(Mandatory)][int]$ExpectedRelations
    )

    Write-Host ''
    Write-Host '=== Object inventory ==='

    $tableCount = @(Get-MtkmAceTableNames -Database $Database).Count
    Add-MtkmCheck -Checks $Checks -Name ("tables ({0} declared)" -f $ExpectedTables) `
        -Pass ($tableCount -eq $ExpectedTables) -Detail ("({0})" -f $tableCount)

    $queryCount = @(Get-MtkmAceQueryNames -Database $Database).Count
    Add-MtkmCheck -Checks $Checks -Name ("QueryDefs ({0} declared)" -f $ExpectedQueries) `
        -Pass ($queryCount -eq $ExpectedQueries) -Detail ("({0})" -f $queryCount)

    $relationCount = 0
    foreach ($relation in $Database.Relations) {
        if ($relation.Name -notlike 'MSys*') { $relationCount++ }
    }
    Add-MtkmCheck -Checks $Checks -Name ("relations ({0} declared)" -f $ExpectedRelations) `
        -Pass ($relationCount -eq $ExpectedRelations) -Detail ("({0})" -f $relationCount)

    $indexCount = Get-MtkmAceIndexCount -Database $Database
    Add-MtkmCheck -Checks $Checks -Name 'indexes present' -Pass ($indexCount -gt 0) -Detail ("({0})" -f $indexCount)
}

function Test-MtkmDatabaseVolumes {
    <#
    .SYNOPSIS
        Compares each seeded table's row count with the seed set's declaration.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Database,
        [Parameter(Mandatory)][object]$Checks,
        [Parameter(Mandatory)][System.Collections.Specialized.OrderedDictionary]$Expected
    )

    Write-Host ''
    Write-Host '=== Row counts ==='

    foreach ($table in $Expected.Keys) {
        $recordset = $Database.OpenRecordset(("SELECT Count(*) AS Total FROM [{0}]" -f $table), 4)
        try { $actual = [int]$recordset.Fields('Total').Value } finally { $recordset.Close() }

        Add-MtkmCheck -Checks $Checks -Name ("rows in {0}" -f $table) `
            -Pass ($actual -eq $Expected[$table]) `
            -Detail ("({0} of {1})" -f $actual, $Expected[$table])
    }
}

function Test-MtkmDatabaseInvariants {
    <#
    .SYNOPSIS
        Verifies the rules that must hold in the assembled file, not just in code.

    .DESCRIPTION
        BR-10  At most one version per document may be flagged current-published.
        BR-31  Referential integrity is enforced by the engine, proven by having
               it reject an orphan row.
        BR-33  No relation cascades a delete, proven by having the engine refuse
               to remove a referenced parent.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Database,
        [Parameter(Mandatory)][object]$Checks
    )

    Write-Host ''
    Write-Host '=== Invariants ==='

    $duplicateSql = @'
SELECT Count(*) AS Total FROM (
    SELECT d.DocumentID
      FROM tblDocuments AS d
           INNER JOIN tblDocumentVersions AS v
                   ON d.DocumentID = v.DocumentID
     WHERE v.IsCurrentPublished = True
     GROUP BY d.DocumentID
    HAVING Count(*) > 1
) AS duplicated
'@
    $recordset = $Database.OpenRecordset($duplicateSql, 4)
    try { $violations = [int]$recordset.Fields('Total').Value } finally { $recordset.Close() }
    Add-MtkmCheck -Checks $Checks -Name 'BR-10 one published version per document' `
        -Pass ($violations -eq 0) -Detail ("({0} violations)" -f $violations)

    # The engine must reject a document pointing at a category that cannot exist.
    $orphanRejected = $false
    try {
        $Database.Execute(
            "INSERT INTO tblDocuments (DocumentCode, DocumentTitle, CategoryID, DocumentType, AuthorID, CreatedAt, IsArchived) VALUES ('ZZZ-ORPHAN', 'orphan probe', 2147483000, 'Reference', 2147483000, Now(), False)",
            128)
    } catch {
        $orphanRejected = $true
    }
    Add-MtkmCheck -Checks $Checks -Name 'BR-31 referential integrity rejects an orphan' -Pass $orphanRejected

    # BR-33 forbids cascade: a referenced category must not be deletable.
    $deleteRejected = $false
    try {
        $Database.Execute("DELETE FROM tblCategories WHERE CategoryID = 1", 128)
    } catch {
        $deleteRejected = $true
    }
    Add-MtkmCheck -Checks $Checks -Name 'BR-33 a referenced row cannot be deleted' -Pass $deleteRejected
}

function Test-MtkmDatabaseDashboard {
    <#
    .SYNOPSIS
        Opens the dashboard counter query and checks its shape.

    .DESCRIPTION
        The dashboard is the first screen anybody sees, so it is verified by name
        rather than only as one of the catalogue. Nine indicators is the contract
        frmDashboard binds to.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Database,
        [Parameter(Mandatory)][object]$Checks
    )

    Write-Host ''
    Write-Host '=== Dashboard ==='

    $recordset = $Database.QueryDefs('qryDashboardCounters').OpenRecordset(4)
    try {
        $hasRow = -not $recordset.EOF
        $fieldCount = $recordset.Fields.Count
        if ($hasRow) {
            $pairs = @()
            foreach ($field in $recordset.Fields) { $pairs += ($field.Name + '=' + [string]$field.Value) }
            Write-Host ('  ' + ($pairs -join '  '))
        }
    } finally {
        $recordset.Close()
    }

    Add-MtkmCheck -Checks $Checks -Name 'qryDashboardCounters returns one row' -Pass $hasRow
    Add-MtkmCheck -Checks $Checks -Name 'qryDashboardCounters yields nine indicators' `
        -Pass ($fieldCount -eq 9) -Detail ("({0})" -f $fieldCount)
}

function Set-MtkmNeutralParameters {
    <#
    .SYNOPSIS
        Binds a value that disables each filter, so the query can be opened.

    .DESCRIPTION
        Every filter in this catalogue is written so that a neutral value turns
        it off: 0 for identifiers, '' for text, True for the include-inactive
        flags. Binding them is what allows the verification to actually run a
        parameterised query. Left unbound, DAO raises a parameter prompt, which
        both blocks a non-interactive check and hides whether the query works.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$QueryDef)

    foreach ($parameter in $QueryDef.Parameters) {
        switch ([int]$parameter.Type) {
            1  { $parameter.Value = $true }                     # dbBoolean
            2  { $parameter.Value = 0 }                         # dbByte
            3  { $parameter.Value = 0 }                         # dbInteger
            4  { $parameter.Value = 0 }                         # dbLong
            5  { $parameter.Value = 0 }                         # dbCurrency
            6  { $parameter.Value = 0 }                         # dbSingle
            7  { $parameter.Value = 0 }                         # dbDouble
            8  { $parameter.Value = (Get-Date).AddYears(-10) }  # dbDate
            10 { $parameter.Value = '' }                        # dbText
            12 { $parameter.Value = '' }                        # dbMemo
            default { $parameter.Value = $null }
        }
    }
}

function Set-MtkmParameterValues {
    <#
    .SYNOPSIS
        Binds an explicit value to each parameter named in a lookup table.

    .DESCRIPTION
        Two details of this engine make the obvious implementation fail.

        1. The value must be assigned through the loop variable of a foreach over
           QueryDef.Parameters, inside a function that receives the QueryDef as
           a parameter. Reaching the same parameter through Parameters.Item(),
           or doing the put inline in the caller, raises "Unable to cast object
           of type 'System.Int32' to type 'System.String'" — the property is
           exposed as a string on that binding path.

        2. The assigned value must be the .NET type the parameter declares.
           Passing an Int32 to a dbLong or a Boolean to a dbYesNo is rejected on
           the same path, which is why the values are coerced per parameter type
           rather than assigned raw.

        ACE reports the name as "[SearchText]" - the brackets are part of the
        Name property - so the name is trimmed to match the caller's table.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$QueryDef,
        [Parameter(Mandatory)][hashtable]$Values
    )

    foreach ($parameter in $QueryDef.Parameters) {
        $key = ([string]$parameter.Name).Trim('[', ']')
        if (-not $Values.ContainsKey($key)) { continue }

        $value = $Values[$key]
        switch ([int]$parameter.Type) {
            1  { $parameter.Value = [bool]$value }       # dbBoolean
            3  { $parameter.Value = [int]$value }        # dbInteger
            4  { $parameter.Value = [int]$value }        # dbLong
            8  { $parameter.Value = [datetime]$value }   # dbDate
            10 { $parameter.Value = [string]$value }     # dbText
            12 { $parameter.Value = [string]$value }     # dbMemo
            default { $parameter.Value = $value }
        }
    }
}

function Test-MtkmDatabaseQueries {
    <#
    .SYNOPSIS
        Executes every saved QueryDef with neutral parameters bound.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Database,
        [Parameter(Mandatory)][object]$Checks
    )

    Write-Host ''
    Write-Host '=== Every saved QueryDef executes ==='

    $names = @(Get-MtkmAceQueryNames -Database $Database)
    $failures = New-Object System.Collections.Generic.List[string]
    $executed = 0

    foreach ($name in $names) {
        if ($name -like 'MSys*') { continue }
        try {
            $queryDef = $Database.QueryDefs($name)
            if ($queryDef.Parameters.Count -gt 0) { Set-MtkmNeutralParameters -QueryDef $queryDef }

            $recordset = $queryDef.OpenRecordset(4)
            try { $null = $recordset.Fields.Count } finally { $recordset.Close() }
            $executed++
        } catch {
            $failures.Add(("{0} :: {1}" -f $name, $_.Exception.Message))
        }
    }

    Write-Host ("  executed: {0} of {1}" -f $executed, $names.Count)
    Add-MtkmCheck -Checks $Checks -Name 'every saved QueryDef executes' `
        -Pass ($failures.Count -eq 0) -Detail ("({0} failed)" -f $failures.Count)

    foreach ($failure in $failures) { Write-Host ('    FAILED: ' + $failure) }
}
function Test-MtkmDatabaseFilters {
    <#
    .SYNOPSIS
        Proves that the list queries return rows when their filters are neutral.

    .DESCRIPTION
        Opening a QueryDef is not the same as it working. A filter written as
        "[P] = ''" looks correct, opens without error, and returns nothing at
        all, because a text parameter bound to an empty string arrives at the
        engine as Null and "Null = ''" is never true. Every list screen in the
        application would silently show an empty grid.

        That defect shipped once. The execution check above did not catch it: the
        query parsed, opened and produced an empty recordset, which is a
        perfectly valid recordset. This check therefore asserts a row count, not
        just an open, on the queries whose neutral filters must return everything.

        The bindings are explicit rather than derived from parameter types. A
        blind neutral binder would set [ResultKind] to '', and
        qryKnowledgeBaseSearch compares it against 'All', 'Document' and
        'Procedure' — '' matches none of them, so the query would return nothing
        for a second, unrelated reason and the check would pass for the wrong
        reason.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Database,
        [Parameter(Mandatory)][object]$Checks
    )

    Write-Host ''
    Write-Host '=== Neutral filters return rows ==='

    $expectations = @(
        @{
            Query = 'qryDocumentsList'
            What  = 'document register'
            Bind  = @{ SearchText = ''; CategoryID = 0; StatusFilter = ''; IncludeArchived = $false }
        },
        @{
            Query = 'qryProceduresList'
            What  = 'SOP register'
            Bind  = @{ SearchText = ''; CategoryID = 0; StatusFilter = ''; IncludeInactive = $false }
        },
        @{
            Query = 'qryReferenceCasesList'
            What  = 'case register'
            Bind  = @{ SearchText = ''; StatusFilter = ''; PriorityFilter = ''; CategoryID = 0
                       IncludeArchived = $false; LinkedOnly = $false }
        },
        @{
            Query = 'qryKnowledgeBaseSearch'
            What  = 'knowledge base'
            Bind  = @{ SearchText = ''; CategoryID = 0; ResultKind = 'All'; ServiceText = ''
                       ProtocolText = ''; Manufacturer = ''; ModelName = '' }
        },
        @{
            Query = 'qryLookupModels'
            What  = 'device model combo'
            Bind  = @{ Manufacturer = '' }
        }
    )

    foreach ($expectation in $expectations) {
        $rows = 0
        $failure = ''
        try {
            $queryDef = $Database.QueryDefs($expectation.Query)

            Set-MtkmParameterValues -QueryDef $queryDef -Values $expectation.Bind

            $recordset = $queryDef.OpenRecordset(4)
            try {
                while (-not $recordset.EOF) { $rows++; $recordset.MoveNext() }
            } finally {
                $recordset.Close()
            }
        } catch {
            $failure = $_.Exception.Message
        }

        $pass = ($failure -eq '') -and ($rows -gt 0)
        $detail = if ($failure -ne '') { "ERROR: $failure" } else { "($rows row(s))" }
        Add-MtkmCheck -Checks $Checks -Name ("{0} returns rows with neutral filters" -f $expectation.What) `
            -Pass $pass -Detail $detail
    }
}
