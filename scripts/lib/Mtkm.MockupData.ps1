<#
.SYNOPSIS
    Reads the built database for the screen renderings, so every row drawn is a real row.

.DESCRIPTION
    A rendering of a screen is worth little if its rows are invented: the reader cannot tell whether
    the query works, whether the columns line up, or whether the screen would be empty in practice.
    Everything here therefore comes from the ACCDB that Build-All.ps1 produced - the same saved
    QueryDefs the forms call, executed through DAO with the filter parameters bound.

    The queries are parameterised. Each declares its own parameter names, so a screen must not
    hard-code them: Get-MtkmMockupRows binds a neutral value to every parameter, then overwrites the
    ones the caller named. A caller that names nothing gets the neutral result, which is what a
    freshly opened screen shows.
#>

Set-StrictMode -Version Latest

function Connect-MtkmMockupDatabase {
    <#
    .SYNOPSIS
        Opens the database and returns the session Close-MtkmAceSession releases.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        throw ("Database not found: {0}" -f $Path)
    }

    $session = New-MtkmAceSession
    try {
        Open-MtkmAceDatabase -Session $session -Path $Path | Out-Null
    } catch {
        Close-MtkmAceSession -Session $session
        throw
    }
    return $session
}

function Get-MtkmMockupQueryParameterNames {
    <#
    .SYNOPSIS
        Lists the parameters a saved query declares, without the brackets ACE adds.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Session,
        [Parameter(Mandatory)][string]$Query
    )

    $names = @()
    $queryDef = $Session.Database.QueryDefs.Item($Query)
    foreach ($parameter in $queryDef.Parameters) {
        $names += ([string]$parameter.Name).Trim('[', ']')
    }
    return $names
}

function Get-MtkmMockupRows {
    <#
    .SYNOPSIS
        Runs a saved query and returns its rows as objects, one property per column.

    .PARAMETER Values
        Filter values keyed by parameter name, matched case-insensitively and without the brackets,
        so 'DocumentID' also matches the parameter ACE reports as '[DocumentID]'.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Session,
        [Parameter(Mandatory)][string]$Query,
        [hashtable]$Values,
        [int]$MaxRows = 200
    )

    $queryDef = $Session.Database.QueryDefs.Item($Query)

    # Neutral first: an unbound parameter makes DAO raise an input prompt, which would block the run.
    Set-MtkmNeutralParameters -QueryDef $queryDef

    if ($Values -and $Values.Count -gt 0) {
        foreach ($parameter in $queryDef.Parameters) {
            $name = ([string]$parameter.Name).Trim('[', ']')
            if (-not $Values.ContainsKey($name)) { continue }
            $match = $Values[$name]

            # The value has to already be the type the parameter declares, or DAO rejects it.
            switch ([int]$parameter.Type) {
                1  { $parameter.Value = [bool]$match }
                2  { $parameter.Value = [byte]$match }
                3  { $parameter.Value = [int16]$match }
                4  { $parameter.Value = [int32]$match }
                5  { $parameter.Value = [decimal]$match }
                6  { $parameter.Value = [single]$match }
                7  { $parameter.Value = [double]$match }
                8  { $parameter.Value = [datetime]$match }
                10 { $parameter.Value = [string]$match }
                12 { $parameter.Value = [string]$match }
                default { $parameter.Value = $match }
            }
        }
    }

    $rows = New-Object System.Collections.Generic.List[object]
    $recordset = $queryDef.OpenRecordset(4, 4)
    try {
        while (-not $recordset.EOF -and $rows.Count -lt $MaxRows) {
            $row = [ordered]@{}
            foreach ($field in $recordset.Fields) {
                $row[$field.Name] = $field.Value
            }
            $rows.Add([pscustomobject]$row)
            $recordset.MoveNext()
        }
    } finally {
        $recordset.Close()
    }

    return $rows.ToArray()
}

function Get-MtkmMockupRowCount {
    <#
    .SYNOPSIS
        Counts the rows a saved query returns, without materialising them.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Session,
        [Parameter(Mandatory)][string]$Query
    )

    $queryDef = $Session.Database.QueryDefs.Item($Query)
    Set-MtkmNeutralParameters -QueryDef $queryDef
    $recordset = $queryDef.OpenRecordset(4, 4)
    try {
        $count = 0
        while (-not $recordset.EOF) { $count++; $recordset.MoveNext() }
        return $count
    } finally {
        $recordset.Close()
    }
}
