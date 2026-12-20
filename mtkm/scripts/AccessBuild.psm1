#requires -Version 5.1
<#
    AccessBuild.psm1
    Helper functions to build ACCDB files through Access COM and DAO.
#>

function New-AccessDatabase {
    param(
        [Parameter(Mandatory = $true)][object]$Access,
        [Parameter(Mandatory = $true)][string]$Path
    )
    if (Test-Path $Path) { Remove-Item $Path -Force }
    $Access.NewCurrentDatabase($Path)
    return $Access.CurrentDb()
}

function Add-AccessTable {
    param(
        [Parameter(Mandatory = $true)][object]$Database,
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][array]$Columns
    )
    $table = $Database.CreateTableDef($Name)
    foreach ($column in $Columns) {
        $type = $column.Type
        $size = if ($column.Size) { $column.Size } else { 0 }
        $field = $table.CreateField($column.Name, $type, $size)
        if ($column.AutoIncrement) { $field.Attributes = 16 }
        if ($column.Required) { $field.Required = $true }
        if ($column.DefaultValue -ne $null) { $field.DefaultValue = $column.DefaultValue }
        if ($column.ValidationRule) {
            $field.ValidationRule = $column.ValidationRule
            $field.ValidationText = $column.ValidationText
        }
        $table.Fields.Append($field)
    }
    $Database.TableDefs.Append($table)

    if ($Columns | Where-Object { $_.PrimaryKey }) {
        $index = $table.CreateIndex("PrimaryKey")
        $index.Primary = $true
        $index.Unique = $true
        foreach ($column in ($Columns | Where-Object { $_.PrimaryKey })) {
            $index.Fields.Append($index.CreateField($column.Name))
        }
        $table.Indexes.Append($index)
    }

    foreach ($column in ($Columns | Where-Object { $_.Unique })) {
        $index = $table.CreateIndex("UQ_$($Name)_$($column.Name)")
        $index.Unique = $true
        $index.Fields.Append($index.CreateField($column.Name))
        $table.Indexes.Append($index)
    }
    return $table
}

function Add-AccessIndex {
    param(
        [Parameter(Mandatory = $true)][object]$Database,
        [Parameter(Mandatory = $true)][string]$Table,
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][string[]]$Fields,
        [switch]$Unique
    )
    $uniqueClause = if ($Unique) { " UNIQUE" } else { "" }
    $columnList = ($Fields | ForEach-Object { "[$_]" }) -join ", "
    $Database.Execute("CREATE$uniqueClause INDEX [$Name] ON [$Table] ($columnList)")
}

function Add-AccessRelation {
    param(
        [Parameter(Mandatory = $true)][object]$Database,
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][string]$ParentTable,
        [Parameter(Mandatory = $true)][string]$ChildTable,
        [Parameter(Mandatory = $true)][string]$ParentField,
        [Parameter(Mandatory = $true)][string]$ChildField,
        [switch]$CascadeUpdate,
        [switch]$CascadeDelete
    )
    $attributes = 0
    if ($CascadeUpdate) { $attributes = $attributes -bor 256 }
    if ($CascadeDelete) { $attributes = $attributes -bor 4096 }
    $relation = $Database.CreateRelation($Name, $ParentTable, $ChildTable, $attributes)
    $field = $relation.CreateField($ParentField)
    $field.ForeignName = $ChildField
    $relation.Fields.Append($field)
    $Database.Relations.Append($relation)
}

function Add-LinkedTable {
    param(
        [Parameter(Mandatory = $true)][object]$Database,
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][string]$BackendPath
    )
    $existing = $Database.TableDefs | Where-Object { $_.Name -eq $Name } | Select-Object -First 1
    if ($existing) { $Database.TableDefs.Delete($Name) }
    $table = $Database.CreateTableDef($Name)
    $table.Connect = ";DATABASE=$BackendPath"
    $table.SourceTableName = $Name
    $Database.TableDefs.Append($table)
}

function Add-AccessQuery {
    param(
        [Parameter(Mandatory = $true)][object]$Database,
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][string]$Sql
    )
    $existing = $Database.QueryDefs | Where-Object { $_.Name -eq $Name } | Select-Object -First 1
    if ($existing) { $Database.QueryDefs.Delete($Name) }
    $Database.CreateQueryDef($Name, $Sql) | Out-Null
}
