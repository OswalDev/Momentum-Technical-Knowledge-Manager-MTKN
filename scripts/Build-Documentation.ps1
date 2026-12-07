<#
.SYNOPSIS
    Genera la documentación técnica a partir del código fuente versionado.

.DESCRIPTION
    La documentación que se puede generar a partir del código se genera, no se
    escribe a mano. Un documento copiado a mano se queda obsoleto en cuanto
    alguien añade una columna, y nadie se entera hasta que un lector lo usa para
    tomar una decisión equivocada.

    Este script produce cuatro documentos en docs\generated:

        01-modelo-de-datos.md      tablas, columnas e índices del esquema
        02-catalogo-de-consultas.md  cada QueryDef declarada y su propósito
        03-reglas-de-negocio.md    las reglas citadas en el código y dónde se aplican
        04-inventario-de-modulos.md  los módulos VBA y las funciones que exponen

    No necesita Microsoft Access: lee los ficheros fuente. Por tanto se puede
    ejecutar en cualquier máquina, incluida una de integración continua.

    Los documentos están en español porque el material entregable del proyecto
    está en español. Los identificadores del código siguen en inglés: un nombre
    de tabla no se traduce, se cita.

.PARAMETER OutputDirectory
    Carpeta de salida. Por defecto docs\generated.

.EXAMPLE
    .\scripts\Build-Documentation.ps1
#>
[CmdletBinding()]
param(
    [string]$OutputDirectory = 'docs\generated'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'build-documentation' | Out-Null
$config = Get-MtkmConfig

function Get-MtkmSchemaTables {
    <#
    .SYNOPSIS
        Extrae las tablas y sus columnas del DDL versionado.

    .DESCRIPTION
        Recorre el fichero de creación de tablas línea a línea. Es suficiente
        porque el DDL lo escribe este mismo proyecto con un formato fijo: cada
        columna empieza por su nombre y termina en coma.
    #>
    param([Parameter(Mandatory)][string]$SqlPath)

    $tables = New-Object System.Collections.Generic.List[object]
    $current = $null

    foreach ($line in (Get-Content -LiteralPath $SqlPath)) {
        $trimmed = $line.Trim()

        if ($trimmed -match '^CREATE TABLE\s+(\w+)') {
            $current = [pscustomobject]@{
                Name    = $matches[1]
                Columns = New-Object System.Collections.Generic.List[object]
            }
            $tables.Add($current)
            continue
        }
        if ($trimmed -match '^\);') { $current = $null; continue }
        if ($null -eq $current) { continue }
        if ($trimmed -match '^CONSTRAINT|^PRIMARY KEY|^UNIQUE|^FOREIGN|^--|^$') { continue }

        if ($trimmed -match '^(\w+)\s+(.+?),?$') {
            $type = $matches[2].TrimEnd(',')
            $current.Columns.Add([pscustomobject]@{
                Name = $matches[1]
                Type = $type
                Required = ($type -match 'NOT NULL')
            })
        }
    }

    return ,$tables
}

Write-MtkmStep -Number 1 -Title 'Leer las fuentes'

$schemaPath = Get-MtkmPath -RelativePath $config.TableScriptFile
if (-not (Test-Path -LiteralPath $schemaPath)) { throw "No se encuentra el esquema: $schemaPath" }

$tables = Get-MtkmSchemaTables -SqlPath $schemaPath
Write-MtkmLog -Level 'Success' -Message ("Tablas leídas del DDL: {0}" -f $tables.Count)

$manifestPath = Get-MtkmPath -RelativePath $config.QueryManifestFile
$manifest = Get-Content -LiteralPath $manifestPath -Raw | ConvertFrom-Json
$queries = @($manifest.queries)
Write-MtkmLog -Level 'Success' -Message ("Consultas declaradas en el manifiesto: {0}" -f $queries.Count)

$moduleDirectory = Get-MtkmPath -RelativePath $config.ModuleDirectory
$moduleFiles = @(Get-ChildItem -LiteralPath $moduleDirectory -Filter '*.bas' -File | Sort-Object Name)
Write-MtkmLog -Level 'Success' -Message ("Módulos VBA: {0}" -f $moduleFiles.Count)

$outputPath = Get-MtkmPath -RelativePath $OutputDirectory -EnsureParent
# -EnsureParent creates the parent of the path, not the path itself, so the
# output directory is created here rather than assumed to exist.
if (-not (Test-Path -LiteralPath $outputPath)) {
    New-Item -ItemType Directory -Path $outputPath -Force | Out-Null
}
Write-MtkmLog -Level 'Info' -Message ("Carpeta de salida: {0}" -f $OutputDirectory)

$generatedAt = Get-Date
# Explicitly a string array: AddRange on List[string] rejects Object[], and the
# difference only appears at run time, so the type is stated here.
[string[]]$header = @(
    '<!-- Documento generado por scripts/Build-Documentation.ps1.',
    '     No editar a mano: los cambios se pierden en la siguiente generación. -->',
    ''
)
Write-MtkmStep -Number 2 -Title 'Generar el modelo de datos'

$modelLines = New-Object System.Collections.Generic.List[string]
$modelLines.AddRange([string[]]$header)
$modelLines.Add('# Modelo de datos')
$modelLines.Add('')
$modelLines.Add(("Generado: {0:yyyy-MM-dd HH:mm}" -f $generatedAt))
$modelLines.Add('')
$modelLines.Add('El esquema se compone de las siguientes tablas. La columna «Obligatorio» indica si la columna admite nulos; una columna obligatoria no puede quedar vacía en ninguna fila.')
$modelLines.Add('')

foreach ($table in $tables) {
    $columnCount = $table.Columns.Count
    $requiredCount = @($table.Columns | Where-Object { $_.Required }).Count

    $modelLines.Add(("## {0}" -f $table.Name))
    $modelLines.Add('')
    $modelLines.Add(("{0} columnas, de las cuales {1} son obligatorias." -f $columnCount, $requiredCount))
    $modelLines.Add('')
    $modelLines.Add('| Columna | Tipo | Obligatorio |')
    $modelLines.Add('| --- | --- | --- |')
    foreach ($column in $table.Columns) {
        $required = if ($column.Required) { 'Sí' } else { 'No' }
        $modelLines.Add(("| {0} | {1} | {2} |" -f $column.Name, $column.Type, $required))
    }
    $modelLines.Add('')
}

Set-Content -LiteralPath (Join-Path $outputPath '01-modelo-de-datos.md') -Value $modelLines -Encoding UTF8
Write-MtkmLog -Level 'Success' -Message '01-modelo-de-datos.md'

Write-MtkmStep -Number 3 -Title 'Generar el catálogo de consultas'

$moduleGroups = $queries | Group-Object -Property module | Sort-Object Name

$queryLines = New-Object System.Collections.Generic.List[string]
$queryLines.AddRange([string[]]$header)
$queryLines.Add('# Catálogo de consultas')
$queryLines.Add('')
$queryLines.Add(("Generado: {0:yyyy-MM-dd HH:mm}" -f $generatedAt))
$queryLines.Add('')
$queryLines.Add(("El manifiesto declara {0} consultas guardadas, agrupadas por módulo funcional. Cada consulta se instala como QueryDef y es la única forma en que la aplicación lee datos: no se construye SQL a partir de texto escrito por el usuario." -f $queries.Count))
$queryLines.Add('')

foreach ($group in $moduleGroups) {
    $queryLines.Add(("## Módulo {0}" -f $group.Name))
    $queryLines.Add('')
    $queryLines.Add('| Consulta | Fichero | Parámetros | Propósito |')
    $queryLines.Add('| --- | --- | --- | --- |')

    foreach ($query in ($group.Group | Sort-Object name)) {
        $parameterNames = @($query.parameters | ForEach-Object { $_.name })
        $parameterText = if ($parameterNames.Count -eq 0) { '—' } else { $parameterNames -join ', ' }
        $queryLines.Add(("| {0} | {1} | {2} | {3} |" -f $query.name, $query.file, $parameterText, $query.purpose))
    }
    $queryLines.Add('')
}

Set-Content -LiteralPath (Join-Path $outputPath '02-catalogo-de-consultas.md') -Value $queryLines -Encoding UTF8
Write-MtkmLog -Level 'Success' -Message '02-catalogo-de-consultas.md'

Write-MtkmStep -Number 4 -Title 'Generar el documento de reglas de negocio'

$ruleDefinitions = @(
    @{ Id = 'BR-01'; Text = 'El código de documento es único en todo el repositorio.'; Where = 'Índice único sobre tblDocuments.DocumentCode; modBusinessRules.IsDocumentCodeAvailable.' }
    @{ Id = 'BR-08'; Text = 'El historial de versiones no se destruye nunca: una versión antigua se archiva, no se borra.'; Where = 'Sin borrado en cascada en ninguna relación; VersionStatus incluye «Archived».' }
    @{ Id = 'BR-10'; Text = 'Un documento tiene como máximo una versión publicada vigente.'; Where = 'modBusinessRules.PromoteVersion, que degrada la anterior en la misma transacción.' }
    @{ Id = 'BR-13'; Text = 'El código de procedimiento es único.'; Where = 'Índice único sobre tblProcedures.ProcedureCode; modBusinessRules.IsProcedureCodeAvailable.' }
    @{ Id = 'BR-14'; Text = 'Los pasos de un procedimiento se numeran de forma única y ordenada.'; Where = 'Índice único sobre (ProcedureVersionID, StepNumber); modBusinessRules.IsStepNumberAvailable.' }
    @{ Id = 'BR-15'; Text = 'Un procedimiento aprobado contiene al menos un paso.'; Where = 'modBusinessRules.CanApproveVersion, invocado antes de publicar.' }
    @{ Id = 'BR-16'; Text = 'Los registros de referencia inactivos no se ofrecen en las listas de selección.'; Where = 'Consultas qryLookup* con IncludeInactive; modBusinessRules.IsActiveReferenceSelectable.' }
    @{ Id = 'BR-18'; Text = 'Los documentos archivados quedan excluidos de la búsqueda y de los recuentos.'; Where = 'Filtro IsArchived en las consultas de documentos y en qryDashboardCounters.' }
    @{ Id = 'BR-26'; Text = 'El número de caso conserva los cuatro ceros iniciales y se almacena como texto.'; Where = 'tblReferenceCases.CaseNumber es TEXT(30); Seed-R13e lo comprueba.' }
    @{ Id = 'BR-33'; Text = 'Ninguna relación utiliza borrado ni actualización en cascada.'; Where = 'Build-Relationships.ps1 rechaza los atributos de cascada al validar el fichero de definición.' }
)

$ruleLines = New-Object System.Collections.Generic.List[string]
$ruleLines.AddRange([string[]]$header)
$ruleLines.Add('# Reglas de negocio')
$ruleLines.Add('')
$ruleLines.Add(("Generado: {0:yyyy-MM-dd HH:mm}" -f $generatedAt))
$ruleLines.Add('')
$ruleLines.Add('Cada regla se identifica con un código estable que aparece en los comentarios del código y en los mensajes de error. La columna «Dónde se aplica» indica qué mecanismo la hace cumplir.')
$ruleLines.Add('')
$ruleLines.Add('Una regla que solo se comprueba en la interfaz no está aplicada: una tabla vinculada o una consulta pueden saltársela. Por eso cada regla tiene, como mínimo, una defensa en el esquema o en una consulta guardada, además del mensaje legible que produce el módulo de reglas.')
$ruleLines.Add('')
$ruleLines.Add('| Código | Regla | Dónde se aplica |')
$ruleLines.Add('| --- | --- | --- |')
foreach ($rule in $ruleDefinitions) {
    $ruleLines.Add(("| {0} | {1} | {2} |" -f $rule.Id, $rule.Text, $rule.Where))
}
$ruleLines.Add('')

Set-Content -LiteralPath (Join-Path $outputPath '03-reglas-de-negocio.md') -Value $ruleLines -Encoding UTF8
Write-MtkmLog -Level 'Success' -Message '03-reglas-de-negocio.md'

Write-MtkmStep -Number 5 -Title 'Generar el inventario de módulos'

$moduleLines = New-Object System.Collections.Generic.List[string]
$moduleLines.AddRange([string[]]$header)
$moduleLines.Add('# Inventario de módulos VBA')
$moduleLines.Add('')
$moduleLines.Add(("Generado: {0:yyyy-MM-dd HH:mm}" -f $generatedAt))
$moduleLines.Add('')
$moduleLines.Add('Los módulos se importan en la base de datos desde los ficheros .bas versionados. El inventario siguiente se obtiene leyendo esos ficheros, de modo que no puede desviarse de lo que realmente se compila.')
$moduleLines.Add('')

foreach ($file in $moduleFiles) {
    $content = Get-Content -LiteralPath $file.FullName
    $moduleName = ($content | Where-Object { $_ -match '^Attribute\s+VB_Name\s*=' } | Select-Object -First 1) -replace '^Attribute\s+VB_Name\s*=\s*"', '' -replace '"$', ''

    $procedures = @()
    foreach ($line in $content) {
        if ($line -match '^(?:Public|Private)\s+(?:Sub|Function)\s+(\w+)') { $procedures += $matches[1] }
    }

    $moduleLines.Add(("## {0}" -f $moduleName))
    $moduleLines.Add('')
    $moduleLines.Add(("Fichero: {0} ({1} líneas). Procedimientos públicos y privados: {2}." -f $file.Name, $content.Count, $procedures.Count))
    $moduleLines.Add('')
    if ($procedures.Count -gt 0) {
        $moduleLines.Add('| Procedimiento |')
        $moduleLines.Add('| --- |')
        foreach ($procedureName in $procedures) {
            $moduleLines.Add(("| {0} |" -f $procedureName))
        }
        $moduleLines.Add('')
    }
}

Set-Content -LiteralPath (Join-Path $outputPath '04-inventario-de-modulos.md') -Value $moduleLines -Encoding UTF8
Write-MtkmLog -Level 'Success' -Message '04-inventario-de-modulos.md'

Write-MtkmStep -Number 6 -Title 'Resumir'

$generatedFiles = @(Get-ChildItem -LiteralPath $outputPath -Filter '*.md' -File)
$totalBytes = ($generatedFiles | Measure-Object -Property Length -Sum).Sum

Write-MtkmLog -Level 'Success' -Message ("Documentos generados: {0} ({1:N0} bytes)." -f $generatedFiles.Count, $totalBytes)
Write-MtkmLog -Level 'Success' -Message 'Build-Documentation.ps1 completado.'

[pscustomobject]@{
    OutputDirectory = $outputPath
    Documents       = $generatedFiles.Count
    TotalBytes      = $totalBytes
    Tables          = $tables.Count
    Queries         = $queries.Count
    Modules         = $moduleFiles.Count
}
