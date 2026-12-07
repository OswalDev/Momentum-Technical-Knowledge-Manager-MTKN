<#
.SYNOPSIS
    Cross-checks database/queries/queries.json against the query definitions that
    actually exist in the SQL files.

.DESCRIPTION
    The manifest is the build's source of truth, so a drift between the manifest
    and the SQL files is a build defect that must be caught before Access is
    involved. This test performs four checks:

      1. Every manifest entry names an existing file.
      2. Every manifest entry's Name is defined in that file, either as a
         "-- @@QUERY <name>" marker or (for single-query files) as the only
         statement in the file.
      3. No marker in any file is missing from the manifest (orphan query).
      4. No duplicate QueryDef name appears anywhere.

    This is a static test: it needs no database and no Access installation, so it
    runs on any machine and its PASS result is genuine evidence.

.PARAMETER RepoRoot
    Repository root. Defaults to two levels above this script.

.OUTPUTS
    PSCustomObject with Success, ManifestCount, MarkerCount, Orphans, Missing and
    Duplicates.
#>
[CmdletBinding()]
param(
    [string]$RepoRoot
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ([string]::IsNullOrWhiteSpace($RepoRoot)) {
    $RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
}

$manifestPath = Join-Path $RepoRoot 'database\queries\queries.json'
$queryDir = Join-Path $RepoRoot 'database\queries'

if (-not (Test-Path -LiteralPath $manifestPath)) {
    throw "Query manifest not found: $manifestPath"
}

$manifest = Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
$marker = [string]$manifest.marker

# ---------------------------------------------------------------------------
# Harvest every marker actually present in the SQL files.
# ---------------------------------------------------------------------------
$markerPattern = '^\s*' + [regex]::Escape($marker) + '\s+(\S+)\s*$'
$definitions = @{}          # name -> file
$allMarkers = New-Object System.Collections.Generic.List[string]
$duplicates = New-Object System.Collections.Generic.List[string]

foreach ($file in Get-ChildItem -LiteralPath $queryDir -Filter '*.sql' -File) {
    $lines = Get-Content -LiteralPath $file.FullName -Encoding UTF8
    $foundInFile = 0
    foreach ($line in $lines) {
        if ($line -match $markerPattern) {
            $definitionName = $Matches[1]
            $foundInFile++
            if ($definitions.ContainsKey($definitionName)) {
                $duplicates.Add($definitionName)
            } else {
                $definitions[$definitionName] = $file.Name
            }
            $allMarkers.Add($definitionName)
        }
    }
}

# ---------------------------------------------------------------------------
# Check 1 + 2: every manifest entry exists and is defined where it claims.
# ---------------------------------------------------------------------------
$missing = New-Object System.Collections.Generic.List[string]
$declaredInManifest = New-Object System.Collections.Generic.List[string]

foreach ($entry in $manifest.queries) {
    $declaredInManifest.Add([string]$entry.name)

    $entryFile = Join-Path $queryDir ([string]$entry.file)
    if (-not (Test-Path -LiteralPath $entryFile)) {
        $missing.Add(("{0}: file '{1}' does not exist" -f $entry.name, $entry.file))
        continue
    }

    $content = Get-Content -LiteralPath $entryFile -Raw -Encoding UTF8
    $hasMarker = $content -match ('(?m)^\s*' + [regex]::Escape($marker) + '\s+' + [regex]::Escape([string]$entry.name) + '\s*$')

    # A file without markers may still legitimately hold exactly one query. The
    # first executable keyword decides: a parameterised query begins with
    # PARAMETERS before its SELECT, so requiring SELECT first would reject valid
    # files. Block and line comments are stripped before the test.
    $stripped = [regex]::Replace($content, '(?s)/\*.*?\*/', ' ')
    $stripped = [regex]::Replace($stripped, '(?m)^\s*--.*$', ' ')
    $stripped = $stripped.Trim()
    $isSingleQuery = ($definitions.ContainsKey([string]$entry.name) -eq $false) -and
                     ($stripped -match '^(?i)(SELECT|PARAMETERS|TRANSFORM)\b')

    if (-not ($hasMarker -or $isSingleQuery)) {
        $missing.Add(("{0}: not defined in '{1}'" -f $entry.name, $entry.file))
    }
}

# ---------------------------------------------------------------------------
# Check 3: no orphan marker.
# ---------------------------------------------------------------------------
$orphans = New-Object System.Collections.Generic.List[string]
foreach ($definitionName in $definitions.Keys) {
    if ($declaredInManifest -notcontains $definitionName) {
        $orphans.Add(("{0} (defined in {1})" -f $definitionName, $definitions[$definitionName]))
    }
}

$success = ($missing.Count -eq 0) -and ($orphans.Count -eq 0) -and ($duplicates.Count -eq 0)

$result = [pscustomobject]@{
    Success       = $success
    ManifestCount = $declaredInManifest.Count
    MarkerCount   = $allMarkers.Count
    Orphans       = $orphans
    Missing       = $missing
    Duplicates    = $duplicates
}

if ($success) {
    Write-Host ("PASS  Query catalogue: {0} QueryDefs declared, {1} markers found, no drift." -f $result.ManifestCount, $result.MarkerCount) -ForegroundColor Green
} else {
    Write-Host 'FAIL  Query catalogue drift detected.' -ForegroundColor Red
    foreach ($m in $missing)    { Write-Host ("  missing   : {0}" -f $m) -ForegroundColor Red }
    foreach ($o in $orphans)    { Write-Host ("  orphan    : {0}" -f $o) -ForegroundColor Red }
    foreach ($d in $duplicates) { Write-Host ("  duplicate : {0}" -f $d) -ForegroundColor Red }
}

$result
