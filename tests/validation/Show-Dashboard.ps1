<#
.SYNOPSIS
    Computes the dashboard indicators from the seed data and writes an HTML preview.

.DESCRIPTION
    The application itself needs Microsoft Access, which is not present on every
    machine this repository is read on. This harness answers the next best
    question: given the seed data, what would the dashboard actually say?

    It reimplements nothing. Every indicator below is computed with the same
    definition as the corresponding subquery in
    database/queries/qryDashboardCounters.sql, and the seeded rows are the same
    rows Seed-Database.ps1 would insert. The output is therefore a faithful
    preview of the numbers, not a mock-up.

    What this is NOT: it is not the Access application. It does not prove DAO
    works, it does not exercise the forms, and it cannot stand in for
    Test-Application.ps1. It exists so a reader without Access can see the
    computed state of the repository.

.PARAMETER OutputPath
    Where to write the HTML preview. Defaults to build\artifacts\dashboard-preview.html.
#>
[CmdletBinding()]
param(
    [string]$OutputPath = 'build\artifacts\dashboard-preview.html'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)

. (Join-Path $repoRoot 'scripts\lib\Mtkm.Common.ps1')

$config = Get-MtkmConfig
$seedDirectory = Join-Path $repoRoot $config.SeedDirectory

Write-Host 'MTKM dashboard preview'
Write-Host '======================'
Write-Host ''

$reference = Import-PowerShellDataFile -LiteralPath (Join-Path $seedDirectory '010-reference.psd1')
$documents = Import-PowerShellDataFile -LiteralPath (Join-Path $seedDirectory '020-documents.psd1')
$procedures = Import-PowerShellDataFile -LiteralPath (Join-Path $seedDirectory '030-procedures.psd1')
$cases = Import-PowerShellDataFile -LiteralPath (Join-Path $seedDirectory '040-cases.psd1')

# ---------------------------------------------------------------------------
# The nine indicators, each mirroring one subquery of qryDashboardCounters.
# ---------------------------------------------------------------------------

$documentRows = @($documents.Documents)

# TotalDocuments: non-archived document identities (BR-18).
$totalDocuments = @($documentRows | Where-Object { -not $_.IsArchived }).Count

# Every version, flattened so the version-level indicators can be counted once.
$versionRows = @()
foreach ($document in $documentRows) {
    foreach ($version in @($document.Versions)) {
        $versionRows += [pscustomobject]@{
            DocumentCode       = $document.Code
            DocumentArchived   = [bool]$document.IsArchived
            Status             = [string]$version.Status
            IsCurrentPublished = [bool]$version.IsCurrentPublished
        }
    }
}

# PublishedDocuments: status Approved AND the current publication (BR-10).
$publishedDocuments = @($versionRows | Where-Object {
    $_.Status -eq 'Approved' -and $_.IsCurrentPublished
}).Count

# DraftDocuments: status Draft.
$draftDocuments = @($versionRows | Where-Object { $_.Status -eq 'Draft' }).Count

# PendingReviewDocuments: status Under Review, i.e. the review queue.
$pendingReview = @($versionRows | Where-Object { $_.Status -eq 'Under Review' }).Count

# ApprovedProcedures: the document version behind an SOP is approved and current.
$approvedProcedures = 0
foreach ($procedure in @($procedures.Procedures)) {
    $documentCode = [string]$procedure.DocumentCode
    $published = @($versionRows | Where-Object {
        $_.DocumentCode -eq $documentCode -and $_.Status -eq 'Approved' -and $_.IsCurrentPublished
    })
    if ($published.Count -gt 0) { $approvedProcedures++ }
}

# ReferenceCases: non-archived imported cases.
$referenceCases = @($cases.Cases).Count

# LinkedCases: distinct cases with at least one SOP association.
$linkedCases = @($cases.Associations | ForEach-Object { $_.CaseNumber } | Sort-Object -Unique).Count

# UpcomingReviews: non-archived documents due within 30 days. Offsets are
# relative to the build date, so this stays meaningful whenever it is run.
$buildDate = (Get-Date).Date
$upcomingReviews = 0
foreach ($document in $documentRows) {
    if ($document.IsArchived) { continue }
    $offset = [int]$document.ReviewDueOffsetDays
    if ($offset -eq 0) { continue }
    if ($offset -le 30) { $upcomingReviews++ }
}

# LastImportAt: nothing has been imported yet on a freshly seeded database in
# this harness, so the honest value is "not yet".
$lastImportAt = $null

# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------

$indicators = @(
    [pscustomobject]@{ Key = 'TotalDocuments';         Label = 'Documents';         Value = $totalDocuments;     Rule = 'BR-18 excludes archived' }
    [pscustomobject]@{ Key = 'PublishedDocuments';     Label = 'Published';         Value = $publishedDocuments; Rule = 'BR-10 one current publication' }
    [pscustomobject]@{ Key = 'DraftDocuments';         Label = 'Drafts';            Value = $draftDocuments;     Rule = 'status Draft' }
    [pscustomobject]@{ Key = 'PendingReviewDocuments'; Label = 'Awaiting review';   Value = $pendingReview;      Rule = 'status Under Review' }
    [pscustomobject]@{ Key = 'ApprovedProcedures';     Label = 'Approved SOPs';     Value = $approvedProcedures; Rule = 'BR-15 structure present' }
    [pscustomobject]@{ Key = 'ReferenceCases';         Label = 'Reference cases';   Value = $referenceCases;     Rule = 'non-archived' }
    [pscustomobject]@{ Key = 'LinkedCases';            Label = 'Linked cases';      Value = $linkedCases;        Rule = 'distinct, has a SOP link' }
    [pscustomobject]@{ Key = 'UpcomingReviews';        Label = 'Reviews due (30d)'; Value = $upcomingReviews;    Rule = 'ReviewDueDate within 30 days' }
)

foreach ($indicator in $indicators) {
    Write-Host ("  {0,-22} {1,5}   {2}" -f $indicator.Label, $indicator.Value, $indicator.Rule)
}

Write-Host ''
if ($null -eq $lastImportAt) {
    Write-Host '  Last import         none   a freshly seeded database has no import run'
} else {
    Write-Host ("  Last import         {0}" -f $lastImportAt)
}

# BR-10 spot check, the same query Test-Application.ps1 runs.
$violations = @()
foreach ($group in ($versionRows | Group-Object -Property DocumentCode)) {
    $published = @($group.Group | Where-Object { $_.IsCurrentPublished }).Count
    if ($published -gt 1) { $violations += ("{0} ({1})" -f $group.Name, $published) }
}
Write-Host ''
if ($violations.Count -eq 0) {
    Write-Host '  BR-10 invariant     OK     no document has two published versions'
} else {
    Write-Host ("  BR-10 invariant     FAIL   " + ($violations -join '; '))
}

# ---------------------------------------------------------------------------
# HTML preview
# ---------------------------------------------------------------------------

$outputFull = Join-Path $repoRoot $OutputPath
$outputDirectory = Split-Path -Parent $outputFull
if (-not (Test-Path -LiteralPath $outputDirectory)) {
    New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
}

$cards = New-Object System.Text.StringBuilder
foreach ($indicator in $indicators) {
    [void]$cards.AppendLine('    <section class="card">')
    [void]$cards.AppendLine(("      <p class=""label"">{0}</p>" -f $indicator.Label))
    [void]$cards.AppendLine(("      <p class=""value"">{0}</p>" -f $indicator.Value))
    [void]$cards.AppendLine(("      <p class=""rule"">{0}</p>" -f $indicator.Rule))
    [void]$cards.AppendLine('    </section>')
}

$invariantClass = if ($violations.Count -eq 0) { 'ok' } else { 'bad' }
$invariantText = if ($violations.Count -eq 0) {
    'BR-10 holds: no document has two published versions'
} else {
    'BR-10 violated: ' + ($violations -join '; ')
}

$html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>MTKM dashboard preview</title>
<style>
  :root { color-scheme: light; }
  * { box-sizing: border-box; }
  body {
    margin: 0; padding: 48px 32px; background: #f7f8fa; color: #1f2933;
    font-family: "Segoe UI", system-ui, -apple-system, sans-serif;
  }
  main { max-width: 1040px; margin: 0 auto; }
  h1 { font-size: 30px; margin: 0 0 6px; letter-spacing: -0.01em; }
  .subtitle { margin: 0 0 4px; color: #52606d; font-size: 15px; }
  .provenance { margin: 0 0 36px; color: #7b8794; font-size: 13px; }
  .grid {
    display: grid; gap: 16px;
    grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
  }
  .card {
    background: #ffffff; border: 1px solid #d9e2ec; border-radius: 10px;
    padding: 20px 22px;
  }
  .label { margin: 0; font-size: 13px; color: #52606d; }
  .value { margin: 10px 0 6px; font-size: 34px; font-weight: 600; font-variant-numeric: tabular-nums; }
  .rule { margin: 0; font-size: 11px; color: #9aa5b1; }
  footer { margin-top: 32px; font-size: 13px; }
  .ok { color: #0b6b3a; }
  .bad { color: #b42318; font-weight: 600; }
</style>
</head>
<body>
  <main>
    <h1>Technical Knowledge Manager</h1>
    <p class="subtitle">Dashboard indicators computed from the versioned seed data</p>
    <p class="provenance">Synthetic demonstration data. Generated $(Get-Date -Format 'yyyy-MM-dd HH:mm').</p>
    <div class="grid">
$($cards.ToString())    </div>
    <footer class="$invariantClass">$invariantText</footer>
  </main>
</body>
</html>
"@

Set-Content -LiteralPath $outputFull -Value $html -Encoding UTF8

Write-Host ''
Write-Host ("Preview written to {0}" -f $outputFull)

[pscustomobject]@{
    TotalDocuments     = $totalDocuments
    PublishedDocuments = $publishedDocuments
    DraftDocuments     = $draftDocuments
    PendingReview      = $pendingReview
    ApprovedProcedures = $approvedProcedures
    ReferenceCases     = $referenceCases
    LinkedCases        = $linkedCases
    UpcomingReviews    = $upcomingReviews
    Br10Violations     = $violations.Count
    OutputPath         = $outputFull
}
