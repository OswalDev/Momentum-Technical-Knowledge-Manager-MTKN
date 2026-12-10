<#
.SYNOPSIS
    Renders the screens MTKM does not have yet, in the visual language of the one it does have.

.DESCRIPTION
    Build-Forms.ps1 creates frmDashboard and nothing else, so screenshots/01-frmDashboard.png is a
    capture of a running form and the other thirteen images cannot be. This script draws them: same
    palette, same typography, same geometry, and every row read from the built ACCDB through the
    saved QueryDefs the forms would call.

    They are renderings of the specification, not captures of a running application. screenshots/
    README.md says so next to the files.

.PARAMETER DatabasePath
    ACCDB to read. Defaults to the database recorded by the most recent build.

.PARAMETER OutputDirectory
    Where to write the PNGs. Defaults to screenshots\.

.EXAMPLE
    .\scripts\Generate-ScreenMockups.ps1
#>
[CmdletBinding()]
param(
    [string]$DatabasePath,
    [string]$OutputDirectory = 'screenshots'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')
. (Join-Path $PSScriptRoot 'lib\Mtkm.Ace.ps1')
. (Join-Path $PSScriptRoot 'lib\Mtkm.DatabaseTest.ps1')
. (Join-Path $PSScriptRoot 'lib\Mtkm.Mockup.ps1')
. (Join-Path $PSScriptRoot 'lib\Mtkm.MockupControls.ps1')
. (Join-Path $PSScriptRoot 'lib\Mtkm.MockupData.ps1')
. (Join-Path $PSScriptRoot 'lib\Mtkm.MockupScreensLists.ps1')
. (Join-Path $PSScriptRoot 'lib\Mtkm.MockupScreensDetail.ps1')
. (Join-Path $PSScriptRoot 'lib\Mtkm.MockupScreensWork.ps1')

Initialize-MtkmLog -Name 'screen-mockups' | Out-Null
$config = Get-MtkmConfig

# ---------------------------------------------------------------------------
# Resolve the database
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 1 -Title 'Resolve the database'

if ([string]::IsNullOrWhiteSpace($DatabasePath)) {
    $pointer = Get-MtkmPath -RelativePath (Join-Path $config.BuildDirectory 'latest-build.json')
    if (-not (Test-Path -LiteralPath $pointer)) {
        throw "No build state at $pointer. Run scripts\Build-All.ps1 first."
    }
    $state = Get-Content -LiteralPath $pointer -Raw | ConvertFrom-Json
    $DatabasePath = Get-MtkmPath -RelativePath $state.DatabasePath
}
Write-MtkmLog -Level 'Info' -Message ("Reading: {0}" -f $DatabasePath)

$outputRoot = Get-MtkmPath -RelativePath $OutputDirectory
if (-not (Test-Path -LiteralPath $outputRoot)) {
    New-Item -ItemType Directory -Path $outputRoot -Force | Out-Null
}

# ---------------------------------------------------------------------------
# Read the data the screens show
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 2 -Title 'Read the built database'

$session = Connect-MtkmMockupDatabase -Path $DatabasePath
try {
    $data = [ordered]@{}

    # @() around each read: a query that returns one row hands back a single object, and a single
    # object has no Count under Set-StrictMode.
    $data.Documents = @(Get-MtkmMockupRows -Session $session -Query 'qryDocumentsList')
    $data.Procedures = @(Get-MtkmMockupRows -Session $session -Query 'qryProceduresList')
    $data.Cases = @(Get-MtkmMockupRows -Session $session -Query 'qryReferenceCasesList')
    $data.Settings = @(Get-MtkmMockupRows -Session $session -Query 'qrySettingsList')
    $data.Categories = @(Get-MtkmMockupRows -Session $session -Query 'qryLookupCategories')
    $data.CategoryCounts = @(Get-MtkmMockupRows -Session $session -Query 'qryDashboardDocumentsByCategory')
    $data.Imports = @(Get-MtkmMockupRows -Session $session -Query 'qryImportHistoryList')

    foreach ($name in @('Documents', 'Procedures', 'Cases', 'Settings', 'Categories', 'CategoryCounts', 'Imports')) {
        Write-MtkmLog -Level 'Info' -Message ("{0}: {1} rows" -f $name, $data[$name].Count)
    }

    # The detail screens need one record and its children.
    $data.Document = $data.Documents[0]
    $data.Procedure = $data.Procedures[0]
    $data.ImportSummaryHeader = $data.Imports[0]

    $data.Versions = @(Get-MtkmMockupRows -Session $session -Query 'qryVersionHistory' -Values @{ DocumentID = [int]$data.Document.DocumentID })
    if ($data.Versions.Count -eq 0) {
        $data.Versions = @(Get-MtkmMockupRows -Session $session -Query 'qryDocumentVersions' -Values @{ DocumentID = [int]$data.Document.DocumentID })
    }
    Write-MtkmLog -Level 'Info' -Message ("Versions of {0}: {1}" -f $data.Document.DocumentCode, $data.Versions.Count)

    $data.Steps = @(Get-MtkmMockupRows -Session $session -Query 'qryProcedureSteps' -Values @{ ProcedureVersionID = [int]$data.Procedure.ProcedureVersionID })
    Write-MtkmLog -Level 'Info' -Message ("Steps of {0}: {1}" -f $data.Procedure.ProcedureCode, $data.Steps.Count)

    $runId = 0
    if ($data.Imports.Count -gt 0) { $runId = [int]$data.Imports[0].ImportID }
    $data.ImportErrors = @(Get-MtkmMockupRows -Session $session -Query 'qryImportErrors' -Values @{ ImportID = $runId })
    Write-MtkmLog -Level 'Info' -Message ("Errors of import run {0}: {1}" -f $runId, $data.ImportErrors.Count)

    $data.ImportStaging = @(Get-MtkmMockupRows -Session $session -Query 'qryImportStagingForRun' -Values @{ ImportID = $runId } -MaxRows 6)
    Write-MtkmLog -Level 'Info' -Message ("Staged rows of import run {0}: {1}" -f $runId, $data.ImportStaging.Count)

    # Knowledge base: pick a search term out of the stored keywords and keep the first one that
    # returns a representative result set. The screen is a rendering of a search, so the term has to
    # be one the content really contains and the count has to be what the query actually returns.
    #
    # Every parameter is bound: the query tests [ResultKind] = 'All' and a Null ResultKind matches
    # neither branch, which is why the same call with SearchText alone returned no rows at all.
    $candidates = New-Object System.Collections.Generic.List[string]
    foreach ($document in $data.Documents) {
        foreach ($word in ([string]$document.Keywords -split '[,;]')) {
            $clean = $word.Trim()
            if ($clean.Length -ge 3 -and $candidates.Count -lt 10 -and -not $candidates.Contains($clean)) {
                $candidates.Add($clean)
            }
        }
        if ($candidates.Count -ge 10) { break }
    }
    if ($candidates.Count -eq 0) { $candidates.Add('SIP') }

    $term = $candidates[0]
    $results = @()
    foreach ($candidate in $candidates) {
        $searchValues = @{
            SearchText   = $candidate
            CategoryID   = 0
            ResultKind   = 'All'
            ServiceText  = ''
            ProtocolText = ''
            Manufacturer = ''
            ModelName    = ''
        }
        $probe = @(Get-MtkmMockupRows -Session $session -Query 'qryKnowledgeBaseSearch' -Values $searchValues -MaxRows 8)

        # Three to eight matches fills the two-column card grid without spilling past it.
        if ($probe.Count -ge 3) { $term = $candidate; $results = $probe; break }
        if ($probe.Count -gt 0 -and $results.Count -eq 0) { $term = $candidate; $results = $probe }
    }
    $data.KnowledgeTerm = $term

    if ($results.Count -eq 0) {
        Write-MtkmLog -Level 'Warn' -Message 'qryKnowledgeBaseSearch returned nothing for the term; falling back to the document register.'
        $results = @()
        # Any status, not only Published: the seeded documents are Approved, so filtering on
        # Published left the screen empty, which is a rendering bug and not a fact about the data.
        foreach ($document in ($data.Documents | Select-Object -First 8)) {
            $results += [pscustomobject]@{
                Kind    = 'Document'
                Code    = $document.DocumentCode
                Title   = $document.DocumentTitle
                Status  = $document.CurrentStatus
                Summary = [string]$document.Keywords
            }
        }
    } else {
        $results = @($results | ForEach-Object {
                [pscustomobject]@{
                    Kind    = [string]$_.ResultKind
                    Code    = [string]$_.ResultCode
                    Title   = [string]$_.ResultTitle
                    Status  = [string]$_.VersionStatus
                    Summary = [string]$_.ResultSummary
                }
            })
    }
    $data.KnowledgeResults = $results
    Write-MtkmLog -Level 'Info' -Message ("Knowledge base results for '{0}': {1}" -f $term, $results.Count)

    $data.SelectedVersion = if ($data.Versions.Count -gt 0) { $data.Versions[0] } else {
        [pscustomobject]@{ ChangeSummary = 'No version recorded for this document yet.' }
    }

    $data.Reports = @(
        [pscustomobject]@{ Name = 'SOP register';            Query = 'qryReportSopRegister';        Description = 'Every published SOP with its steps, devices and estimated time.' }
        [pscustomobject]@{ Name = 'SOP details';             Query = 'qryReportSopDetails';         Description = 'One SOP in full, step by step, for printing and for the audit file.' }
        [pscustomobject]@{ Name = 'SOP steps';               Query = 'qryReportSopSteps';           Description = 'The step list on its own, for the technician at the equipment.' }
        [pscustomobject]@{ Name = 'Document catalogue';      Query = 'qryReportDocumentCatalog';    Description = 'Every document, its category, current version and status.' }
        [pscustomobject]@{ Name = 'Procedure coverage';      Query = 'qryReportProcedureCoverage';  Description = 'How many documents and cases each SOP covers.' }
        [pscustomobject]@{ Name = 'Documents pending review'; Query = 'qryReportDocumentsPendingReview'; Description = 'Documents whose review date has passed or is due.' }
        [pscustomobject]@{ Name = 'Audit history';           Query = 'qryReportAuditHistory';       Description = 'Who changed what, when, for the period selected.' }
    )
} finally {
    Close-MtkmAceSession -Session $session
}

# ---------------------------------------------------------------------------
# Render
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 3 -Title 'Render the screens'

$screens = @(
    @{ File = '02-documents.png';            Render = 'New-MtkmMockupDocumentRegister' }
    @{ File = '03-document-details.png';     Render = 'New-MtkmMockupDocumentDetails' }
    @{ File = '04-procedures.png';           Render = 'New-MtkmMockupProcedureRegister' }
    @{ File = '05-procedure-details.png';    Render = 'New-MtkmMockupProcedureDetails' }
    @{ File = '06-knowledge-base.png';       Render = 'New-MtkmMockupKnowledgeBase' }
    @{ File = '07-version-control.png';      Render = 'New-MtkmMockupVersionControl' }
    @{ File = '08-reference-cases.png';      Render = 'New-MtkmMockupReferenceCases' }
    @{ File = '09-import-salesforce.png';    Render = 'New-MtkmMockupSalesforceImport' }
    @{ File = '10-import-history.png';       Render = 'New-MtkmMockupImportHistory' }
    @{ File = '11-reports.png';              Render = 'New-MtkmMockupReports' }
    @{ File = '12-settings.png';             Render = 'New-MtkmMockupSettings' }
    @{ File = '13-categories.png';           Render = 'New-MtkmMockupCategories' }
    @{ File = '14-pdf-report.png';           Render = 'New-MtkmMockupReportPage' }
)

$written = New-Object System.Collections.Generic.List[string]
$failed = 0

foreach ($screen in $screens) {
    $path = Join-Path $outputRoot $screen.File
    try {
        & $screen.Render -Data ([pscustomobject]$data) -Path $path | Out-Null
        $written.Add($screen.File)
        Write-Host ("  {0}" -f $screen.File)
        Write-MtkmLog -Level 'Success' -Message $screen.File
    } catch {
        $failed++
        $message = ("{0}: {1}" -f $screen.File, $_.Exception.Message)
        Write-Host ("  FAILED " + $message)
        Write-MtkmLog -Level 'Error' -Message $message
    }
}

# ---------------------------------------------------------------------------
# Summary
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 4 -Title 'Summary'
Write-Host ("Screens rendered: {0}   failed: {1}" -f $written.Count, $failed)
Write-Host ("They are renderings of the specification, not captures of a running form.")
Write-MtkmLog -Level 'Info' -Message ("Rendered {0} screen(s), {1} failure(s)" -f $written.Count, $failed)

if ($failed -gt 0) { exit 1 }
exit 0
