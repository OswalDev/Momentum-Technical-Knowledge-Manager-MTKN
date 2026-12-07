<#
.SYNOPSIS
    Static validation of the synthetic seed data.

.DESCRIPTION
    Runs without Microsoft Access. It parses every database/seeds/*.psd1 file and
    verifies the properties the database will later enforce, so a defect in the
    demonstration data is found on any machine rather than only on one with
    Access installed.

    Rules are named Seed-Rnn and map to the numbered business rules they protect.

.PARAMETER RepoRoot
    Repository root. Defaults to two levels above this script.

.OUTPUTS
    PSCustomObject with Success, CheckCount, FailureCount and Checks.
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

$seedDir = Join-Path $RepoRoot 'database\seeds'
$configPath = Join-Path $RepoRoot 'config\build.config.psd1'

$checks = New-Object System.Collections.Generic.List[object]
$script:failureCount = 0

function Add-Check {
    param(
        [string]$Id,
        [string]$Description,
        [bool]$Passed,
        [string]$Detail = ''
    )
    $script:checks.Add([pscustomobject]@{
        Rule        = $Id
        Description = $Description
        Status      = $(if ($Passed) { 'PASS' } else { 'FAIL' })
        Detail      = $Detail
    })
    if (-not $Passed) { $script:failureCount++ }
}

# ---------------------------------------------------------------------------
# Load
# ---------------------------------------------------------------------------
$config = Import-PowerShellDataFile -LiteralPath $configPath
$reference = Import-PowerShellDataFile -LiteralPath (Join-Path $seedDir '010-reference.psd1')
$documentsData = Import-PowerShellDataFile -LiteralPath (Join-Path $seedDir '020-documents.psd1')
$proceduresData = Import-PowerShellDataFile -LiteralPath (Join-Path $seedDir '030-procedures.psd1')
$casesData = Import-PowerShellDataFile -LiteralPath (Join-Path $seedDir '040-cases.psd1')

$categories = @($reference.Categories)
$technicians = @($reference.Technicians)
$devices = @($reference.Devices)
$documents = @($documentsData.Documents)
$procedures = @($proceduresData.Procedures)
$cases = @($casesData.Cases)
$associations = @($casesData.Associations)

$versions = New-Object System.Collections.Generic.List[object]
foreach ($doc in $documents) {
    foreach ($v in $doc.Versions) {
        $versions.Add([pscustomobject]@{
            DocumentCode = [string]$doc.Code
            Major        = [int]$v.Major
            Minor        = [int]$v.Minor
            Status       = [string]$v.Status
            StorageType  = [string]$v.StorageType
            FileLocation = [string]$v.FileLocation
            IsCurrent    = [bool]$v.IsCurrentPublished
            CreatedBy    = [string]$v.CreatedByCode
            ReviewedBy   = [string]$v.ReviewedByCode
        })
    }
}

# Import-PowerShellDataFile returns hashtables. Hashtable keys are reachable
# through the hashtable adapter ($h.Key) but not through Select-Object
# -ExpandProperty, which only reads real PSObject properties. Project the keys
# explicitly so the script behaves identically on PowerShell 5.1 and 7.
$categoryCodes = @($categories | ForEach-Object { [string]$_['Code'] })
$technicianCodes = @($technicians | ForEach-Object { [string]$_['Code'] })
$documentCodes = @($documents | ForEach-Object { [string]$_['Code'] })
$procedureCodes = @($procedures | ForEach-Object { [string]$_['Code'] })
$caseNumbers = @($cases | ForEach-Object { [string]$_['CaseNumber'] })
$devicePairs = @($devices | ForEach-Object { "$($_['Manufacturer'])|$($_['ModelName'])" })
$volumes = $config.SeedVolumes
# ---------------------------------------------------------------------------
# Seed-R01 required reference volumes
# ---------------------------------------------------------------------------
Add-Check 'Seed-R01a' 'Eight categories are seeded' ($categories.Count -eq $volumes.Categories) ("found {0}" -f $categories.Count)
Add-Check 'Seed-R01b' 'Five technicians are seeded' ($technicians.Count -eq $volumes.Technicians) ("found {0}" -f $technicians.Count)
Add-Check 'Seed-R01c' 'Fifteen devices are seeded' ($devices.Count -eq $volumes.Devices) ("found {0}" -f $devices.Count)

# ---------------------------------------------------------------------------
# Seed-R02 reference uniqueness
# ---------------------------------------------------------------------------
$dupCategories = @($categoryCodes | Group-Object | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_.Name })
Add-Check 'Seed-R02a' 'Category codes are unique' ($dupCategories.Count -eq 0) ($dupCategories -join ', ')

$dupTechnicians = @($technicianCodes | Group-Object | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_.Name })
Add-Check 'Seed-R02b' 'Technician codes are unique' ($dupTechnicians.Count -eq 0) ($dupTechnicians -join ', ')

$dupDevices = @($devicePairs | Group-Object | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_.Name })
Add-Check 'Seed-R02c' 'Device manufacturer and model pairs are unique' ($dupDevices.Count -eq 0) ($dupDevices -join ', ')

# ---------------------------------------------------------------------------
# Seed-R03 document code uniqueness (BR-01)
# ---------------------------------------------------------------------------
$dupDocuments = @($documentCodes | Group-Object | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_.Name })
Add-Check 'Seed-R03' 'Document codes are unique (BR-01)' ($dupDocuments.Count -eq 0) ($dupDocuments -join ', ')

# ---------------------------------------------------------------------------
# Seed-R04 foreign keys resolve
# ---------------------------------------------------------------------------
$badCategoryRefs = @($documents | Where-Object { $categoryCodes -notcontains $_.CategoryCode } | ForEach-Object { $_.Code })
Add-Check 'Seed-R04a' 'Every document category exists' ($badCategoryRefs.Count -eq 0) ($badCategoryRefs -join ', ')

$badAuthorRefs = @($documents | Where-Object { $technicianCodes -notcontains $_.AuthorCode } | ForEach-Object { $_.Code })
Add-Check 'Seed-R04b' 'Every document author exists' ($badAuthorRefs.Count -eq 0) ($badAuthorRefs -join ', ')

$badCreatedBy = @($versions | Where-Object { $_.CreatedBy -ne '' -and $technicianCodes -notcontains $_.CreatedBy } | ForEach-Object { "$($_.DocumentCode) $($_.Major).$($_.Minor)" })
Add-Check 'Seed-R04c' 'Every version creator exists' ($badCreatedBy.Count -eq 0) ($badCreatedBy -join ', ')

$badReviewedBy = @($versions | Where-Object { $_.ReviewedBy -ne '' -and $_.ReviewedBy -ne '0' -and $technicianCodes -notcontains $_.ReviewedBy } | ForEach-Object { "$($_.DocumentCode) $($_.Major).$($_.Minor)" })
Add-Check 'Seed-R04d' 'Every version reviewer exists' ($badReviewedBy.Count -eq 0) ($badReviewedBy -join ', ')

# ---------------------------------------------------------------------------
# Seed-R05 published implies approved (BR-10)
# ---------------------------------------------------------------------------
$badPublished = @($versions | Where-Object { $_.IsCurrent -and $_.Status -ne 'Approved' } | ForEach-Object { "$($_.DocumentCode) $($_.Major).$($_.Minor) is $($_.Status)" })
Add-Check 'Seed-R05' 'Only approved versions are flagged as the current publication (BR-10)' ($badPublished.Count -eq 0) ($badPublished -join '; ')

# ---------------------------------------------------------------------------
# Seed-R06 one published version per document (BR-10)
# ---------------------------------------------------------------------------
$multiPublished = @($versions | Where-Object { $_.IsCurrent } | Group-Object -Property DocumentCode | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_.Name })
Add-Check 'Seed-R06' 'At most one published version per document (BR-10)' ($multiPublished.Count -eq 0) ($multiPublished -join ', ')

# ---------------------------------------------------------------------------
# Seed-R07 version number uniqueness (UX_DocumentVersions_Number)
# ---------------------------------------------------------------------------
$versionKeys = @($versions | ForEach-Object { "$($_.DocumentCode)|$($_.Major)|$($_.Minor)" })
$dupVersions = @($versionKeys | Group-Object | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_.Name })
Add-Check 'Seed-R07' 'Version numbers are unique per document' ($dupVersions.Count -eq 0) ($dupVersions -join ', ')
# ---------------------------------------------------------------------------
# Seed-R08 status vocabulary
# ---------------------------------------------------------------------------
$allowedStatus = @('Draft', 'Under Review', 'Approved', 'Archived')
$badStatus = @($versions | Where-Object { $allowedStatus -notcontains $_.Status } | ForEach-Object { "$($_.DocumentCode) $($_.Status)" })
Add-Check 'Seed-R08' 'Version status values are in the allowed vocabulary' ($badStatus.Count -eq 0) ($badStatus -join '; ')

# ---------------------------------------------------------------------------
# Seed-R09 storage type and file location
# ---------------------------------------------------------------------------
$allowedStorage = @('InlineText', 'LocalFile', 'ExternalLink')
$badStorage = @($versions | Where-Object { $allowedStorage -notcontains $_.StorageType } | ForEach-Object { "$($_.DocumentCode) $($_.StorageType)" })
Add-Check 'Seed-R09a' 'Storage types are in the allowed vocabulary' ($badStorage.Count -eq 0) ($badStorage -join '; ')

$allowedExtensions = @($config.SupportedDocumentExtensions)
$badFileLocations = @($versions | Where-Object {
        $_.StorageType -eq 'LocalFile' -and (
            [string]::IsNullOrWhiteSpace($_.FileLocation) -or
            $_.FileLocation -match '^[A-Za-z]:' -or
            $_.FileLocation -match '\.\.' -or
            $allowedExtensions -notcontains ([System.IO.Path]::GetExtension($_.FileLocation))
        )
    } | ForEach-Object { "$($_.DocumentCode): '$($_.FileLocation)'" })
Add-Check 'Seed-R09b' 'LocalFile versions use relative paths with allowed extensions' ($badFileLocations.Count -eq 0) ($badFileLocations -join '; ')

# ---------------------------------------------------------------------------
# Seed-R10 procedure codes (BR-13) and procedure to document links
# ---------------------------------------------------------------------------
$dupProcedures = @($procedureCodes | Group-Object | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_.Name })
Add-Check 'Seed-R10a' 'Procedure codes are unique (BR-13)' ($dupProcedures.Count -eq 0) ($dupProcedures -join ', ')

$badProcedureDocs = @($procedures | Where-Object { $documentCodes -notcontains $_.DocumentCode } | ForEach-Object { $_.Code })
Add-Check 'Seed-R10b' 'Every procedure references an existing document' ($badProcedureDocs.Count -eq 0) ($badProcedureDocs -join ', ')

# ---------------------------------------------------------------------------
# Seed-R11 step numbering (BR-14)
# ---------------------------------------------------------------------------
$badStepNumbers = New-Object System.Collections.Generic.List[string]
foreach ($proc in $procedures) {
    $numbers = @($proc.Steps | ForEach-Object { [int]$_.Number })
    if (@($numbers | Where-Object { $_ -lt 1 }).Count -gt 0) {
        $badStepNumbers.Add("$($proc.Code): non-positive step number")
    }
    if (@($numbers | Group-Object | Where-Object { $_.Count -gt 1 }).Count -gt 0) {
        $badStepNumbers.Add("$($proc.Code): duplicate step number")
    }
    if (-not ($numbers -contains 1)) {
        $badStepNumbers.Add("$($proc.Code): no step numbered 1")
    }
}
Add-Check 'Seed-R11' 'Step numbers start at 1 and are unique per procedure (BR-14)' ($badStepNumbers.Count -eq 0) ($badStepNumbers -join '; ')

# ---------------------------------------------------------------------------
# Seed-R12 approved procedures carry steps (BR-15)
# ---------------------------------------------------------------------------
$stepLessApproved = @($procedures | Where-Object { $_.Status -eq 'Approved' -and @($_.Steps).Count -eq 0 } | ForEach-Object { $_.Code })
Add-Check 'Seed-R12' 'Every approved procedure has at least one step (BR-15)' ($stepLessApproved.Count -eq 0) ($stepLessApproved -join ', ')

# ---------------------------------------------------------------------------
# Seed-R13 Salesforce identifiers and case numbers (BR-26)
# ---------------------------------------------------------------------------
$salesforceIds = @($cases | ForEach-Object { [string]$_.SalesforceId })
$dupSalesforceIds = @($salesforceIds | Group-Object | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_.Name })
Add-Check 'Seed-R13a' 'Salesforce identifiers are unique' ($dupSalesforceIds.Count -eq 0) ($dupSalesforceIds -join ', ')

$badSalesforceLength = @($cases | Where-Object { ([string]$_.SalesforceId).Length -ne $config.SalesforceIdLongLength } | ForEach-Object { "$($_.SalesforceId) ($(([string]$_.SalesforceId).Length))" })
Add-Check 'Seed-R13b' 'Salesforce identifiers are 18 characters' ($badSalesforceLength.Count -eq 0) ($badSalesforceLength -join ', ')

$badSalesforcePrefix = @($cases | Where-Object { ([string]$_.SalesforceId) -notmatch '^500' } | ForEach-Object { $_.SalesforceId })
Add-Check 'Seed-R13c' 'Salesforce identifiers carry the case prefix 500' ($badSalesforcePrefix.Count -eq 0) ($badSalesforcePrefix -join ', ')

$dupCaseNumbers = @($caseNumbers | Group-Object | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_.Name })
Add-Check 'Seed-R13d' 'Case numbers are unique' ($dupCaseNumbers.Count -eq 0) ($dupCaseNumbers -join ', ')

$badCaseNumberFormat = @($cases | Where-Object { ([string]$_.CaseNumber) -notmatch '^0000\d+$' } | ForEach-Object { $_.CaseNumber })
Add-Check 'Seed-R13e' 'Case numbers keep their four leading zeros (BR-26)' ($badCaseNumberFormat.Count -eq 0) ($badCaseNumberFormat -join ', ')

$badStatusVocabulary = @($cases | Where-Object { $config.CsvAcceptedStatuses -notcontains $_.Status } | ForEach-Object { "$($_.CaseNumber) $($_.Status)" })
Add-Check 'Seed-R13f' 'Case statuses are in the accepted vocabulary' ($badStatusVocabulary.Count -eq 0) ($badStatusVocabulary -join '; ')

$badPriorityVocabulary = @($cases | Where-Object { $config.CsvAcceptedPriorities -notcontains $_.Priority } | ForEach-Object { "$($_.CaseNumber) $($_.Priority)" })
Add-Check 'Seed-R13g' 'Case priorities are in the accepted vocabulary' ($badPriorityVocabulary.Count -eq 0) ($badPriorityVocabulary -join '; ')

$badOwner = @($cases | Where-Object { $_.OwnerCode -and $technicianCodes -notcontains $_.OwnerCode } | ForEach-Object { "$($_.CaseNumber) $($_.OwnerCode)" })
Add-Check 'Seed-R13h' 'Every case owner exists' ($badOwner.Count -eq 0) ($badOwner -join '; ')

$badClosedDates = @($cases | Where-Object { $_.Status -eq 'Closed' -and [int]$_.ClosedOffsetDays -eq 0 } | ForEach-Object { $_.CaseNumber })
Add-Check 'Seed-R13i' 'Every closed case carries a closing date' ($badClosedDates.Count -eq 0) ($badClosedDates -join ', ')

$openWithResolution = @($cases | Where-Object { $_.Status -ne 'Closed' -and -not [string]::IsNullOrWhiteSpace([string]$_.Resolution) } | ForEach-Object { $_.CaseNumber })
Add-Check 'Seed-R13j' 'No open case carries a resolution' ($openWithResolution.Count -eq 0) ($openWithResolution -join ', ')

$closedWithoutResolution = @($cases | Where-Object { $_.Status -eq 'Closed' -and [string]::IsNullOrWhiteSpace([string]$_.Resolution) } | ForEach-Object { $_.CaseNumber })
Add-Check 'Seed-R13k' 'Every closed case carries a resolution' ($closedWithoutResolution.Count -eq 0) ($closedWithoutResolution -join ', ')

# ---------------------------------------------------------------------------
# Seed-R14 associations resolve and are unique
# ---------------------------------------------------------------------------
$badAssociationCases = @($associations | Where-Object { $caseNumbers -notcontains $_.CaseNumber } | ForEach-Object { $_.CaseNumber })
Add-Check 'Seed-R14a' 'Every association references an existing case' ($badAssociationCases.Count -eq 0) ($badAssociationCases -join ', ')

$badAssociationProcedures = @($associations | Where-Object { $procedureCodes -notcontains $_.ProcedureCode } | ForEach-Object { $_.ProcedureCode })
Add-Check 'Seed-R14b' 'Every association references an existing procedure' ($badAssociationProcedures.Count -eq 0) ($badAssociationProcedures -join ', ')

$associationKeys = @($associations | ForEach-Object { "$($_.CaseNumber)|$($_.ProcedureCode)" })
$dupAssociations = @($associationKeys | Group-Object | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_.Name })
Add-Check 'Seed-R14c' 'Case and procedure association pairs are unique' ($dupAssociations.Count -eq 0) ($dupAssociations -join ', ')

$linkedCases = @($associations | ForEach-Object { [string]$_['CaseNumber'] } | Sort-Object -Unique)
Add-Check 'Seed-R14d' 'Every case is linked to at least one procedure' ($linkedCases.Count -eq $cases.Count) ("linked {0} of {1}" -f $linkedCases.Count, $cases.Count)

# ---------------------------------------------------------------------------
# Seed-R15 demonstration volumes
# ---------------------------------------------------------------------------
$stepCount = 0
foreach ($proc in $procedures) { $stepCount += @($proc.Steps).Count }

Add-Check 'Seed-R15a' 'The document volume is met' ($documents.Count -eq $volumes.Documents) ("{0} of {1}" -f $documents.Count, $volumes.Documents)
Add-Check 'Seed-R15b' 'The document version volume is met' ($versions.Count -eq $volumes.DocumentVersions) ("{0} of {1}" -f $versions.Count, $volumes.DocumentVersions)
Add-Check 'Seed-R15c' 'The procedure volume is met' ($procedures.Count -eq $volumes.Procedures) ("{0} of {1}" -f $procedures.Count, $volumes.Procedures)
Add-Check 'Seed-R15d' 'The procedure step volume is met' ($stepCount -ge $volumes.ProcedureSteps) ("{0} of at least {1}" -f $stepCount, $volumes.ProcedureSteps)
Add-Check 'Seed-R15e' 'The reference case volume is met' ($cases.Count -eq $volumes.ReferenceCases) ("{0} of {1}" -f $cases.Count, $volumes.ReferenceCases)
Add-Check 'Seed-R15f' 'The case to procedure volume is met' ($associations.Count -eq $volumes.CaseProcedures) ("{0} of {1}" -f $associations.Count, $volumes.CaseProcedures)

# ---------------------------------------------------------------------------
# Seed-R16 seed labelling: nothing in the seed may present itself as real
# ---------------------------------------------------------------------------
$seedFiles = @(Get-ChildItem -LiteralPath $seedDir -Filter '*.psd1')
$unlabelled = @($seedFiles | Where-Object {
        $text = Get-Content -LiteralPath $_.FullName -Raw
        $text -notmatch 'SYNTHETIC|FICTIONAL'
    } | ForEach-Object { $_.Name })
Add-Check 'Seed-R16' 'Every seed file states that its content is synthetic' ($unlabelled.Count -eq 0) ($unlabelled -join ', ')

# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------
$success = ($script:failureCount -eq 0)

foreach ($check in $checks) {
    if ($check.Status -eq 'PASS') {
        Write-Host ("PASS  {0}  {1}" -f $check.Rule, $check.Description)
    } else {
        Write-Host ("FAIL  {0}  {1}  [{2}]" -f $check.Rule, $check.Description, $check.Detail) -ForegroundColor Red
    }
}

Write-Host ''
if ($success) {
    Write-Host ("Seed validation: {0} of {0} checks passed." -f $checks.Count) -ForegroundColor Green
} else {
    Write-Host ("Seed validation: {0} of {1} checks FAILED." -f $script:failureCount, $checks.Count) -ForegroundColor Red
}

[pscustomobject]@{
    Success      = $success
    CheckCount   = $checks.Count
    FailureCount = $script:failureCount
    Checks       = $checks
}
