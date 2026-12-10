<#
.SYNOPSIS
    Loads the synthetic demonstration data from database\seeds into the built ACCDB.

.DESCRIPTION
    Build-from-source applies to data as well as to schema: the seed set lives in
    versioned PowerShell data files and this script is the only thing that writes
    it into a database.

    Load order follows the foreign keys:

        tblCategories, tblTechnicians, tblDevices, tblSettings
        tblDocuments
        tblDocumentVersions
        tblProcedures, tblProcedureVersions, tblProcedureSteps, tblProcedureDevices
        tblReferenceCases, tblCaseProcedures

    Dates
    -----
    Every date in the seed files is a day offset from the build date, never a
    literal date. This keeps relative age meaningful in the demonstration - some
    documents overdue for review, some due soon, some fresh - without the data
    drifting into the past as the calendar advances.

    Fields that are narrative only
    ------------------------------
    A few fields in the case seed (account, contact, owner, case type, origin,
    resolution) are annotations for the reader explaining the scenario. They are
    NOT columns of tblReferenceCases, because the Salesforce CSV contract this
    prototype consumes does not deliver them. The loader deliberately ignores
    them rather than inventing storage the schema does not have. The schema is
    the authority.

    All data is claimed as synthetic by Seed-R16 in Test-SeedData.ps1, and the
    loader records the import in tblImportHistory so the provenance is visible
    inside the application itself.

.PARAMETER DatabasePath
    Full path to the ACCDB. Defaults to the database recorded by the most recent
    Build-Database.ps1 run.

.PARAMETER WhatIf
    Report the volumes that would be loaded without touching the database.

.EXAMPLE
    .\scripts\Seed-Database.ps1
#>
[CmdletBinding()]
param(
    [string]$DatabasePath,
    [switch]$WhatIf
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'seed-database' | Out-Null
$config = Get-MtkmConfig

$script:BuildDate = (Get-Date).Date

function ConvertTo-MtkmSeedDate {
    <#
    .SYNOPSIS
        Converts a day offset from the build date into a date, or returns $null.

    .DESCRIPTION
        An offset of 0 means "not set" for optional dates such as ReviewedAt on a
        draft version. Callers that need a real date pass a negative or positive
        offset; callers that need an absence pass 0.
    #>
    param([int]$OffsetDays)

    if ($OffsetDays -eq 0) { return $null }
    return $script:BuildDate.AddDays($OffsetDays)
}

function Add-MtkmDays {
    <#
    .SYNOPSIS
        Returns a required date from an offset. Used for CreatedAt, which is NOT NULL.
    #>
    param([int]$OffsetDays)
    return $script:BuildDate.AddDays($OffsetDays)
}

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
    $resolved = Get-MtkmPath -RelativePath $state.DatabasePath
    if (-not (Test-Path -LiteralPath $resolved)) { throw "Database from build state not found: $resolved" }
    return $resolved
}

function New-MtkmInsertSql {
    <#
    .SYNOPSIS
        Builds one INSERT statement from a table name and an ordered column map.

    .DESCRIPTION
        Values pass through ConvertTo-MtkmSqlLiteral, which doubles embedded
        apostrophes and emits #...# for dates. The seed content contains prose with
        apostrophes, so this is not optional.

    .PARAMETER Values
        Ordered dictionary of column name to value. A $null value emits NULL.
    #>
    param(
        [Parameter(Mandatory)][string]$Table,
        [Parameter(Mandatory)][System.Collections.Specialized.OrderedDictionary]$Values
    )

    $columnList = New-Object System.Collections.Generic.List[string]
    $valueList = New-Object System.Collections.Generic.List[string]

    foreach ($key in $Values.Keys) {
        $columnList.Add($key)
        $valueList.Add((ConvertTo-MtkmSqlLiteral -Value $Values[$key]))
    }

    return ("INSERT INTO {0} ( {1} ) VALUES ( {2} )" -f $Table, ($columnList -join ', '), ($valueList -join ', '))
}

function Invoke-MtkmInsert {
    <#
    .SYNOPSIS
        Executes one INSERT and returns the identity of the new row.

    .DESCRIPTION
        Access has no OUTPUT clause, so the identity is read with
        SELECT @@IDENTITY immediately after the insert, on the same connection.
    #>
    param(
        [Parameter(Mandatory)][object]$Database,
        [Parameter(Mandatory)][string]$Table,
        [Parameter(Mandatory)][System.Collections.Specialized.OrderedDictionary]$Values
    )

    $sql = New-MtkmInsertSql -Table $Table -Values $Values
    # dbFailOnError = 128
    $Database.Execute($sql, 128)

    $recordset = $Database.OpenRecordset('SELECT @@IDENTITY AS NewID', 4)
    try {
        $newId = $recordset.Fields['NewID'].Value
    } finally {
        $recordset.Close()
    }
    return [int]$newId
}
# ===========================================================================
# Reference data
# ===========================================================================

function Import-MtkmReferenceData {
    <#
    .SYNOPSIS
        Loads categories, technicians, devices and settings from 010-reference.psd1.

    .DESCRIPTION
        Returns a lookup hashtable mapping seed codes to generated identities, so
        later stages never re-query the database for a key they already hold.

    .PARAMETER Database
        The DAO Database object.

    .PARAMETER Data
        The parsed 010-reference.psd1 hashtable.
    #>
    param(
        [Parameter(Mandatory)][object]$Database,
        [Parameter(Mandatory)][object]$Data
    )

    $lookup = @{
        Categories  = @{}
        Technicians = @{}
        Devices     = @{}
    }

    Write-MtkmStep -Number 2 -Title 'Load reference data'

    $categoryCount = 0
    foreach ($category in @($Data.Categories)) {
        $values = [ordered]@{
            CategoryCode        = [string]$category.Code
            CategoryName        = [string]$category.Name
            CategoryDescription = [string]$category.Description
            IsActive            = $true
            CreatedAt           = $script:BuildDate
            UpdatedAt           = $null
        }
        $id = Invoke-MtkmInsert -Database $Database -Table 'tblCategories' -Values $values
        $lookup.Categories[[string]$category.Code] = $id
        $categoryCount++
    }
    Write-MtkmLog -Level 'Success' -Message ("Categories loaded: {0}" -f $categoryCount)

    $technicianCount = 0
    foreach ($technician in @($Data.Technicians)) {
        $values = [ordered]@{
            TechnicianCode = [string]$technician.Code
            FullName       = [string]$technician.FullName
            EmailAddress   = [string]$technician.Email
            DepartmentName = [string]$technician.Department
            JobTitle       = [string]$technician.JobTitle
            IsActive       = $true
            CreatedAt      = $script:BuildDate
        }
        $id = Invoke-MtkmInsert -Database $Database -Table 'tblTechnicians' -Values $values
        $lookup.Technicians[[string]$technician.Code] = $id
        $technicianCount++
    }
    Write-MtkmLog -Level 'Success' -Message ("Technicians loaded: {0}" -f $technicianCount)

    $deviceCount = 0
    foreach ($device in @($Data.Devices)) {
        $values = [ordered]@{
            Manufacturer      = [string]$device.Manufacturer
            ModelName         = [string]$device.ModelName
            DeviceType        = [string]$device.DeviceType
            DeviceDescription = [string]$device.Description
            IsActive          = $true
        }
        $id = Invoke-MtkmInsert -Database $Database -Table 'tblDevices' -Values $values
        $lookup.Devices[("{0}|{1}" -f $device.Manufacturer, $device.ModelName)] = $id
        $deviceCount++
    }
    Write-MtkmLog -Level 'Success' -Message ("Devices loaded: {0}" -f $deviceCount)

    # Settings use update-or-insert so the two baseline rows written by
    # Build-Database.ps1 are refined rather than duplicated.
    $settingCount = 0
    foreach ($setting in @($Data.Settings)) {
        $key = [string]$setting.Key
        $value = [string]$setting.Value
        $description = [string]$setting.Description
        $keyLiteral = ConvertTo-MtkmSqlLiteral -Value $key

        $existing = $Database.OpenRecordset(
            ("SELECT SettingID FROM tblSettings WHERE SettingKey = {0}" -f $keyLiteral), 4)
        try {
            $isNew = [bool]$existing.EOF
        } finally {
            $existing.Close()
        }

        if ($isNew) {
            $values = [ordered]@{
                SettingKey         = $key
                SettingValue       = $value
                SettingDescription = $description
                UpdatedAt          = $script:BuildDate
            }
            [void](Invoke-MtkmInsert -Database $Database -Table 'tblSettings' -Values $values)
        } else {
            $Database.Execute(
                ("UPDATE tblSettings SET SettingValue = {0}, SettingDescription = {1}, UpdatedAt = {2} WHERE SettingKey = {3}" -f
                    (ConvertTo-MtkmSqlLiteral -Value $value),
                    (ConvertTo-MtkmSqlLiteral -Value $description),
                    (ConvertTo-MtkmSqlLiteral -Value $script:BuildDate),
                    $keyLiteral), 128)
        }
        $settingCount++
    }
    Write-MtkmLog -Level 'Success' -Message ("Settings applied: {0}" -f $settingCount)

    return $lookup
}
# ===========================================================================
# Documents and versions
# ===========================================================================

function Import-MtkmDocuments {
    <#
    .SYNOPSIS
        Loads tblDocuments and tblDocumentVersions from 020-documents.psd1.

    .DESCRIPTION
        Returns a lookup of document code to identity, plus a second lookup of
        "code|major.minor" to version identity, so the procedure stage can anchor
        procedure versions to the exact document revision they describe (BR-15).

    .PARAMETER Database
        The DAO Database object.

    .PARAMETER Data
        The parsed 020-documents.psd1 hashtable.

    .PARAMETER Lookup
        The reference lookup from Import-MtkmReferenceData.
    #>
    param(
        [Parameter(Mandatory)][object]$Database,
        [Parameter(Mandatory)][object]$Data,
        [Parameter(Mandatory)][hashtable]$Lookup
    )

    $documents = @{}
    $versions = @{}
    $versionCount = 0
    $publishCount = 0

    Write-MtkmStep -Number 3 -Title 'Load documents and versions'

    foreach ($document in @($Data.Documents)) {
        $code = [string]$document.Code
        $categoryId = $Lookup.Categories[[string]$document.CategoryCode]
        if (-not $categoryId) { throw "Document $code references unknown category $($document.CategoryCode)." }
        $authorId = $Lookup.Technicians[[string]$document.AuthorCode]
        if (-not $authorId) { throw "Document $code references unknown author $($document.AuthorCode)." }

        # The document row's CreatedAt is the earliest version creation date, so
        # the register ordering reflects when the document first existed.
        $earliestOffset = 0
        $firstVersion = @($document.Versions)[0]
        $earliestOffset = [int]$firstVersion.CreatedOffsetDays
        foreach ($candidate in @($document.Versions)) {
            if ([int]$candidate.CreatedOffsetDays -lt $earliestOffset) { $earliestOffset = [int]$candidate.CreatedOffsetDays }
        }

        $documentValues = [ordered]@{
            DocumentCode        = $code
            DocumentTitle       = [string]$document.Title
            DocumentDescription = [string]$document.Description
            CategoryID          = [int]$categoryId
            DocumentType        = [string]$document.DocumentType
            AuthorID            = [int]$authorId
            ReviewDueDate       = ConvertTo-MtkmSeedDate -OffsetDays ([int]$document.ReviewDueOffsetDays)
            Keywords            = [string]$document.Keywords
            CreatedAt           = Add-MtkmDays -OffsetDays $earliestOffset
            UpdatedAt           = $null
            IsArchived          = [bool]$document.IsArchived
        }

        $documentId = Invoke-MtkmInsert -Database $Database -Table 'tblDocuments' -Values $documentValues
        $documents[$code] = $documentId

        foreach ($version in @($document.Versions)) {
            $createdBy = $Lookup.Technicians[[string]$version.CreatedByCode]

            $reviewedBy = $null
            $reviewedCode = [string]$version.ReviewedByCode
            if (-not [string]::IsNullOrWhiteSpace($reviewedCode) -and $reviewedCode -ne '0') {
                $reviewedBy = $Lookup.Technicians[$reviewedCode]
            }

            $isCurrent = [bool]$version.IsCurrentPublished
            if ($isCurrent) { $publishCount++ }

            $versionValues = [ordered]@{
                DocumentID         = [int]$documentId
                MajorVersion       = [int]$version.Major
                MinorVersion       = [int]$version.Minor
                VersionStatus      = [string]$version.Status
                VersionTitle       = [string]$version.Title
                VersionSummary     = [string]$version.Summary
                DocumentContent    = [string]$version.Content
                FileLocation       = [string]$version.FileLocation
                StorageType        = [string]$version.StorageType
                ChangeSummary      = [string]$version.ChangeSummary
                CreatedByID        = $(if ($createdBy) { [int]$createdBy } else { $null })
                ReviewedByID       = $(if ($reviewedBy) { [int]$reviewedBy } else { $null })
                CreatedAt          = Add-MtkmDays -OffsetDays ([int]$version.CreatedOffsetDays)
                ReviewedAt         = ConvertTo-MtkmSeedDate -OffsetDays ([int]$version.ReviewedOffsetDays)
                ApprovedAt         = ConvertTo-MtkmSeedDate -OffsetDays ([int]$version.ApprovedOffsetDays)
                IsCurrentPublished = $isCurrent
            }

            $versionId = Invoke-MtkmInsert -Database $Database -Table 'tblDocumentVersions' -Values $versionValues
            $versions[("{0}|{1}.{2}" -f $code, $version.Major, $version.Minor)] = $versionId
            $versionCount++
        }
    }

    Write-MtkmLog -Level 'Success' -Message ("Documents loaded: {0}" -f $documents.Count)
    Write-MtkmLog -Level 'Success' -Message ("Document versions loaded: {0} ({1} flagged as the current publication)" -f $versionCount, $publishCount)

    return @{ Documents = $documents; Versions = $versions }
}
# ===========================================================================
# Procedures
# ===========================================================================

function Import-MtkmProcedures {
    <#
    .SYNOPSIS
        Loads tblProcedures, tblProcedureVersions, tblProcedureSteps and
        tblProcedureDevices from 030-procedures.psd1.

    .DESCRIPTION
        A procedure version is anchored to the document version that is currently
        published for its document, which is what makes BR-15 checkable: the SOP
        structure behind the revision a technician is reading.

    .PARAMETER DocumentData
        The parsed 020-documents.psd1 hashtable, used to find the published
        version number for each SOP-backed document.
    #>
    param(
        [Parameter(Mandatory)][object]$Database,
        [Parameter(Mandatory)][object]$Data,
        [Parameter(Mandatory)][hashtable]$Lookup,
        [Parameter(Mandatory)][object]$DocumentData,
        [Parameter(Mandatory)][hashtable]$DocumentLookup
    )

    # Map document code to its published "code|major.minor" key.
    $publishedVersionKey = @{}
    foreach ($document in @($DocumentData.Documents)) {
        foreach ($version in @($document.Versions)) {
            if ([bool]$version.IsCurrentPublished) {
                $publishedVersionKey[[string]$document.Code] = ("{0}|{1}.{2}" -f $document.Code, $version.Major, $version.Minor)
            }
        }
    }

    $procedureCount = 0
    $stepCount = 0
    $deviceLinkCount = 0

    Write-MtkmStep -Number 4 -Title 'Load procedures, steps and device coverage'

    foreach ($procedure in @($Data.Procedures)) {
        $code = [string]$procedure.Code
        $documentCode = [string]$procedure.DocumentCode

        $documentId = $DocumentLookup.Documents[$documentCode]
        if (-not $documentId) { throw "Procedure $code references unknown document $documentCode." }

        $versionKey = $publishedVersionKey[$documentCode]
        if (-not $versionKey) { throw "Document $documentCode has no published version, so procedure $code cannot be anchored (BR-15)." }
        $documentVersionId = $DocumentLookup.Versions[$versionKey]
        if (-not $documentVersionId) { throw "Published version $versionKey not found for procedure $code." }

        $procedureValues = [ordered]@{
            DocumentID    = [int]$documentId
            ProcedureCode = $code
            CreatedAt     = $script:BuildDate
            IsActive      = ([string]$procedure.Status -eq 'Approved')
        }
        $procedureId = Invoke-MtkmInsert -Database $Database -Table 'tblProcedures' -Values $procedureValues

        $procedureVersionValues = [ordered]@{
            ProcedureID         = [int]$procedureId
            VersionID           = [int]$documentVersionId
            ProcedureObjective  = [string]$procedure.Objective
            ProcedureScope      = [string]$procedure.Scope
            Symptoms            = [string]$procedure.Symptoms
            PossibleCauses      = [string]$procedure.PossibleCauses
            Prerequisites       = [string]$procedure.Prerequisites
            EscalationCriteria  = [string]$procedure.Escalation
            ExpectedOutcome     = [string]$procedure.Expected
            RequiredTools       = [string]$procedure.RequiredTools
            EstimatedMinutes    = [int]$procedure.EstimatedMinutes
        }
        $procedureVersionId = Invoke-MtkmInsert -Database $Database -Table 'tblProcedureVersions' -Values $procedureVersionValues

        foreach ($step in @($procedure.Steps)) {
            $stepValues = [ordered]@{
                ProcedureVersionID = [int]$procedureVersionId
                StepNumber         = [int]$step.Number
                StepTitle          = [string]$step.Title
                StepInstructions   = [string]$step.Instructions
                ExpectedResult     = [string]$step.ExpectedResult
                IsMandatory        = [bool]$step.IsMandatory
            }
            [void](Invoke-MtkmInsert -Database $Database -Table 'tblProcedureSteps' -Values $stepValues)
            $stepCount++
        }

        foreach ($deviceKey in @($procedure.Devices)) {
            $deviceId = $Lookup.Devices[[string]$deviceKey]
            if (-not $deviceId) {
                # A device named by a procedure but absent from the reference set
                # is a seed defect, not something to silently drop.
                throw "Procedure $code references unknown device $deviceKey."
            }
            $deviceValues = [ordered]@{
                ProcedureVersionID = [int]$procedureVersionId
                DeviceID           = [int]$deviceId
            }
            [void](Invoke-MtkmInsert -Database $Database -Table 'tblProcedureDevices' -Values $deviceValues)
            $deviceLinkCount++
        }

        $procedureCount++
    }

    Write-MtkmLog -Level 'Success' -Message ("Procedures loaded: {0}" -f $procedureCount)
    Write-MtkmLog -Level 'Success' -Message ("Procedure steps loaded: {0}" -f $stepCount)
    Write-MtkmLog -Level 'Success' -Message ("Procedure device links loaded: {0}" -f $deviceLinkCount)

    return @{ Procedures = $procedureCount; Steps = $stepCount; DeviceLinks = $deviceLinkCount }
}
# ===========================================================================
# Salesforce reference cases and their procedure links
# ===========================================================================

function Import-MtkmCases {
    <#
    .SYNOPSIS
        Loads tblReferenceCases and tblCaseProcedures from 040-cases.psd1.

    .DESCRIPTION
        Only the columns the Salesforce CSV contract actually delivers are stored.
        The richer scenario fields in the seed file (account, contact, owner, case
        type, origin, resolution) are narrative annotations and are deliberately
        not persisted - see the script header.

        Procedure versions are resolved by querying the database rather than by
        threading another return value through the procedure stage, because the
        association is a genuine many-to-many lookup by code.

    .PARAMETER Lookup
        The reference lookup from Import-MtkmReferenceData.
    #>
    param(
        [Parameter(Mandatory)][object]$Database,
        [Parameter(Mandatory)][object]$Data
    )

    Write-MtkmStep -Number 5 -Title 'Load Salesforce reference cases'

    # Resolve procedure code to the procedure version that carries its SOP content.
    $procedureVersionByCode = @{}
    $procedureRecordset = $Database.OpenRecordset(
        'SELECT p.ProcedureCode, pv.ProcedureVersionID FROM tblProcedures p INNER JOIN tblProcedureVersions pv ON p.ProcedureID = pv.ProcedureID', 4)
    try {
        while (-not $procedureRecordset.EOF) {
            $procedureVersionByCode[[string]$procedureRecordset.Fields['ProcedureCode'].Value] =
                [int]$procedureRecordset.Fields['ProcedureVersionID'].Value
            $procedureRecordset.MoveNext()
        }
    } finally {
        $procedureRecordset.Close()
    }

    $caseIds = @{}
    $caseCount = 0
    foreach ($case in @($Data.Cases)) {
        $caseNumber = [string]$case.CaseNumber
        $openedOffset = [int]$case.OpenedOffsetDays
        $closedOffset = [int]$case.ClosedOffsetDays

        $values = [ordered]@{
            SalesforceID     = [string]$case.SalesforceId
            CaseNumber       = $caseNumber
            CaseSubject      = [string]$case.Subject
            CaseDescription  = [string]$case.Description
            CaseStatus       = [string]$case.Status
            CasePriority     = [string]$case.Priority
            CategoryID       = $null
            CreatedDate      = Add-MtkmDays -OffsetDays $openedOffset
            ClosedDate       = $(if ($closedOffset -eq 0) { $null } else { Add-MtkmDays -OffsetDays $closedOffset })
            SourceModifiedAt = Add-MtkmDays -OffsetDays $openedOffset
            ImportedAt       = $script:BuildDate
            IsArchived       = $false
        }

        $caseIds[$caseNumber] = Invoke-MtkmInsert -Database $Database -Table 'tblReferenceCases' -Values $values
        $caseCount++
    }
    Write-MtkmLog -Level 'Success' -Message ("Reference cases loaded: {0}" -f $caseCount)

    Write-MtkmStep -Number 6 -Title 'Load case-to-procedure associations'

    $associationCount = 0
    foreach ($association in @($Data.Associations)) {
        $caseNumber = [string]$association.CaseNumber
        $procedureCode = [string]$association.ProcedureCode

        $caseId = $caseIds[$caseNumber]
        if (-not $caseId) { throw "Association references unknown case $caseNumber." }

        $procedureVersionId = $procedureVersionByCode[$procedureCode]
        if (-not $procedureVersionId) { throw "Association references unknown procedure $procedureCode." }

        $values = [ordered]@{
            ReferenceCaseID    = [int]$caseId
            ProcedureVersionID = [int]$procedureVersionId
            AssociationNotes   = [string]$association.Outcome
            LinkedAt           = $script:BuildDate
            LinkedByID         = $null
        }
        [void](Invoke-MtkmInsert -Database $Database -Table 'tblCaseProcedures' -Values $values)
        $associationCount++
    }
    Write-MtkmLog -Level 'Success' -Message ("Case-procedure associations loaded: {0}" -f $associationCount)

    return @{ Cases = $caseCount; Associations = $associationCount }
}
# ===========================================================================
# Run
# ===========================================================================

Write-MtkmStep -Number 1 -Title 'Parse the seed files'

$seedDirectory = Get-MtkmPath -RelativePath $config.SeedDirectory
$referencePath = Join-Path $seedDirectory '010-reference.psd1'
$documentsPath = Join-Path $seedDirectory '020-documents.psd1'
$proceduresPath = Join-Path $seedDirectory '030-procedures.psd1'
$casesPath = Join-Path $seedDirectory '040-cases.psd1'

foreach ($required in @($referencePath, $documentsPath, $proceduresPath, $casesPath)) {
    if (-not (Test-Path -LiteralPath $required)) { throw "Seed file not found: $required" }
}

$referenceData = Import-PowerShellDataFile -LiteralPath $referencePath
$documentData = Import-PowerShellDataFile -LiteralPath $documentsPath
$procedureData = Import-PowerShellDataFile -LiteralPath $proceduresPath
$caseData = Import-PowerShellDataFile -LiteralPath $casesPath

# Expected volumes are computed from the seed files themselves, so the check
# proves "everything parsed was written" rather than comparing against a number
# somebody had to remember to update.
$expectedDocuments = @($documentData.Documents).Count
$expectedVersions = 0
foreach ($document in @($documentData.Documents)) { $expectedVersions += @($document.Versions).Count }

$expectedSteps = 0
$expectedDeviceLinks = 0
foreach ($procedure in @($procedureData.Procedures)) {
    $expectedSteps += @($procedure.Steps).Count
    $expectedDeviceLinks += @($procedure.Devices).Count
}

Write-MtkmLog -Level 'Info' -Message ("Build date (offset origin): {0:yyyy-MM-dd}" -f $script:BuildDate)
Write-MtkmLog -Level 'Info' -Message ("Expected: {0} categories, {1} technicians, {2} devices" -f @($referenceData.Categories).Count, @($referenceData.Technicians).Count, @($referenceData.Devices).Count)
Write-MtkmLog -Level 'Info' -Message ("Expected: {0} documents, {1} versions, {2} procedures, {3} steps, {4} device links" -f $expectedDocuments, $expectedVersions, @($procedureData.Procedures).Count, $expectedSteps, $expectedDeviceLinks)
Write-MtkmLog -Level 'Info' -Message ("Expected: {0} cases, {1} associations" -f @($caseData.Cases).Count, @($caseData.Associations).Count)

if ($WhatIf) {
    Write-MtkmLog -Level 'Info' -Message 'WhatIf: the seed files parsed cleanly; no database change was made.'
    return
}

$DatabasePath = Get-MtkmTargetDatabase -Explicit $DatabasePath -BaseRelative $config.BuildDirectory
Write-MtkmLog -Level 'Info' -Message ("Target database: {0}" -f $DatabasePath)

# Seeding is pure DAO: INSERT statements and @@IDENTITY lookups. It therefore
# runs with full Access and with the Access Runtime / ACE engine alike.
$capability = Get-MtkmBuildCapability
if ($capability.Mode -eq 'None') {
    Write-MtkmLog -Level 'Error' -Message $capability.Reason
    throw 'Cannot seed the database: neither Microsoft Access COM nor the ACE engine is available.'
}

$useAce = ($capability.Mode -eq 'DataOnly')
Write-MtkmLog -Level 'Info' -Message ("Engine: {0}" -f $(if ($useAce) { 'ACE through DAO' } else { 'Microsoft Access COM' }))

$session = $null
$aceSession = $null
$summary = [ordered]@{}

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

    $lookup = Import-MtkmReferenceData -Database $db -Data $referenceData
    $documentLookup = Import-MtkmDocuments -Database $db -Data $documentData -Lookup $lookup
    $procedureSummary = Import-MtkmProcedures -Database $db -Data $procedureData -Lookup $lookup -DocumentData $documentData -DocumentLookup $documentLookup
    $caseSummary = Import-MtkmCases -Database $db -Data $caseData

    $summary['Documents'] = $documentLookup.Documents.Count
    $summary['Versions'] = $documentLookup.Versions.Count
    $summary['Procedures'] = $procedureSummary.Procedures
    $summary['Steps'] = $procedureSummary.Steps
    $summary['DeviceLinks'] = $procedureSummary.DeviceLinks
    $summary['Cases'] = $caseSummary.Cases
    $summary['Associations'] = $caseSummary.Associations

    # Record the seed as an import run so its provenance is visible in the
    # application itself, not only in the build log.
    $importValues = [ordered]@{
        FileName     = 'database/seeds (synthetic demonstration data)'
        StartedAt    = Get-Date
        CompletedAt  = Get-Date
        TotalRows    = $expectedDocuments + $expectedVersions + $expectedSteps + @($caseData.Cases).Count
        InsertedRows = $expectedDocuments + $expectedVersions + $expectedSteps + @($caseData.Cases).Count
        UpdatedRows  = 0
        SkippedRows  = 0
        RejectedRows = 0
        ImportStatus = 'Completed'
        ImportNotes  = 'Seeded from the versioned seed files. All content is synthetic and fictional.'
    }
    [void](Invoke-MtkmInsert -Database $db -Table 'tblImportHistory' -Values $importValues)

    Write-MtkmStep -Number 7 -Title 'Verify the loaded volumes'

    $checks = @(
        [pscustomobject]@{ Table = 'tblCategories'; Expected = @($referenceData.Categories).Count },
        [pscustomobject]@{ Table = 'tblTechnicians'; Expected = @($referenceData.Technicians).Count },
        [pscustomobject]@{ Table = 'tblDevices'; Expected = @($referenceData.Devices).Count },
        [pscustomobject]@{ Table = 'tblDocuments'; Expected = $expectedDocuments },
        [pscustomobject]@{ Table = 'tblDocumentVersions'; Expected = $expectedVersions },
        [pscustomobject]@{ Table = 'tblProcedures'; Expected = @($procedureData.Procedures).Count },
        [pscustomobject]@{ Table = 'tblProcedureSteps'; Expected = $expectedSteps },
        [pscustomobject]@{ Table = 'tblProcedureDevices'; Expected = $expectedDeviceLinks },
        [pscustomobject]@{ Table = 'tblReferenceCases'; Expected = @($caseData.Cases).Count },
        [pscustomobject]@{ Table = 'tblCaseProcedures'; Expected = @($caseData.Associations).Count }
    )

    $mismatches = 0
    foreach ($check in $checks) {
        $recordset = $db.OpenRecordset(("SELECT Count(*) AS Total FROM {0}" -f $check.Table), 4)
        try { $actual = [int]$recordset.Fields['Total'].Value } finally { $recordset.Close() }

        if ($actual -eq $check.Expected) {
            Write-MtkmLog -Level 'Success' -Message ("{0,-22} {1,4} rows" -f $check.Table, $actual)
        } else {
            $mismatches++
            Write-MtkmLog -Level 'Error' -Message ("{0,-22} {1,4} rows, expected {2}" -f $check.Table, $actual, $check.Expected)
        }
    }

    if ($mismatches -gt 0) {
        throw ("{0} table(s) hold a different number of rows than the seed declares." -f $mismatches)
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

Write-MtkmLog -Level 'Success' -Message 'Seed-Database.ps1 completed.'

[pscustomobject]@{
    DatabasePath = $DatabasePath
    BuildDate    = $script:BuildDate
    Volumes      = [pscustomobject]$summary
}
