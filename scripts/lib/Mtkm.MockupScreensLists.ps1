<#
.SYNOPSIS
    The list screens: register, SOPs, reference cases, import history, settings and categories.

.DESCRIPTION
    One function per screen. Each receives the rows already read from the built database and writes
    one PNG. Nothing here reads the database, so a screen can be re-rendered against different data
    without touching DAO.

    The layout is the one the running dashboard establishes: window band, title, subtitle, a filter
    row, a grid, and a status bar that states what the grid is showing.
#>

Set-StrictMode -Version Latest

function New-MtkmMockupDocumentRegister {
    <#
    .SYNOPSIS
        frmDocuments - the document register, the screen every other module is reached from.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Data,
        [Parameter(Mandatory)][string]$Path
    )

    $frame = New-MtkmMockupFrame -Title 'Document register' `
        -Subtitle 'Every document, its current version and where it stands in the review cycle' `
        -Caption 'MTKM - Documents' -Active 'Documents'
    $canvas = $frame.Canvas

    $left = $frame.X
    $width = $frame.ContentWidth
    $row = $frame.Y + 4

    Add-MtkmMockupInput -Canvas $canvas -X $left -Y $row -Width 330 -Kind Search -Text 'Search code, title or keyword' -Label 'Search'
    Add-MtkmMockupInput -Canvas $canvas -X ($left + 342) -Y $row -Width 190 -Kind Combo -Text 'All categories' -Label 'Category'
    Add-MtkmMockupInput -Canvas $canvas -X ($left + 544) -Y $row -Width 165 -Kind Combo -Text 'All statuses' -Label 'Status'
    Add-MtkmMockupInput -Canvas $canvas -X ($left + 721) -Y $row -Width 150 -Kind Check -Text 'Include archived'
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 268) -Y $row -Width 128 -Text 'New document' -Kind Primary
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 132) -Y $row -Width 132 -Text 'Open in details'

    $tableTop = Add-MtkmMockupSection -Canvas $canvas -X $left -Y ($row + 48) -Width $width `
        -Title 'Documents' -Hint ("{0} of {1} shown - archived excluded (BR-18)" -f 18, $Data.Documents.Count)

    $columns = @(
        @{ Header = 'Code';          Field = 'DocumentCode';   Width = 108 },
        @{ Header = 'Title';         Field = 'DocumentTitle' },
        @{ Header = 'Category';      Field = 'CategoryName';   Width = 150 },
        @{ Header = 'Version';       Field = 'CurrentVersion'; Width = 76 },
        @{ Header = 'Status';        Field = 'CurrentStatus';  Width = 118 },
        @{ Header = 'Author';        Field = 'AuthorName';     Width = 124 },
        @{ Header = 'Review due';    Field = 'ReviewDueDate';  Width = 96 }
    )

    $bottom = Add-MtkmMockupTable -Canvas $canvas -X $left -Y $tableTop -Width $width -Columns $columns `
        -Rows $Data.Documents -MaxRows 18 -PillStatus -StatusField 'CurrentStatus'

    Add-MtkmMockupStatusBar -Canvas $canvas -Text 'Ready. Double-click a row to open the document, its versions and its audit trail.' `
        -Right 'Record 1 of 30'
    Save-MtkmMockupCanvas -Canvas $canvas -Path $Path
    return $bottom
}

function New-MtkmMockupProcedureRegister {
    <#
    .SYNOPSIS
        frmProcedures - the SOP register, with coverage in steps and devices.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Data,
        [Parameter(Mandatory)][string]$Path
    )

    $frame = New-MtkmMockupFrame -Title 'Standard operating procedures' `
        -Subtitle 'SOPs with their version, approval state and the coverage of their steps' `
        -Caption 'MTKM - Procedures' -Active 'Procedures'
    $canvas = $frame.Canvas

    $left = $frame.X
    $width = $frame.ContentWidth
    $row = $frame.Y + 4

    Add-MtkmMockupInput -Canvas $canvas -X $left -Y $row -Width 320 -Kind Search -Text 'Search SOP code or title' -Label 'Search'
    Add-MtkmMockupInput -Canvas $canvas -X ($left + 332) -Y $row -Width 190 -Kind Combo -Text 'All categories' -Label 'Category'
    Add-MtkmMockupInput -Canvas $canvas -X ($left + 534) -Y $row -Width 165 -Kind Combo -Text 'Published only' -Label 'Version state'
    Add-MtkmMockupInput -Canvas $canvas -X ($left + 712) -Y $row -Width 140 -Kind Check -Text 'Active only'
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 150) -Y $row -Width 150 -Text 'Open procedure'

    $tableTop = Add-MtkmMockupSection -Canvas $canvas -X $left -Y ($row + 48) -Width $width `
        -Title 'Procedures' -Hint ("{0} SOPs - one published version per document (BR-10)" -f $Data.Procedures.Count)

    $columns = @(
        @{ Header = 'Code';        Field = 'ProcedureCode';  Width = 92 },
        @{ Header = 'Title';       Field = 'DocumentTitle' },
        @{ Header = 'Category';    Field = 'CategoryName';   Width = 158 },
        @{ Header = 'Version';     Field = 'VersionNumber';  Width = 74 },
        @{ Header = 'Status';      Field = 'VersionStatus';  Width = 100 },
        @{ Header = 'Steps';       Field = 'StepCount';      Width = 58 },
        @{ Header = 'Devices';     Field = 'DeviceCount';    Width = 66 },
        @{ Header = 'Est. min';    Field = 'EstimatedMinutes'; Width = 64 },
        @{ Header = 'Author';      Field = 'AuthorName';     Width = 142 }
    )

    $bottom = Add-MtkmMockupTable -Canvas $canvas -X $left -Y $tableTop -Width $width -Columns $columns `
        -Rows $Data.Procedures -MaxRows 18 -PillStatus -StatusField 'VersionStatus'

    Add-MtkmMockupStatusBar -Canvas $canvas -Text 'Ready. A procedure opens on its steps; promoting a version demotes the previous one in one transaction.' `
        -Right 'Record 1 of 20'
    Save-MtkmMockupCanvas -Canvas $canvas -Path $Path
    return $bottom
}

function New-MtkmMockupReferenceCases {
    <#
    .SYNOPSIS
        frmReferenceCases - the cases imported from Salesforce, with how many SOPs each one uses.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Data,
        [Parameter(Mandatory)][string]$Path
    )

    $frame = New-MtkmMockupFrame -Title 'Reference cases' `
        -Subtitle 'Cases imported from Salesforce, and the SOPs that were linked to each one' `
        -Caption 'MTKM - Reference cases' -Active 'Reference cases'
    $canvas = $frame.Canvas

    $left = $frame.X
    $width = $frame.ContentWidth
    $row = $frame.Y + 4

    # The filter row has to stop short of the command buttons: at 140px the check box ran under them.
    Add-MtkmMockupInput -Canvas $canvas -X $left -Y $row -Width 300 -Kind Search -Text 'Search case number, subject or account' -Label 'Search'
    Add-MtkmMockupInput -Canvas $canvas -X ($left + 312) -Y $row -Width 130 -Kind Combo -Text 'All statuses' -Label 'Status'
    Add-MtkmMockupInput -Canvas $canvas -X ($left + 454) -Y $row -Width 130 -Kind Combo -Text 'All priorities' -Label 'Priority'
    Add-MtkmMockupInput -Canvas $canvas -X ($left + 596) -Y $row -Width 120 -Kind Check -Text 'Include archived'
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 212) -Y $row -Width 100 -Text 'Link SOP'
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 104) -Y $row -Width 104 -Text 'Open case'

    $tableTop = Add-MtkmMockupSection -Canvas $canvas -X $left -Y ($row + 48) -Width $width `
        -Title 'Cases' -Hint ("{0} cases - {1} linked SOPs in total" -f $Data.Cases.Count, (($Data.Cases | Measure-Object -Property LinkedProcedureCount -Sum).Sum))

    $columns = @(
        @{ Header = 'Case';        Field = 'CaseNumber';  Width = 96 },
        @{ Header = 'Subject';     Field = 'CaseSubject' },
        @{ Header = 'Status';      Field = 'CaseStatus';  Width = 112 },
        @{ Header = 'Priority';    Field = 'CasePriority'; Width = 76 },
        @{ Header = 'Category';    Field = 'CategoryName'; Width = 132 },
        @{ Header = 'Opened';      Field = 'CreatedDate';  Width = 90 },
        @{ Header = 'Linked SOPs'; Field = 'LinkedProcedureCount'; Width = 96 }
    )

    $bottom = Add-MtkmMockupTable -Canvas $canvas -X $left -Y $tableTop -Width $width -Columns $columns `
        -Rows $Data.Cases -MaxRows 18 -PillStatus -StatusField 'CaseStatus'

    Add-MtkmMockupStatusBar -Canvas $canvas -Text 'Ready. Linking a case to a published SOP is recorded in the audit log (BR-26).' `
        -Right 'Record 1 of 30'
    Save-MtkmMockupCanvas -Canvas $canvas -Path $Path
    return $bottom
}

function New-MtkmMockupImportHistory {
    <#
    .SYNOPSIS
        frmImportHistory - one line per CSV import, with its row accounting and its errors.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Data,
        [Parameter(Mandatory)][string]$Path
    )

    $frame = New-MtkmMockupFrame -Title 'Import history' `
        -Subtitle 'Every Salesforce CSV import, what it inserted, what it skipped and what it rejected' `
        -Caption 'MTKM - Import history' -Active 'Import'
    $canvas = $frame.Canvas

    $left = $frame.X
    $width = $frame.ContentWidth
    $row = $frame.Y + 4

    Add-MtkmMockupInput -Canvas $canvas -X $left -Y $row -Width 200 -Kind Combo -Text 'All outcomes' -Label 'Status'
    Add-MtkmMockupInput -Canvas $canvas -X ($left + 212) -Y $row -Width 180 -Kind TextBox -Text '2026-10-01' -Label 'From'
    Add-MtkmMockupInput -Canvas $canvas -X ($left + 404) -Y $row -Width 180 -Kind TextBox -Text '2026-12-10' -Label 'To'
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 252) -Y $row -Width 120 -Text 'View errors'
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 124) -Y $row -Width 124 -Text 'New import' -Kind Primary

    $tableTop = Add-MtkmMockupSection -Canvas $canvas -X $left -Y ($row + 48) -Width $width `
        -Title 'Import runs' -Hint 'Ordered by start time, newest first'

    $columns = @(
        @{ Header = 'File';        Field = 'FileName';      Width = 250 },
        @{ Header = 'Started';     Field = 'StartedAt';     Width = 132 },
        @{ Header = 'Seconds';     Field = 'DurationSeconds'; Width = 74 },
        @{ Header = 'Rows';        Field = 'TotalRows';     Width = 66 },
        @{ Header = 'Inserted';    Field = 'InsertedRows';  Width = 78 },
        @{ Header = 'Updated';     Field = 'UpdatedRows';   Width = 76 },
        @{ Header = 'Skipped';     Field = 'SkippedRows';   Width = 74 },
        @{ Header = 'Rejected';    Field = 'RejectedRows';  Width = 78 },
        @{ Header = 'Status';      Field = 'ImportStatus';  Width = 92 }
    )

    $bottom = Add-MtkmMockupTable -Canvas $canvas -X $left -Y $tableTop -Width $width -Columns $columns `
        -Rows $Data.Imports -MaxRows 12 -PillStatus -StatusField 'ImportStatus'

    # What the run in the first row did, read from its own summary query.
    $detailTop = $bottom + 22
    $detailTop = Add-MtkmMockupSection -Canvas $canvas -X $left -Y $detailTop -Width $width `
        -Title 'Summary of the selected run' -Hint 'qryImportSummary'
    Add-MtkmMockupField -Canvas $canvas -X $left -Y ($detailTop + 20) -Width 270 -Label 'Outcome' -Value ($Data.ImportSummaryHeader.ImportStatus) -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 282) -Y ($detailTop + 20) -Width 270 -Label 'Notes' -Value ($Data.ImportSummaryHeader.ImportNotes) -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 564) -Y ($detailTop + 20) -Width 270 -Label 'Errors recorded' -Value ([string]$Data.ImportSummaryHeader.ErrorCount) -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 846) -Y ($detailTop + 20) -Width 270 -Label 'Duration' -Value (("{0} s" -f $Data.ImportSummaryHeader.DurationSeconds)) -Kind ReadOnly

    # The errors of that run, so an empty lower half means "no errors", not "nothing here".
    $errorsTop = Add-MtkmMockupSection -Canvas $canvas -X $left -Y ($detailTop + 66) -Width $width `
        -Title 'Errors of the selected run' -Hint 'qryImportErrors'
    $errorColumns = @(
        @{ Header = 'Row';     Field = 'RowNumber';  Width = 70 },
        @{ Header = 'Source';  Field = 'SourceIdentifier'; Width = 170 },
        @{ Header = 'Code';    Field = 'ErrorCode';  Width = 120 },
        @{ Header = 'Description'; Field = 'ErrorDescription' }
    )

    # A run with no errors states that once, in its own empty state; drawing an empty grid first and
    # a sentence under it says the same thing twice.
    if ($Data.ImportErrors.Count -gt 0) {
        $errorBottom = Add-MtkmMockupTable -Canvas $canvas -X $left -Y $errorsTop -Width $width -Columns $errorColumns `
            -Rows $Data.ImportErrors -MaxRows 8
    } else {
        # Same column resolver the grid uses, so the empty state's header lines up with the table
        # that would replace it the moment the run has an error in it.
        $errorLayout = Get-MtkmMockupColumnLayout -Columns $errorColumns -Width $width
        Add-MtkmMockupRectangle -Canvas $canvas -X $left -Y $errorsTop -Width $width -Height 26 -Fill 'HeaderBand' -Line 'Border'
        $cursor = $left
        foreach ($entry in $errorLayout) {
            Add-MtkmMockupText -Canvas $canvas -Text $entry.Header -X ($cursor + 9) -Y $errorsTop -Width ($entry.Width - 13) -Height 26 -Size 8 -Style Bold -Color '#33414E'
            $cursor += $entry.Width
        }
        $errorBottom = $errorsTop + 26
        Add-MtkmMockupRectangle -Canvas $canvas -X $left -Y $errorBottom -Width $width -Height 34 -Fill 'Surface' -Line 'Border'
        Add-MtkmMockupText -Canvas $canvas -Text ('This run rejected no rows: the import reported {0} errors and wrote every row it read.' -f $Data.ImportSummaryHeader.ErrorCount) `
            -X ($left + 10) -Y $errorBottom -Width ($width - 20) -Height 34 -Size 8.5 -Color 'TextMuted'
        $errorBottom += 34
    }

    # What the run staged, first rows only: the staging table is the import's own working set and
    # the screen has to show that the rows exist rather than leave the lower half blank.
    $stagingHint = if ($Data.ImportStaging.Count -eq 0) {
        'no staging rows retained'
    } else {
        "{0} of {1} staged rows" -f $Data.ImportStaging.Count, $Data.ImportSummaryHeader.TotalRows
    }
    $stagingTop = Add-MtkmMockupSection -Canvas $canvas -X $left -Y ($errorBottom + 22) -Width $width `
        -Title 'Rows staged by the selected run' -Hint $stagingHint
    $stagingColumns = @(
        @{ Header = 'Row';         Field = 'SourceRowNumber';  Width = 64 },
        @{ Header = 'Salesforce ID'; Field = 'RawSalesforceID'; Width = 150 },
        @{ Header = 'Case';        Field = 'RawCaseNumber';    Width = 96 },
        @{ Header = 'Subject';     Field = 'RawSubject' },
        @{ Header = 'Status';      Field = 'RawStatus';        Width = 96 },
        @{ Header = 'Validation';  Field = 'ValidationStatus'; Width = 100 }
    )
    if ($Data.ImportStaging.Count -gt 0) {
        Add-MtkmMockupTable -Canvas $canvas -X $left -Y $stagingTop -Width $width -Columns $stagingColumns `
            -Rows $Data.ImportStaging -MaxRows 6 | Out-Null
    } else {
        # "No records match the current filters" is wrong here: this panel has no filters at all.
        $stagingLayout = Get-MtkmMockupColumnLayout -Columns $stagingColumns -Width $width
        Add-MtkmMockupRectangle -Canvas $canvas -X $left -Y $stagingTop -Width $width -Height 26 -Fill 'HeaderBand' -Line 'Border'
        $cursor = $left
        foreach ($entry in $stagingLayout) {
            Add-MtkmMockupText -Canvas $canvas -Text $entry.Header -X ($cursor + 9) -Y $stagingTop -Width ($entry.Width - 13) -Height 26 -Size 8 -Style Bold -Color '#33414E'
            $cursor += $entry.Width
        }
        Add-MtkmMockupRectangle -Canvas $canvas -X $left -Y ($stagingTop + 26) -Width $width -Height 34 -Fill 'Surface' -Line 'Border'
        Add-MtkmMockupText -Canvas $canvas -Text 'No staging rows were retained for this run.' `
            -X ($left + 10) -Y ($stagingTop + 26) -Width ($width - 20) -Height 34 -Size 8.5 -Color 'TextMuted'
    }

    Add-MtkmMockupStatusBar -Canvas $canvas -Text 'Ready. Rejected rows never reach the case table; they are listed under View errors.' `
        -Right 'Record 1 of 1'
    Save-MtkmMockupCanvas -Canvas $canvas -Path $Path
    return $detailTop
}

function New-MtkmMockupSettings {
    <#
    .SYNOPSIS
        frmSettings - the runtime settings tblSettings carries, with their edit affordances.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Data,
        [Parameter(Mandatory)][string]$Path
    )

    $frame = New-MtkmMockupFrame -Title 'Settings' `
        -Subtitle 'Runtime values the application reads at start-up, stored in tblSettings' `
        -Caption 'MTKM - Settings' -Active 'Settings'
    $canvas = $frame.Canvas

    $left = $frame.X
    $width = $frame.ContentWidth
    $row = $frame.Y + 4

    Add-MtkmMockupInput -Canvas $canvas -X $left -Y $row -Width 300 -Kind Search -Text 'Search key or description' -Label 'Search'
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 128) -Y $row -Width 128 -Text 'Save changes' -Kind Primary

    $tableTop = Add-MtkmMockupSection -Canvas $canvas -X $left -Y ($row + 48) -Width $width `
        -Title 'Settings' -Hint ("{0} keys" -f $Data.Settings.Count)

    $columns = @(
        @{ Header = 'Key';          Field = 'SettingKey';         Width = 230 },
        @{ Header = 'Value';        Field = 'SettingValue';       Width = 300 },
        @{ Header = 'Description';  Field = 'SettingDescription' },
        @{ Header = 'Updated';      Field = 'UpdatedAt';          Width = 104 }
    )

    $bottom = Add-MtkmMockupTable -Canvas $canvas -X $left -Y $tableTop -Width $width -Columns $columns `
        -Rows $Data.Settings -MaxRows 12

    # The selected key, editable: the grid alone left the lower half of the screen empty.
    $selected = $Data.Settings[0]
    $selectedTop = Add-MtkmMockupSection -Canvas $canvas -X $left -Y ($bottom + 18) -Width $width `
        -Title 'Selected setting' -Hint 'qrySettingsList'
    $fieldTop = $selectedTop + 40
    Add-MtkmMockupField -Canvas $canvas -X $left -Y $fieldTop -Width 320 -Label 'Key' -Value (Get-MtkmMockupCellValue -Row $selected -Field 'SettingKey') -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 332) -Y $fieldTop -Width 320 -Label 'Value' -Value (Get-MtkmMockupCellValue -Row $selected -Field 'SettingValue') -Kind Input
    Add-MtkmMockupField -Canvas $canvas -X ($left + 664) -Y $fieldTop -Width ($width - 664) -Label 'Description' -Value (Get-MtkmMockupCellValue -Row $selected -Field 'SettingDescription') -Kind ReadOnly

    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 240) -Y ($fieldTop + 50) -Width 112 -Text 'Save changes' -Kind Primary
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 120) -Y ($fieldTop + 50) -Width 120 -Text 'Revert'
    Add-MtkmMockupText -Canvas $canvas -X $left -Y ($fieldTop + 50) -Width ($width - 260) -Height 27 -Size 8.5 -Color 'TextMuted' `
        -Text 'A blank required value is refused on save; the change is written to the audit log with the user and the time.'

    Add-MtkmMockupStatusBar -Canvas $canvas -Text 'Ready. A blank required value is refused on save, and the change is written to the audit log.' `
        -Right 'Record 1 of 9'
    Save-MtkmMockupCanvas -Canvas $canvas -Path $Path
    return $bottom
}

function New-MtkmMockupCategories {
    <#
    .SYNOPSIS
        frmCategories - the category vocabulary and how many documents each one holds.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Data,
        [Parameter(Mandatory)][string]$Path
    )

    $frame = New-MtkmMockupFrame -Title 'Categories and lookups' `
        -Subtitle 'The controlled vocabulary documents, SOPs and cases are classified with' `
        -Caption 'MTKM - Categories' -Active 'Categories'
    $canvas = $frame.Canvas

    $left = $frame.X
    $width = $frame.ContentWidth
    $row = $frame.Y + 4

    Add-MtkmMockupInput -Canvas $canvas -X $left -Y $row -Width 230 -Kind Combo -Text 'Document categories' -Label 'Vocabulary'
    Add-MtkmMockupInput -Canvas $canvas -X ($left + 242) -Y $row -Width 150 -Kind Check -Text 'Show inactive'
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 268) -Y $row -Width 128 -Text 'New category'
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 132) -Y $row -Width 132 -Text 'Save changes' -Kind Primary

    $half = [Math]::Floor(($width - 24) / 2)

    $tableTop = Add-MtkmMockupSection -Canvas $canvas -X $left -Y ($row + 48) -Width $half `
        -Title 'Categories' -Hint ("{0} rows" -f $Data.Categories.Count)

    $columns = @(
        @{ Header = 'Code';      Field = 'CategoryCode'; Width = 96 },
        @{ Header = 'Name';      Field = 'CategoryName' },
        @{ Header = 'Active';    Field = 'IsActive';     Width = 70 }
    )
    $bottom = Add-MtkmMockupTable -Canvas $canvas -X $left -Y $tableTop -Width $half -Columns $columns `
        -Rows $Data.Categories -MaxRows 12

    $rightX = $left + $half + 24
    # No hint here: the query name is longer than the column and ran into the grid header.
    $countTop = Add-MtkmMockupSection -Canvas $canvas -X $rightX -Y ($row + 48) -Width $half `
        -Title 'Documents per category'

    $countColumns = @(
        @{ Header = 'Category';    Field = 'CategoryName' },
        @{ Header = 'Documents';   Field = 'DocumentCount'; Width = 110 }
    )
    Add-MtkmMockupTable -Canvas $canvas -X $rightX -Y $countTop -Width $half -Columns $countColumns `
        -Rows $Data.CategoryCounts -MaxRows 12 | Out-Null

    Add-MtkmMockupStatusBar -Canvas $canvas -Text 'Ready. A category in use by a document cannot be deactivated until it is reclassified.' `
        -Right 'Vocabulary: 8 categories'
    Save-MtkmMockupCanvas -Canvas $canvas -Path $Path
    return $bottom
}
