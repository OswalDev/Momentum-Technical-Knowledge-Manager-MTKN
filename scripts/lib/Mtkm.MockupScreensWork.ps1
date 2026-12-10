<#
.SYNOPSIS
    The working screens: the Salesforce import, the report centre and one exported report page.

.DESCRIPTION
    Same language as the rest of the set - window band, title, sections, hairline grids - with the
    three shapes this group needs: a left-hand step list with a mapping table, a card per report, and
    a page of paper for the exported PDF.
#>

Set-StrictMode -Version Latest

function New-MtkmMockupSalesforceImport {
    <#
    .SYNOPSIS
        frmImportSalesforce - pick a CSV, confirm the mapping, look at the rows, import them.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Data,
        [Parameter(Mandatory)][string]$Path
    )

    $frame = New-MtkmMockupFrame -Title 'Import reference cases from Salesforce' `
        -Subtitle 'A CSV export is validated, staged, and only then written to the case table' `
        -Caption 'MTKM - Import Salesforce' -Active 'Import' -RefreshText 'Reload file'
    $canvas = $frame.Canvas

    $left = $frame.X
    $width = $frame.ContentWidth
    $top = $frame.Y + 4

    # Step list down the left, the way the import actually runs.
    $steps = @(
        @{ Number = '1'; Title = 'Choose file';   State = 'Success'; Note = 'salesforce-cases-2026-12-10.csv' },
        @{ Number = '2'; Title = 'Map columns';   State = 'Success'; Note = '8 of 8 mapped' },
        @{ Number = '3'; Title = 'Validate rows'; State = 'Warning'; Note = '3 rows need attention' },
        @{ Number = '4'; Title = 'Import';        State = 'Neutral'; Note = 'not started' }
    )

    $stepY = $top
    foreach ($step in $steps) {
        Add-MtkmMockupRectangle -Canvas $canvas -X $left -Y $stepY -Width 250 -Height 56 -Fill 'Surface' -Line 'Border'
        Add-MtkmMockupPill -Canvas $canvas -X ($left + 10) -Y ($stepY + 10) -Width 24 -Height 20 -Text $step.Number -Kind $step.State
        Add-MtkmMockupText -Canvas $canvas -Text $step.Title -X ($left + 42) -Y ($stepY + 8) -Width 196 -Height 20 -Size 9.5 -Style Bold -Color 'TextPrimary'
        Add-MtkmMockupText -Canvas $canvas -Text $step.Note -X ($left + 42) -Y ($stepY + 28) -Width 196 -Height 20 -Size 8 -Color 'TextMuted'
        $stepY += 64
    }

    $mainX = $left + 274
    $mainWidth = $width - 274

    # Column mapping.
    $mappingTop = Add-MtkmMockupSection -Canvas $canvas -X $mainX -Y $top -Width $mainWidth `
        -Title 'Column mapping' -Hint 'Source CSV column to MTKM field'
    $mappingColumns = @(
        @{ Header = 'CSV column';      Field = 'Source'; Width = 250 },
        @{ Header = 'MTKM field';      Field = 'Target' },
        @{ Header = 'Transform';       Field = 'Transform'; Width = 160 }
    )
    $mappingRows = @(
        [pscustomobject]@{ Source = 'CaseNumber';      Target = 'CaseNumber';      Transform = 'trim' },
        [pscustomobject]@{ Source = 'Id';              Target = 'SalesforceID';    Transform = 'trim' },
        [pscustomobject]@{ Source = 'Subject';         Target = 'CaseSubject';     Transform = 'trim, 250 max' },
        [pscustomobject]@{ Source = 'Status';          Target = 'CaseStatus';      Transform = 'vocabulary check' },
        [pscustomobject]@{ Source = 'Priority';        Target = 'CasePriority';    Transform = 'vocabulary check' },
        [pscustomobject]@{ Source = 'CreatedDate';     Target = 'CreatedDate';     Transform = 'ISO 8601' },
        [pscustomobject]@{ Source = 'ClosedDate';      Target = 'ClosedDate';      Transform = 'ISO 8601 or blank' },
        [pscustomobject]@{ Source = 'Model__c';        Target = 'CategoryName';    Transform = 'lookup, else Other' }
    )
    $bottom = Add-MtkmMockupTable -Canvas $canvas -X $mainX -Y $mappingTop -Width $mainWidth -Columns $mappingColumns `
        -Rows $mappingRows -MaxRows 8 -RowHeight 24

    # Preview of the rows that will be written.
    $previewTop = Add-MtkmMockupSection -Canvas $canvas -X $mainX -Y ($bottom + 18) -Width $mainWidth `
        -Title 'Preview' -Hint ("{0} rows read from the file" -f $Data.Cases.Count)
    $previewColumns = @(
        @{ Header = 'Case';     Field = 'CaseNumber';  Width = 96 },
        @{ Header = 'Subject';  Field = 'CaseSubject' },
        @{ Header = 'Status';   Field = 'CaseStatus';  Width = 96 },
        @{ Header = 'Priority'; Field = 'CasePriority'; Width = 80 },
        @{ Header = 'Opened';   Field = 'CreatedDate'; Width = 92 }
    )
    $previewBottom = Add-MtkmMockupTable -Canvas $canvas -X $mainX -Y $previewTop -Width $mainWidth -Columns $previewColumns `
        -Rows $Data.Cases -MaxRows 5 -PillStatus -StatusField 'CaseStatus'

    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 420) -Y ($previewBottom + 16) -Width 130 -Text 'View 3 warnings'
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 278) -Y ($previewBottom + 16) -Width 130 -Text 'Cancel'
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 136) -Y ($previewBottom + 16) -Width 136 -Text 'Import 30 rows' -Kind Primary

    Add-MtkmMockupStatusBar -Canvas $canvas -Text 'Row 3 has an unknown Priority and rows 11 and 24 have no CaseNumber: they will be rejected, not imported.' `
        -Right '30 rows ready'
    Save-MtkmMockupCanvas -Canvas $canvas -Path $Path
    return $previewBottom
}

function New-MtkmMockupReports {
    <#
    .SYNOPSIS
        frmReports - the report centre: choose a report, set its period, preview or export it.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Data,
        [Parameter(Mandatory)][string]$Path
    )

    $frame = New-MtkmMockupFrame -Title 'Reports' `
        -Subtitle 'The report catalogue, each one backed by a saved query in the database' `
        -Caption 'MTKM - Reports' -Active 'Reports' -RefreshText 'Reload catalogue'
    $canvas = $frame.Canvas

    $left = $frame.X
    $width = $frame.ContentWidth
    $top = $frame.Y + 4

    $sideWidth = 340
    $mainX = $left + $sideWidth + 24
    $mainWidth = $width - $sideWidth - 24

    # Period and export options.
    Add-MtkmMockupSection -Canvas $canvas -X $left -Y $top -Width $sideWidth -Title 'Period and output' | Out-Null
    $y = $top + 30
    Add-MtkmMockupInput -Canvas $canvas -X $left -Y $y -Width $sideWidth -Kind TextBox -Text '2026-10-01' -Label 'From'
    $y += 56
    Add-MtkmMockupInput -Canvas $canvas -X $left -Y $y -Width $sideWidth -Kind TextBox -Text '2026-12-31' -Label 'To'
    $y += 56
    Add-MtkmMockupInput -Canvas $canvas -X $left -Y $y -Width $sideWidth -Kind Combo -Text 'All categories' -Label 'Category'
    $y += 56
    Add-MtkmMockupInput -Canvas $canvas -X $left -Y $y -Width $sideWidth -Kind Check -Text 'Include archived records'
    $y += 40
    Add-MtkmMockupButton -Canvas $canvas -X $left -Y $y -Width $sideWidth -Text 'Export selected report to PDF' -Kind Primary

    $y += 44
    Add-MtkmMockupRectangle -Canvas $canvas -X $left -Y $y -Width $sideWidth -Height 92 -Fill 'Surface' -Line 'Border'
    Add-MtkmMockupText -Canvas $canvas -Text 'Last export' -X ($left + 12) -Y ($y + 8) -Width ($sideWidth - 24) -Height 18 -Size 8.5 -Color 'TextMuted'
    Add-MtkmMockupText -Canvas $canvas -Text 'SOP register - 2026-12-10 16:26' -X ($left + 12) -Y ($y + 26) -Width ($sideWidth - 24) -Height 20 -Size 9 -Style Bold -Color 'TextPrimary'
    Add-MtkmMockupText -Canvas $canvas -Text 'build\reports\sop-register-20261210.pdf' -X ($left + 12) -Y ($y + 48) -Width ($sideWidth - 24) -Height 20 -Size 8 -Color 'TextMuted'
    Add-MtkmMockupText -Canvas $canvas -Text '20 SOPs, 1 page' -X ($left + 12) -Y ($y + 66) -Width ($sideWidth - 24) -Height 18 -Size 8 -Color 'TextFaint'

    # Report catalogue as cards.
    Add-MtkmMockupSection -Canvas $canvas -X $mainX -Y $top -Width $mainWidth `
        -Title 'Report catalogue' -Hint ("{0} reports" -f $Data.Reports.Count)

    $cardWidth = [Math]::Floor(($mainWidth - 16) / 2)
    $cardHeight = 88
    $cardY = $top + 30
    $index = 0
    foreach ($report in $Data.Reports) {
        $column = $index % 2
        $x = $mainX + ($column * ($cardWidth + 16))
        if ($column -eq 0 -and $index -gt 0) { $cardY += $cardHeight + 12 }

        Add-MtkmMockupRectangle -Canvas $canvas -X $x -Y $cardY -Width $cardWidth -Height $cardHeight -Fill 'Surface' -Line 'Border'
        Add-MtkmMockupText -Canvas $canvas -Text $report.Name -X ($x + 12) -Y ($cardY + 10) -Width ($cardWidth - 24) -Height 22 -Size 9.5 -Style Bold -Color 'TextPrimary'
        Add-MtkmMockupText -Canvas $canvas -Text $report.Description -X ($x + 12) -Y ($cardY + 32) -Width ($cardWidth - 24) -Height 30 -Size 8 -Color 'TextMuted'
        # Leave room for the Preview button on the same line: at cardWidth - 100 the pill touched it.
        Add-MtkmMockupPill -Canvas $canvas -X ($x + 12) -Y ($cardY + $cardHeight - 26) -Text $report.Query -Kind 'Info' -Width ([Math]::Min(($cardWidth - 116), 190))
        Add-MtkmMockupButton -Canvas $canvas -X ($x + $cardWidth - 84) -Y ($cardY + $cardHeight - 30) -Width 72 -Text 'Preview'
        $index++
    }

    Add-MtkmMockupStatusBar -Canvas $canvas -Text 'Ready. A report with no saved query behind it cannot be exported, and the row says so.' `
        -Right 'Catalogue: 7 reports'
    Save-MtkmMockupCanvas -Canvas $canvas -Path $Path
    return $cardY
}

function New-MtkmMockupReportPage {
    <#
    .SYNOPSIS
        The exported PDF - a page of paper, not a screen of the application.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Data,
        [Parameter(Mandatory)][string]$Path
    )

    # A4 proportions at 96 dpi, on the same background the application uses.
    $canvas = New-MtkmMockupCanvas -Width 900 -Height 760
    $pageX = 40
    $pageY = 20
    $pageWidth = 820
    $pageHeight = 720

    Add-MtkmMockupRectangle -Canvas $canvas -X $pageX -Y $pageY -Width $pageWidth -Height $pageHeight -Fill 'Surface' -Line 'Border'

    $left = $pageX + 44
    $width = $pageWidth - 88

    Add-MtkmMockupText -Canvas $canvas -Text 'Momentum Technical Knowledge Manager' -X $left -Y ($pageY + 30) -Width $width -Height 24 -Size 13 -Style Bold -Color 'TextPrimary'
    Add-MtkmMockupText -Canvas $canvas -Text 'SOP register - published versions' -X $left -Y ($pageY + 58) -Width $width -Height 22 -Size 11 -Color 'TextBody'
    Add-MtkmMockupText -Canvas $canvas -Text 'Period 2026-10-01 to 2026-12-31 - generated 2026-12-10 16:26 - qryReportSopRegister' `
        -X $left -Y ($pageY + 80) -Width $width -Height 20 -Size 8 -Color 'TextMuted'

    Add-MtkmMockupLine -Canvas $canvas -X $left -Y ($pageY + 108) -Width $width -Color 'Border'

    $tableTop = $pageY + 124
    $columns = @(
        @{ Header = 'SOP';      Field = 'ProcedureCode'; Width = 104 },
        @{ Header = 'Title';    Field = 'DocumentTitle' },
        @{ Header = 'Version';  Field = 'VersionNumber'; Width = 58 },
        @{ Header = 'Steps';    Field = 'StepCount';     Width = 50 },
        @{ Header = 'Devices';  Field = 'DeviceCount';   Width = 58 },
        @{ Header = 'Published'; Field = 'IsCurrentPublished'; Width = 68 }
    )
    # All twenty SOPs fit on one page at this row height, so the footer states one page.
    $bottom = Add-MtkmMockupTable -Canvas $canvas -X $left -Y $tableTop -Width $width -Columns $columns `
        -Rows $Data.Procedures -MaxRows 20 -RowHeight 24

    Add-MtkmMockupText -Canvas $canvas -Text 'Page 1 of 1' -X $left -Y ($pageY + $pageHeight - 44) -Width ($width / 2) -Height 18 -Size 8 -Color 'TextFaint'
    Add-MtkmMockupText -Canvas $canvas -Text 'MTKM - internal document' -X ($left + $width / 2) -Y ($pageY + $pageHeight - 44) -Width ($width / 2) -Height 18 -Size 8 -Color 'TextFaint' -Align 'Far'

    Add-MtkmMockupText -Canvas $canvas -Text 'Exportado a PDF por frmReports' -X 0 -Y 748 -Width 900 -Height 14 -Size 7.5 -Color 'TextFaint' -Align 'Center'

    Save-MtkmMockupCanvas -Canvas $canvas -Path $Path
    return $bottom
}
