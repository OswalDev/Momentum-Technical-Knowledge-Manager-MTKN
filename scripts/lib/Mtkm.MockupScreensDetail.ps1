<#
.SYNOPSIS
    The detail screens: one document, one procedure, the knowledge base and version control.

.DESCRIPTION
    Detail screens are two columns: the record on the left, its children on the right, and the
    actions along the bottom. The proportions follow the dashboard: a wide main column and a narrower
    side column, separated by a vertical rule rather than a gap, so the eye reads one surface.
#>

Set-StrictMode -Version Latest

function New-MtkmMockupDocumentDetails {
    <#
    .SYNOPSIS
        frmDocumentDetails - the document, its keywords and the versions recorded against it.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Data,
        [Parameter(Mandatory)][string]$Path
    )

    $document = $Data.Document
    $frame = New-MtkmMockupFrame -Title ('{0} - {1}' -f $document.DocumentCode, $document.DocumentTitle) `
        -Subtitle 'Document record, classification and the versions recorded against it' `
        -Caption 'MTKM - Document details' -Active 'Documents'
    $canvas = $frame.Canvas

    $left = $frame.X
    $width = $frame.ContentWidth
    $mainWidth = [Math]::Floor($width * 0.60)
    $sideX = $left + $mainWidth + 26
    $sideWidth = $width - $mainWidth - 26
    $top = $frame.Y + 6

    Add-MtkmMockupSection -Canvas $canvas -X $left -Y $top -Width $mainWidth -Title 'Record' | Out-Null

    # A field prints its label 17px above its box, so the first row has to clear the section title.
    $row = $top + 42
    Add-MtkmMockupField -Canvas $canvas -X $left -Y $row -Width 160 -Label 'Document code' -Value $document.DocumentCode -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 172) -Y $row -Width 220 -Label 'Type' -Value $document.DocumentType
    Add-MtkmMockupField -Canvas $canvas -X ($left + 404) -Y $row -Width 220 -Label 'Category' -Value $document.CategoryName

    $row += 58
    Add-MtkmMockupField -Canvas $canvas -X $left -Y $row -Width ($mainWidth) -Label 'Title' -Value $document.DocumentTitle

    $row += 58
    Add-MtkmMockupField -Canvas $canvas -X $left -Y $row -Width ($mainWidth) -Label 'Keywords' -Value $document.Keywords

    $row += 58
    Add-MtkmMockupField -Canvas $canvas -X $left -Y $row -Width ($mainWidth) -Label 'Storage location' -Value ([string]$document.FileLocation) -Kind ReadOnly

    $row += 58
    Add-MtkmMockupField -Canvas $canvas -X $left -Y $row -Width 200 -Label 'Author' -Value $document.AuthorName -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 212) -Y $row -Width 150 -Label 'Review due' -Value ([string]$document.ReviewDueDate)
    Add-MtkmMockupField -Canvas $canvas -X ($left + 374) -Y $row -Width 150 -Label 'Archived' -Value $(if ($document.IsArchived) { 'Yes - BR-18' } else { 'No' }) -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 536) -Y $row -Width 140 -Label 'Updated' -Value ([string]$document.UpdatedAt) -Kind ReadOnly

    # Right column: the current version and the version history.
    Add-MtkmMockupSection -Canvas $canvas -X $sideX -Y $top -Width $sideWidth -Title 'Current version' | Out-Null
    $cardTop = $top + 30
    Add-MtkmMockupRectangle -Canvas $canvas -X $sideX -Y $cardTop -Width $sideWidth -Height 96 -Fill 'Surface' -Line 'Border'
    Add-MtkmMockupText -Canvas $canvas -Text ('Version {0}' -f $document.CurrentVersion) -X ($sideX + 14) -Y ($cardTop + 10) -Width ($sideWidth - 28) -Height 24 -Size 12 -Style Bold -Color 'TextPrimary'
    Add-MtkmMockupPill -Canvas $canvas -X ($sideX + 14) -Y ($cardTop + 38) -Text $document.CurrentStatus -Kind (Get-MtkmMockupPillKind -Status $document.CurrentStatus)
    Add-MtkmMockupText -Canvas $canvas -Text ('Storage: {0}' -f $document.StorageType) -X ($sideX + 14) -Y ($cardTop + 62) -Width ($sideWidth - 28) -Height 20 -Size 8.5 -Color 'TextMuted'

    $versionsTop = Add-MtkmMockupSection -Canvas $canvas -X $sideX -Y ($cardTop + 112) -Width $sideWidth -Title 'Version history' -Hint 'qryDocumentVersions'
    $versionColumns = @(
        @{ Header = 'Version';  Field = 'VersionNumber'; Width = 66 },
        @{ Header = 'Status';   Field = 'VersionStatus'; Width = 82 },
        @{ Header = 'Created';  Field = 'CreatedAt' }
    )
    $bottom = Add-MtkmMockupTable -Canvas $canvas -X $sideX -Y $versionsTop -Width $sideWidth -Columns $versionColumns `
        -Rows $Data.Versions -MaxRows 6 -PillStatus -StatusField 'VersionStatus'

    # The record column and the version column end at different heights, so the command row is
    # placed below whichever one is taller instead of below the table alone.
    $actionsTop = [Math]::Max(($row + 46), ($bottom + 18))
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 396) -Y $actionsTop -Width 124 -Text 'Save changes' -Kind Primary
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 262) -Y $actionsTop -Width 124 -Text 'New version'
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 128) -Y $actionsTop -Width 128 -Text 'Archive (BR-18)'

    Add-MtkmMockupStatusBar -Canvas $canvas -Text 'Ready. Promoting a version demotes the previous published one in the same transaction (BR-10).' `
        -Right ('Document {0} of 30' -f $document.DocumentID)
    Save-MtkmMockupCanvas -Canvas $canvas -Path $Path
    return $bottom
}

function New-MtkmMockupProcedureDetails {
    <#
    .SYNOPSIS
        frmProcedureDetails - the SOP with its numbered steps and the devices it applies to.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Data,
        [Parameter(Mandatory)][string]$Path
    )

    $procedure = $Data.Procedure
    $frame = New-MtkmMockupFrame -Title ('{0} - {1}' -f $procedure.ProcedureCode, $procedure.DocumentTitle) `
        -Subtitle 'Procedure record, its steps in order, and the devices it covers' `
        -Caption 'MTKM - Procedure details' -Active 'Procedures'
    $canvas = $frame.Canvas

    $left = $frame.X
    $width = $frame.ContentWidth
    $mainWidth = [Math]::Floor($width * 0.62)
    $sideX = $left + $mainWidth + 26
    $sideWidth = $width - $mainWidth - 26
    $top = $frame.Y + 6

    Add-MtkmMockupSection -Canvas $canvas -X $left -Y $top -Width $mainWidth -Title 'Record' | Out-Null

    # A field prints its label 17px above its box, so the first row has to clear the section title.
    $row = $top + 42
    Add-MtkmMockupField -Canvas $canvas -X $left -Y $row -Width 150 -Label 'SOP code' -Value $procedure.ProcedureCode -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 162) -Y $row -Width 150 -Label 'Version' -Value ([string]$procedure.VersionNumber) -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 324) -Y $row -Width 170 -Label 'Status' -Value $procedure.VersionStatus -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 506) -Y $row -Width 150 -Label 'Est. minutes' -Value ([string]$procedure.EstimatedMinutes)

    $row += 58
    Add-MtkmMockupField -Canvas $canvas -X $left -Y $row -Width ($mainWidth) -Label 'Title' -Value $procedure.DocumentTitle
    $row += 58
    Add-MtkmMockupField -Canvas $canvas -X $left -Y $row -Width 300 -Label 'Category' -Value $procedure.CategoryName
    Add-MtkmMockupField -Canvas $canvas -X ($left + 312) -Y $row -Width 180 -Label 'Author' -Value $procedure.AuthorName -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 504) -Y $row -Width 152 -Label 'Active' -Value $(if ($procedure.IsActive) { 'Yes' } else { 'No' }) -Kind ReadOnly

    $stepsTop = Add-MtkmMockupSection -Canvas $canvas -X $left -Y ($row + 62) -Width $mainWidth `
        -Title 'Steps' -Hint ("{0} steps recorded" -f $procedure.StepCount)
    $stepColumns = @(
        @{ Header = '#';        Field = 'StepNumber';       Width = 40 },
        @{ Header = 'Step';     Field = 'StepTitle';        Width = 168 },
        @{ Header = 'Instructions'; Field = 'StepInstructions' },
        @{ Header = 'Mandatory'; Field = 'IsMandatory';     Width = 74 }
    )
    $bottom = Add-MtkmMockupTable -Canvas $canvas -X $left -Y $stepsTop -Width $mainWidth -Columns $stepColumns `
        -Rows $Data.Steps -MaxRows 8

    # Side column: coverage.
    Add-MtkmMockupSection -Canvas $canvas -X $sideX -Y $top -Width $sideWidth -Title 'Coverage' | Out-Null
    Add-MtkmMockupKpi -Canvas $canvas -X $sideX -Y ($top + 26) -Width $sideWidth -Height 68 -Caption 'Steps' -Value ([string]$procedure.StepCount)
    Add-MtkmMockupKpi -Canvas $canvas -X $sideX -Y ($top + 104) -Width $sideWidth -Height 68 -Caption 'Devices covered' -Value ([string]$procedure.DeviceCount)
    Add-MtkmMockupKpi -Canvas $canvas -X $sideX -Y ($top + 182) -Width $sideWidth -Height 68 -Caption 'Estimated minutes' -Value ([string]$procedure.EstimatedMinutes)
    Add-MtkmMockupKpi -Canvas $canvas -X $sideX -Y ($top + 260) -Width $sideWidth -Height 68 -Caption 'Published version' `
        -Value $(if ($procedure.IsCurrentPublished) { 'Yes' } else { 'No' })

    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 396) -Y ($bottom + 18) -Width 124 -Text 'Save changes' -Kind Primary
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 262) -Y ($bottom + 18) -Width 124 -Text 'Add step'
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 128) -Y ($bottom + 18) -Width 128 -Text 'Publish version'

    Add-MtkmMockupStatusBar -Canvas $canvas -Text 'Ready. A procedure cannot be published while a mandatory step has no instructions (BR-14).' `
        -Right ('Procedure {0} of 20' -f $procedure.ProcedureID)
    Save-MtkmMockupCanvas -Canvas $canvas -Path $Path
    return $bottom
}

function New-MtkmMockupKnowledgeBase {
    <#
    .SYNOPSIS
        frmKnowledgeBase - one search box over documents and SOPs, results as cards.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Data,
        [Parameter(Mandatory)][string]$Path
    )

    $frame = New-MtkmMockupFrame -Title 'Knowledge base' `
        -Subtitle 'Search documents and procedures at once; published versions rank first' `
        -Caption 'MTKM - Knowledge base' -Active 'Knowledge base'
    $canvas = $frame.Canvas

    $left = $frame.X
    $width = $frame.ContentWidth
    $row = $frame.Y + 4

    Add-MtkmMockupInput -Canvas $canvas -X $left -Y $row -Width 660 -Kind Search -Text $Data.KnowledgeTerm -Label 'Search'
    Add-MtkmMockupInput -Canvas $canvas -X ($left + 672) -Y $row -Width 190 -Kind Combo -Text 'Documents and SOPs' -Label 'Scope'
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 110) -Y $row -Width 110 -Text 'Search' -Kind Primary

    $resultsTop = Add-MtkmMockupSection -Canvas $canvas -X $left -Y ($row + 50) -Width $width `
        -Title 'Results' -Hint ("{0} matches" -f $Data.KnowledgeResults.Count)

    # Two columns of result cards, as the specification describes the screen.
    $cardWidth = [Math]::Floor(($width - 22) / 2)
    $cardHeight = 96
    $y = $resultsTop
    $index = 0
    foreach ($result in $Data.KnowledgeResults) {
        if ($index -ge 8) { break }
        $column = $index % 2
        $x = $left + ($column * ($cardWidth + 22))
        if ($column -eq 0 -and $index -gt 0) { $y += $cardHeight + 12 }

        Add-MtkmMockupRectangle -Canvas $canvas -X $x -Y $y -Width $cardWidth -Height $cardHeight -Fill 'Surface' -Line 'Border'
        Add-MtkmMockupPill -Canvas $canvas -X ($x + 12) -Y ($y + 12) -Text $result.Kind -Kind 'Info' -Width 84
        Add-MtkmMockupText -Canvas $canvas -Text $result.Code -X ($x + 106) -Y ($y + 10) -Width ($cardWidth - 200) -Height 20 -Size 9.5 -Style Bold -Color 'TextPrimary'
        Add-MtkmMockupPill -Canvas $canvas -X ($x + $cardWidth - 96) -Y ($y + 12) -Text $result.Status -Kind (Get-MtkmMockupPillKind -Status $result.Status) -Width 84
        Add-MtkmMockupText -Canvas $canvas -Text $result.Title -X ($x + 12) -Y ($y + 34) -Width ($cardWidth - 24) -Height 20 -Size 9 -Color 'TextBody'
        Add-MtkmMockupText -Canvas $canvas -Text $result.Summary -X ($x + 12) -Y ($y + 54) -Width ($cardWidth - 24) -Height 32 -Size 8 -Color 'TextMuted'
        $index++
    }

    $lastRow = $y + $cardHeight
    Add-MtkmMockupStatusBar -Canvas $canvas -Text 'Ready. Results carry the document and SOP counts the search actually matched.' `
        -Right 'Published versions first'
    Save-MtkmMockupCanvas -Canvas $canvas -Path $Path
    return $lastRow
}

function New-MtkmMockupVersionControl {
    <#
    .SYNOPSIS
        frmVersionControl - the versions of one document, with promotion and demotion.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Data,
        [Parameter(Mandatory)][string]$Path
    )

    $document = $Data.Document
    $frame = New-MtkmMockupFrame -Title ('Version control - {0}' -f $document.DocumentCode) `
        -Subtitle 'Exactly one version of a document may be published at a time (BR-10)' `
        -Caption 'MTKM - Version control' -Active 'Versions'
    $canvas = $frame.Canvas

    $left = $frame.X
    $width = $frame.ContentWidth
    $row = $frame.Y + 4

    Add-MtkmMockupField -Canvas $canvas -X $left -Y $row -Width 360 -Label 'Document' -Value $document.DocumentTitle -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 372) -Y $row -Width 180 -Label 'Current published' -Value $document.CurrentVersion -Kind ReadOnly
    Add-MtkmMockupInput -Canvas $canvas -X ($left + 564) -Y $row -Width 190 -Kind Combo -Text 'All versions' -Label 'Filter'
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 118) -Y $row -Width 118 -Text 'New version' -Kind Primary

    $tableTop = Add-MtkmMockupSection -Canvas $canvas -X $left -Y ($row + 52) -Width $width `
        -Title 'Versions' -Hint 'qryVersionHistory'

    $columns = @(
        @{ Header = 'Version';      Field = 'VersionNumber';       Width = 74 },
        @{ Header = 'Status';       Field = 'VersionStatus';       Width = 96 },
        @{ Header = 'Title';        Field = 'VersionTitle' },
        @{ Header = 'Published';    Field = 'IsCurrentPublished';  Width = 82 },
        @{ Header = 'Created';      Field = 'CreatedAt';           Width = 92 },
        @{ Header = 'Created by';   Field = 'CreatedByName';       Width = 130 },
        @{ Header = 'Reviewed by';  Field = 'ReviewedByName';      Width = 130 }
    )

    $bottom = Add-MtkmMockupTable -Canvas $canvas -X $left -Y $tableTop -Width $width -Columns $columns `
        -Rows $Data.Versions -MaxRows 10 -PillStatus -StatusField 'VersionStatus'

    $detailTop = Add-MtkmMockupSection -Canvas $canvas -X $left -Y ($bottom + 20) -Width $width `
        -Title 'Selected version' -Hint 'Demoting requires a reason, and both changes are audited'

    # One version is a real result, not a gap: the panel underneath carries its own metadata so the
    # screen is not half empty when a document has only ever had one version.
    $fieldTop = $detailTop + 40
    Add-MtkmMockupField -Canvas $canvas -X $left -Y $fieldTop -Width ($width - 250) -Label 'Change summary' -Value $Data.SelectedVersion.ChangeSummary -Kind ReadOnly
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 238) -Y $fieldTop -Width 112 -Text 'Promote' -Kind Primary
    Add-MtkmMockupButton -Canvas $canvas -X ($left + $width - 118) -Y $fieldTop -Width 118 -Text 'Demote'

    # Read through the tolerant accessor: a column the view does not carry must print as empty
    # rather than abort the screen, which is what direct property access did.
    $version = $Data.SelectedVersion
    $metaTop = $fieldTop + 56
    Add-MtkmMockupField -Canvas $canvas -X $left -Y $metaTop -Width 200 -Label 'Version title' -Value (Get-MtkmMockupCellValue -Row $version -Field 'VersionTitle') -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 212) -Y $metaTop -Width 200 -Label 'Version number' -Value (Get-MtkmMockupCellValue -Row $version -Field 'VersionNumber') -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 424) -Y $metaTop -Width 200 -Label 'Storage' -Value (Get-MtkmMockupCellValue -Row $version -Field 'StorageType') -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 636) -Y $metaTop -Width ($width - 636) -Label 'File location' -Value (Get-MtkmMockupCellValue -Row $version -Field 'FileLocation') -Kind ReadOnly

    $datesTop = $metaTop + 56
    Add-MtkmMockupField -Canvas $canvas -X $left -Y $datesTop -Width 200 -Label 'Created' -Value (Get-MtkmMockupCellValue -Row $version -Field 'CreatedAt') -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 212) -Y $datesTop -Width 200 -Label 'Reviewed' -Value (Get-MtkmMockupCellValue -Row $version -Field 'ReviewedAt') -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 424) -Y $datesTop -Width 200 -Label 'Approved' -Value (Get-MtkmMockupCellValue -Row $version -Field 'ApprovedAt') -Kind ReadOnly
    Add-MtkmMockupField -Canvas $canvas -X ($left + 636) -Y $datesTop -Width ($width - 636) -Label 'Reviewed by' -Value (Get-MtkmMockupCellValue -Row $version -Field 'ReviewedByName') -Kind ReadOnly

    $versionLabel = if ($Data.Versions.Count -eq 1) { '1 version' } else { '{0} versions' -f $Data.Versions.Count }
    Add-MtkmMockupStatusBar -Canvas $canvas -Text 'Ready. Promotion is refused when the version has not been reviewed (BR-15).' `
        -Right $versionLabel
    Save-MtkmMockupCanvas -Canvas $canvas -Path $Path
    return $detailTop
}
