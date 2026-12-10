<#
.SYNOPSIS
    Screen definitions and data extraction for the MTKM screen preview.

.DESCRIPTION
    The presentation layer of this project is specified but not built: src/forms/ is
    empty, and the Access Runtime cannot create forms. What does exist is the data
    behind every screen — 67 saved QueryDefs over 16 tables.

    This library turns that into something a reader can look at: each screen is
    declared here as the sections it would show and the QueryDef each section reads,
    and the rows are pulled from the real built database. Nothing is invented; a
    section that cannot be read is reported as an error on the page instead of being
    filled with placeholder text.

.NOTES
    Dot-sourced by scripts/lib/Mtkm.Common.ps1. Requires an open DAO Database.
#>

function Get-MtkmScreenDefinition {
    <#
    .SYNOPSIS
        Returns the eight screens, their sections and the QueryDef behind each.

    .DESCRIPTION
        The section list follows ARCHITECTURE.md: what each module must show, bound to
        the query that already serves it. Bind values are the same neutral values a
        form would pass when it opens with empty filters; without a binding the query
        prompts for parameters and cannot be opened non-interactively.
    #>
    [CmdletBinding()]
    param()

    return @(
        @{
            Key      = 'dashboard'
            NavLabel = 'Dashboard'
            Title    = 'Dashboard'
            Form     = 'frmDashboard'
            Blurb    = 'Live indicators read from the database on open; no cached figures.'
            Sections = @(
                @{ Kind = 'cards'; Query = 'qryDashboardCounters';              Heading = 'Key indicators';        Bind = @{} }
                @{ Kind = 'table'; Query = 'qryDashboardStatusDistribution';    Heading = 'Status distribution';   Bind = @{}; MaxRows = 8 }
                @{ Kind = 'table'; Query = 'qryDashboardDocumentsByCategory';   Heading = 'Documents by category'; Bind = @{}; MaxRows = 8 }
                @{ Kind = 'table'; Query = 'qryDashboardRecentlyUpdated';       Heading = 'Recently updated';      Bind = @{}; MaxRows = 5 }
                @{ Kind = 'table'; Query = 'qryDashboardUpcomingReviews';       Heading = 'Upcoming reviews';      Bind = @{}; MaxRows = 5 }
            )
        },
        @{
            Key      = 'documents'
            NavLabel = 'Documents'
            Title    = 'Documents'
            Form     = 'frmDocuments'
            Blurb    = 'The document register with an empty search box: every published document must appear.'
            Sections = @(
                @{ Kind = 'table'; Heading = 'Register'
                   Query = 'qryDocumentsList'
                   Bind  = @{ SearchText = ''; CategoryID = 0; StatusFilter = ''; IncludeArchived = $false }
                   MaxRows = 30 }
            )
        },
        @{
            Key      = 'procedures'
            NavLabel = 'Procedures'
            Title    = 'Standard Operating Procedures'
            Form     = 'frmProcedures'
            Blurb    = 'The SOP register, then one procedure broken into its ordered steps and covered devices.'
            Sections = @(
                @{ Kind = 'table'; Heading = 'Register'
                   Query = 'qryProceduresList'
                   Bind  = @{ SearchText = ''; CategoryID = 0; StatusFilter = ''; IncludeInactive = $false }
                   MaxRows = 6 }
                @{ Kind = 'table'; Heading = 'Steps of SOP-ID 1'
                   Query = 'qryProcedureSteps'; Bind = @{ ProcedureVersionID = 1 }; MaxRows = 6 }
                @{ Kind = 'table'; Heading = 'Devices covered by SOP-ID 1'
                   Query = 'qryProcedureDevices'; Bind = @{ ProcedureVersionID = 1 }; MaxRows = 6 }
            )
        },
        @{
            Key      = 'knowledge'
            NavLabel = 'Knowledge base'
            Title    = 'Knowledge base'
            Form     = 'frmKnowledgeBase'
            Blurb    = 'One search field over documents and procedures. Here it is typed "SIP".'
            Sections = @(
                @{ Kind = 'table'; Heading = 'Results for "SIP"'
                   Query = 'qryKnowledgeBaseSearch'
                   Bind  = @{ SearchText = 'SIP'; CategoryID = 0; ResultKind = 'All'; ServiceText = ''
                              ProtocolText = ''; Manufacturer = ''; ModelName = '' }
                   MaxRows = 12 }
            )
        },
        @{
            Key      = 'cases'
            NavLabel = 'Salesforce cases'
            Title    = 'Salesforce references'
            Form     = 'frmReferenceCases'
            Blurb    = 'Read-only import of synthetic cases, with the run history that produced them.'
            Sections = @(
                @{ Kind = 'table'; Heading = 'Cases'
                   Query = 'qryReferenceCasesList'
                   Bind  = @{ SearchText = ''; StatusFilter = ''; PriorityFilter = ''; CategoryID = 0
                              IncludeArchived = $false; LinkedOnly = $false }
                   MaxRows = 8 }
                @{ Kind = 'table'; Heading = 'Import history'
                   Query = 'qryImportHistoryList'; Bind = @{}; MaxRows = 5 }
            )
        },
        @{
            Key      = 'versions'
            NavLabel = 'Version control'
            Title    = 'Version control'
            Form     = 'frmVersionControl'
            Blurb    = 'Every document version with its state. BR-10 allows at most one published version per document.'
            Sections = @(
                @{ Kind = 'table'; Heading = 'Versions'
                   Query = 'qryVersionHistoryReport'; Bind = @{}; MaxRows = 12 }
            )
        },
        @{
            Key      = 'reports'
            NavLabel = 'Reports'
            Title    = 'Reports'
            Form     = 'frmReports'
            Blurb    = 'The saved queries each printable report is bound to.'
            Sections = @(
                @{ Kind = 'table'; Heading = 'SOP register (rptSopRegister)'
                   Query = 'qryReportSopRegister'; Bind = @{}; MaxRows = 6 }
                @{ Kind = 'table'; Heading = 'Procedure coverage (rptProcedureCoverage)'
                   Query = 'qryReportProcedureCoverage'; Bind = @{}; MaxRows = 6 }
                @{ Kind = 'table'; Heading = 'Document catalogue (rptDocumentCatalog)'
                   Query = 'qryReportDocumentCatalog'; Bind = @{}; MaxRows = 6 }
            )
        },
        @{
            Key      = 'settings'
            NavLabel = 'Settings'
            Title    = 'Settings and catalogs'
            Form     = 'frmSettings'
            Blurb    = 'Runtime configuration stored in the database, and the category catalogue.'
            Sections = @(
                @{ Kind = 'table'; Heading = 'Settings'
                   Query = 'qrySettingsList'; Bind = @{}; MaxRows = 10 }
                @{ Kind = 'table'; Heading = 'Categories'
                   Query = 'qryLookupCategories'; Bind = @{ IncludeInactive = $false }; MaxRows = 10 }
            )
        }
    )
}

function Get-MtkmScreenSection {
    <#
    .SYNOPSIS
        Executes one section's QueryDef and returns its rows and column names.

    .DESCRIPTION
        A DAO recordset is read into plain objects so the HTML layer never touches COM.
        Any failure is captured and returned rather than thrown: one unreadable section
        must not blank the whole page, and hiding it would misrepresent what works.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Database,
        [Parameter(Mandatory)][hashtable]$Section
    )

    $result = [pscustomobject]@{
        Heading   = $Section.Heading
        Query     = $Section.Query
        Kind      = $Section.Kind
        Columns   = @()
        Rows      = @()
        TotalRows = 0
        Error     = ''
    }

    $maxRows = if ($Section.ContainsKey('MaxRows')) { [int]$Section.MaxRows } else { 20 }
    $bind = if ($Section.ContainsKey('Bind')) { $Section.Bind } else { @{} }

    try {
        $queryDef = $Database.QueryDefs($Section.Query)
        if ($bind.Count -gt 0) { Set-MtkmParameterValues -QueryDef $queryDef -Values $bind }

        $recordset = $queryDef.OpenRecordset(4)
        try {
            $columns = @()
            for ($i = 0; $i -lt $recordset.Fields.Count; $i++) { $columns += [string]$recordset.Fields.Item($i).Name }
            $result.Columns = $columns

            $rows = @()
            while (-not $recordset.EOF) {
                if ($result.TotalRows -lt $maxRows) {
                    $cells = [ordered]@{}
                    foreach ($column in $columns) {
                        $raw = $recordset.Fields.Item($column).Value
                        $cells[$column] = if ($null -eq $raw) { '' } else { [string]$raw }
                    }
                    $rows += [pscustomobject]$cells
                }
                $result.TotalRows++
                $recordset.MoveNext()
            }
            $result.Rows = $rows
        } finally {
            $recordset.Close()
        }
    } catch {
        $result.Error = $_.Exception.Message
    }

    return $result
}
