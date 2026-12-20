#requires -Version 5.1
<#
    Build-Backend.ps1
    Creates TechnicalKnowledge_BE.accdb with all tables, indexes and relations
    described in the internship specification.
#>
[CmdletBinding()]
param(
    [string]$OutputPath
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
if (-not $OutputPath) { $OutputPath = Join-Path $root "data\TechnicalKnowledge_BE.accdb" }
$logPath = Join-Path $root "logs\Build-Backend.log"
New-Item -ItemType Directory -Force -Path (Split-Path -Parent $OutputPath), (Split-Path -Parent $logPath) | Out-Null
if (Test-Path $logPath) { Remove-Item $logPath -Force }

function Log($message) {
    $line = "$(Get-Date -Format 'HH:mm:ss.fff') $message"
    Add-Content -Path $logPath -Value $line
    Write-Host $line
}

Import-Module (Join-Path $root "scripts\AccessBuild.psm1") -Force

$access = $null
try {
    Log "Starting backend build -> $OutputPath"
    $access = New-Object -ComObject Access.Application
    $access.Visible = $false
    $access.AutomationSecurity = 1
    $db = New-AccessDatabase -Access $access -Path $OutputPath
    Log "ACCDB created"

    $tables = @(
        @{ Name = "Users"; Columns = @(
            @{ Name = "UserID"; Type = 4; PrimaryKey = $true; AutoIncrement = $true }
            @{ Name = "Name"; Type = 10; Size = 120; Required = $true }
            @{ Name = "Role"; Type = 10; Size = 20; Required = $true; DefaultValue = "'Author'"; ValidationRule = "In ('Author','Reviewer','Approver','Admin')"; ValidationText = "Role must be Author, Reviewer, Approver or Admin" }
            @{ Name = "Email"; Type = 10; Size = 180 }
            @{ Name = "IsActive"; Type = 1; Required = $true; DefaultValue = "True" }
        ) }
        @{ Name = "Categories"; Columns = @(
            @{ Name = "CategoryID"; Type = 4; PrimaryKey = $true; AutoIncrement = $true }
            @{ Name = "Name"; Type = 10; Size = 100; Required = $true; Unique = $true }
            @{ Name = "Description"; Type = 12 }
        ) }
        @{ Name = "Documents"; Columns = @(
            @{ Name = "DocumentID"; Type = 4; PrimaryKey = $true; AutoIncrement = $true }
            @{ Name = "Code"; Type = 10; Size = 50; Required = $true; Unique = $true }
            @{ Name = "Title"; Type = 10; Size = 255; Required = $true }
            @{ Name = "CategoryID"; Type = 4 }
            @{ Name = "CurrentVersion"; Type = 10; Size = 20; Required = $true; DefaultValue = "'1.0'" }
            @{ Name = "Status"; Type = 10; Size = 30; Required = $true; DefaultValue = "'Draft'"; ValidationRule = "In ('Draft','In Review','Changes Requested','Approved','Published','Archived')"; ValidationText = "Invalid document status" }
            @{ Name = "AuthorID"; Type = 4 }
            @{ Name = "ReviewDue"; Type = 8 }
            @{ Name = "Description"; Type = 12 }
            @{ Name = "Keywords"; Type = 10; Size = 255 }
            @{ Name = "CreatedDate"; Type = 8; Required = $true }
            @{ Name = "LastUpdated"; Type = 8; Required = $true }
            @{ Name = "IsArchived"; Type = 1; Required = $true; DefaultValue = "False" }
            @{ Name = "SharePointLink"; Type = 12 }
            @{ Name = "SalesforceRelatedID"; Type = 10; Size = 80 }
        ) }
        @{ Name = "DocumentVersions"; Columns = @(
            @{ Name = "VersionID"; Type = 4; PrimaryKey = $true; AutoIncrement = $true }
            @{ Name = "DocumentID"; Type = 4; Required = $true }
            @{ Name = "VersionNumber"; Type = 10; Size = 20; Required = $true }
            @{ Name = "Status"; Type = 10; Size = 30; Required = $true; DefaultValue = "'Draft'"; ValidationRule = "In ('Draft','In Review','Changes Requested','Approved','Published','Superseded')"; ValidationText = "Invalid version status" }
            @{ Name = "CreatedDate"; Type = 8; Required = $true }
            @{ Name = "AuthorID"; Type = 4 }
            @{ Name = "ReviewerID"; Type = 4 }
            @{ Name = "ChangeSummary"; Type = 12 }
            @{ Name = "ApprovalDate"; Type = 8 }
            @{ Name = "Content"; Type = 12 }
        ) }
        @{ Name = "SOPs"; Columns = @(
            @{ Name = "SOPID"; Type = 4; PrimaryKey = $true; AutoIncrement = $true }
            @{ Name = "Code"; Type = 10; Size = 50; Required = $true; Unique = $true }
            @{ Name = "Title"; Type = 10; Size = 255; Required = $true }
            @{ Name = "Objective"; Type = 12 }
            @{ Name = "Scope"; Type = 12 }
            @{ Name = "EstimatedDuration"; Type = 4 }
            @{ Name = "Status"; Type = 10; Size = 30; Required = $true; DefaultValue = "'Draft'"; ValidationRule = "In ('Draft','In Review','Changes Requested','Approved','Published','Archived')"; ValidationText = "Invalid SOP status" }
            @{ Name = "CurrentVersion"; Type = 10; Size = 20; Required = $true; DefaultValue = "'1.0'" }
            @{ Name = "AuthorID"; Type = 4 }
            @{ Name = "ApprovalDate"; Type = 8 }
            @{ Name = "ReviewDue"; Type = 8 }
            @{ Name = "CreatedDate"; Type = 8; Required = $true }
            @{ Name = "LastUpdated"; Type = 8; Required = $true }
            @{ Name = "IsArchived"; Type = 1; Required = $true; DefaultValue = "False" }
        ) }
        @{ Name = "SOPSteps"; Columns = @(
            @{ Name = "StepID"; Type = 4; PrimaryKey = $true; AutoIncrement = $true }
            @{ Name = "SOPID"; Type = 4; Required = $true }
            @{ Name = "StepOrder"; Type = 4; Required = $true }
            @{ Name = "Name"; Type = 10; Size = 255; Required = $true }
            @{ Name = "Instructions"; Type = 12 }
            @{ Name = "ExpectedResult"; Type = 12 }
            @{ Name = "RequiredCondition"; Type = 12 }
        ) }
        @{ Name = "SOPDevices"; Columns = @(
            @{ Name = "ID"; Type = 4; PrimaryKey = $true; AutoIncrement = $true }
            @{ Name = "SOPID"; Type = 4; Required = $true }
            @{ Name = "Manufacturer"; Type = 10; Size = 100; Required = $true }
            @{ Name = "Model"; Type = 10; Size = 100 }
            @{ Name = "DeviceType"; Type = 10; Size = 80 }
        ) }
        @{ Name = "ReferenceCases"; Columns = @(
            @{ Name = "CaseID"; Type = 4; PrimaryKey = $true; AutoIncrement = $true }
            @{ Name = "CaseNumber"; Type = 10; Size = 50; Required = $true; Unique = $true }
            @{ Name = "Subject"; Type = 10; Size = 255; Required = $true }
            @{ Name = "Status"; Type = 10; Size = 30; Required = $true; DefaultValue = "'New'"; ValidationRule = "In ('New','Open','In Progress','Pending Customer','Escalated','Resolved','Closed')"; ValidationText = "Invalid case status" }
            @{ Name = "Priority"; Type = 10; Size = 20; Required = $true; DefaultValue = "'Medium'"; ValidationRule = "In ('Low','Medium','High','Critical')"; ValidationText = "Invalid case priority" }
            @{ Name = "Category"; Type = 10; Size = 100 }
            @{ Name = "CreatedDate"; Type = 8; Required = $true }
            @{ Name = "SalesforceID"; Type = 10; Size = 80 }
            @{ Name = "LinkedSOPCount"; Type = 4; Required = $true; DefaultValue = "0" }
            @{ Name = "IsArchived"; Type = 1; Required = $true; DefaultValue = "False" }
        ) }
        @{ Name = "CaseSOPLinks"; Columns = @(
            @{ Name = "LinkID"; Type = 4; PrimaryKey = $true; AutoIncrement = $true }
            @{ Name = "CaseID"; Type = 4; Required = $true }
            @{ Name = "SOPID"; Type = 4; Required = $true }
            @{ Name = "LinkedDate"; Type = 8; Required = $true }
            @{ Name = "Notes"; Type = 12 }
        ) }
        @{ Name = "Reviews"; Columns = @(
            @{ Name = "ReviewID"; Type = 4; PrimaryKey = $true; AutoIncrement = $true }
            @{ Name = "EntityType"; Type = 10; Size = 20; Required = $true; ValidationRule = "In ('Document','SOP')"; ValidationText = "EntityType must be Document or SOP" }
            @{ Name = "EntityID"; Type = 4; Required = $true }
            @{ Name = "RequestedBy"; Type = 4 }
            @{ Name = "ReviewerID"; Type = 4 }
            @{ Name = "Status"; Type = 10; Size = 30; Required = $true; DefaultValue = "'Draft'"; ValidationRule = "In ('Draft','Pending','Changes Requested','Approved','Rejected')"; ValidationText = "Invalid review status" }
            @{ Name = "RequestDate"; Type = 8; Required = $true }
            @{ Name = "DecisionDate"; Type = 8 }
            @{ Name = "Comments"; Type = 12 }
        ) }
        @{ Name = "RevisionTracking"; Columns = @(
            @{ Name = "TrackingID"; Type = 4; PrimaryKey = $true; AutoIncrement = $true }
            @{ Name = "EntityType"; Type = 10; Size = 20; Required = $true; ValidationRule = "In ('Document','SOP')"; ValidationText = "EntityType must be Document or SOP" }
            @{ Name = "EntityID"; Type = 4; Required = $true }
            @{ Name = "ScheduledReviewDate"; Type = 8; Required = $true }
            @{ Name = "LastReviewDate"; Type = 8 }
            @{ Name = "NextAction"; Type = 10; Size = 255 }
            @{ Name = "ResponsibleID"; Type = 4 }
        ) }
    )

    foreach ($table in $tables) {
        Add-AccessTable -Database $db -Name $table.Name -Columns $table.Columns | Out-Null
        Log "Table created: $($table.Name)"
    }

    Add-AccessIndex -Database $db -Table "Documents" -Name "IX_Documents_CategoryID" -Fields @("CategoryID")
    Add-AccessIndex -Database $db -Table "Documents" -Name "IX_Documents_AuthorID" -Fields @("AuthorID")
    Add-AccessIndex -Database $db -Table "Documents" -Name "IX_Documents_Status" -Fields @("Status")
    Add-AccessIndex -Database $db -Table "Documents" -Name "IX_Documents_ReviewDue" -Fields @("ReviewDue")
    Add-AccessIndex -Database $db -Table "DocumentVersions" -Name "IX_DocumentVersions_DocumentID" -Fields @("DocumentID")
    Add-AccessIndex -Database $db -Table "DocumentVersions" -Name "IX_DocumentVersions_Status" -Fields @("Status")
    Add-AccessIndex -Database $db -Table "SOPs" -Name "IX_SOPs_Status" -Fields @("Status")
    Add-AccessIndex -Database $db -Table "SOPs" -Name "IX_SOPs_ReviewDue" -Fields @("ReviewDue")
    Add-AccessIndex -Database $db -Table "SOPSteps" -Name "IX_SOPSteps_SOPID" -Fields @("SOPID")
    Add-AccessIndex -Database $db -Table "SOPSteps" -Name "UQ_SOPSteps_SOP_Order" -Fields @("SOPID", "StepOrder") -Unique
    Add-AccessIndex -Database $db -Table "SOPDevices" -Name "IX_SOPDevices_SOPID" -Fields @("SOPID")
    Add-AccessIndex -Database $db -Table "ReferenceCases" -Name "IX_ReferenceCases_Status" -Fields @("Status")
    Add-AccessIndex -Database $db -Table "ReferenceCases" -Name "IX_ReferenceCases_Priority" -Fields @("Priority")
    Add-AccessIndex -Database $db -Table "ReferenceCases" -Name "IX_ReferenceCases_SalesforceID" -Fields @("SalesforceID")
    Add-AccessIndex -Database $db -Table "CaseSOPLinks" -Name "IX_CaseSOPLinks_CaseID" -Fields @("CaseID")
    Add-AccessIndex -Database $db -Table "CaseSOPLinks" -Name "IX_CaseSOPLinks_SOPID" -Fields @("SOPID")
    Add-AccessIndex -Database $db -Table "CaseSOPLinks" -Name "UQ_CaseSOPLinks_Case_SOP" -Fields @("CaseID", "SOPID") -Unique
    Add-AccessIndex -Database $db -Table "Reviews" -Name "IX_Reviews_Entity" -Fields @("EntityType", "EntityID")
    Add-AccessIndex -Database $db -Table "Reviews" -Name "IX_Reviews_Status" -Fields @("Status")
    Add-AccessIndex -Database $db -Table "RevisionTracking" -Name "IX_RevisionTracking_Entity" -Fields @("EntityType", "EntityID")
    Add-AccessIndex -Database $db -Table "RevisionTracking" -Name "IX_RevisionTracking_ScheduledReviewDate" -Fields @("ScheduledReviewDate")
    Log "Indexes created"

    Add-AccessRelation -Database $db -Name "rel_Categories_Documents" -ParentTable "Categories" -ChildTable "Documents" -ParentField "CategoryID" -ChildField "CategoryID" -CascadeUpdate
    Add-AccessRelation -Database $db -Name "rel_Users_Documents" -ParentTable "Users" -ChildTable "Documents" -ParentField "UserID" -ChildField "AuthorID" -CascadeUpdate
    Add-AccessRelation -Database $db -Name "rel_Documents_DocumentVersions" -ParentTable "Documents" -ChildTable "DocumentVersions" -ParentField "DocumentID" -ChildField "DocumentID" -CascadeUpdate -CascadeDelete
    Add-AccessRelation -Database $db -Name "rel_Users_DocumentVersions_Author" -ParentTable "Users" -ChildTable "DocumentVersions" -ParentField "UserID" -ChildField "AuthorID" -CascadeUpdate
    Add-AccessRelation -Database $db -Name "rel_Users_DocumentVersions_Reviewer" -ParentTable "Users" -ChildTable "DocumentVersions" -ParentField "UserID" -ChildField "ReviewerID" -CascadeUpdate
    Add-AccessRelation -Database $db -Name "rel_Users_SOPs" -ParentTable "Users" -ChildTable "SOPs" -ParentField "UserID" -ChildField "AuthorID" -CascadeUpdate
    Add-AccessRelation -Database $db -Name "rel_SOPs_SOPSteps" -ParentTable "SOPs" -ChildTable "SOPSteps" -ParentField "SOPID" -ChildField "SOPID" -CascadeUpdate -CascadeDelete
    Add-AccessRelation -Database $db -Name "rel_SOPs_SOPDevices" -ParentTable "SOPs" -ChildTable "SOPDevices" -ParentField "SOPID" -ChildField "SOPID" -CascadeUpdate -CascadeDelete
    Add-AccessRelation -Database $db -Name "rel_ReferenceCases_CaseSOPLinks" -ParentTable "ReferenceCases" -ChildTable "CaseSOPLinks" -ParentField "CaseID" -ChildField "CaseID" -CascadeUpdate -CascadeDelete
    Add-AccessRelation -Database $db -Name "rel_SOPs_CaseSOPLinks" -ParentTable "SOPs" -ChildTable "CaseSOPLinks" -ParentField "SOPID" -ChildField "SOPID" -CascadeUpdate
    Add-AccessRelation -Database $db -Name "rel_Users_Reviews_RequestedBy" -ParentTable "Users" -ChildTable "Reviews" -ParentField "UserID" -ChildField "RequestedBy" -CascadeUpdate
    Add-AccessRelation -Database $db -Name "rel_Users_Reviews_Reviewer" -ParentTable "Users" -ChildTable "Reviews" -ParentField "UserID" -ChildField "ReviewerID" -CascadeUpdate
    Add-AccessRelation -Database $db -Name "rel_Users_RevisionTracking" -ParentTable "Users" -ChildTable "RevisionTracking" -ParentField "UserID" -ChildField "ResponsibleID" -CascadeUpdate
    Log "Relations created: $($db.Relations.Count)"

    $tableCount = ($db.TableDefs | Where-Object { -not $_.Name.StartsWith("MSys") }).Count
    $relationCount = $db.Relations.Count
    $access.CloseCurrentDatabase()
    $access.Quit()
    $access = $null
    Log "Backend build complete. Tables=$tableCount Relations=$relationCount Path=$OutputPath"
}
catch {
    Log "ERROR=$($_.Exception.Message)"
    throw
}
finally {
    if ($access -ne $null) { try { $access.Quit() } catch {} }
}
