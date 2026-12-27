<#
    Momentum Technical Knowledge Manager (MTKM)
    Build configuration data file.

    This file is read with Import-PowerShellDataFile, which parses it without
    executing code, so it stays a pure description of build inputs. Every path
    is expressed relative to the repository root using backslashes.

    Nothing in this file may contain a credential, token, password or customer
    identifier: the prototype stores no secrets by design.
#>
@{
    # ---------------------------------------------------------------- identity
    ApplicationName        = 'Momentum Technical Knowledge Manager'
    ApplicationShortName   = 'MTKM'
    ApplicationVersion     = '1.0.0'
    DatabaseVersion        = '1.0.0'
    SchemaVersion          = '1.0.0'
    BuildAuthor            = 'MTKM Build System'

    # ------------------------------------------------------------ build output
    BuildDirectory         = 'build'
    BuildReportDirectory   = 'build\reports'
    BuildReportFile        = 'build\reports\build-report.json'
    DistDirectory          = 'dist'
    ReleaseDirectory       = 'dist\MTKM-v1.0.0'
    DatabaseFileName       = 'MomentumTechnicalKnowledgeManager.accdb'
    # Timestamped output is mandatory: an existing user database is never
    # overwritten by the build system.
    TimestampedBuildDirectory = $true

    # ---------------------------------------------------- executable (launcher)
    # MTKM.exe is the front door of the application: a small native Windows
    # executable compiled from src\launcher\*.cs by Build-Launcher.ps1. It
    # starts Microsoft Access on the database beside it. The release puts
    # MTKM.exe and the ACCDB in the same folder.
    LauncherDirectory      = 'build\launcher'
    LauncherFileName       = 'MTKM.exe'
    LauncherSourceDirectory = 'src\launcher'

    # -------------------------------------------------------------- source tree
    SchemaDirectory        = 'database\schema'
    IndexDirectory         = 'database\indexes'
    RelationshipDirectory  = 'database\relationships'
    QueryDirectory         = 'database\queries'
    SeedDirectory          = 'database\seeds'
    ModuleDirectory        = 'src\modules'
    FormDirectory          = 'src\forms'
    ReportDirectory        = 'src\reports'
    SampleDirectory        = 'data\samples'
    DocumentDirectory      = 'data\documents'

    # -------------------------------------------------------- schema entry points
    TableScriptFile        = 'database\schema\001_CreateTables.sql'
    IndexScriptFile        = 'database\indexes\001_CreateIndexes.sql'
    QueryManifestFile      = 'database\queries\queries.json'
    RelationshipFile       = 'database\relationships\relationships.psd1'
    SeedManifestFile       = 'database\seeds\seed-manifest.json'

    # ------------------------------------------------------------- Access policy
    # The build never changes Access trust settings. When VBA project object
    # model access is denied, Build-Modules.ps1 and Build-Forms.ps1 stop with an
    # actionable message instead of altering the registry.
    NeverModifyOfficeSecurity = $true
    # Optional password for the generated ACCDB. Empty means no password, which
    # is correct for the academic prototype: access control relies on Windows
    # file permissions.
    DatabasePassword       = ''
    StartupFormName        = 'frmDashboard'
    ApplicationTitle       = 'Momentum Technical Knowledge Manager'
    RibbonName             = ''

    # ------------------------------------------------------------------ documents
    # Repository root for local document files. Relative to the ACCDB location at
    # runtime; the build only records it in tblSettings.
    DocumentRepositoryRelative = '..\..\data\documents'
    ExportDirectoryRelative    = '..\..\build\exports'
    SupportedDocumentExtensions = @('.pdf', '.docx', '.xlsx', '.txt')

    # Approved HTTPS hosts for external document links. A link to any other host
    # is rejected by modFileManagement.
    ApprovedLinkHosts      = @(
        'sharepoint.com'
        '*.sharepoint.com'
        'onedrive.live.com'
        '*.sharepoint.us'
        'momentumtelecom.sharepoint.com'
    )

    # ------------------------------------------------------------- business rules
    DefaultReviewPeriodDays = 180
    MinimumReviewPeriodDays = 7
    MaximumReviewPeriodDays = 1095
    MaxDocumentTitleLength  = 200
    MaxDocumentCodeLength   = 40
    MaxProcedureCodeLength  = 40
    MaxSummaryLength        = 1000
    MaxKeywordsLength       = 500

    # --------------------------------------------------------- Salesforce contract
    # Exact and ordered. The importer rejects a file whose header differs.
    CsvColumns = @(
        'Id'
        'CaseNumber'
        'Subject'
        'Description'
        'Status'
        'Priority'
        'CreatedDate'
        'ClosedDate'
        'LastModifiedDate'
        'Category'
    )

    # Maximum accepted field lengths from the normalized CSV contract.
    CsvFieldLengths = @{
        Id               = 18
        CaseNumber       = 30
        Subject          = 255
        Description      = 32000
        Status           = 60
        Priority         = 60
        CreatedDate      = 40
        ClosedDate       = 40
        LastModifiedDate = 40
        Category         = 120
    }

    # Status and priority vocabularies accepted from Salesforce. Values are
    # matched case-insensitively and stored in their canonical form.
    CsvAcceptedStatuses = @(
        'New'
        'Open'
        'In Progress'
        'Pending Customer'
        'Escalated'
        'Resolved'
        'Closed'
    )
    CsvAcceptedPriorities = @(
        'Critical'
        'High'
        'Medium'
        'Low'
    )

    # Salesforce identifiers are 15 or 18 characters. Fifteen-character values
    # are normalised to 18 by the importer.
    SalesforceIdShortLength  = 15
    SalesforceIdLongLength   = 18
    SalesforceIdCasePrefix   = '500'
    SalesforceCaseNumberPrefix = '0000'

    # --------------------------------------------------------------------- QA
    # Demonstration data volumes required by the academic specification.
    SeedVolumes = @{
        Categories           = 8
        Technicians          = 5
        Devices              = 15
        Documents            = 30
        DocumentVersions     = 40
        Procedures           = 20
        ProcedureSteps       = 100
        ReferenceCases       = 30
        CaseProcedures       = 40
    }

    # --------------------------------------------------------------- diagnostics
    LogDirectory           = 'logs'
    VerboseSql             = $false
    StopOnFirstSqlError    = $true
}
