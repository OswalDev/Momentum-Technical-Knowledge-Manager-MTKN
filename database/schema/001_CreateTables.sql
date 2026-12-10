-- ============================================================================
--  Momentum Technical Knowledge Manager (MTKM)
--  001_CreateTables.sql
-- ----------------------------------------------------------------------------
--  Canonical Access SQL DDL for the 16 tables of the MTKM database.
--
--  Target:   Microsoft Access ACCDB, ACE engine
--  Executed by: scripts/Build-Tables.ps1 through DAO Database.Execute,
--               one statement per `GO` batch (see Split-MtkmSqlBatch).
--
--  Conventions used throughout the schema
--  --------------------------------------
--  * AutoNumber primary keys:            AUTOINCREMENT
--  * Foreign keys:                       LONG          (32-bit Long Integer)
--  * Short text:                         TEXT(n)       (n <= 255)
--  * Long text:                          MEMO          (unbounded, 1 GB limit)
--  * Boolean:                            YESNO         (stored as -1 / 0)
--  * Timestamps:                         DATETIME      (Access Date/Time, UTC+local
--                                                       as written by VBA Now/Date)
--  * Counter / duration columns:         LONG
--
--  Design rules applied
--  --------------------
--  * Referential integrity is declared in database/relationships/relationships.psd1
--    and applied through DAO, because Access DDL cannot express FOREIGN KEY.
--  * NO CASCADE DELETE anywhere. Historical information is logically archived
--    (IsArchived / IsActive / VersionStatus = 'Archived'), never physically
--    removed. A physical delete is refused by the relation definitions.
--  * Field-level DEFAULT values and VALIDATION RULEs cannot be expressed in
--    Access DDL either; they are declared in
--    database/schema/002_ColumnProperties.psd1 and applied by Build-Tables.ps1
--    through DAO Field properties.
--  * Uniqueness is enforced with CREATE UNIQUE INDEX statements in
--    database/indexes/001_CreateIndexes.sql, not inline, so that the index
--    inventory is reviewable on its own.
--
--  Demonstration data is synthetic. See database/seeds/.
-- ============================================================================


-- ----------------------------------------------------------------------------
-- 1. tblCategories
--    Taxonomy of technical domains: VoIP, UCaaS, Networking, SIP, RTP and Call
--    Quality, Device Configuration, Monitoring, Technical Escalation.
-- ----------------------------------------------------------------------------
CREATE TABLE tblCategories
(
    CategoryID          AUTOINCREMENT,
    CategoryCode        TEXT(20)    NOT NULL,
    CategoryName        TEXT(120)   NOT NULL,
    CategoryDescription MEMO,
    IsActive            YESNO       NOT NULL,
    CreatedAt           DATETIME    NOT NULL,
    UpdatedAt           DATETIME,
    CONSTRAINT PK_tblCategories PRIMARY KEY (CategoryID)
);
GO


-- ----------------------------------------------------------------------------
-- 2. tblTechnicians
--    Reference catalogue of support staff used as document authors, reviewers
--    and procedure owners. These are NOT authentication accounts: the
--    application implements no login and stores no credential.
-- ----------------------------------------------------------------------------
CREATE TABLE tblTechnicians
(
    TechnicianID   AUTOINCREMENT,
    TechnicianCode TEXT(20)  NOT NULL,
    FullName       TEXT(150) NOT NULL,
    EmailAddress   TEXT(200),
    DepartmentName TEXT(120),
    JobTitle       TEXT(120),
    IsActive       YESNO    NOT NULL,
    CreatedAt      DATETIME NOT NULL,
    CONSTRAINT PK_tblTechnicians PRIMARY KEY (TechnicianID)
);
GO


-- ----------------------------------------------------------------------------
-- 3. tblDevices
--    Device model reference catalogue (Cisco, Yealink, Poly, EdgeMarc, Adtran,
--    AudioCodes). Procedures declare which models they cover through
--    tblProcedureDevices.
-- ----------------------------------------------------------------------------
CREATE TABLE tblDevices
(
    DeviceID          AUTOINCREMENT,
    Manufacturer      TEXT(80)  NOT NULL,
    ModelName         TEXT(120) NOT NULL,
    DeviceType        TEXT(60)  NOT NULL,
    DeviceDescription MEMO,
    IsActive          YESNO    NOT NULL,
    CONSTRAINT PK_tblDevices PRIMARY KEY (DeviceID)
);
GO


-- ----------------------------------------------------------------------------
-- 4. tblDocuments
--    Stable identity of a technical document. Content lives in
--    tblDocumentVersions so that revisions never destroy history.
-- ----------------------------------------------------------------------------
CREATE TABLE tblDocuments
(
    DocumentID          AUTOINCREMENT,
    DocumentCode        TEXT(40)  NOT NULL,
    DocumentTitle       TEXT(200) NOT NULL,
    DocumentDescription MEMO,
    CategoryID          LONG      NOT NULL,
    DocumentType        TEXT(40)  NOT NULL,
    AuthorID            LONG      NOT NULL,
    ReviewDueDate       DATETIME,
    -- MEMO, not TEXT(500): the ACE engine caps TEXT at 255 characters and
    -- rejects a larger declared size outright. The 500-character limit stated
    -- in build.config.psd1 (MaxKeywordsLength) is a rule enforced by
    -- modValidation, not a column width.
    Keywords            MEMO,
    CreatedAt           DATETIME  NOT NULL,
    UpdatedAt           DATETIME,
    IsArchived          YESNO     NOT NULL,
    CONSTRAINT PK_tblDocuments PRIMARY KEY (DocumentID)
);
GO


-- ----------------------------------------------------------------------------
-- 5. tblDocumentVersions
--    Immutable content per revision plus the mutable workflow state.
--
--    VersionStatus  : Draft | Under Review | Approved | Archived
--    StorageType    : InlineText | LocalFile | ExternalLink
--    FileLocation   : either a repository-relative path (LocalFile) or an
--                     approved https:// SharePoint/OneDrive URL (ExternalLink);
--                     NULL for InlineText, whose content is in DocumentContent.
--
--    IsCurrentPublished is the "currently published revision" flag. Access has
--    no filtered unique index, so the invariant "at most one true value per
--    DocumentID" is maintained transactionally by modVersionControl and
--    verified by modVersionControl.VerifySinglePublishedVersion after every
--    approval.
-- ----------------------------------------------------------------------------
CREATE TABLE tblDocumentVersions
(
    VersionID          AUTOINCREMENT,
    DocumentID         LONG      NOT NULL,
    MajorVersion       LONG      NOT NULL,
    MinorVersion       LONG      NOT NULL,
    VersionStatus      TEXT(20)  NOT NULL,
    VersionTitle       TEXT(200),
    VersionSummary     MEMO,
    DocumentContent    MEMO,
    FileLocation       TEXT(255),
    StorageType        TEXT(20)  NOT NULL,
    ChangeSummary      MEMO,
    CreatedByID        LONG,
    ReviewedByID       LONG,
    CreatedAt          DATETIME  NOT NULL,
    ReviewedAt         DATETIME,
    ApprovedAt         DATETIME,
    IsCurrentPublished YESNO     NOT NULL,
    CONSTRAINT PK_tblDocumentVersions PRIMARY KEY (VersionID)
);
GO


-- ----------------------------------------------------------------------------
-- 6. tblProcedures
--    A Standard Operating Procedure is a document with structure: it owns a
--    procedures row that points back at the document identity.
-- ----------------------------------------------------------------------------
CREATE TABLE tblProcedures
(
    ProcedureID   AUTOINCREMENT,
    DocumentID    LONG      NOT NULL,
    ProcedureCode TEXT(40)  NOT NULL,
    CreatedAt     DATETIME  NOT NULL,
    IsActive      YESNO     NOT NULL,
    CONSTRAINT PK_tblProcedures PRIMARY KEY (ProcedureID)
);
GO


-- ----------------------------------------------------------------------------
-- 7. tblProcedureVersions
--    Structured SOP content for one document version. The VersionID foreign key
--    is what guarantees that a procedure version belongs to the correct
--    document version: the version row already belongs to a single document.
--
--    EstimatedMinutes is the technician effort estimate, used for coverage
--    reporting; it is not an SLA and no SLA is modelled anywhere.
-- ----------------------------------------------------------------------------
CREATE TABLE tblProcedureVersions
(
    ProcedureVersionID AUTOINCREMENT,
    ProcedureID        LONG     NOT NULL,
    VersionID          LONG     NOT NULL,
    ProcedureObjective MEMO,
    ProcedureScope     MEMO,
    Symptoms           MEMO,
    PossibleCauses     MEMO,
    Prerequisites      MEMO,
    EscalationCriteria MEMO,
    ExpectedOutcome    MEMO,
    RequiredTools      MEMO,
    EstimatedMinutes   LONG,
    CONSTRAINT PK_tblProcedureVersions PRIMARY KEY (ProcedureVersionID)
);
GO


-- ----------------------------------------------------------------------------
-- 8. tblProcedureSteps
--    Ordered troubleshooting steps belonging to one procedure version.
--    StepNumber starts at 1 and is unique per procedure version within an
--    ordering that modProcedures keeps dense; uniqueness is enforced by
--    IDX_ProcedureSteps_Order.
-- ----------------------------------------------------------------------------
CREATE TABLE tblProcedureSteps
(
    StepID              AUTOINCREMENT,
    ProcedureVersionID  LONG      NOT NULL,
    StepNumber          LONG      NOT NULL,
    StepTitle           TEXT(200) NOT NULL,
    StepInstructions    MEMO,
    ExpectedResult      MEMO,
    IsMandatory         YESNO     NOT NULL,
    CONSTRAINT PK_tblProcedureSteps PRIMARY KEY (StepID)
);
GO


-- ----------------------------------------------------------------------------
-- 9. tblProcedureDevices
--    Many-to-many coverage between a procedure version and device models.
--    Scoped to the version so historical coverage survives revisioning.
-- ----------------------------------------------------------------------------
CREATE TABLE tblProcedureDevices
(
    ProcedureDeviceID  AUTOINCREMENT,
    ProcedureVersionID LONG NOT NULL,
    DeviceID           LONG NOT NULL,
    CONSTRAINT PK_tblProcedureDevices PRIMARY KEY (ProcedureDeviceID)
);
GO


-- ----------------------------------------------------------------------------
-- 10. tblReferenceCases
--     Read-only projection of a Salesforce case. Salesforce remains the
--     authoritative incident platform: MTKM never writes back, never assigns,
--     never closes and never computes an SLA.
--
--     SalesforceID  : normalised 18-character identifier (unique)
--     CaseNumber    : preserved verbatim, including leading zeros
--     SourceModifiedAt : the Salesforce LastModifiedDate, normalised to UTC;
--                        this is the column the importer compares, never
--                        ImportedAt.
-- ----------------------------------------------------------------------------
CREATE TABLE tblReferenceCases
(
    ReferenceCaseID  AUTOINCREMENT,
    SalesforceID     TEXT(18)  NOT NULL,
    CaseNumber       TEXT(30)  NOT NULL,
    CaseSubject      TEXT(255) NOT NULL,
    CaseDescription  MEMO,
    CaseStatus       TEXT(60),
    CasePriority     TEXT(60),
    CategoryID       LONG,
    CreatedDate      DATETIME,
    ClosedDate       DATETIME,
    SourceModifiedAt DATETIME,
    ImportedAt       DATETIME  NOT NULL,
    IsArchived       YESNO     NOT NULL,
    CONSTRAINT PK_tblReferenceCases PRIMARY KEY (ReferenceCaseID)
);
GO


-- ----------------------------------------------------------------------------
-- 11. tblCaseProcedures
--     Many-to-many between a reference case and the exact procedure version
--     that resolved it. This is the knowledge-transfer artefact: the link
--     survives every later revision of the procedure and every later import of
--     the case.
-- ----------------------------------------------------------------------------
CREATE TABLE tblCaseProcedures
(
    CaseProcedureID    AUTOINCREMENT,
    ReferenceCaseID    LONG     NOT NULL,
    ProcedureVersionID LONG     NOT NULL,
    AssociationNotes   MEMO,
    LinkedAt           DATETIME NOT NULL,
    LinkedByID         LONG,
    CONSTRAINT PK_tblCaseProcedures PRIMARY KEY (CaseProcedureID)
);
GO


-- ----------------------------------------------------------------------------
-- 12. tblImportHistory
--     One row per CSV import run. Counts must satisfy
--     TotalRows = InsertedRows + UpdatedRows + SkippedRows + RejectedRows,
--     verified by modSalesforceImport before the transaction commits.
-- ----------------------------------------------------------------------------
CREATE TABLE tblImportHistory
(
    ImportID     AUTOINCREMENT,
    FileName     TEXT(255) NOT NULL,
    StartedAt    DATETIME   NOT NULL,
    CompletedAt  DATETIME,
    TotalRows    LONG,
    InsertedRows LONG,
    UpdatedRows  LONG,
    SkippedRows  LONG,
    RejectedRows LONG,
    ImportStatus TEXT(20)   NOT NULL,
    ImportNotes  MEMO,
    CONSTRAINT PK_tblImportHistory PRIMARY KEY (ImportID)
);
GO


-- ----------------------------------------------------------------------------
-- 13. tblImportErrors
--     Row-level rejection detail. Retained after the import so that a rejected
--     record can be explained to the operator without re-running anything.
-- ----------------------------------------------------------------------------
CREATE TABLE tblImportErrors
(
    ImportErrorID    AUTOINCREMENT,
    ImportID         LONG      NOT NULL,
    RowNumber        LONG,
    SourceIdentifier TEXT(80),
    ErrorCode        TEXT(20),
    ErrorDescription TEXT(255),
    CreatedAt        DATETIME  NOT NULL,
    CONSTRAINT PK_tblImportErrors PRIMARY KEY (ImportErrorID)
);
GO


-- ----------------------------------------------------------------------------
-- 14. tblAuditLog
--     Application-level action log written by modAudit. It records who did what
--     inside the application. It is NOT tamper-proof, it is NOT an immutable
--     ledger, and it implies NO regulatory compliance.
-- ----------------------------------------------------------------------------
CREATE TABLE tblAuditLog
(
    AuditID      AUTOINCREMENT,
    WindowsUser  TEXT(120) NOT NULL,
    ActionType   TEXT(40)  NOT NULL,
    EntityName   TEXT(60)  NOT NULL,
    EntityID     LONG,
    ActionDetails MEMO,
    CreatedAt    DATETIME  NOT NULL,
    CONSTRAINT PK_tblAuditLog PRIMARY KEY (AuditID)
);
GO


-- ----------------------------------------------------------------------------
-- 15. tblSettings
--     Key/value configuration read and written by modSettings. Keys are defined
--     in modConstants; values are text and converted by typed accessors.
-- ----------------------------------------------------------------------------
CREATE TABLE tblSettings
(
    SettingID          AUTOINCREMENT,
    SettingKey         TEXT(80)  NOT NULL,
    SettingValue       MEMO,
    SettingDescription TEXT(255),
    UpdatedAt          DATETIME  NOT NULL,
    CONSTRAINT PK_tblSettings PRIMARY KEY (SettingID)
);
GO


-- ----------------------------------------------------------------------------
-- 16. tblImportStaging
--     Raw, unparsed projection of every CSV row for one import. Staging is
--     written before any merge so that an import is fully reproducible and any
--     rejection can be explained from durable evidence.
--
--     Raw* date columns are TEXT on purpose: the source value is preserved
--     verbatim, and the parse result plus its diagnostic live in
--     ValidationStatus / ValidationMessage.
-- ----------------------------------------------------------------------------
CREATE TABLE tblImportStaging
(
    StagingID             AUTOINCREMENT,
    ImportID              LONG      NOT NULL,
    SourceRowNumber       LONG      NOT NULL,
    RawSalesforceID       TEXT(30),
    RawCaseNumber         TEXT(40),
    RawSubject            TEXT(255),
    RawDescription        MEMO,
    RawStatus             TEXT(60),
    RawPriority           TEXT(60),
    RawCreatedDate        TEXT(40),
    RawClosedDate         TEXT(40),
    RawLastModifiedDate   TEXT(40),
    RawCategory           TEXT(120),
    ValidationStatus      TEXT(20),
    ValidationMessage     TEXT(255),
    CONSTRAINT PK_tblImportStaging PRIMARY KEY (StagingID)
);
GO
