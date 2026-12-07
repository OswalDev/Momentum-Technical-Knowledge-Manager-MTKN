-- ============================================================================
--  Momentum Technical Knowledge Manager (MTKM)
--  001_CreateIndexes.sql
-- ----------------------------------------------------------------------------
--  Unique constraints and search indexes for the 16-table schema.
--
--  Executed by: scripts/Build-Tables.ps1 after 001_CreateTables.sql.
--
--  Access dialect notes
--  -------------------
--  * Access SQL supports  CREATE [UNIQUE] INDEX name ON table (col, col)
--    and the modifiers  WITH PRIMARY | WITH DISALLOW NULL | WITH IGNORE NULL.
--  * Only the PRIMARY KEY variant may be created once per table and is already
--    declared inline in 001_CreateTables.sql, so it is not repeated here.
--  * There is no filtered / partial unique index in Access. The invariant
--    "at most one IsCurrentPublished = True per DocumentID" therefore cannot
--    be expressed declaratively; it is enforced transactionally in
--    modVersionControl.ApproveVersion and re-verified by
--    modVersionControl.VerifySinglePublishedVersion.
--  * Index names are prefixed by intent so the inventory is readable:
--        UX_  unique constraint          IX_  non-unique search index
--  * SQL Server syntax (CREATE UNIQUE INDEX ... WHERE ...) is invalid here and
--    is deliberately not used.
-- ============================================================================


-- ----------------------------------------------------------------------------
-- A. UNIQUE CONSTRAINTS
-- ----------------------------------------------------------------------------

-- A.1  Category codes are the human key used by imports and reports.
CREATE UNIQUE INDEX UX_Categories_Code
    ON tblCategories (CategoryCode)
    WITH DISALLOW NULL;
GO

-- A.2  Technician codes are the human key used by authors / reviewers.
CREATE UNIQUE INDEX UX_Technicians_Code
    ON tblTechnicians (TechnicianCode)
    WITH DISALLOW NULL;
GO

-- A.3  A device model is identified by its manufacturer plus model name.
CREATE UNIQUE INDEX UX_Devices_Manufacturer_Model
    ON tblDevices (Manufacturer, ModelName)
    WITH DISALLOW NULL;
GO

-- A.4  BR-01  Document codes are unique across the whole repository.
CREATE UNIQUE INDEX UX_Documents_Code
    ON tblDocuments (DocumentCode)
    WITH DISALLOW NULL;
GO

-- A.5  BR-05  A document has at most one version per Major.Minor pair.
CREATE UNIQUE INDEX UX_DocumentVersions_Number
    ON tblDocumentVersions (DocumentID, MajorVersion, MinorVersion)
    WITH DISALLOW NULL;
GO

-- A.6  BR-13  Procedure codes are unique across the whole repository.
CREATE UNIQUE INDEX UX_Procedures_Code
    ON tblProcedures (ProcedureCode)
    WITH DISALLOW NULL;
GO

-- A.7  A document may own at most one procedure: this is the one-to-one
--      tblDocuments <-> tblProcedures edge of the model.
CREATE UNIQUE INDEX UX_Procedures_Document
    ON tblProcedures (DocumentID)
    WITH DISALLOW NULL;
GO

-- A.8  A document version may back at most one procedure version: this is the
--      one-to-one tblDocumentVersions <-> tblProcedureVersions edge, and the
--      structural guarantee that a procedure version belongs to exactly one
--      document version.
CREATE UNIQUE INDEX UX_ProcedureVersions_Version
    ON tblProcedureVersions (VersionID)
    WITH DISALLOW NULL;
GO

-- A.9  BR-14  Step numbers are positive and unique within a procedure version.
--      Positivity itself is a field validation rule (StepNumber > 0) applied by
--      Build-Tables.ps1 from 002_ColumnProperties.psd1; uniqueness is here.
CREATE UNIQUE INDEX UX_ProcedureSteps_Order
    ON tblProcedureSteps (ProcedureVersionID, StepNumber)
    WITH DISALLOW NULL;
GO

-- A.10 A device model may be listed only once per procedure version.
CREATE UNIQUE INDEX UX_ProcedureDevices_Pair
    ON tblProcedureDevices (ProcedureVersionID, DeviceID)
    WITH DISALLOW NULL;
GO

-- A.11 BR-26  A Salesforce case may appear only once; this is the duplicate
--      guard the importer relies on. The column is NOT NULL so DISALLOW NULL
--      is redundant but harmless.
CREATE UNIQUE INDEX UX_ReferenceCases_SalesforceId
    ON tblReferenceCases (SalesforceID)
    WITH DISALLOW NULL;
GO

-- A.12 Salesforce case numbers are unique in the source system and are used as
--      the human search key.
CREATE UNIQUE INDEX UX_ReferenceCases_CaseNumber
    ON tblReferenceCases (CaseNumber)
    WITH DISALLOW NULL;
GO

-- A.13 A case may be linked to a given procedure version only once.
CREATE UNIQUE INDEX UX_CaseProcedures_Pair
    ON tblCaseProcedures (ReferenceCaseID, ProcedureVersionID)
    WITH DISALLOW NULL;
GO

-- A.14 Setting keys are unique; modSettings resolves them by key.
CREATE UNIQUE INDEX UX_Settings_Key
    ON tblSettings (SettingKey)
    WITH DISALLOW NULL;
GO

-- A.15 A source row number appears once per import. This makes the staging
--      table self-describing and prevents duplicated staging fragments if an
--      import is retried into the same ImportID.
CREATE UNIQUE INDEX UX_ImportStaging_Row
    ON tblImportStaging (ImportID, SourceRowNumber)
    WITH DISALLOW NULL;
GO


-- ----------------------------------------------------------------------------
-- B. SEARCH AND JOIN INDEXES
-- ----------------------------------------------------------------------------

-- B.1 Documents: filter by category, by author, by archive state.
CREATE INDEX IX_Documents_Category
    ON tblDocuments (CategoryID);
GO

CREATE INDEX IX_Documents_Author
    ON tblDocuments (AuthorID);
GO

CREATE INDEX IX_Documents_ArchiveState
    ON tblDocuments (IsArchived, UpdatedAt);
GO

-- B.2 Documents: review due date drives the "upcoming reviews" dashboard tile
--     and the "documents pending review" report.
CREATE INDEX IX_Documents_ReviewDueDate
    ON tblDocuments (ReviewDueDate);
GO

-- B.3 Versions: the version list on frmDocumentDetails filters by document and
--     orders by status then version number.
CREATE INDEX IX_DocumentVersions_Document
    ON tblDocumentVersions (DocumentID, VersionStatus);
GO

-- B.4 Versions: the "pending review" and "approved" dashboard counters scan by
--     status.
CREATE INDEX IX_DocumentVersions_Status
    ON tblDocumentVersions (VersionStatus);
GO

-- B.5 Versions: locating the currently published revision of every document.
CREATE INDEX IX_DocumentVersions_Current
    ON tblDocumentVersions (IsCurrentPublished, DocumentID);
GO

-- B.6 Versions: reviewer workload list.
CREATE INDEX IX_DocumentVersions_Reviewer
    ON tblDocumentVersions (ReviewedByID);
GO

-- B.7 Procedure versions: resolve the SOP behind a document version, and the
--     document version behind an SOP (used by every knowledge-base join).
CREATE INDEX IX_ProcedureVersions_Procedure
    ON tblProcedureVersions (ProcedureID);
GO

-- B.8 Steps: ordered retrieval for preview and PDF export.
CREATE INDEX IX_ProcedureSteps_Version
    ON tblProcedureSteps (ProcedureVersionID, StepNumber);
GO

-- B.9 Device coverage: "which SOPs cover model X" is a knowledge-base filter.
CREATE INDEX IX_ProcedureDevices_Device
    ON tblProcedureDevices (DeviceID);
GO

-- B.10 Reference cases: filters on the cases screen.
CREATE INDEX IX_ReferenceCases_Category
    ON tblReferenceCases (CategoryID);
GO

CREATE INDEX IX_ReferenceCases_Status
    ON tblReferenceCases (CaseStatus, CasePriority);
GO

-- B.11 Reference cases: the importer's "is the source newer?" comparison.
CREATE INDEX IX_ReferenceCases_SourceModified
    ON tblReferenceCases (SourceModifiedAt);
GO

-- B.12 Case procedures: navigate from a case to its procedures and back.
CREATE INDEX IX_CaseProcedures_Procedure
    ON tblCaseProcedures (ProcedureVersionID);
GO

-- B.13 Import history: the history screen lists newest first.
CREATE INDEX IX_ImportHistory_StartedAt
    ON tblImportHistory (StartedAt);
GO

-- B.14 Import errors: grouped per import for the error report.
CREATE INDEX IX_ImportErrors_Import
    ON tblImportErrors (ImportID, RowNumber);
GO

-- B.15 Staging: per-import retrieval during the merge phase.
CREATE INDEX IX_ImportStaging_Import
    ON tblImportStaging (ImportID, ValidationStatus);
GO

-- B.16 Audit log: the audit report filters by entity and by date range.
CREATE INDEX IX_AuditLog_Entity
    ON tblAuditLog (EntityName, EntityID);
GO

CREATE INDEX IX_AuditLog_CreatedAt
    ON tblAuditLog (CreatedAt);
GO

CREATE INDEX IX_AuditLog_User
    ON tblAuditLog (WindowsUser, CreatedAt);
GO
