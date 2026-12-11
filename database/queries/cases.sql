-- ============================================================================
--  MTKM saved queries - Salesforce reference cases and import bookkeeping
-- ----------------------------------------------------------------------------
--  MULTI-QUERY FILE. Each query starts with a line:  -- @@QUERY <QueryDefName>
--
--  Salesorce is authoritative. Everything here is read-only projection plus the
--  bookkeeping of the import that produced it. No query writes back.
-- ============================================================================


-- @@QUERY qryReferenceCasesList
-- Searchable case register for frmReferenceCases.
--
-- Parameters - neutral values disable a filter:
--   [SearchText]      Text(255)  case number, subject or description
--   [StatusFilter]    Text(60)   '' = every status
--   [PriorityFilter]  Text(60)   '' = every priority
--   [CategoryID]      Long        0 = every category
--   [IncludeArchived] YesNo      True = include archived cases
--   [LinkedOnly]      YesNo      True = only cases with at least one SOP link
PARAMETERS
    [SearchText] Text(255),
    [StatusFilter] Text(60),
    [PriorityFilter] Text(60),
    [CategoryID] Long,
    [IncludeArchived] YesNo,
    [LinkedOnly] YesNo;
SELECT
    rc.ReferenceCaseID,
    rc.SalesforceID,
    rc.CaseNumber,
    rc.CaseSubject,
    rc.CaseStatus,
    rc.CasePriority,
    rc.CategoryID,
    IIf(rc.CategoryID Is Null, 'Unmapped', c.CategoryName) AS CategoryName,
    rc.CreatedDate,
    rc.ClosedDate,
    rc.SourceModifiedAt,
    rc.ImportedAt,
    rc.IsArchived,
    (SELECT Count(*) FROM tblCaseProcedures AS cp
      WHERE cp.ReferenceCaseID = rc.ReferenceCaseID) AS LinkedProcedureCount
FROM tblReferenceCases AS rc
     LEFT JOIN tblCategories AS c
            ON rc.CategoryID = c.CategoryID
WHERE ([IncludeArchived] = True OR rc.IsArchived = False)
  AND ([CategoryID] = 0 OR rc.CategoryID = [CategoryID])
-- A text parameter bound to '' reaches the engine as Null, and Null = '' is not
-- true, so the neutral test must accept Null first or the register silently
-- returns no rows. See qryDocumentsList.sql for the full explanation.
  AND ([StatusFilter] Is Null OR [StatusFilter] = '' OR rc.CaseStatus = [StatusFilter])
  AND ([PriorityFilter] Is Null OR [PriorityFilter] = '' OR rc.CasePriority = [PriorityFilter])
  AND ([SearchText] Is Null OR [SearchText] = ''
       OR rc.CaseNumber Like '*' & [SearchText] & '*'
       OR rc.CaseSubject Like '*' & [SearchText] & '*'
       OR rc.CaseDescription Like '*' & [SearchText] & '*')
  AND ([LinkedOnly] = False
       OR rc.ReferenceCaseID In
          (SELECT cp2.ReferenceCaseID FROM tblCaseProcedures AS cp2))
ORDER BY
    rc.CaseNumber;


-- @@QUERY qryReferenceCaseDetail
-- Full case projection for frmCaseDetails, including the mapped category.
PARAMETERS [ReferenceCaseID] Long;
SELECT
    rc.ReferenceCaseID,
    rc.SalesforceID,
    rc.CaseNumber,
    rc.CaseSubject,
    rc.CaseDescription,
    rc.CaseStatus,
    rc.CasePriority,
    rc.CategoryID,
    c.CategoryCode,
    c.CategoryName,
    rc.CreatedDate,
    rc.ClosedDate,
    rc.SourceModifiedAt,
    rc.ImportedAt,
    rc.IsArchived
FROM tblReferenceCases AS rc
     LEFT JOIN tblCategories AS c
            ON rc.CategoryID = c.CategoryID
WHERE rc.ReferenceCaseID = [ReferenceCaseID];


-- @@QUERY qryCaseProcedures
-- SOP versions associated with one case, resolved to code, title and version so
-- the case detail form can navigate straight to the procedure.
PARAMETERS [ReferenceCaseID] Long;
SELECT
    cp.CaseProcedureID,
    cp.ReferenceCaseID,
    cp.ProcedureVersionID,
    cp.AssociationNotes,
    cp.LinkedAt,
    cp.LinkedByID,
    t.FullName AS LinkedByName,
    p.ProcedureID,
    p.ProcedureCode,
    d.DocumentID,
    d.DocumentTitle,
    dv.VersionID,
    dv.MajorVersion & '.' & dv.MinorVersion AS VersionNumber,
    dv.VersionStatus,
    dv.IsCurrentPublished
FROM ((((tblCaseProcedures AS cp
         INNER JOIN tblProcedureVersions AS pv
                 ON cp.ProcedureVersionID = pv.ProcedureVersionID)
        INNER JOIN tblProcedures AS p
                ON pv.ProcedureID = p.ProcedureID)
       INNER JOIN tblDocumentVersions AS dv
               ON pv.VersionID = dv.VersionID)
      INNER JOIN tblDocuments AS d
              ON dv.DocumentID = d.DocumentID)
     LEFT JOIN tblTechnicians AS t
            ON cp.LinkedByID = t.TechnicianID
WHERE cp.ReferenceCaseID = [ReferenceCaseID]
ORDER BY
    p.ProcedureCode;


-- @@QUERY qryProcedureCases
-- Inverse navigation: which cases were resolved by this procedure version. Used
-- by the case-procedure association report and by frmProcedureDetails.
PARAMETERS [ProcedureVersionID] Long;
SELECT
    rc.ReferenceCaseID,
    rc.CaseNumber,
    rc.CaseSubject,
    rc.CaseStatus,
    rc.CasePriority,
    rc.SourceModifiedAt,
    cp.LinkedAt,
    cp.AssociationNotes
FROM tblCaseProcedures AS cp
     INNER JOIN tblReferenceCases AS rc
             ON cp.ReferenceCaseID = rc.ReferenceCaseID
WHERE cp.ProcedureVersionID = [ProcedureVersionID]
ORDER BY
    rc.CaseNumber;
-- @@QUERY qryCaseBySalesforceId
-- Lookup used by the importer's merge phase: given a normalised Salesforce ID,
-- return the stored row and the timestamp that decides insert / update / skip.
-- Only SourceModifiedAt is compared (BR-29); ImportedAt is informational.
PARAMETERS [SalesforceID] Text(18);
SELECT
    rc.ReferenceCaseID,
    rc.SalesforceID,
    rc.CaseNumber,
    rc.SourceModifiedAt,
    rc.ImportedAt
FROM tblReferenceCases AS rc
WHERE rc.SalesforceID = [SalesforceID];


-- @@QUERY qryCaseNumberExists
-- Secondary duplicate guard: a different Salesforce ID that already claims the
-- same case number is a data problem in the source extract and must be rejected
-- rather than silently overwriting (BR-26).
PARAMETERS [CaseNumber] Text(30), [SalesforceID] Text(18);
SELECT
    rc.ReferenceCaseID,
    rc.SalesforceID,
    rc.CaseNumber
FROM tblReferenceCases AS rc
WHERE rc.CaseNumber = [CaseNumber]
  AND rc.SalesforceID <> [SalesforceID];


-- @@QUERY qryImportHistoryList
-- Import runs, newest first, with the rejection count attached so the history
-- screen does not need a second query per row.
SELECT
    ih.ImportID,
    ih.FileName,
    ih.StartedAt,
    ih.CompletedAt,
    IIf(ih.CompletedAt Is Null, Null,
        DateDiff('s', ih.StartedAt, ih.CompletedAt)) AS DurationSeconds,
    ih.TotalRows,
    ih.InsertedRows,
    ih.UpdatedRows,
    ih.SkippedRows,
    ih.RejectedRows,
    ih.ImportStatus,
    ih.ImportNotes,
    (SELECT Count(*) FROM tblImportErrors AS ie
      WHERE ie.ImportID = ih.ImportID) AS ErrorCount
FROM tblImportHistory AS ih
ORDER BY
    ih.StartedAt DESC;


-- @@QUERY qryImportErrors
-- Rejection detail for one import run.
PARAMETERS [ImportID] Long;
SELECT
    ie.ImportErrorID,
    ie.ImportID,
    ie.RowNumber,
    ie.SourceIdentifier,
    ie.ErrorCode,
    ie.ErrorDescription,
    ie.CreatedAt
FROM tblImportErrors AS ie
WHERE ie.ImportID = [ImportID]
ORDER BY
    ie.RowNumber,
    ie.ImportErrorID;


-- @@QUERY qryImportSummary
-- Aggregate per import run for the "import summaries" report: volume, split and
-- a computed integrity check that the four buckets add up to the row total.
--
-- Nz() is deliberately NOT used. It is a VBA function, not a Jet/ACE one: it
-- resolves only when Access itself provides the expression service. A database
-- opened through the ACE engine alone answers "Undefined function 'Nz' in
-- expression" and the query fails. IIf() plus an explicit Is Null test is part
-- of the engine and behaves identically in both hosts.
SELECT
    ih.ImportID,
    ih.FileName,
    ih.StartedAt,
    ih.ImportStatus,
    ih.TotalRows,
    ih.InsertedRows,
    ih.UpdatedRows,
    ih.SkippedRows,
    ih.RejectedRows,
    (IIf(ih.InsertedRows Is Null, 0, ih.InsertedRows)
     + IIf(ih.UpdatedRows Is Null, 0, ih.UpdatedRows)
     + IIf(ih.SkippedRows Is Null, 0, ih.SkippedRows)
     + IIf(ih.RejectedRows Is Null, 0, ih.RejectedRows)) AS AccountedRows,
    IIf(IIf(ih.TotalRows Is Null, 0, ih.TotalRows)
        = (IIf(ih.InsertedRows Is Null, 0, ih.InsertedRows)
           + IIf(ih.UpdatedRows Is Null, 0, ih.UpdatedRows)
           + IIf(ih.SkippedRows Is Null, 0, ih.SkippedRows)
           + IIf(ih.RejectedRows Is Null, 0, ih.RejectedRows)),
        'Balanced', 'Not balanced') AS BucketCheck,
    (SELECT Count(*) FROM tblImportErrors AS ie
      WHERE ie.ImportID = ih.ImportID) AS ErrorCount
FROM tblImportHistory AS ih
ORDER BY
    ih.StartedAt DESC;


-- @@QUERY qryImportStagingForRun
-- The raw rows of one import run, used by the preview panel of
-- frmImportSalesforce and by the rejection diagnostics.
PARAMETERS [ImportID] Long;
SELECT
    st.StagingID,
    st.ImportID,
    st.SourceRowNumber,
    st.RawSalesforceID,
    st.RawCaseNumber,
    st.RawSubject,
    st.RawStatus,
    st.RawPriority,
    st.RawLastModifiedDate,
    st.RawCategory,
    st.ValidationStatus,
    st.ValidationMessage
FROM tblImportStaging AS st
WHERE st.ImportID = [ImportID]
ORDER BY
    st.SourceRowNumber;


-- @@QUERY qryCaseProcedureAssociationReport
-- Case-to-procedure associations for the association report. Not filtered, so
-- the report itself can group by case or by procedure.
SELECT
    rc.CaseNumber,
    rc.CaseSubject,
    rc.CaseStatus,
    rc.CasePriority,
    p.ProcedureCode,
    d.DocumentTitle,
    dv.MajorVersion & '.' & dv.MinorVersion AS VersionNumber,
    dv.VersionStatus,
    cp.LinkedAt,
    cp.AssociationNotes
FROM ((((tblCaseProcedures AS cp
         INNER JOIN tblReferenceCases AS rc
                 ON cp.ReferenceCaseID = rc.ReferenceCaseID)
        INNER JOIN tblProcedureVersions AS pv
                ON cp.ProcedureVersionID = pv.ProcedureVersionID)
       INNER JOIN tblProcedures AS p
               ON pv.ProcedureID = p.ProcedureID)
      INNER JOIN tblDocumentVersions AS dv
              ON pv.VersionID = dv.VersionID)
     INNER JOIN tblDocuments AS d
             ON dv.DocumentID = d.DocumentID
ORDER BY
    rc.CaseNumber,
    p.ProcedureCode;
