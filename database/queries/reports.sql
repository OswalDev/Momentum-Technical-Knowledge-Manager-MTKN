-- ============================================================================
--  MTKM saved queries - report data sources
-- ----------------------------------------------------------------------------
--  MULTI-QUERY FILE. Each query starts with a line:  -- @@QUERY <QueryDefName>
--
--  A native Access report may bind only to one RecordSource, but a report needs
--  a main body plus grouped detail. The pairing used here is therefore
--  "one header query + one detail query", and the report's grouping and sorting
--  is declared in src/reports/<name>.report.psd1.
--
--  XLSX export is performed by modReports against the SAME QueryDef, using
--  DoCmd.TransferSpreadsheet with acSpreadsheetTypeExcel12Xml. That is why each
--  report query keeps flat, uniquely named columns: a spreadsheet must not have
--  duplicate headers, so every column alias is distinct and spelled out.
-- ============================================================================


-- @@QUERY qryReportSopDetails
-- Header rows for the "SOP details" report: one row per approved SOP, with its
-- document identity, taxonomy, ownership and approval metadata.
SELECT
    p.ProcedureCode,
    d.DocumentCode,
    d.DocumentTitle,
    c.CategoryName,
    dv.MajorVersion & '.' & dv.MinorVersion AS SopVersion,
    pv.ProcedureObjective,
    pv.ProcedureScope,
    pv.Symptoms,
    pv.PossibleCauses,
    pv.Prerequisites,
    pv.RequiredTools,
    pv.EscalationCriteria,
    pv.ExpectedOutcome,
    pv.EstimatedMinutes,
    author.FullName AS AuthorName,
    reviewer.FullName AS ReviewedByName,
    dv.ApprovedAt
-- The whole chain is parenthesised, with the two optional technician lookups
-- inside the outermost parentheses. Jet/ACE rejects an outer join appended after
-- a closed chain ("JOIN expression not supported").
FROM (((((tblProcedureVersions AS pv
          INNER JOIN tblProcedures AS p
                  ON pv.ProcedureID = p.ProcedureID)
         INNER JOIN tblDocumentVersions AS dv
                 ON pv.VersionID = dv.VersionID)
        INNER JOIN tblDocuments AS d
                ON dv.DocumentID = d.DocumentID)
       INNER JOIN tblCategories AS c
               ON d.CategoryID = c.CategoryID)
      LEFT JOIN tblTechnicians AS author
             ON d.AuthorID = author.TechnicianID)
     LEFT JOIN tblTechnicians AS reviewer
            ON dv.ReviewedByID = reviewer.TechnicianID
WHERE dv.VersionStatus = 'Approved'
  AND dv.IsCurrentPublished = True
  AND d.IsArchived = False
ORDER BY
    p.ProcedureCode;


-- @@QUERY qryReportSopSteps
-- Detail rows for the "SOP details" report: every step of every approved SOP,
-- ordered so the subreport prints them in sequence.
SELECT
    p.ProcedureCode,
    s.StepNumber,
    s.StepTitle,
    s.StepInstructions,
    s.ExpectedResult,
    s.IsMandatory
FROM ((tblProcedureSteps AS s
       INNER JOIN tblProcedureVersions AS pv
               ON s.ProcedureVersionID = pv.ProcedureVersionID)
      INNER JOIN tblProcedures AS p
              ON pv.ProcedureID = p.ProcedureID)
     INNER JOIN tblDocumentVersions AS dv
             ON pv.VersionID = dv.VersionID
WHERE dv.VersionStatus = 'Approved'
  AND dv.IsCurrentPublished = True
ORDER BY
    p.ProcedureCode,
    s.StepNumber;


-- @@QUERY qryReportSopDevices
-- Device coverage rows for the "SOP details" report.
SELECT
    p.ProcedureCode,
    dev.Manufacturer,
    dev.ModelName,
    dev.DeviceType
FROM (((tblProcedureDevices AS pd
        INNER JOIN tblDevices AS dev
                ON pd.DeviceID = dev.DeviceID)
       INNER JOIN tblProcedureVersions AS pv
               ON pd.ProcedureVersionID = pv.ProcedureVersionID)
      INNER JOIN tblProcedures AS p
              ON pv.ProcedureID = p.ProcedureID)
     INNER JOIN tblDocumentVersions AS dv
             ON pv.VersionID = dv.VersionID
WHERE dv.VersionStatus = 'Approved'
  AND dv.IsCurrentPublished = True
ORDER BY
    p.ProcedureCode,
    dev.Manufacturer,
    dev.ModelName;


-- @@QUERY qryReportDocumentCatalog
-- Flat catalogue for the "document catalogue" report and its XLSX export.
SELECT
    d.DocumentCode,
    d.DocumentTitle,
    d.DocumentType,
    c.CategoryCode,
    c.CategoryName,
    author.FullName AS AuthorName,
    dv.ReviewedByName,
    dv.MajorVersion & '.' & dv.MinorVersion AS CurrentVersion,
    IIf(dv.VersionID Is Null, 'Draft', dv.VersionStatus) AS CurrentStatus,
    d.ReviewDueDate,
    d.IsArchived,
    d.Keywords,
    d.CreatedAt,
    d.UpdatedAt,
    dv.ApprovedAt
-- The version/reviewer pair is a derived table: an outer join's ON clause accepts
-- only a single equality in Jet/ACE, and the nullable side of a LEFT JOIN cannot
-- be a parenthesised join. Resolving the reviewer first keeps the LEFT JOIN, so a
-- document with no published version still appears in the catalogue.
FROM ((tblDocuments AS d
       INNER JOIN tblCategories AS c
               ON d.CategoryID = c.CategoryID)
      LEFT JOIN tblTechnicians AS author
             ON d.AuthorID = author.TechnicianID)
     LEFT JOIN (SELECT dv2.VersionID, dv2.DocumentID, dv2.MajorVersion,
                       dv2.MinorVersion, dv2.VersionStatus, dv2.ApprovedAt,
                       rt.FullName AS ReviewedByName
                  FROM tblDocumentVersions AS dv2
                       LEFT JOIN tblTechnicians AS rt
                              ON dv2.ReviewedByID = rt.TechnicianID
                 WHERE dv2.IsCurrentPublished = True) AS dv
            ON d.DocumentID = dv.DocumentID
ORDER BY
    c.CategoryName,
    d.DocumentCode;
-- @@QUERY qryReportProcedureCoverage
-- "Procedure coverage" report: for every published SOP, how complete it is —
-- number of steps, number of mandatory steps, how many device models it covers
-- and how many reference cases point at it. This is the evidence a reviewer
-- needs to judge whether the SOP actually standardises the work.
SELECT
    p.ProcedureCode,
    d.DocumentCode,
    d.DocumentTitle,
    c.CategoryName,
    dv.MajorVersion & '.' & dv.MinorVersion AS SopVersion,
    dv.ApprovedAt,
    (SELECT Count(*) FROM tblProcedureSteps AS s
      WHERE s.ProcedureVersionID = pv.ProcedureVersionID) AS StepCount,
    (SELECT Count(*) FROM tblProcedureSteps AS sm
      WHERE sm.ProcedureVersionID = pv.ProcedureVersionID
        AND sm.IsMandatory = True) AS MandatoryStepCount,
    (SELECT Count(*) FROM tblProcedureDevices AS pd
      WHERE pd.ProcedureVersionID = pv.ProcedureVersionID) AS DeviceCount,
    (SELECT Count(*) FROM tblCaseProcedures AS cp
      WHERE cp.ProcedureVersionID = pv.ProcedureVersionID) AS CaseCount,
    pv.EstimatedMinutes
FROM ((((tblProcedureVersions AS pv
         INNER JOIN tblProcedures AS p
                 ON pv.ProcedureID = p.ProcedureID)
        INNER JOIN tblDocumentVersions AS dv
                ON pv.VersionID = dv.VersionID)
       INNER JOIN tblDocuments AS d
               ON dv.DocumentID = d.DocumentID)
      INNER JOIN tblCategories AS c
              ON d.CategoryID = c.CategoryID)
WHERE dv.VersionStatus = 'Approved'
  AND dv.IsCurrentPublished = True
ORDER BY
    c.CategoryName,
    p.ProcedureCode;


-- @@QUERY qryReportSopRegister
-- Compact register of every SOP with its workflow state, for the SOP register
-- listing at the front of the printed procedure pack.
SELECT
    p.ProcedureCode,
    d.DocumentCode,
    d.DocumentTitle,
    c.CategoryName,
    IIf(dv.VersionID Is Null, '(no version)', dv.MajorVersion & '.' & dv.MinorVersion) AS SopVersion,
    IIf(dv.VersionID Is Null, 'Draft', dv.VersionStatus) AS SopStatus,
    IIf(dv.IsCurrentPublished = True, 'Yes', 'No') AS IsPublished,
    author.FullName AS AuthorName,
    d.ReviewDueDate,
    p.IsActive
FROM (((tblProcedures AS p
        INNER JOIN tblDocuments AS d
                ON p.DocumentID = d.DocumentID)
       INNER JOIN tblCategories AS c
               ON d.CategoryID = c.CategoryID)
      LEFT JOIN tblTechnicians AS author
             ON d.AuthorID = author.TechnicianID)
     LEFT JOIN (SELECT dv2.DocumentID, dv2.VersionID, dv2.MajorVersion,
                       dv2.MinorVersion, dv2.VersionStatus, dv2.IsCurrentPublished
                  FROM tblDocumentVersions AS dv2
                       INNER JOIN tblProcedureVersions AS pv2
                               ON pv2.VersionID = dv2.VersionID
                 WHERE dv2.IsCurrentPublished = True) AS dv
            ON d.DocumentID = dv.DocumentID
ORDER BY
    c.CategoryName,
    p.ProcedureCode;


-- @@QUERY qryReportDocumentsPendingReview
-- Flat version of the pending-review queue with the waiting age in days, for the
-- printable review agenda.
SELECT
    d.DocumentCode,
    d.DocumentTitle,
    c.CategoryName,
    dv.MajorVersion & '.' & dv.MinorVersion AS PendingVersion,
    dv.CreatedAt,
    Date() - DateValue(dv.CreatedAt) AS DaysWaiting,
    IIf(reviewer.FullName Is Null, '(unassigned)', reviewer.FullName) AS AssignedReviewer,
    author.FullName AS AuthorName,
    d.ReviewDueDate
FROM (((tblDocumentVersions AS dv
        INNER JOIN tblDocuments AS d
                ON dv.DocumentID = d.DocumentID)
       INNER JOIN tblCategories AS c
               ON d.CategoryID = c.CategoryID)
      LEFT JOIN tblTechnicians AS reviewer
             ON dv.ReviewedByID = reviewer.TechnicianID)
     LEFT JOIN tblTechnicians AS author
            ON d.AuthorID = author.TechnicianID
WHERE dv.VersionStatus = 'Under Review'
ORDER BY
    dv.CreatedAt;


-- @@QUERY qryReportAuditHistory
-- Audit rows joined to nothing (tblAuditLog has no foreign keys by design) but
-- formatted for print: the detail column is already bounded by modAudit.
SELECT
    a.CreatedAt,
    a.WindowsUser,
    a.ActionType,
    a.EntityName,
    a.EntityID,
    a.ActionDetails
FROM tblAuditLog AS a
ORDER BY
    a.CreatedAt DESC;


-- @@QUERY qryReportImportSummaries
-- Import runs formatted for the printed import summary, including the bucket
-- integrity check computed in qryImportSummary.
--
-- Nz() is deliberately NOT used. It is a VBA function, not a Jet/ACE one: it
-- resolves only when Access provides the expression service, and a database
-- opened through the ACE engine alone answers "Undefined function 'Nz' in
-- expression". IIf() plus an explicit Is Null test belongs to the engine and
-- behaves identically in both hosts.
SELECT
    ih.ImportID,
    ih.FileName,
    ih.StartedAt,
    ih.CompletedAt,
    ih.ImportStatus,
    IIf(ih.TotalRows Is Null, 0, ih.TotalRows) AS TotalRows,
    IIf(ih.InsertedRows Is Null, 0, ih.InsertedRows) AS InsertedRows,
    IIf(ih.UpdatedRows Is Null, 0, ih.UpdatedRows) AS UpdatedRows,
    IIf(ih.SkippedRows Is Null, 0, ih.SkippedRows) AS SkippedRows,
    IIf(ih.RejectedRows Is Null, 0, ih.RejectedRows) AS RejectedRows,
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
