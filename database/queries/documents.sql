-- ============================================================================
--  MTKM saved queries - document management
-- ----------------------------------------------------------------------------
--  MULTI-QUERY FILE
--  Each query starts with a marker line:      -- @@QUERY <QueryDefName>
--  scripts/Build-Queries.ps1 splits the file on that marker and creates one
--  saved QueryDef per section, named exactly as the marker. Lines before the
--  first marker are file-level comments and are ignored.
--
--  Rationale: keeping the queries of one module in one reviewable file makes the
--  data contract of that module visible in a single diff, while the marker keeps
--  each QueryDef independently addressable from VBA (CurrentDb.QueryDefs).
-- ============================================================================
-- @@QUERY qryDocumentVersions
-- Every version of one document, newest first, with reviewer and creator
-- resolved. Used by frmDocumentDetails and by the version-history report.
PARAMETERS [DocumentID] Long;
SELECT
    dv.VersionID,
    dv.DocumentID,
    dv.MajorVersion,
    dv.MinorVersion,
    dv.MajorVersion & "." & dv.MinorVersion AS VersionNumber,
    dv.VersionStatus,
    dv.VersionTitle,
    dv.VersionSummary,
    dv.ChangeSummary,
    dv.StorageType,
    dv.FileLocation,
    dv.IsCurrentPublished,
    dv.CreatedAt,
    dv.ReviewedAt,
    dv.ApprovedAt,
    creator.FullName AS CreatedByName,
    reviewer.FullName AS ReviewedByName
FROM (tblDocumentVersions AS dv
      LEFT JOIN tblTechnicians AS creator
             ON dv.CreatedByID = creator.TechnicianID)
     LEFT JOIN tblTechnicians AS reviewer
            ON dv.ReviewedByID = reviewer.TechnicianID
WHERE dv.DocumentID = [DocumentID]
ORDER BY
    dv.MajorVersion DESC,
    dv.MinorVersion DESC;


-- @@QUERY qryDocumentVersionContent
-- One version with everything needed to read it: the document identity,
-- category, author, reviewer and the stored content. For LocalFile versions
-- DocumentContent is empty by design; the form resolves FileLocation against
-- the document repository and shows the file text or offers to open it.
PARAMETERS [VersionID] Long;
SELECT
    dv.VersionID,
    dv.DocumentID,
    d.DocumentCode,
    d.DocumentTitle,
    d.DocumentDescription,
    d.DocumentType,
    c.CategoryName,
    author.FullName AS AuthorName,
    d.ReviewDueDate,
    d.Keywords,
    dv.MajorVersion,
    dv.MinorVersion,
    dv.MajorVersion & "." & dv.MinorVersion AS VersionNumber,
    dv.VersionStatus,
    dv.VersionSummary,
    dv.DocumentContent,
    dv.StorageType,
    dv.FileLocation,
    dv.ChangeSummary,
    dv.CreatedAt,
    dv.ReviewedAt,
    dv.ApprovedAt,
    dv.IsCurrentPublished,
    creator.FullName AS CreatedByName,
    reviewer.FullName AS ReviewedByName
FROM ((((tblDocumentVersions AS dv
        INNER JOIN tblDocuments AS d
                ON dv.DocumentID = d.DocumentID)
       INNER JOIN tblCategories AS c
               ON d.CategoryID = c.CategoryID)
      LEFT JOIN tblTechnicians AS author
             ON d.AuthorID = author.TechnicianID)
     LEFT JOIN tblTechnicians AS creator
            ON dv.CreatedByID = creator.TechnicianID)
     LEFT JOIN tblTechnicians AS reviewer
            ON dv.ReviewedByID = reviewer.TechnicianID
WHERE dv.VersionID = [VersionID];


-- @@QUERY qryCurrentPublishedVersions
-- The single published revision of every document, plus the owning document and
-- its category. Default source for the knowledge base (BR-17).
SELECT
    d.DocumentID,
    d.DocumentCode,
    d.DocumentTitle,
    d.DocumentType,
    d.Keywords,
    c.CategoryName,
    dv.VersionID,
    dv.MajorVersion & "." & dv.MinorVersion AS VersionNumber,
    dv.VersionTitle,
    dv.VersionSummary,
    dv.StorageType,
    dv.FileLocation,
    dv.ApprovedAt,
    t.FullName AS AuthorName
FROM ((tblDocuments AS d
       INNER JOIN tblCategories AS c
               ON d.CategoryID = c.CategoryID)
      INNER JOIN tblDocumentVersions AS dv
              ON d.DocumentID = dv.DocumentID)
     LEFT JOIN tblTechnicians AS t
            ON d.AuthorID = t.TechnicianID
WHERE d.IsArchived = False
  AND dv.VersionStatus = 'Approved'
  AND dv.IsCurrentPublished = True
ORDER BY
    d.DocumentCode;


-- @@QUERY qryDocumentsCatalog
-- Full document catalog for the catalog report. Archived documents are included
-- so the printed catalog is a complete inventory; the report filters if needed.
SELECT
    d.DocumentCode,
    d.DocumentTitle,
    d.DocumentType,
    c.CategoryCode,
    c.CategoryName,
    author.FullName AS AuthorName,
    d.ReviewDueDate,
    d.Keywords,
    d.IsArchived,
    d.CreatedAt,
    d.UpdatedAt,
    dv.MajorVersion & "." & dv.MinorVersion AS CurrentVersion,
    IIf(dv.VersionID Is Null, "Draft", dv.VersionStatus) AS CurrentStatus,
    dv.ReviewedByName,
    dv.ApprovedAt
-- The version/reviewer pair is materialised as a derived table. Two reasons,
-- both enforced by the Jet/ACE engine: an outer join's ON clause accepts only a
-- single equality ("JOIN expression not supported" otherwise), and the nullable
-- side of a LEFT JOIN cannot itself be a parenthesised join. The derived table
-- resolves the reviewer first and keeps the LEFT JOIN, so a document without a
-- published version still appears.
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


-- @@QUERY qryDocumentsByCategory
-- Count and age profile per category, for the "documents by category" report.
SELECT
    c.CategoryCode,
    c.CategoryName,
    c.IsActive,
    Count(d.DocumentID) AS DocumentCount,
    Sum(IIf(d.IsArchived = True, 1, 0)) AS ArchivedCount,
    Min(d.CreatedAt) AS FirstCreatedAt,
    Max(d.UpdatedAt) AS LastUpdatedAt
FROM tblCategories AS c
     LEFT JOIN tblDocuments AS d
            ON c.CategoryID = d.CategoryID
GROUP BY
    c.CategoryCode,
    c.CategoryName,
    c.IsActive
ORDER BY
    c.CategoryName;


-- @@QUERY qryDocumentsPendingReview
-- The review queue: versions awaiting a decision, how long they have waited and
-- who owns them. Drives the "documents pending review" report.
SELECT
    d.DocumentCode,
    d.DocumentTitle,
    c.CategoryName,
    dv.MajorVersion & "." & dv.MinorVersion AS VersionNumber,
    dv.VersionStatus,
    dv.CreatedAt,
    Date() - DateValue(dv.CreatedAt) AS DaysWaiting,
    reviewer.FullName AS AssignedReviewer,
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


-- @@QUERY qryPublishedDocuments
-- Only the currently published, approved revisions of non-archived documents,
-- with a review-overdue flag. Drives the "published documents" report.
SELECT
    d.DocumentCode,
    d.DocumentTitle,
    d.DocumentType,
    c.CategoryName,
    t.FullName AS AuthorName,
    dv.MajorVersion & "." & dv.MinorVersion AS VersionNumber,
    dv.ApprovedAt,
    dv.StorageType,
    dv.FileLocation,
    d.ReviewDueDate,
    IIf(d.ReviewDueDate Is Null, "No review scheduled",
        IIf(d.ReviewDueDate < Date(), "Overdue", "In date")) AS ReviewState
FROM ((tblDocuments AS d
       INNER JOIN tblCategories AS c
               ON d.CategoryID = c.CategoryID)
      INNER JOIN tblDocumentVersions AS dv
              ON d.DocumentID = dv.DocumentID)
     LEFT JOIN tblTechnicians AS t
            ON d.AuthorID = t.TechnicianID
WHERE d.IsArchived = False
  AND dv.VersionStatus = 'Approved'
  AND dv.IsCurrentPublished = True
ORDER BY
    c.CategoryName,
    d.DocumentCode;


-- @@QUERY qryDocumentCodeExists
-- Duplicate-code guard used before insert (BR-01). Returns one row per match.
PARAMETERS [DocumentCode] Text(40), [ExcludeDocumentID] Long;
SELECT
    d.DocumentID,
    d.DocumentCode
FROM tblDocuments AS d
WHERE d.DocumentCode = [DocumentCode]
  AND ([ExcludeDocumentID] = 0 OR d.DocumentID <> [ExcludeDocumentID]);
