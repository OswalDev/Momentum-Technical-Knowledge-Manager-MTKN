-- ============================================================================
--  MTKM saved queries - version control
-- ----------------------------------------------------------------------------
--  MULTI-QUERY FILE. Each query starts with a line:  -- @@QUERY <QueryDefName>
--
--  Read side of the workflow Draft -> Under Review -> Approved -> Archived and
--  of the invariant "at most one currently published version per document"
--  (BR-10). modVersionControl owns the writes; these queries only observe.
-- ============================================================================
-- @@QUERY qryVersionHistory
-- Every version of one document with its state, authors and timestamps. Nothing
-- is filtered out: preserved history is the point of the module (BR-08).
PARAMETERS [DocumentID] Long;
SELECT
    dv.VersionID,
    dv.DocumentID,
    dv.MajorVersion,
    dv.MinorVersion,
    dv.MajorVersion & '.' & dv.MinorVersion AS VersionNumber,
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
    reviewer.FullName AS ReviewedByName,
    IIf(dv.IsCurrentPublished = True, 'Current', '') AS CurrentMarker
FROM (tblDocumentVersions AS dv
      LEFT JOIN tblTechnicians AS creator
             ON dv.CreatedByID = creator.TechnicianID)
     LEFT JOIN tblTechnicians AS reviewer
            ON dv.ReviewedByID = reviewer.TechnicianID
WHERE dv.DocumentID = [DocumentID]
ORDER BY
    dv.MajorVersion DESC,
    dv.MinorVersion DESC;


-- @@QUERY qryVersionDetail
-- One version in full, including stored content, so the comparison panel can
-- show historical text without loading the whole table.
PARAMETERS [VersionID] Long;
SELECT
    dv.VersionID,
    dv.DocumentID,
    d.DocumentCode,
    d.DocumentTitle,
    dv.MajorVersion,
    dv.MinorVersion,
    dv.MajorVersion & '.' & dv.MinorVersion AS VersionNumber,
    dv.VersionStatus,
    dv.VersionTitle,
    dv.VersionSummary,
    dv.DocumentContent,
    dv.FileLocation,
    dv.StorageType,
    dv.ChangeSummary,
    dv.CreatedByID,
    dv.ReviewedByID,
    dv.CreatedAt,
    dv.ReviewedAt,
    dv.ApprovedAt,
    dv.IsCurrentPublished
FROM tblDocumentVersions AS dv
     INNER JOIN tblDocuments AS d
             ON dv.DocumentID = d.DocumentID
WHERE dv.VersionID = [VersionID];


-- @@QUERY qryPublishedVersionCount
-- Invariant probe: how many versions of this document are flagged as the current
-- publication. Legal values are 0 (never published) and 1; anything else is a
-- defect that modVersionControl refuses to commit (BR-10).
PARAMETERS [DocumentID] Long;
SELECT
    Count(*) AS PublishedCount
FROM tblDocumentVersions AS dv
WHERE dv.DocumentID = [DocumentID]
  AND dv.IsCurrentPublished = True;


-- @@QUERY qryCurrentPublishedVersionOf
-- The version currently published for one document, if any. Used by the approval
-- transaction to find the row it must supersede.
PARAMETERS [DocumentID] Long;
SELECT
    dv.VersionID,
    dv.MajorVersion,
    dv.MinorVersion,
    dv.VersionStatus,
    dv.ApprovedAt
FROM tblDocumentVersions AS dv
WHERE dv.DocumentID = [DocumentID]
  AND dv.IsCurrentPublished = True;


-- @@QUERY qryNextVersionNumber
-- Highest Major and the highest Minor used within it, for this document.
-- modVersionControl derives the successor from this inside the approval
-- transaction so two operators cannot mint the same number.
PARAMETERS [DocumentID] Long;
SELECT
    Max(dv.MajorVersion) AS MaxMajor,
    (SELECT Max(dv2.MinorVersion)
       FROM tblDocumentVersions AS dv2
      WHERE dv2.DocumentID = [DocumentID]
        AND dv2.MajorVersion =
            (SELECT Max(dv3.MajorVersion)
               FROM tblDocumentVersions AS dv3
              WHERE dv3.DocumentID = [DocumentID])) AS MaxMinor
FROM tblDocumentVersions AS dv
WHERE dv.DocumentID = [DocumentID];


-- @@QUERY qryVersionExists
-- Uniqueness probe for (DocumentID, MajorVersion, MinorVersion), so a friendly
-- message is produced before the engine raises a duplicate-key error.
PARAMETERS [DocumentID] Long, [MajorVersion] Long, [MinorVersion] Long;
SELECT
    dv.VersionID,
    dv.MajorVersion,
    dv.MinorVersion
FROM tblDocumentVersions AS dv
WHERE dv.DocumentID = [DocumentID]
  AND dv.MajorVersion = [MajorVersion]
  AND dv.MinorVersion = [MinorVersion];


-- @@QUERY qryVersionHistoryReport
-- Unfiltered history across all documents for the "version history" report.
SELECT
    d.DocumentCode,
    d.DocumentTitle,
    dv.MajorVersion & '.' & dv.MinorVersion AS VersionNumber,
    dv.VersionStatus,
    dv.IsCurrentPublished,
    dv.ChangeSummary,
    dv.CreatedAt,
    dv.ReviewedAt,
    dv.ApprovedAt,
    creator.FullName AS CreatedByName,
    reviewer.FullName AS ReviewedByName
FROM ((tblDocumentVersions AS dv
       INNER JOIN tblDocuments AS d
               ON dv.DocumentID = d.DocumentID)
      LEFT JOIN tblTechnicians AS creator
             ON dv.CreatedByID = creator.TechnicianID)
     LEFT JOIN tblTechnicians AS reviewer
            ON dv.ReviewedByID = reviewer.TechnicianID
ORDER BY
    d.DocumentCode,
    dv.MajorVersion DESC,
    dv.MinorVersion DESC;
