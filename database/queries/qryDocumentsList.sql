-- ============================================================================
-- qryDocumentsList
-- ----------------------------------------------------------------------------
-- Searchable document list used by frmDocuments and by the knowledge base.
--
-- Parameters (all required; pass the neutral value to disable a filter, which
-- keeps the query a single stable QueryDef instead of building SQL at runtime):
--   [SearchText]  Text(255)  matches code, title, description or keywords
--   [CategoryID]  Long        0 = every category
--   [StatusFilter] Text(20)   '' = every status
--   [IncludeArchived] YesNo   True = include archived documents
--
-- The current published version is joined through IsCurrentPublished = True. A
-- document with no published version yet appears with a Null version number and
-- the literal status Draft, so a freshly registered document is never invisible.
-- ============================================================================
PARAMETERS
    [SearchText] Text(255),
    [CategoryID] Long,
    [StatusFilter] Text(20),
    [IncludeArchived] YesNo;

SELECT
    d.DocumentID,
    d.DocumentCode,
    d.DocumentTitle,
    d.DocumentType,
    c.CategoryID,
    c.CategoryCode,
    c.CategoryName,
    t.FullName AS AuthorName,
    d.ReviewDueDate,
    d.Keywords,
    d.IsArchived,
    d.CreatedAt,
    d.UpdatedAt,
    dv.VersionID,
    dv.MajorVersion,
    dv.MinorVersion,
    IIf(dv.VersionID Is Null, Null, dv.MajorVersion & "." & dv.MinorVersion) AS CurrentVersion,
    IIf(dv.VersionID Is Null, "Draft", dv.VersionStatus) AS CurrentStatus,
    IIf(dv.VersionID Is Null, "", dv.StorageType) AS StorageType,
    IIf(dv.VersionID Is Null, "", dv.FileLocation) AS FileLocation,
    IIf(d.ReviewDueDate Is Null, "", IIf(d.ReviewDueDate < Date(), "Overdue", "Scheduled")) AS ReviewState
FROM ((tblDocuments AS d
       INNER JOIN tblCategories AS c
               ON d.CategoryID = c.CategoryID)
      LEFT JOIN tblTechnicians AS t
             ON d.AuthorID = t.TechnicianID)
     LEFT JOIN tblDocumentVersions AS dv
            ON d.DocumentID = dv.DocumentID
           AND dv.IsCurrentPublished = True
WHERE ([IncludeArchived] = True OR d.IsArchived = False)
  AND ([CategoryID] = 0 OR d.CategoryID = [CategoryID])
  AND ([StatusFilter] = "" OR IIf(dv.VersionID Is Null, "Draft", dv.VersionStatus) = [StatusFilter])
  AND ([SearchText] = ""
       OR d.DocumentCode Like "*" & [SearchText] & "*"
       OR d.DocumentTitle Like "*" & [SearchText] & "*"
       OR d.DocumentDescription Like "*" & [SearchText] & "*"
       OR d.Keywords Like "*" & [SearchText] & "*")
ORDER BY
    d.DocumentCode;
