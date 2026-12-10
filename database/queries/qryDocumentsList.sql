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
-- The "currently published version" filter is pushed into a derived table.
-- The Jet/ACE engine accepts only a single equality in an outer join's ON clause
-- and otherwise answers "JOIN expression not supported"; filtering inside the
-- derived table keeps the LEFT JOIN, so a document with no published version
-- still appears (with a Null version number and the literal status Draft).
FROM ((tblDocuments AS d
       INNER JOIN tblCategories AS c
               ON d.CategoryID = c.CategoryID)
      LEFT JOIN tblTechnicians AS t
             ON d.AuthorID = t.TechnicianID)
     LEFT JOIN (SELECT VersionID, DocumentID, MajorVersion, MinorVersion,
                       VersionStatus, StorageType, FileLocation
                  FROM tblDocumentVersions
                 WHERE IsCurrentPublished = True) AS dv
            ON d.DocumentID = dv.DocumentID
WHERE ([IncludeArchived] = True OR d.IsArchived = False)
  AND ([CategoryID] = 0 OR d.CategoryID = [CategoryID])
-- A text parameter bound to an empty string arrives at the engine as Null, and
-- Null = '' is not true, so a neutral filter written as "[P] = ''" silently
-- returns zero rows instead of every row. Every neutral test must therefore
-- accept Null first: Is Null catches the neutral case, = '' catches an explicit
-- empty string, and the equality catches a real value.
  AND ([StatusFilter] Is Null OR [StatusFilter] = ""
       OR IIf(dv.VersionID Is Null, "Draft", dv.VersionStatus) = [StatusFilter])
  AND ([SearchText] Is Null OR [SearchText] = ""
       OR d.DocumentCode Like "*" & [SearchText] & "*"
       OR d.DocumentTitle Like "*" & [SearchText] & "*"
       OR d.DocumentDescription Like "*" & [SearchText] & "*"
       OR d.Keywords Like "*" & [SearchText] & "*")
ORDER BY
    d.DocumentCode;
