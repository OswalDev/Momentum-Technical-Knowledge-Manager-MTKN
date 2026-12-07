-- ============================================================================
-- qryDashboardRecentlyUpdated
-- ----------------------------------------------------------------------------
-- The ten most recently touched document versions, with the owning document and
-- the responsible technician resolved. Archival state is carried so the tile can
-- mark archived rows instead of hiding them (BR-18 excludes them from search,
-- not from the activity feed).
-- ============================================================================
SELECT TOP 10
    dv.VersionID,
    d.DocumentCode,
    d.DocumentTitle,
    dv.MajorVersion,
    dv.MinorVersion,
    dv.VersionStatus,
    dv.CreatedAt,
    dv.ApprovedAt,
    t.FullName AS CreatedByName
FROM (tblDocumentVersions AS dv
      INNER JOIN tblDocuments AS d
              ON dv.DocumentID = d.DocumentID)
     LEFT JOIN tblTechnicians AS t
            ON dv.CreatedByID = t.TechnicianID
ORDER BY
    dv.CreatedAt DESC;
