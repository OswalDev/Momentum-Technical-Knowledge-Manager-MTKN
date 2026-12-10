-- ============================================================================
-- qryDashboardCounters
-- ----------------------------------------------------------------------------
-- One row, nine indicators, consumed by frmDashboard.
--
-- Created as a saved QueryDef by scripts/Build-Queries.ps1 and opened by
-- modDashboard/the dashboard form's timer refresh. Access SQL supports scalar
-- subqueries in the SELECT list, so the whole dashboard costs one round trip.
--
-- Definitions
--   TotalDocuments          non-archived document identities (BR-18)
--   PublishedDocuments      versions currently published and approved (BR-10)
--   DraftDocuments          versions in Draft
--   PendingReviewDocuments  versions in Under Review (the review queue)
--   ApprovedProcedures      SOPs whose published version is Approved
--   ReferenceCases          non-archived imported cases
--   LinkedCases             distinct cases that have at least one SOP link
--   LastImportAt            start time of the most recent import run
--   UpcomingReviews         documents due for review within 30 days
-- ============================================================================
SELECT
    (SELECT Count(*)
       FROM tblDocuments
      WHERE IsArchived = False) AS TotalDocuments,

    (SELECT Count(*)
       FROM tblDocumentVersions
      WHERE VersionStatus = 'Approved'
        AND IsCurrentPublished = True) AS PublishedDocuments,

    (SELECT Count(*)
       FROM tblDocumentVersions
      WHERE VersionStatus = 'Draft') AS DraftDocuments,

    (SELECT Count(*)
       FROM tblDocumentVersions
      WHERE VersionStatus = 'Under Review') AS PendingReviewDocuments,

    (SELECT Count(*)
       FROM tblProcedureVersions AS pv
            INNER JOIN tblDocumentVersions AS dv
                    ON pv.VersionID = dv.VersionID
      WHERE dv.VersionStatus = 'Approved'
        AND dv.IsCurrentPublished = True) AS ApprovedProcedures,

    (SELECT Count(*)
       FROM tblReferenceCases
      WHERE IsArchived = False) AS ReferenceCases,

    (SELECT Count(*)
       FROM (SELECT DISTINCT ReferenceCaseID FROM tblCaseProcedures) AS linked) AS LinkedCases,

    (SELECT Max(StartedAt)
       FROM tblImportHistory) AS LastImportAt,

    (SELECT Count(*)
       FROM tblDocuments
      WHERE IsArchived = False
        AND ReviewDueDate Is Not Null
        AND ReviewDueDate <= (Date() + 30)) AS UpcomingReviews
-- ACE requires a datasource for every saved query: a statement whose SELECT list
-- holds only scalar subqueries is rejected when it is opened, with error 3012
-- "Query input must contain at least one table or query". SQLite accepts such a
-- statement, which is why this only surfaced against the real engine.
--
-- The anchor is an aggregate with no GROUP BY, so it yields exactly one row even
-- when tblSettings is empty. That keeps the dashboard at one row / nine
-- indicators without depending on any particular settings row existing.
FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor;
