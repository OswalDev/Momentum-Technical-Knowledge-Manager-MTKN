-- ============================================================================
-- qryDashboardStatusDistribution
-- ----------------------------------------------------------------------------
-- Count of document versions per workflow state. The four state literals are
-- the fixed vocabulary enforced by the VersionStatus validation rule, and the
-- UNION shape guarantees the dashboard always shows all four buckets even when
-- a bucket is empty (a bare GROUP BY would silently omit it).
-- ============================================================================
SELECT
    'Draft' AS VersionStatus,
    (SELECT Count(*) FROM tblDocumentVersions WHERE VersionStatus = 'Draft') AS StatusCount
UNION ALL
SELECT
    'Under Review',
    (SELECT Count(*) FROM tblDocumentVersions WHERE VersionStatus = 'Under Review')
UNION ALL
SELECT
    'Approved',
    (SELECT Count(*) FROM tblDocumentVersions WHERE VersionStatus = 'Approved')
UNION ALL
SELECT
    'Archived',
    (SELECT Count(*) FROM tblDocumentVersions WHERE VersionStatus = 'Archived');
