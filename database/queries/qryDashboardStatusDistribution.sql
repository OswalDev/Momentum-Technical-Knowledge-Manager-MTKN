-- ============================================================================
-- qryDashboardStatusDistribution
-- ----------------------------------------------------------------------------
-- Count of document versions per workflow state. The four state literals are
-- the fixed vocabulary enforced by the VersionStatus validation rule, and the
-- UNION shape guarantees the dashboard always shows all four buckets even when
-- a bucket is empty (a bare GROUP BY would silently omit it).
-- ============================================================================
-- Every UNION branch carries a FROM. ACE rejects a saved query whose branches
-- select only literals, answering error 3012 "Query input must contain at least
-- one table or query" when the query is opened - not when it is created. SQLite
-- accepts the datasource-less form, which is why this only surfaced against the
-- real engine.
--
-- The anchor is an aggregate with no GROUP BY, so each branch yields exactly one
-- row even when tblSettings is empty. The chart therefore always plots all four
-- workflow states, which is the whole point of the UNION shape.
SELECT
    'Draft' AS VersionStatus,
    (SELECT Count(*) FROM tblDocumentVersions WHERE VersionStatus = 'Draft') AS StatusCount
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor01
UNION ALL
SELECT
    'Under Review',
    (SELECT Count(*) FROM tblDocumentVersions WHERE VersionStatus = 'Under Review')
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor02
UNION ALL
SELECT
    'Approved',
    (SELECT Count(*) FROM tblDocumentVersions WHERE VersionStatus = 'Approved')
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor03
UNION ALL
SELECT
    'Archived',
    (SELECT Count(*) FROM tblDocumentVersions WHERE VersionStatus = 'Archived')
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor04;
