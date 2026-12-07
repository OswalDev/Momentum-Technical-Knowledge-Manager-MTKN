-- ============================================================================
-- qryDashboardDocumentsByCategory
-- ----------------------------------------------------------------------------
-- Document count per technical category, non-archived only, with the category
-- code and name resolved for display. Ordered so the dashboard chart shows a
-- stable sequence between refreshes.
-- ============================================================================
SELECT
    c.CategoryID,
    c.CategoryCode,
    c.CategoryName,
    Count(d.DocumentID) AS DocumentCount
FROM tblCategories AS c
     LEFT JOIN tblDocuments AS d
            ON c.CategoryID = d.CategoryID
           AND d.IsArchived = False
GROUP BY
    c.CategoryID,
    c.CategoryCode,
    c.CategoryName
ORDER BY
    Count(d.DocumentID) DESC,
    c.CategoryName;
