-- ============================================================================
-- qryDashboardDocumentsByCategory
-- ----------------------------------------------------------------------------
-- Document count per technical category, non-archived only, with the category
-- code and name resolved for display. Ordered so the dashboard chart shows a
-- stable sequence between refreshes.
--
-- The archive filter lives in a derived table rather than in the join predicate.
-- The Jet/ACE engine accepts only a single equality in an outer join's ON
-- clause and answers "JOIN expression not supported" otherwise. Filtering before
-- the join is the portable form and still preserves the LEFT JOIN: a category
-- with no documents reports DocumentCount = 0 instead of disappearing.
-- ============================================================================
SELECT
    c.CategoryID,
    c.CategoryCode,
    c.CategoryName,
    Count(d.DocumentID) AS DocumentCount
FROM tblCategories AS c
     LEFT JOIN (SELECT DocumentID, CategoryID
                  FROM tblDocuments
                 WHERE IsArchived = False) AS d
            ON c.CategoryID = d.CategoryID
GROUP BY
    c.CategoryID,
    c.CategoryCode,
    c.CategoryName
ORDER BY
    Count(d.DocumentID) DESC,
    c.CategoryName;
