-- ============================================================================
-- qryDashboardUpcomingReviews
-- ----------------------------------------------------------------------------
-- Documents whose scheduled review falls inside the next 30 days, plus those
-- already overdue. Overdue rows are the ones where ReviewDueDate is before today;
-- the dashboard marks them in the warning colour rather than excluding them,
-- because an overdue review is the more urgent case.
--
-- Non-archived documents only: an archived document is not scheduled for review.
-- ============================================================================
SELECT
    d.DocumentID,
    d.DocumentCode,
    d.DocumentTitle,
    c.CategoryName,
    d.ReviewDueDate,
    IIf(d.ReviewDueDate < Date(), 'Overdue', 'Due soon') AS ReviewState,
    (d.ReviewDueDate - Date()) AS DaysRemaining,
    t.FullName AS AuthorName
FROM (tblDocuments AS d
      INNER JOIN tblCategories AS c
              ON d.CategoryID = c.CategoryID)
     LEFT JOIN tblTechnicians AS t
            ON d.AuthorID = t.TechnicianID
WHERE d.IsArchived = False
  AND d.ReviewDueDate Is Not Null
  AND d.ReviewDueDate <= (Date() + 30)
ORDER BY
    d.ReviewDueDate;
