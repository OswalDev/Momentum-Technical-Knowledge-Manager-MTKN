-- ============================================================================
--  MTKM saved queries - audit trail
-- ----------------------------------------------------------------------------
--  MULTI-QUERY FILE. Each query starts with a line:  -- @@QUERY <QueryDefName>
--
--  tblAuditLog records application actions. It is an operational log written by
--  modAudit, NOT a security control: it is not tamper-proof, it is not an
--  immutable ledger, and nothing here implies a compliance certification.
-- ============================================================================


-- @@QUERY qryAuditTrail
-- Filtered audit view for the audit-history report and screen.
--
-- Parameters
--   [DateFrom]    DateTime   inclusive lower bound on CreatedAt
--   [DateTo]      DateTime   inclusive upper bound on CreatedAt
--   [EntityName]  Text(60)   '' = every entity
--   [WindowsUser] Text(120)  '' = every user
PARAMETERS
    [DateFrom] DateTime,
    [DateTo] DateTime,
    [EntityName] Text(60),
    [WindowsUser] Text(120);
SELECT
    a.AuditID,
    a.CreatedAt,
    a.WindowsUser,
    a.ActionType,
    a.EntityName,
    a.EntityID,
    a.ActionDetails
FROM tblAuditLog AS a
WHERE a.CreatedAt >= [DateFrom]
  AND a.CreatedAt <= [DateTo]
-- A text parameter bound to '' reaches the engine as Null, and Null = '' is not
-- true, so the neutral test must accept Null first or the trail silently returns
-- no rows. See qryDocumentsList.sql for the full explanation.
  AND ([EntityName] Is Null OR [EntityName] = '' OR a.EntityName = [EntityName])
  AND ([WindowsUser] Is Null OR [WindowsUser] = '' OR a.WindowsUser = [WindowsUser])
ORDER BY
    a.CreatedAt DESC,
    a.AuditID DESC;


-- @@QUERY qryAuditRecent
-- The twenty most recent audited actions, for the dashboard activity strip.
SELECT TOP 20
    a.AuditID,
    a.CreatedAt,
    a.WindowsUser,
    a.ActionType,
    a.EntityName,
    a.EntityID,
    a.ActionDetails
FROM tblAuditLog AS a
ORDER BY
    a.CreatedAt DESC,
    a.AuditID DESC;


-- @@QUERY qryAuditSummary
-- Action counts by type over the whole log, for the audit report summary band.
SELECT
    a.ActionType,
    Count(*) AS ActionCount,
    Max(a.CreatedAt) AS LastOccurredAt
FROM tblAuditLog AS a
GROUP BY
    a.ActionType
ORDER BY
    Count(*) DESC;


-- @@QUERY qryAuditEntityTypes
-- Distinct entity names, so the audit screen can populate its filter combo from
-- what has actually been recorded rather than from a hard-coded list.
SELECT DISTINCT
    a.EntityName
FROM tblAuditLog AS a
ORDER BY
    a.EntityName;


-- @@QUERY qryAuditUsers
-- Distinct Windows users present in the log, for the same reason.
SELECT DISTINCT
    a.WindowsUser
FROM tblAuditLog AS a
ORDER BY
    a.WindowsUser;
