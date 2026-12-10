-- ============================================================================
--  MTKM saved queries - reference lookups for combo boxes and settings
-- ----------------------------------------------------------------------------
--  MULTI-QUERY FILE. Each query starts with a line:  -- @@QUERY <QueryDefName>
--
--  Every combo box in the application binds to one of these queries rather than
--  to a table, because a table binds every row including deactivated ones.
--  BR-16 requires that inactive categories, technicians and devices are not
--  selectable for new records; the "[IncludeInactive] = False" default enforces
--  that at the query level so a form cannot accidentally bypass it.
-- ============================================================================


-- @@QUERY qryLookupCategories
-- Category combo source. Ordered by name so the list is stable.
PARAMETERS [IncludeInactive] YesNo;
SELECT
    c.CategoryID,
    c.CategoryCode,
    c.CategoryName,
    c.IsActive
FROM tblCategories AS c
WHERE ([IncludeInactive] = True OR c.IsActive = True)
ORDER BY
    c.CategoryName;


-- @@QUERY qryLookupTechnicians
-- Technician combo source used for author, reviewer and association author.
-- These are reference records, not accounts: nothing here authenticates anybody.
PARAMETERS [IncludeInactive] YesNo;
SELECT
    t.TechnicianID,
    t.TechnicianCode,
    t.FullName,
    t.DepartmentName,
    t.JobTitle,
    t.IsActive,
    t.TechnicianCode & ' - ' & t.FullName AS DisplayName
FROM tblTechnicians AS t
WHERE ([IncludeInactive] = True OR t.IsActive = True)
ORDER BY
    t.FullName;


-- @@QUERY qryLookupDevices
-- Device combo source. DisplayName concatenation keeps the grid compact on
-- frmProcedureDetails where the list is embedded rather than dropped down.
PARAMETERS [IncludeInactive] YesNo;
SELECT
    dv.DeviceID,
    dv.Manufacturer,
    dv.ModelName,
    dv.DeviceType,
    dv.IsActive,
    dv.Manufacturer & ' ' & dv.ModelName AS DisplayName
FROM tblDevices AS dv
WHERE ([IncludeInactive] = True OR dv.IsActive = True)
ORDER BY
    dv.Manufacturer,
    dv.ModelName;


-- ----------------------------------------------------------------------------
--  Vocabulary lookups
-- ----------------------------------------------------------------------------
--  The four queries below return a fixed list of allowed values rather than
--  rows from a table. That is deliberate: a validation rule is enforced by the
--  engine, so the control must offer every permitted value, including ones no
--  record currently uses. Deriving the list from the data would silently shrink
--  it.
--
--  Two engine constraints shape the text.
--
--  1. Every UNION branch carries a FROM. ACE rejects a saved query in which
--     every branch selects only literals, answering error 3012 "Query input
--     must contain at least one table or query" when the query is opened - not
--     when it is created. SQLite accepts the datasource-less form, so the
--     defect only appears against the real engine.
--
--  2. The anchor is an aggregate with no GROUP BY, so it yields exactly one row
--     even when tblSettings is empty. The vocabulary length is therefore fixed
--     regardless of any data.
-- ----------------------------------------------------------------------------


-- @@QUERY qryLookupDocumentTypes
-- Document type vocabulary. Mirrors the ValidationRule on
-- tblDocuments.DocumentType, so the combo can never offer a value the field
-- would reject.
SELECT 'Reference' AS DocumentType
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor01
UNION ALL SELECT 'Runbook'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor02
UNION ALL SELECT 'Network Diagram'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor03
UNION ALL SELECT 'Configuration Guide'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor04
UNION ALL SELECT 'Troubleshooting Guide'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor05
UNION ALL SELECT 'Policy'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor06
UNION ALL SELECT 'Standard Operating Procedure'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor07
UNION ALL SELECT 'Checklist'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor08
UNION ALL SELECT 'Vendor Bulletin'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor09;


-- @@QUERY qryLookupVersionStatuses
-- Workflow state vocabulary for filter combos. The four states are the only
-- values tblDocumentVersions.VersionStatus accepts.
SELECT 'Draft' AS VersionStatus
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor01
UNION ALL SELECT 'Under Review'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor02
UNION ALL SELECT 'Approved'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor03
UNION ALL SELECT 'Archived'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor04;


-- @@QUERY qryLookupStorageTypes
-- Storage vocabulary for tblDocumentVersions.StorageType.
SELECT 'InlineText' AS StorageType
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor01
UNION ALL SELECT 'LocalFile'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor02
UNION ALL SELECT 'ExternalLink'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor03;


-- @@QUERY qryLookupCaseStatuses
-- Case status vocabulary, matching CsvAcceptedStatuses in build.config.psd1.
SELECT 'New' AS CaseStatus
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor01
UNION ALL SELECT 'Open'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor02
UNION ALL SELECT 'In Progress'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor03
UNION ALL SELECT 'Pending Customer'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor04
UNION ALL SELECT 'Escalated'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor05
UNION ALL SELECT 'Resolved'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor06
UNION ALL SELECT 'Closed'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor07;


-- @@QUERY qryLookupCasePriorities
-- Case priority vocabulary for tblReferenceCases.CasePriority.
SELECT 'Critical' AS CasePriority
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor01
UNION ALL SELECT 'High'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor02
UNION ALL SELECT 'Medium'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor03
UNION ALL SELECT 'Low'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor04;


-- @@QUERY qrySettingsList
-- Configuration rows for frmSettings. edSettings. Only getters convert the text
-- value to its declared type.
SELECT
    st.SettingID,
    st.SettingKey,
    st.SettingValue,
    st.SettingDescription,
    st.UpdatedAt
FROM tblSettings AS st
ORDER BY
    st.SettingKey;
