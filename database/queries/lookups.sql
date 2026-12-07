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


-- @@QUERY qryLookupDocumentTypes
-- Document type vocabulary. Mirrors the ValidationRule on
-- tblDocuments.DocumentType, so the combo can never offer a value the field
-- would reject.
SELECT 'Reference' AS DocumentType
UNION ALL SELECT 'Runbook'
UNION ALL SELECT 'Network Diagram'
UNION ALL SELECT 'Configuration Guide'
UNION ALL SELECT 'Troubleshooting Guide'
UNION ALL SELECT 'Policy'
UNION ALL SELECT 'Standard Operating Procedure'
UNION ALL SELECT 'Checklist'
UNION ALL SELECT 'Vendor Bulletin';


-- @@QUERY qryLookupVersionStatuses
-- Workflow state vocabulary for filter combos.
SELECT 'Draft' AS VersionStatus
UNION ALL SELECT 'Under Review'
UNION ALL SELECT 'Approved'
UNION ALL SELECT 'Archived';


-- @@QUERY qryLookupStorageTypes
SELECT 'InlineText' AS StorageType
UNION ALL SELECT 'LocalFile'
UNION ALL SELECT 'ExternalLink';


-- @@QUERY qryLookupCaseStatuses
-- Case status vocabulary, matching CsvAcceptedStatuses in build.config.psd1.
SELECT 'New' AS CaseStatus
UNION ALL SELECT 'Open'
UNION ALL SELECT 'In Progress'
UNION ALL SELECT 'Pending Customer'
UNION ALL SELECT 'Escalated'
UNION ALL SELECT 'Resolved'
UNION ALL SELECT 'Closed';


-- @@QUERY qryLookupCasePriorities
SELECT 'Critical' AS CasePriority
UNION ALL SELECT 'High'
UNION ALL SELECT 'Medium'
UNION ALL SELECT 'Low';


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
