-- ============================================================================
--  MTKM saved queries - Standard Operating Procedures
-- ----------------------------------------------------------------------------
--  MULTI-QUERY FILE. Each query starts with a line:  -- @@QUERY <QueryDefName>
--  Sections are split and installed as saved QueryDefs by Build-Queries.ps1.
-- ============================================================================
-- @@QUERY qryProceduresList
-- The SOP register used by frmProcedures. Neutral parameter values disable a
-- filter, so one stable QueryDef serves every combination the UI can produce.
--
-- Parameters
--   [SearchText]  Text(255)  matches code, title, symptoms, causes, objective
--   [CategoryID]  Long        0 = every category
--   [StatusFilter] Text(20)   '' = every status
--   [IncludeInactive] YesNo   True = include deactivated procedures
PARAMETERS
    [SearchText] Text(255),
    [CategoryID] Long,
    [StatusFilter] Text(20),
    [IncludeInactive] YesNo;
SELECT
    p.ProcedureID,
    p.ProcedureCode,
    p.IsActive,
    d.DocumentID,
    d.DocumentCode,
    d.DocumentTitle,
    d.IsArchived,
    c.CategoryID,
    c.CategoryName,
    dv.VersionID,
    dv.MajorVersion & "." & dv.MinorVersion AS VersionNumber,
    dv.VersionStatus,
    dv.IsCurrentPublished,
    pv.ProcedureVersionID,
    pv.EstimatedMinutes,
    t.FullName AS AuthorName,
    (SELECT Count(*) FROM tblProcedureSteps AS s
      WHERE s.ProcedureVersionID = pv.ProcedureVersionID) AS StepCount,
    (SELECT Count(*) FROM tblProcedureDevices AS pd
      WHERE pd.ProcedureVersionID = pv.ProcedureVersionID) AS DeviceCount
FROM (((tblProcedures AS p
        INNER JOIN tblDocuments AS d
                ON p.DocumentID = d.DocumentID)
       INNER JOIN tblCategories AS c
               ON d.CategoryID = c.CategoryID)
      LEFT JOIN tblTechnicians AS t
             ON d.AuthorID = t.TechnicianID)
     LEFT JOIN (tblDocumentVersions AS dv
                INNER JOIN tblProcedureVersions AS pv
                        ON pv.VersionID = dv.VersionID)
            ON dv.DocumentID = d.DocumentID
           AND dv.IsCurrentPublished = True
WHERE ([IncludeInactive] = True OR p.IsActive = True)
  AND ([CategoryID] = 0 OR d.CategoryID = [CategoryID])
  AND ([StatusFilter] = "" OR dv.VersionStatus = [StatusFilter])
  AND ([SearchText] = ""
       OR p.ProcedureCode Like "*" & [SearchText] & "*"
       OR d.DocumentTitle Like "*" & [SearchText] & "*"
       OR pv.Symptoms Like "*" & [SearchText] & "*"
       OR pv.PossibleCauses Like "*" & [SearchText] & "*"
       OR pv.ProcedureObjective Like "*" & [SearchText] & "*")
ORDER BY
    p.ProcedureCode;


-- @@QUERY qryProcedureDetail
-- The full structured SOP payload for one procedure version: objective, scope,
-- symptoms, causes, prerequisites, tools, escalation, expected outcome, plus the
-- owning document identity and the review metadata.
PARAMETERS [ProcedureVersionID] Long;
SELECT
    pv.ProcedureVersionID,
    pv.ProcedureID,
    pv.VersionID,
    p.ProcedureCode,
    p.IsActive,
    d.DocumentID,
    d.DocumentCode,
    d.DocumentTitle,
    d.DocumentDescription,
    d.Keywords,
    d.ReviewDueDate,
    c.CategoryName,
    dv.MajorVersion & "." & dv.MinorVersion AS VersionNumber,
    dv.VersionStatus,
    dv.IsCurrentPublished,
    dv.CreatedAt,
    dv.ApprovedAt,
    pv.ProcedureObjective,
    pv.ProcedureScope,
    pv.Symptoms,
    pv.PossibleCauses,
    pv.Prerequisites,
    pv.RequiredTools,
    pv.EscalationCriteria,
    pv.ExpectedOutcome,
    pv.EstimatedMinutes,
    author.FullName AS AuthorName,
    reviewer.FullName AS ReviewedByName
FROM ((((tblProcedureVersions AS pv
         INNER JOIN tblProcedures AS p
                 ON pv.ProcedureID = p.ProcedureID)
        INNER JOIN tblDocumentVersions AS dv
                ON pv.VersionID = dv.VersionID)
       INNER JOIN tblDocuments AS d
               ON dv.DocumentID = d.DocumentID)
      INNER JOIN tblCategories AS c
              ON d.CategoryID = c.CategoryID)
     LEFT JOIN tblTechnicians AS author
            ON dv.CreatedByID = author.TechnicianID
     LEFT JOIN tblTechnicians AS reviewer
            ON dv.ReviewedByID = reviewer.TechnicianID
WHERE pv.ProcedureVersionID = [ProcedureVersionID];


-- @@QUERY qryProcedureSteps
-- Ordered troubleshooting steps for one procedure version. Ordered by StepNumber
-- so the subform sfrmProcedureSteps and the PDF export agree on sequence (BR-14).
PARAMETERS [ProcedureVersionID] Long;
SELECT
    s.StepID,
    s.ProcedureVersionID,
    s.StepNumber,
    s.StepTitle,
    s.StepInstructions,
    s.ExpectedResult,
    s.IsMandatory
FROM tblProcedureSteps AS s
WHERE s.ProcedureVersionID = [ProcedureVersionID]
ORDER BY
    s.StepNumber;


-- @@QUERY qryProcedureDevices
-- Device models covered by one procedure version, resolved to manufacturer and
-- model so the detail form and the PDF export can show them without a second
-- lookup.
PARAMETERS [ProcedureVersionID] Long;
SELECT
    pd.ProcedureDeviceID,
    pd.ProcedureVersionID,
    dv.DeviceID,
    dv.Manufacturer,
    dv.ModelName,
    dv.DeviceType,
    dv.IsActive
FROM tblProcedureDevices AS pd
     INNER JOIN tblDevices AS dv
             ON pd.DeviceID = dv.DeviceID
WHERE pd.ProcedureVersionID = [ProcedureVersionID]
ORDER BY
    dv.Manufacturer,
    dv.ModelName;


-- @@QUERY qryProcedureCoverage
-- Procedure coverage matrix for the "procedure coverage" report: how many SOPs
-- cover each device model, and how many steps a technician faces on that model.
SELECT
    dv.Manufacturer,
    dv.ModelName,
    dv.DeviceType,
    dv.IsActive,
    Count(DISTINCT pd.ProcedureVersionID) AS ProcedureCount,
    (SELECT Count(*)
       FROM tblProcedureSteps AS s
      WHERE s.ProcedureVersionID In
            (SELECT pd2.ProcedureVersionID
               FROM tblProcedureDevices AS pd2
              WHERE pd2.DeviceID = dv.DeviceID)) AS TotalSteps
FROM tblDevices AS dv
     LEFT JOIN tblProcedureDevices AS pd
            ON dv.DeviceID = pd.DeviceID
GROUP BY
    dv.DeviceID,
    dv.Manufacturer,
    dv.ModelName,
    dv.DeviceType,
    dv.IsActive
ORDER BY
    dv.Manufacturer,
    dv.ModelName;


-- @@QUERY qryProcedureCodeExists
-- Duplicate-code guard used before insert (BR-13).
PARAMETERS [ProcedureCode] Text(40), [ExcludeProcedureID] Long;
SELECT
    p.ProcedureID,
    p.ProcedureCode
FROM tblProcedures AS p
WHERE p.ProcedureCode = [ProcedureCode]
  AND ([ExcludeProcedureID] = 0 OR p.ProcedureID <> [ExcludeProcedureID]);


-- @@QUERY qryProcedureVersionByDocumentVersion
-- Resolves the SOP content row for a document version. Used by
-- modVersionControl when it must report whether a version carries SOP structure
-- (and therefore whether the "at least one step" approval rule applies, BR-15).
PARAMETERS [VersionID] Long;
SELECT
    pv.ProcedureVersionID,
    pv.ProcedureID,
    pv.VersionID,
    p.ProcedureCode,
    pv.ProcedureObjective,
    (SELECT Count(*) FROM tblProcedureSteps AS s
      WHERE s.ProcedureVersionID = pv.ProcedureVersionID) AS StepCount,
    (SELECT Count(*) FROM tblProcedureSteps AS s2
      WHERE s2.ProcedureVersionID = pv.ProcedureVersionID
        AND s2.IsMandatory = True) AS MandatoryStepCount
FROM tblProcedureVersions AS pv
     INNER JOIN tblProcedures AS p
             ON pv.ProcedureID = p.ProcedureID
WHERE pv.VersionID = [VersionID];


-- @@QUERY qryProcedureVersionExists
-- Duplicate guard for the one-to-one edge between a document version and its
-- procedure content (UX_ProcedureVersions_Version).
PARAMETERS [VersionID] Long;
SELECT
    pv.ProcedureVersionID,
    pv.VersionID
FROM tblProcedureVersions AS pv
WHERE pv.VersionID = [VersionID];
