-- ============================================================================
--  MTKM saved queries - technical knowledge base
-- ----------------------------------------------------------------------------
--  MULTI-QUERY FILE. Each query starts with a line:  -- @@QUERY <QueryDefName>
--
--  ACCESS DIALECT CONSTRAINT
--  Access SQL has no EXISTS predicate. Every "does a related row exist" test in
--  this file is written as an IN (subquery) predicate instead.
--
--  DESIGN NOTE - the "Service" and "Protocol" filters
--  Service and Protocol are not columns in the 16-table schema, which the
--  academic specification fixes. They are handled as controlled vocabularies
--  (qryLookupServices / qryLookupProtocols) matched textually against each
--  result. Restricting a search to "SIP" is therefore a text restriction, not a
--  foreign key. Recorded as DECISION-04 in docs/technical/01-manual-tecnico.md.
--
--  DESIGN NOTE - device filters
--  Manufacturer and ModelName narrow results to procedures whose device
--  coverage includes that model. A plain document has no device coverage of its
--  own, so a device filter excludes documents from the result set. The screen
--  says so in the filter label rather than silently doing something else.
-- ============================================================================


-- @@QUERY qryLookupServices
-- Controlled vocabulary of service lines: the documented category taxonomy.
SELECT
    c.CategoryID AS ServiceID,
    c.CategoryCode AS ServiceCode,
    c.CategoryName AS ServiceName
FROM tblCategories AS c
WHERE c.IsActive = True
ORDER BY
    c.CategoryName;


-- @@QUERY qryLookupProtocols
-- Controlled vocabulary of protocols and transports a support technician
-- recognises. Fixed reference data: the schema does not model protocols as
-- entities, and adding a seventeenth table is outside the specified design.
--
-- Every UNION branch carries a FROM. ACE rejects a saved query whose branches
-- select only literals, answering error 3012 "Query input must contain at least
-- one table or query" when the query is opened - not when it is created, so the
-- defect is invisible until the query is actually run. The anchor is an
-- aggregate without GROUP BY, which is exactly one row even for an empty
-- tblSettings, so the vocabulary length never depends on data.
SELECT 'SIP' AS ProtocolName
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor01
UNION ALL SELECT 'SDP'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor02
UNION ALL SELECT 'RTP'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor03
UNION ALL SELECT 'SRTP'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor04
UNION ALL SELECT 'TLS'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor05
UNION ALL SELECT 'TCP'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor06
UNION ALL SELECT 'UDP'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor07
UNION ALL SELECT 'DNS'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor08
UNION ALL SELECT 'DHCP'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor09
UNION ALL SELECT 'NTP'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor10
UNION ALL SELECT 'HTTP'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor11
UNION ALL SELECT 'MGCP'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor12
UNION ALL SELECT 'SCCP'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor13
UNION ALL SELECT 'H.323'
  FROM (SELECT Count(*) AS AnchorValue FROM tblSettings) AS anchor14;


-- @@QUERY qryLookupManufacturers
-- Manufacturer list of the active device catalogue.
SELECT DISTINCT
    dv.Manufacturer
FROM tblDevices AS dv
WHERE dv.IsActive = True
ORDER BY
    dv.Manufacturer;


-- @@QUERY qryLookupModels
-- Model list filtered by manufacturer. [Manufacturer] = '' returns every active
-- model, which is what the combo shows until a manufacturer is chosen.
PARAMETERS [Manufacturer] Text(80);
SELECT
    dv.DeviceID,
    dv.Manufacturer,
    dv.ModelName,
    dv.DeviceType
FROM tblDevices AS dv
WHERE dv.IsActive = True
-- A text parameter bound to '' reaches the engine as Null, so the neutral test
-- must accept Null first. See qryDocumentsList.sql for the full explanation.
  AND ([Manufacturer] Is Null OR [Manufacturer] = '' OR dv.Manufacturer = [Manufacturer])
ORDER BY
    dv.Manufacturer,
    dv.ModelName;
-- @@QUERY qryKnowledgeBaseSearch
-- Unified technical search across published documents and published SOPs.
-- Default result set is approved, currently published, non-archived material
-- only (BR-17, BR-18).
--
-- Parameters - all required; the neutral value disables that filter so the
-- QueryDef stays a single stable object:
--   [SearchText]    Text(255)  code, title, keywords, symptoms, causes,
--                              objectives, prerequisites, steps, expected result
--   [CategoryID]    Long        0 = all categories
--   [ResultKind]    Text(20)   'All' | 'Document' | 'Procedure'
--   [ServiceText]   Text(120)  '' = all services  (textual, see file header)
--   [ProtocolText]  Text(20)   '' = all protocols (textual, see file header)
--   [Manufacturer]  Text(80)   '' = all manufacturers (procedures only)
--   [ModelName]     Text(120)  '' = all models        (procedures only)
PARAMETERS
    [SearchText] Text(255),
    [CategoryID] Long,
    [ResultKind] Text(20),
    [ServiceText] Text(120),
    [ProtocolText] Text(20),
    [Manufacturer] Text(80),
    [ModelName] Text(120);

SELECT
    'Document' AS ResultKind,
    d.DocumentID AS EntityID,
    dv.VersionID AS VersionID,
    0 AS ProcedureVersionID,
    d.DocumentCode AS ResultCode,
    d.DocumentTitle AS ResultTitle,
    c.CategoryID AS CategoryID,
    c.CategoryName AS CategoryName,
    dv.VersionStatus AS VersionStatus,
    dv.MajorVersion & '.' & dv.MinorVersion AS VersionNumber,
    dv.VersionSummary AS ResultSummary,
    d.Keywords AS ResultKeywords,
    '' AS SymptomText,
    '' AS CauseText,
    0 AS StepCount,
    0 AS DeviceCount,
    dv.ApprovedAt AS PublishedAt
FROM (tblDocuments AS d
      INNER JOIN tblCategories AS c
              ON d.CategoryID = c.CategoryID)
     INNER JOIN tblDocumentVersions AS dv
             ON d.DocumentID = dv.DocumentID
WHERE d.IsArchived = False
  AND dv.VersionStatus = 'Approved'
  AND dv.IsCurrentPublished = True
  AND ([ResultKind] = 'All' OR [ResultKind] = 'Document')
  AND ([CategoryID] = 0 OR d.CategoryID = [CategoryID])
  AND ([ServiceText] Is Null OR [ServiceText] = '' OR c.CategoryName = [ServiceText])
  AND ([SearchText] Is Null OR [SearchText] = ''
       OR d.DocumentCode Like '*' & [SearchText] & '*'
       OR d.DocumentTitle Like '*' & [SearchText] & '*'
       OR d.Keywords Like '*' & [SearchText] & '*'
       OR dv.VersionSummary Like '*' & [SearchText] & '*'
       OR dv.DocumentContent Like '*' & [SearchText] & '*')
  AND ([ProtocolText] Is Null OR [ProtocolText] = ''
       OR d.Keywords Like '*' & [ProtocolText] & '*'
       OR dv.VersionSummary Like '*' & [ProtocolText] & '*'
       OR dv.DocumentContent Like '*' & [ProtocolText] & '*')
  AND ([Manufacturer] Is Null OR [Manufacturer] = ''
       OR d.DocumentID In
          (SELECT p1.DocumentID
             FROM (tblProcedures AS p1
                   INNER JOIN tblProcedureVersions AS pv1
                           ON p1.ProcedureID = pv1.ProcedureID)
                  INNER JOIN (tblProcedureDevices AS pd1
                              INNER JOIN tblDevices AS dev1
                                      ON pd1.DeviceID = dev1.DeviceID)
                          ON pv1.ProcedureVersionID = pd1.ProcedureVersionID
            WHERE dev1.Manufacturer = [Manufacturer]))

UNION ALL

SELECT
    'Procedure',
    p.ProcedureID,
    dv.VersionID,
    pv.ProcedureVersionID,
    p.ProcedureCode,
    d.DocumentTitle,
    c.CategoryID,
    c.CategoryName,
    dv.VersionStatus,
    dv.MajorVersion & '.' & dv.MinorVersion,
    pv.ProcedureObjective,
    d.Keywords,
    pv.Symptoms,
    pv.PossibleCauses,
    (SELECT Count(*) FROM tblProcedureSteps AS sc
      WHERE sc.ProcedureVersionID = pv.ProcedureVersionID),
    (SELECT Count(*) FROM tblProcedureDevices AS dc
      WHERE dc.ProcedureVersionID = pv.ProcedureVersionID),
    dv.ApprovedAt
FROM (((tblProcedures AS p
        INNER JOIN tblDocuments AS d
                ON p.DocumentID = d.DocumentID)
       INNER JOIN tblCategories AS c
               ON d.CategoryID = c.CategoryID)
      INNER JOIN tblDocumentVersions AS dv
              ON dv.DocumentID = d.DocumentID)
     INNER JOIN tblProcedureVersions AS pv
             ON pv.VersionID = dv.VersionID
-- "Is the published version" is a filter, not a join predicate. Jet/ACE allows
-- only a single equality in an outer join's ON clause, and it rejects a
-- compound ON with "JOIN expression not supported". Putting the test in WHERE
-- is equivalent for an INNER JOIN and is accepted.
WHERE p.IsActive = True
  AND d.IsArchived = False
  AND dv.VersionStatus = 'Approved'
  AND dv.IsCurrentPublished = True
  AND ([ResultKind] = 'All' OR [ResultKind] = 'Procedure')
  AND ([CategoryID] = 0 OR d.CategoryID = [CategoryID])
  AND ([ServiceText] Is Null OR [ServiceText] = '' OR c.CategoryName = [ServiceText])
  AND ([Manufacturer] Is Null OR [Manufacturer] = ''
       OR pv.ProcedureVersionID In
          (SELECT pdm.ProcedureVersionID
             FROM tblProcedureDevices AS pdm
                  INNER JOIN tblDevices AS devm
                          ON pdm.DeviceID = devm.DeviceID
            WHERE devm.Manufacturer = [Manufacturer]))
  AND ([ModelName] Is Null OR [ModelName] = ''
       OR pv.ProcedureVersionID In
          (SELECT pdn.ProcedureVersionID
             FROM tblProcedureDevices AS pdn
                  INNER JOIN tblDevices AS devn
                          ON pdn.DeviceID = devn.DeviceID
            WHERE devn.ModelName = [ModelName]))
  AND ([SearchText] Is Null OR [SearchText] = ''
       OR p.ProcedureCode Like '*' & [SearchText] & '*'
       OR d.DocumentTitle Like '*' & [SearchText] & '*'
       OR d.Keywords Like '*' & [SearchText] & '*'
       OR pv.ProcedureObjective Like '*' & [SearchText] & '*'
       OR pv.ProcedureScope Like '*' & [SearchText] & '*'
       OR pv.Symptoms Like '*' & [SearchText] & '*'
       OR pv.PossibleCauses Like '*' & [SearchText] & '*'
       OR pv.Prerequisites Like '*' & [SearchText] & '*'
       OR pv.EscalationCriteria Like '*' & [SearchText] & '*'
       OR pv.ExpectedOutcome Like '*' & [SearchText] & '*'
       OR pv.ProcedureVersionID In
          (SELECT sx.ProcedureVersionID
             FROM tblProcedureSteps AS sx
            WHERE sx.StepTitle Like '*' & [SearchText] & '*'
               OR sx.StepInstructions Like '*' & [SearchText] & '*'
               OR sx.ExpectedResult Like '*' & [SearchText] & '*'))
  AND ([ProtocolText] Is Null OR [ProtocolText] = ''
       OR pv.Symptoms Like '*' & [ProtocolText] & '*'
       OR pv.PossibleCauses Like '*' & [ProtocolText] & '*'
       OR pv.ProcedureObjective Like '*' & [ProtocolText] & '*'
       OR pv.Prerequisites Like '*' & [ProtocolText] & '*'
       OR pv.ProcedureVersionID In
          (SELECT sp.ProcedureVersionID
             FROM tblProcedureSteps AS sp
            WHERE sp.StepTitle Like '*' & [ProtocolText] & '*'
               OR sp.StepInstructions Like '*' & [ProtocolText] & '*'))

ORDER BY
    ResultCode;
