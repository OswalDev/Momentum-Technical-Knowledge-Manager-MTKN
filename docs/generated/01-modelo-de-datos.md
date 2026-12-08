<!-- Documento generado por scripts/Build-Documentation.ps1.
     No editar a mano: los cambios se pierden en la siguiente generaciÃ³n. -->

# Modelo de datos

Generado: 2026-12-07 22:25

El esquema se compone de las siguientes tablas. La columna Â«ObligatorioÂ» indica si la columna admite nulos; una columna obligatoria no puede quedar vacÃ­a en ninguna fila.

## tblCategories

7 columnas, de las cuales 4 son obligatorias.

| Columna | Tipo | Obligatorio |
| --- | --- | --- |
| CategoryID | AUTOINCREMENT | No |
| CategoryCode | TEXT(20)    NOT NULL | SÃ­ |
| CategoryName | TEXT(120)   NOT NULL | SÃ­ |
| CategoryDescription | MEMO | No |
| IsActive | YESNO       NOT NULL | SÃ­ |
| CreatedAt | DATETIME    NOT NULL | SÃ­ |
| UpdatedAt | DATETIME | No |

## tblTechnicians

8 columnas, de las cuales 4 son obligatorias.

| Columna | Tipo | Obligatorio |
| --- | --- | --- |
| TechnicianID | AUTOINCREMENT | No |
| TechnicianCode | TEXT(20)  NOT NULL | SÃ­ |
| FullName | TEXT(150) NOT NULL | SÃ­ |
| EmailAddress | TEXT(200) | No |
| DepartmentName | TEXT(120) | No |
| JobTitle | TEXT(120) | No |
| IsActive | YESNO    NOT NULL | SÃ­ |
| CreatedAt | DATETIME NOT NULL | SÃ­ |

## tblDevices

6 columnas, de las cuales 4 son obligatorias.

| Columna | Tipo | Obligatorio |
| --- | --- | --- |
| DeviceID | AUTOINCREMENT | No |
| Manufacturer | TEXT(80)  NOT NULL | SÃ­ |
| ModelName | TEXT(120) NOT NULL | SÃ­ |
| DeviceType | TEXT(60)  NOT NULL | SÃ­ |
| DeviceDescription | MEMO | No |
| IsActive | YESNO    NOT NULL | SÃ­ |

## tblDocuments

12 columnas, de las cuales 7 son obligatorias.

| Columna | Tipo | Obligatorio |
| --- | --- | --- |
| DocumentID | AUTOINCREMENT | No |
| DocumentCode | TEXT(40)  NOT NULL | SÃ­ |
| DocumentTitle | TEXT(200) NOT NULL | SÃ­ |
| DocumentDescription | MEMO | No |
| CategoryID | LONG      NOT NULL | SÃ­ |
| DocumentType | TEXT(40)  NOT NULL | SÃ­ |
| AuthorID | LONG      NOT NULL | SÃ­ |
| ReviewDueDate | DATETIME | No |
| Keywords | TEXT(500) | No |
| CreatedAt | DATETIME  NOT NULL | SÃ­ |
| UpdatedAt | DATETIME | No |
| IsArchived | YESNO     NOT NULL | SÃ­ |

## tblDocumentVersions

17 columnas, de las cuales 7 son obligatorias.

| Columna | Tipo | Obligatorio |
| --- | --- | --- |
| VersionID | AUTOINCREMENT | No |
| DocumentID | LONG      NOT NULL | SÃ­ |
| MajorVersion | LONG      NOT NULL | SÃ­ |
| MinorVersion | LONG      NOT NULL | SÃ­ |
| VersionStatus | TEXT(20)  NOT NULL | SÃ­ |
| VersionTitle | TEXT(200) | No |
| VersionSummary | MEMO | No |
| DocumentContent | MEMO | No |
| FileLocation | TEXT(255) | No |
| StorageType | TEXT(20)  NOT NULL | SÃ­ |
| ChangeSummary | MEMO | No |
| CreatedByID | LONG | No |
| ReviewedByID | LONG | No |
| CreatedAt | DATETIME  NOT NULL | SÃ­ |
| ReviewedAt | DATETIME | No |
| ApprovedAt | DATETIME | No |
| IsCurrentPublished | YESNO     NOT NULL | SÃ­ |

## tblProcedures

5 columnas, de las cuales 4 son obligatorias.

| Columna | Tipo | Obligatorio |
| --- | --- | --- |
| ProcedureID | AUTOINCREMENT | No |
| DocumentID | LONG      NOT NULL | SÃ­ |
| ProcedureCode | TEXT(40)  NOT NULL | SÃ­ |
| CreatedAt | DATETIME  NOT NULL | SÃ­ |
| IsActive | YESNO     NOT NULL | SÃ­ |

## tblProcedureVersions

12 columnas, de las cuales 2 son obligatorias.

| Columna | Tipo | Obligatorio |
| --- | --- | --- |
| ProcedureVersionID | AUTOINCREMENT | No |
| ProcedureID | LONG     NOT NULL | SÃ­ |
| VersionID | LONG     NOT NULL | SÃ­ |
| ProcedureObjective | MEMO | No |
| ProcedureScope | MEMO | No |
| Symptoms | MEMO | No |
| PossibleCauses | MEMO | No |
| Prerequisites | MEMO | No |
| EscalationCriteria | MEMO | No |
| ExpectedOutcome | MEMO | No |
| RequiredTools | MEMO | No |
| EstimatedMinutes | LONG | No |

## tblProcedureSteps

7 columnas, de las cuales 4 son obligatorias.

| Columna | Tipo | Obligatorio |
| --- | --- | --- |
| StepID | AUTOINCREMENT | No |
| ProcedureVersionID | LONG      NOT NULL | SÃ­ |
| StepNumber | LONG      NOT NULL | SÃ­ |
| StepTitle | TEXT(200) NOT NULL | SÃ­ |
| StepInstructions | MEMO | No |
| ExpectedResult | MEMO | No |
| IsMandatory | YESNO     NOT NULL | SÃ­ |

## tblProcedureDevices

3 columnas, de las cuales 2 son obligatorias.

| Columna | Tipo | Obligatorio |
| --- | --- | --- |
| ProcedureDeviceID | AUTOINCREMENT | No |
| ProcedureVersionID | LONG NOT NULL | SÃ­ |
| DeviceID | LONG NOT NULL | SÃ­ |

## tblReferenceCases

13 columnas, de las cuales 5 son obligatorias.

| Columna | Tipo | Obligatorio |
| --- | --- | --- |
| ReferenceCaseID | AUTOINCREMENT | No |
| SalesforceID | TEXT(18)  NOT NULL | SÃ­ |
| CaseNumber | TEXT(30)  NOT NULL | SÃ­ |
| CaseSubject | TEXT(255) NOT NULL | SÃ­ |
| CaseDescription | MEMO | No |
| CaseStatus | TEXT(60) | No |
| CasePriority | TEXT(60) | No |
| CategoryID | LONG | No |
| CreatedDate | DATETIME | No |
| ClosedDate | DATETIME | No |
| SourceModifiedAt | DATETIME | No |
| ImportedAt | DATETIME  NOT NULL | SÃ­ |
| IsArchived | YESNO     NOT NULL | SÃ­ |

## tblCaseProcedures

6 columnas, de las cuales 3 son obligatorias.

| Columna | Tipo | Obligatorio |
| --- | --- | --- |
| CaseProcedureID | AUTOINCREMENT | No |
| ReferenceCaseID | LONG     NOT NULL | SÃ­ |
| ProcedureVersionID | LONG     NOT NULL | SÃ­ |
| AssociationNotes | MEMO | No |
| LinkedAt | DATETIME NOT NULL | SÃ­ |
| LinkedByID | LONG | No |

## tblImportHistory

11 columnas, de las cuales 3 son obligatorias.

| Columna | Tipo | Obligatorio |
| --- | --- | --- |
| ImportID | AUTOINCREMENT | No |
| FileName | TEXT(255) NOT NULL | SÃ­ |
| StartedAt | DATETIME   NOT NULL | SÃ­ |
| CompletedAt | DATETIME | No |
| TotalRows | LONG | No |
| InsertedRows | LONG | No |
| UpdatedRows | LONG | No |
| SkippedRows | LONG | No |
| RejectedRows | LONG | No |
| ImportStatus | TEXT(20)   NOT NULL | SÃ­ |
| ImportNotes | MEMO | No |

## tblImportErrors

7 columnas, de las cuales 2 son obligatorias.

| Columna | Tipo | Obligatorio |
| --- | --- | --- |
| ImportErrorID | AUTOINCREMENT | No |
| ImportID | LONG      NOT NULL | SÃ­ |
| RowNumber | LONG | No |
| SourceIdentifier | TEXT(80) | No |
| ErrorCode | TEXT(20) | No |
| ErrorDescription | TEXT(255) | No |
| CreatedAt | DATETIME  NOT NULL | SÃ­ |

## tblAuditLog

7 columnas, de las cuales 4 son obligatorias.

| Columna | Tipo | Obligatorio |
| --- | --- | --- |
| AuditID | AUTOINCREMENT | No |
| WindowsUser | TEXT(120) NOT NULL | SÃ­ |
| ActionType | TEXT(40)  NOT NULL | SÃ­ |
| EntityName | TEXT(60)  NOT NULL | SÃ­ |
| EntityID | LONG | No |
| ActionDetails | MEMO | No |
| CreatedAt | DATETIME  NOT NULL | SÃ­ |

## tblSettings

5 columnas, de las cuales 2 son obligatorias.

| Columna | Tipo | Obligatorio |
| --- | --- | --- |
| SettingID | AUTOINCREMENT | No |
| SettingKey | TEXT(80)  NOT NULL | SÃ­ |
| SettingValue | MEMO | No |
| SettingDescription | TEXT(255) | No |
| UpdatedAt | DATETIME  NOT NULL | SÃ­ |

## tblImportStaging

15 columnas, de las cuales 2 son obligatorias.

| Columna | Tipo | Obligatorio |
| --- | --- | --- |
| StagingID | AUTOINCREMENT | No |
| ImportID | LONG      NOT NULL | SÃ­ |
| SourceRowNumber | LONG      NOT NULL | SÃ­ |
| RawSalesforceID | TEXT(30) | No |
| RawCaseNumber | TEXT(40) | No |
| RawSubject | TEXT(255) | No |
| RawDescription | MEMO | No |
| RawStatus | TEXT(60) | No |
| RawPriority | TEXT(60) | No |
| RawCreatedDate | TEXT(40) | No |
| RawClosedDate | TEXT(40) | No |
| RawLastModifiedDate | TEXT(40) | No |
| RawCategory | TEXT(120) | No |
| ValidationStatus | TEXT(20) | No |
| ValidationMessage | TEXT(255) | No |

