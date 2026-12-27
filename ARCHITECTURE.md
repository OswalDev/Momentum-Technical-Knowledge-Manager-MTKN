# MTKM — Architecture

**Momentum Technical Knowledge Manager** — a three-layer Windows desktop application built entirely
from Microsoft-native technology: Access (presentation), VBA (business logic), ACE/DAO (data).

---

## 1. Constraints that shaped the design

| Constraint | Origin | Consequence |
|---|---|---|
| Microsoft Access desktop only | Academic scope; the department runs Microsoft 365 | No web tier, no server, no REST services |
| Single ACCDB file | Prototype must be distributable and inspectable | All logic ships inside the database; no external DLLs |
| ACE + DAO | Native to Access | `DAO.Database`, `DAO.Recordset`, `DAO.QueryDef`, `DAO.Workspace`, `dbFailOnError`, transactions |
| Read-only Salesforce | Salesforce stays authoritative | CSV extract only; no API, no credentials, no write-back |
| Microsoft 365 is a link target, not a store | Documents remain where the organisation already keeps them | `StorageType` discriminates `LocalFile` / `ExternalLink` / `InlineText`; no OAuth |
| No custom authentication | No identity server exists in scope | Windows/NTFS governs access; `tblTechnicians` is a reference catalogue, not a login table |
| Academic honesty | Coursework deliverable | Synthetic data only; audit log not described as tamper-proof; no compliance claims |

---

## 2. Layer model

```
┌──────────────────────────────────────────────────────────────────────────────┐
│  PRESENTATION — native Access forms, subforms, reports, controls             │
│                                                                              │
│  frmDashboard      frmDocuments        frmDocumentDetails   frmVersionControl│
│  frmProcedures     frmProcedureDetails sfrmProcedureSteps    frmKnowledgeBase │
│  frmReferenceCases frmCaseDetails      frmImportSalesforce   frmImportHistory │
│  frmReports        frmCategories       frmTechnicians        frmDevices       │
│  frmSettings                                                                 │
│                                                                              │
│  Rules: no SQL text, no FileSystemObject, no DAO — controls call the layer   │
│  below and render what it returns. Every command button maps to one public   │
│  function or procedure.                                                      │
└───────────────────────────────────┬──────────────────────────────────────────┘
                                    │ strongly-typed calls, error codes
┌───────────────────────────────────▼──────────────────────────────────────────┐
│  BUSINESS LOGIC — 16 VBA standard modules                                    │
│                                                                              │
│  modConstants  modDatabase   modValidation  modDocuments    modProcedures    │
│  modKnowledgeBase  modVersionControl  modCsvParser  modSalesforceImport      │
│  modReports    modAudit      modNavigation  modSettings     modFileManagement │
│  modErrorHandler  modUtils                                                   │
│                                                                              │
│  Rules: owns every business rule (BR-xx) and every transaction boundary.     │
│  Returns UDTs / objects, never renders. Raises through modErrorHandler only.  │
└───────────────────────────────────┬──────────────────────────────────────────┘
                                    │ DAO only, parameterised
┌───────────────────────────────────▼──────────────────────────────────────────┐
│  DATA — Microsoft ACE, single ACCDB, 16 tables                               │
│                                                                              │
│  tblCategories  tblTechnicians  tblDevices  tblDocuments                     │
│  tblDocumentVersions  tblProcedures  tblProcedureVersions  tblProcedureSteps │
│  tblProcedureDevices  tblReferenceCases  tblCaseProcedures  tblImportHistory │
│  tblImportErrors  tblImportStaging  tblAuditLog  tblSettings                 │
│                                                                              │
│  Rules: referential integrity on; no cascading delete of history; unique     │
│  indexes enforce every stated uniqueness rule; logical archiving only.       │
└──────────────────────────────────────────────────────────────────────────────┘
```

Data flows in exactly one direction per operation:

* **Write:** form → validation module → business module → `DAO.Workspace` transaction → table.
* **Read:** form → business module → `DAO.QueryDef` (saved, parameterised) → recordset → form.
* **Report:** form → `modReports` → saved query name → `DoCmd.OutputTo` / `DoCmd.OpenReport`.

---

## 3. Module responsibilities

| Module | Responsibility | Business rules owned |
|---|---|---|
| `modConstants` | Every literal: colour, table/field names, status literals, limits, setting keys | — |
| `modDatabase` | Connection surface. `GetDatabase`, `OpenRecordset`, `ExecParameterized`, `BeginTransaction`/`Commit`/`Rollback`, `RecordExists`, `NextSequence` | — (transactions only) |
| `modValidation` | Pure predicates. Code format, required text, length, date order, extension, HTTPS host, ID shape | BR-01, BR-02, BR-05, BR-21, BR-24, BR-25 |
| `modErrorHandler` | Structured error creation and user-facing messages; log sanitisation | — |
| `modUtils` | Date/number/text helpers, `FormatVersion`, `ParseVersion`, CSV-safe trimming, `Nz`-style defaults | — |
| `modAudit` | `LogAction` with entity + details, truncation, current Windows user | BR-20 |
| `modSettings` | Typed read/write of `tblSettings`, caching per session, defaults | — |
| `modFileManagement` | Path confinement, extension allow-list, link validation, shell open, existence checks | BR-21, BR-22, BR-23 |
| `modDocuments` | Document CRUD, search, archive, catalog data | BR-01…BR-04, BR-08 |
| `modVersionControl` | Version lifecycle, cloning, approval, supersede, `IsCurrentPublished` invariant | BR-06…BR-12 |
| `modProcedures` | SOP CRUD, ordered steps, device links, preview payload | BR-13…BR-16 |
| `modKnowledgeBase` | Cross-entity search and scoring | BR-17, BR-18 |
| `modCsvParser` | RFC4180-compatible parser, header validation, staging row production | BR-24, BR-25 |
| `modSalesforceImport` | Transactional import driver: insert / update / skip / reject, association preservation | BR-19, BR-26…BR-31 |
| `modReports` | Report catalogue, filter application, PDF/XLSX export | BR-32 |
| `modNavigation` | Single navigation entry point; opens forms, closes siblings, sets context | — |

---

## 4. The versioning model (the hardest invariant)

A **document** is a stable identity: code, title, category, author, review cadence.
A **document version** is immutable content plus mutable state.

```
tblDocuments (1) ──< (N) tblDocumentVersions
                             │
                             │ VersionID
                             ▼
                     tblProcedures (1) ──< (N) tblProcedureVersions
                                                    │
                                    ┌───────────────┼────────────────┐
                                    ▼               ▼                ▼
                          tblProcedureSteps  tblProcedureDevices  tblCaseProcedures
```

* `tblProcedures.DocumentID` ties a procedure to *the document that owns it*, so a procedure is a
  document with structure.
* `tblProcedureVersions.VersionID` points at the immutable content version. Therefore **a
  procedure version always belongs to exactly one document version**, and the rule "procedure
  versions belong to the correct document version" is enforced structurally, not by convention.
* `tblProcedureSteps` hang off `ProcedureVersionID`, not off the procedure, so historical step
  lists survive revisioning untouched.
* `tblCaseProcedures` references `ProcedureVersionID`: a Salesforce case is linked to *the exact
  revision that solved it*, which is the knowledge-transfer property the project exists for.

### State machine

```
        createDraft            submitForReview
  (none) ─────────► Draft ───────────────────► Under Review
                     ▲  ▲                            │
      returnToDraft  │  │                            │ approve
        (reject)     │  └────────────────────────────┘
                     │                               │
                     │                               ▼
                     │                          Approved
                     │                               │
                     │                               │ supersede
                     │                               ▼
                     └──────────────────────────  Archived
                          (new draft created)
```

Guards, all enforced in `modVersionControl`:

1. **Only `Draft` is editable.** `Under Review`, `Approved`, `Archived` reject content changes.
2. **Approval requires at least one valid step** for a procedure (BR-15).
3. **Approval is transactional.** Insert/supersede/flag happen inside one `DAO.Workspace`; any
   failure rolls the whole thing back (BR-10).
4. **Exactly one `IsCurrentPublished = True` per `DocumentID`.** Enforced by a unique composite
   index over `(DocumentID, IsCurrentPublished)` restricted to true values through a partial
   validation in `modVersionControl` plus the approval transaction ordering: clear the old flag,
   set the new one, both in the same transaction.
5. **Archived documents are excluded from default searches** (BR-18) but remain visible in
   version history and reports.

Version numbers are `Major.Minor`. `1.1 → 2.0` on approval of a breaking change, `1.1 → 1.2` on a
minor revision. `NextVersionNumber` computes the successor inside the transaction so two operators
cannot produce the same `Major.Minor`.

---

## 5. Salesforce import pipeline

```
CSV file (UTF-8, optional BOM)
   │
   │ modCsvParser.ParseFile
   ▼
Rows (field array + source row number)
   │
   │ header validation against CSV_COLUMNS
   │ per-field validation: length, date, status, priority, ID shape, category
   ▼
tblImportStaging  ── every row, valid or not, plus ValidationStatus/ValidationMessage
   │
   │ modSalesforceImport: single transaction
   ├── match on SalesforceID
   │      ├── not found            → INSERT  (InsertedRows)
   │      ├── found, source newer  → UPDATE  (UpdatedRows)
   │      └── found, source older
   │           or equal            → SKIP    (SkippedRows)
   ├── unmatched & invalid         → REJECT  (RejectedRows) + tblImportErrors row
   └── never touches tblCaseProcedures
   ▼
tblImportHistory (counts, status, timing)  +  tblAuditLog
```

Key decisions:

* **Staging first, merge second.** Staging is a durable record of what the file said, which makes
  an import auditable and re-runnable.
* **Timestamps compare in UTC.** `RawLastModifiedDate` is normalised to UTC before comparison, so
  a file exported from a different timezone cannot silently roll a case backwards (BR-28).
* **Comparisons use `SourceModifiedAt`, not `ImportedAt`** (BR-29).
* **Associations are never re-derived.** `tblCaseProcedures` is untouched by the import; a case
  update preserves its procedure links (BR-30).
* **Rollback is total.** A failure inside the merge rolls back staging rows, case rows, history and
  errors together. The only artefact left behind is the log line (BR-31).

### CSV normalisation contract

```csv
Id,CaseNumber,Subject,Description,Status,Priority,CreatedDate,ClosedDate,LastModifiedDate,Category
```

The parser is written from the RFC 4180 grammar, not from `Split(line, ",")`:

* quoted fields, embedded commas and embedded newlines (multiline `Description`)
* doubled quotes (`""`) inside quoted fields
* a UTF-8 BOM stripped from the first header cell
* empty values preserved as empty strings, not as `Null`
* leading zeros in `CaseNumber` preserved (`00001042`)
* 15-character Salesforce IDs normalised to 18 characters (case-insensitive suffix checksum)

---

## 6. Cross-cutting concerns

### Error handling

`modErrorHandler` is the only module that formats a message for a human. It carries an error code
(`MTKM-E-####`), a user-facing sentence in plain language, an optional technical detail, and the
originating procedure. Callers use a consistent shape:

```vba
On Error GoTo HandleErr
...
Cleanup:
    On Error Resume Next
    '<release recordsets, workspaces>
    On Error GoTo 0
    Exit Sub
HandleErr:
    modErrorHandler.RaiseError "modDocuments.CreateDocument", Err.Number, Err.Description
    Resume Cleanup
```

Log entries are sanitised: no connection strings, no full file paths outside the repository, no
free-form user input beyond 2000 characters.

### Transactions

Three operations require a transaction and are the only places where `DAO.Workspace` is created:

| Operation | Reason |
|---|---|
| Approve a version | clear old flag + set new flag + supersede + audit must be atomic |
| Import a CSV batch | staging + merge + history + errors must be atomic |
| Create a procedure with its initial steps | parent + ordered children must not half-exist |

Everything else relies on single-statement atomicity plus `dbFailOnError`.

### Auditing

`modAudit.LogAction` is called by the business layer on every state change (create, update,
approve, archive, import, settings change). It records Windows user, action type, entity, entity
id and a bounded detail string. It is an application log, not a security control, and it is
described as such in every manual.

### Security posture

| Threat | Control |
|---|---|
| Path traversal to a file outside the repository | `modFileManagement.ResolveRepositoryPath` rejects `..` escaping the root and absolute paths |
| Opening an executable disguised as a document | extension allow-list `.pdf .docx .xlsx .txt` |
| Following a malicious hyperlink | `https` scheme + approved-host allow-list |
| SQL injection through a search box | every runtime query is a saved `QueryDef` with parameters |
| Credential leakage | nothing to leak: no passwords or tokens are stored anywhere |
| Accidental data loss | logical archiving; `Build-AccessDatabase.ps1` never overwrites an existing database |

Explicitly **not** claimed: tamper-proof audit, encryption at rest, RBAC, regulatory compliance.
Access control is Windows' job.

---

## 7. Build architecture

```
Build-AccessDatabase.ps1            orchestrator — 14 steps, one build report
├── Test-Environment.ps1            capability probe, exit codes 0/1/2
├── New build directory            fresh or timestamped; never overwrite
├── NewCurrentDatabase             creates the empty ACCDB
├── Build-Tables.ps1               executes database/schema/*.sql via DAO
├── Build-Relationships.ps1        appends DAO Relation objects
├── Build-Queries.ps1              creates saved QueryDefs from database/queries/
├── Build-Modules.ps1              LoadFromText(acModule) for src/modules/*.bas
├── Build-Forms.ps1                CreateForm/CreateControl + VBE code injection
├── Build-Reports.ps1              CreateReport/CreateReportControl
├── Build-Launcher.ps1             compiles src/launcher/*.cs (C# 5) into MTKM.exe, then --check
├── Seed-Database.ps1              deterministic synthetic data
├── Startup configuration          CurrentDb.Properties("StartupForm")
├── Validation                     object inventory compared to manifest
├── DoCmd.CompileVBAProject        compilation gate
└── Close + release COM            deterministic release, process must be gone
```

Design points that matter:

* **PowerShell holds no business logic.** It creates database objects and loads text. All rules
  live in VBA so the shipped application is self-contained.
* **Form definitions are declarative.** `src/forms/*.form.psd1` describe controls; the generator
  translates them to `CreateControl` calls. Handwritten `.form.txt` "import" files are not a
  supported Access mechanism and are not used.
* **Event code is real source.** `src/forms/*.vba` are injected into each form's class module via
  `VBE.ActiveVBProject.VBComponents(name).CodeModule`, so what runs is exactly what Git tracks.
* **Idempotence.** Table creation uses `IF NOT EXISTS`-style guards through a pre-existence check
  in DAO, so a partially failed build can be resumed.
* **The build never edits Office security.** If VBA object-model access is off, it stops and says
  exactly which setting the operator must enable by hand.
* **The application starts through an executable.** `Build-Launcher.ps1` compiles `src\launcher\*.cs`
  (C# 5) with the `csc.exe` inside the .NET Framework into `build\launcher\MTKM.exe`, and
  `New-Release.ps1` copies it next to the database. The launcher is deliberately thin: it finds the
  database and `MSACCESS.EXE`, offers once to add the folder to the user's Access Trusted Locations
  (writes under `HKCU`, and only on an explicit Yes), starts Access and returns its exit code. It
  contains no business logic and never opens the database itself.

---

## 8. Deliberate non-goals

No REST API. No web front end. No external database. No microservices. No Docker. No ORM. No
background service. No real-time sync. No mobile client. No cloud deployment. Each was excluded
because it adds operational surface without serving the stated objective, and the academic scope
requires a maintainable undergraduate deliverable rather than a platform.
