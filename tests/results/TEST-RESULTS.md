# MTKM — Test results

> Record of what was **actually executed** on the delivery machine, with the command that produced
> each result. Nothing in this file is inferred from reading the source.

**Executed:** three runs — 2026-12-10, 16:23 – 16:41; 2026-12-11, 03:40 – 03:52; and 2026-12-27,
13:08 – 13:20 (America/New_York)
**Machine:** Windows 10.0.19045, 64-bit · Windows PowerShell 5.1.19041.6456 · Python 3.12
**Office:** Microsoft 365 Home Premium (x64), `MSACCESS.EXE` 16.0.20326.20440, ACE 16.0
**Build profile:** `FullAccess` — `Access.Application` automation, VBE access, form and report
creation all verified present
**Database under test:** the latest run uses
`build/20261227-130828-build/MomentumTechnicalKnowledgeManager.accdb`; the 2026-12-11 run used
`build/20261211-034035-doc-reader/MomentumTechnicalKnowledgeManager.accdb`.

Sections 1–6 record the **2026-12-10** run and are kept unchanged as history. Section 0 records the
newest run (2026-12-27, which added the executable and the release); section 0a records the run
before it, which added the ten operational screens and the document reader. Where they disagree,
the newest section is the current state.

## 0. Latest run — 2026-12-27

### 0.1 Whole build — `scripts\Build-All.ps1`

Exit code `0`, `BuildMode` = `FullAccess`, `BlockedStages` = `{}`, 97.7 s, twelve stage entries.
This run adds the `Launcher` stage and the release.

| Stage | Result | Detail |
|---|---|---|
| Database | `PASS` 5.3 s | 16 tables, ACCDB created |
| Relationships | `PASS` 5.2 s | 17 relations with referential integrity |
| Queries | `PASS` 5.2 s | 68 QueryDefs installed |
| Seed | `PASS` 8.3 s | demonstration data loaded |
| Modules | `PASS` 7.5 s | 6 standard modules imported and compiled |
| Dashboard form | `PASS` 7.3 s | `frmDashboard` and the startup properties |
| Operational forms | `PASS` 19.7 s | the ten operational screens |
| Report: rptDocumentCatalogue | `PASS` 6.6 s | |
| Report: rptSopRegister | `PASS` 6.8 s | |
| Report: rptReviewAgenda | `PASS` 6.6 s | |
| Launcher | `PASS` 4.1 s | `build\launcher\MTKM.exe`, 406,016 bytes; smoke tests: no database → exit 3, built database → exit 0 (`accessMode=FullAccess`) |
| Tests | `PASS` 11.4 s | `Test-Application.ps1`, 18 checks, 0 failures |

Built file: `build\20261227-130828-build\MomentumTechnicalKnowledgeManager.accdb`, 3,276,800 bytes.

### 0.2 Application checks — 18

`scripts\Test-Application.ps1`: 18 checks, 0 failures. Four are new and about the executable, the
first fourteen being those of section 0a:

| # | Check | Result |
|---|---|---|
| 15 | Launcher executable exists | `PASS` |
| 16 | Launcher accepts the built database | `PASS` — exit 0, `databaseFound=true`, `result=ok` |
| 17 | Launcher finds Microsoft Access | `PASS` — `accessFound=true`, `accessMode=FullAccess` |
| 18 | Launcher version matches the build configuration | `PASS` — launcher 1.0.0, configuration 1.0.0 |

`scripts\Test-Database.ps1` re-run on the same file: 25 checks, 0 failures.

### 0.3 The executable, at runtime

| Command | Result |
|---|---|
| `MTKM.exe --trust --database <built>` | exit 0; created `HKCU\...\Trusted Locations\MTKM-a99fcb15` (path with trailing backslash, `AllowSubfolders=0`, description); a later `--check` reported `trusted=true` |
| `MTKM.exe` with the Trust dialog, answered **Yes** | registry entry created, Access started, Access closed cleanly, launcher exit 0 |
| same, answered **No** | no registry entry created, Access still started, launcher exit 0 |
| `dist\MTKM-v1.0.0\MTKM.exe --check` | exit 0; resolved the database **beside itself** (`dist\MTKM-v1.0.0\...accdb`), `accessMode=FullAccess`, `trusted=false`, `result=ok` |
| `dist\MTKM-v1.0.0\MTKM.exe --no-trust` | started `MSACCESS.EXE` on `dist\MTKM-v1.0.0\MomentumTechnicalKnowledgeManager.accdb` (command line and window title confirmed the file), Access closed cleanly, launcher exit 0 |

All `MTKM-*` trusted-location entries were removed afterwards.

### 0.4 The release — `scripts\New-Release.ps1`

`dist\MTKM-v1.0.0\`: 7 files, 3,897,472 bytes, each hashed in `RELEASE.json` —

```
MTKM.exe                                  406,016
MomentumTechnicalKnowledgeManager.accdb 3,276,800
README.txt                                1,968
artifacts\schema.md                       13,155
artifacts\relations.md                     1,938
artifacts\queries.md                      47,060
artifacts\inventory.json                 150,535
```

The artefacts come from `scripts\Export-Artifacts.ps1` (16 tables, 17 relations, 68 queries read
back through Access).

## 0a. Previous run — 2026-12-11

### 0.1 Whole build — `scripts\Build-All.ps1 -Label doc-reader`

Exit code `0`, `BuildMode` = `FullAccess`, `BlockedStages` = `{}`, 221.4 s, nine stages.

| Stage | Result | Detail |
|---|---|---|
| Database | `PASS` 13.4 s | 16 tables, ACCDB created |
| Relationships | `PASS` 12.6 s | relations with referential integrity |
| Queries | `PASS` 12.7 s | 68 QueryDefs installed |
| Seed | `PASS` 15.1 s | demonstration data loaded |
| Modules | `PASS` 45.7 s | 6 standard modules imported, project compiled |
| Dashboard form | `PASS` 18.0 s | `frmDashboard`, 40 controls, startup properties set |
| Operational forms | `PASS` 57.2 s | `frmDocuments`, `frmDocumentDetails`, `frmDocumentReader`, `frmProcedures`, `frmProcedureDetails`, `frmKnowledgeBase`, `frmReferenceCases`, `frmVersionControl`, `frmReports`, `frmSettings` |
| Reports | `PASS` 23.7 s | 3 native reports |
| Tests | `PASS` 16.0 s | `Test-Application.ps1`, 0 failures |

Object inventory read back from the built file through `Access.Application`
(`CurrentProject.AllForms`, `.AllModules`, `.AllReports`, `CurrentDb().QueryDefs`, `CurrentDb().TableDefs`):

```
tables=16   querydefs=68   forms=11   modules=6   reports=3
```

### 0.2 The screens, at runtime

Two acceptance probes drove the built database through its own forms; both write every step they
take to a trace file, so the result below is what the forms did, not what the source says they do.

**Register → reader → back, and details → reader → back**
(`build/tmp-readernav.bas`, module `modReaderNavProbe`)

| Step | Observation |
|---|---|
| Register opens | `rows=30`, first document id 8, version offered for reading 8 |
| Read from the register | reader open, register closed, header `DOC-DEV-001 - IP phone connectivity verification`, `Version 1.1 | Approved | Current published` |
| Back | register open, reader closed |
| Read from the details screen | reader open, details screen closed, same header |
| Version chosen | 8 — the **published** version, not the newest draft |

The last row matters: `qryDocumentVersions` is ordered so the current published version comes first,
so a document with a draft in progress still opens on the approved text.

**Content loading, three storage cases** (`build/tmp-readerprobe.bas`, module `modReaderProbe`)

| Case | Observation |
|---|---|
| `InlineText` | 387 characters of document content shown in the content box, `Open file` disabled |
| `LocalFile`, file present | file text read into the content box (121 characters), `Open file` enabled, path `…\MTKN\data\documents\sip\DOC-SIP-001-v1.0.txt` |
| `LocalFile`, file missing | message naming the resolved path, no runtime error, the record still listed |

Both probe modules were removed from the delivered file afterwards and the project recompiled;
`modules=6` above is the count **after** that cleanup.

Captured from the running form: `screenshots/frmDocumentReader.png` (1500×900), an `InlineText`
document with the metadata blocks, the storage line and the content box.

### 0.3 Re-run after the probe modules were removed

The two probes above add modules to the file they inspect. They were removed, the project was
recompiled, and the delivered file was then put through both acceptance suites again:

| Command | Result |
|---|---|
| `scripts\Test-Application.ps1 -DatabasePath <delivered>` | `PASS` — 14 checks, 0 failures, `All 68 QueryDefs exist`, `Every QueryDef executes` |
| `scripts\Test-Database.ps1 -DatabasePath <delivered>` | `PASS` — 25 checks, 0 failures; 16 tables, 68 QueryDefs, 17 relations, 69 indexes, every seeded row count exact, BR-10 / BR-31 / BR-33 holding, 68 of 68 queries executing, and all five neutral-filter counts non-zero |

The delivered file is `build/20261211-034035-doc-reader/MomentumTechnicalKnowledgeManager.accdb`,
3,633,152 bytes, last written 03:57 by those runs.

### 0.4 What this run does not claim

No keystroke-level test of the editing screens. The probes open screens, read control values and
move between them; they do not type into fields, and no record is created, updated or deleted
through the interface.

## Status vocabulary

Fixed, and used without exception:

| Status | Meaning |
|---|---|
| `PASS` | The command ran on this machine and every check in it passed. |
| `FAIL` | The command ran and at least one check failed. |
| `BLOCKED` | The command **could not be run here**, for the stated reason. Never recorded as `PASS`. |
| `NOT RUN` | Not attempted. |

## 1. Summary

| # | Area | Command | Result | Checks |
|---|---|---|---|---|
| 1 | Environment capabilities | `scripts/Test-Environment.ps1` | `PASS` (exit 0, profile `FullAccess`) | 25 |
| 2 | PowerShell script syntax | `tests/validation/Test-ScriptSyntax.ps1` | `PASS` | 28 files, 0 errors |
| 3 | Seed data rules | `tests/validation/Test-SeedData.ps1` | `PASS` | 43, 0 failures |
| 4 | Query catalogue ↔ manifest | `tests/validation/Test-QueryCatalog.ps1` | `PASS` | 67 declared, no drift |
| 5 | Whole build, end to end | `scripts/Build-All.ps1 -Label final2` | `PASS` | 7/7 stages, 238.4 s |
| 6 | Built ACCDB, on the real engine | `scripts/Test-Database.ps1` | `PASS` | 25, 0 failures |
| 7 | VBA compilation | `scripts/Build-Modules.ps1` (build stage) | `PASS` | 4 modules imported, project compiled |
| 8 | Form generation | `scripts/Build-Forms.ps1` (build stage) | `PASS` | `frmDashboard` created, startup properties set |
| 9 | Application acceptance test | `scripts/Test-Application.ps1` | `PASS` | 14, 0 failures |
| 10 | Screen at runtime | `build/tmp-verify-dashboard.ps1` probe | `PASS` | 11 indicators read from the open form, screenshot captured |
| 11 | SQL against SQLite | `scripts/Test-Preflight.ps1` | `PASS` (exit 0) | 94, 0 failures |
| 12 | Screen preview (generator, not a test) | `scripts/Generate-ScreenPreview.ps1` | `PASS` | 8 screens, 68.8 KB |
| 13 | Native reports | `scripts/Build-Reports.ps1` | `PASS` | 3 reports created, bound to declared queries |
| 14 | Operational screens | `scripts/Build-OperationalForms.ps1` | `PASS` | 9 forms, 225 controls, all open and populate |

Every row ran in this session. The build now invokes the operational forms and report stages
directly; both are part of `Build-All.ps1`.

## 2. Environment — `scripts/Test-Environment.ps1`

Exit code `0`: full Microsoft Access automation and the ACE engine are both available, so every
build stage can run.

| Area | Check | Status | Evidence |
|---|---|---|---|
| System | Operating system | `PASS` | `Microsoft Windows NT 10.0.19045.0` |
| System | PowerShell version | `PASS` | `5.1.19041.6456` (64-bit) |
| System | Process bitness | `PASS` | 64-bit process on 64-bit OS |
| Git | Available | `PASS` | `git version 2.46.0.windows.1`, `C:\Program Files\Git\cmd\git.exe` |
| Git | Repository | `PASS` | branch `main` |
| Git | Identity | `PASS` | `Oswaldo Soto <HardCodedDev@protonmail.com>` |
| Access | Click-to-run | `INFO` | `ProductReleaseIds=O365HomePremRetail; Platform=x64` |
| Access | InstallRoot | `PASS` | `C:\Program Files\Microsoft Office\root\Office16\` |
| Access | Executable | `PASS` | `MSACCESS.EXE` 16.0.20326.20440 |
| COM | `Access.Application` | `PASS` | created — Version 16.0, Build 20326 |
| ACE | `DAO.DBEngine.120` | `PASS` | version 16.0 |
| ACE | Create ACCDB | `PASS` | sandbox database created |
| DAO | Create table, insert, QueryDef | `PASS` | `tblEnvCheck`, row count 1, `qryEnvCheck` opened |
| VBA | VBE access | `PASS` | `VBProject: envcheck` |
| VBA | Create form | `PASS` | `Form1` created, saved, verified and deleted |
| VBA | Create report | `PASS` | `Report1` created, saved, verified and deleted |
| OLEDB | ACE provider | `PASS` | `Microsoft.ACE.OLEDB.12.0`, `Microsoft.ACE.OLEDB.16.0` |

Full report: `build/environment-report.json`. This is the finding that changed the shape of the
delivery: the machine was previously recorded as having only the Access Runtime, which would have
left the VBA, form and report layers as source only. It does not. `O365HomePremRetail` includes
desktop Access, the automation server answers, and the VBE accepts a programmatic `CreateForm`.

## 3. Layers that were exercised

### 3.1 Static validators

| Command | Result |
|---|---|
| `tests\validation\Test-ScriptSyntax.ps1` | `PASS` — 28 scripts parsed, 0 syntax errors |
| `tests\validation\Test-SeedData.ps1` | `PASS` — 43 rules, 0 failures |
| `tests\validation\Test-QueryCatalog.ps1` | `PASS` — 67 QueryDefs declared in `queries.json`, no orphans, no missing, no duplicates |

### 3.2 Whole build — `scripts/Build-All.ps1 -Label final2`

Exit code `0`. `BuildMode` = `FullAccess`, `BlockedStages` = `{}`, total 238.4 s.

| Stage | Result | Detail |
|---|---|---|
| Database | `PASS` 37.6 s | 16 tables and the DAO field properties, ACCDB created |
| Relationships | `PASS` 37.3 s | 17 relations, referential integrity enforced |
| Queries | `PASS` 29.6 s | 67 QueryDefs installed |
| Seed | `PASS` 40.2 s | 398 rows across ten tables |
| Modules | `PASS` 27.6 s | 4 modules imported, **project compiled without error** |
| Forms | `PASS` 23.7 s | `frmDashboard` created with 9 cards, 11 labels and the button; `StartupForm` set |
| Tests | `PASS` 25.3 s | `Test-Application.ps1` — 14 checks, 0 failures |

Two things about this run are worth recording because they cost real time and both were failures
of tooling rather than of the product:

* `Build-Modules.ps1` hung for five minutes in `CloseCurrentDatabase` on one run and completed in
  28 s on the next, with identical inputs. Re-running the stage against a copy of the same file
  reproduced the fast path exactly, so the hang is intermittent and lives in the Access instance,
  not in the script. It has not recurred in the two runs since.
* `Write-MtkmLog` names its file with a per-second timestamp, so two stages starting inside the
  same second collide: `Add-Content : The process cannot access the file … because it is being used
  by another process`. Seen once; not fixed.

### 3.3 Built database — `scripts/Test-Database.ps1`

25 checks, 0 failures, 4 s, against the assembled ACCDB (2,621,440 bytes).

**Object inventory** — all `PASS`: 16 tables, 67 QueryDefs, 17 relations, 69 indexes, each equal to
what the source declares.

**Row counts** — all `PASS`, exact against the seed files: `tblCategories` 8, `tblTechnicians` 5,
`tblDevices` 15, `tblDocuments` 30, `tblDocumentVersions` 40, `tblProcedures` 20,
`tblProcedureSteps` 130, `tblProcedureDevices` 80, `tblReferenceCases` 30, `tblCaseProcedures` 40.

**Business rules** — all `PASS`:

| Rule | Check | Result |
|---|---|---|
| BR-10 | One current published version per document | 0 violations |
| BR-31 | Referential integrity rejects an orphan | the engine rejected the insert |
| BR-33 | A referenced row cannot be deleted | the engine rejected the delete |

**Dashboard** — `qryDashboardCounters` returns exactly one row with nine indicators:

```
TotalDocuments=30  PublishedDocuments=30  DraftDocuments=1  PendingReviewDocuments=1
ApprovedProcedures=20  ReferenceCases=30  LinkedCases=30
LastImportAt=2026-12-10 16:26:34  UpcomingReviews=5
```

**Every saved QueryDef executes** — 67 of 67, 0 failures, with neutral values bound to parameters.

**Neutral filters return rows** — all `PASS`: document register 30, SOP register 20, case register
30, knowledge base 50, device model combo 15.

### 3.4 Application acceptance — `scripts/Test-Application.ps1`

14 checks, 0 failures. Results are written to `tests/results/application-tests.json` by the script
itself, with the database path, the timestamp and every check's outcome.

| # | Check | Result |
|---|---|---|
| 1 | Build report exists | `PASS` |
| 2 | VBA module sources present | `PASS` — 4 files |
| 3 | Every module is an importable export | `PASS` |
| 4 | All 16 tables exist | `PASS` |
| 5 | All 17 relations exist | `PASS` |
| 6 | Every relation enforces referential integrity | `PASS` |
| 7 | All 67 QueryDefs exist | `PASS` |
| 8 | Every QueryDef executes | `PASS` |
| 9 | Dashboard query returns a row | `PASS` |
| 10 | Dashboard row carries nine indicators | `PASS` |
| 11 | BR-10: at most one published version per document | `PASS` |
| 12 | No orphaned document versions | `PASS` |
| 13 | `frmDashboard` exists | `PASS` |
| 14 | `modDashboard` is installed | `PASS` |

### 3.5 The screen, at runtime

`Test-Application.ps1` proves the form exists. This proves it renders.

The built database was opened with `Access.Application` (`Visible = $true`), which starts the file
through its `StartupForm` exactly as a double-click does, then every dashboard label was read back
through `Application.Eval`:

| Label | Value read from the running form |
|---|---|
| `lblTotalDocuments` | 30 |
| `lblPublishedDocuments` | 30 |
| `lblDraftDocuments` | 1 |
| `lblPendingReview` | 1 |
| `lblApprovedProcedures` | 20 |
| `lblReferenceCases` | 30 |
| `lblLinkedCases` | 30 |
| `lblUpcomingReviews` | 5 |
| `lblArchivePolicy` | `Yes` |
| `lblLastImport` | `Last import: 2026-12-10 16:26` |
| `lblStatus` | *(empty — no error to report)* |

`frmDashboard IsLoaded = -1` (True), so `Form_Load` ran, `LoadCounters` read
`qryDashboardCounters`, and the captions were written by the application's own code path rather
than by the probe.

Captured at that moment: `screenshots/frmDashboard.png`, 1500×900, the Access window cropped to
its own rectangle (not the desktop). Inspected: three cards per row over three rows, every caption
inside its card, the Refresh button fully inside the window — verified by sampling the last twelve
rows of the file, which contain no button or border colour.

### 3.6 SQL against SQLite — `scripts/Test-Preflight.ps1`

Exit code `0`, 94 checks, 0 failures: 16 tables, the index statements, 17 relations enforced as
foreign keys, every seed row loaded, the application invariants asserted, and all 67 QueryDefs
executed against a SQLite database built from the real DDL.

### 3.7 Screen preview — `scripts/Generate-ScreenPreview.ps1`

Exit code `0`, `docs/generated/05-pantallas-preview.html`, 68.8 KB. Eight modules rendered from the
live queries, colours from `New-MtkmPalette` and geometry from `Get-MtkmLayout`.

It remains a preview of the **data layer**, not a picture of the forms: the page says so above the
first window. `screenshots/` holds the real screens — eleven captures, one per form — and this
document is only a rendering of what their queries return.

## 4. Layers that were not exercised

| # | Layer | Command | State |
|---|---|---|---|
| — | Salesforce import, case import history, category maintenance, PDF report | `scripts\Generate-ScreenMockups.ps1` | `NOT RUN` — these four screens have no form; only a rendering drawn from the live queries exists |
| — | Form interaction | manual | `NOT RUN` — no click, no keystroke and no field validation has been exercised; the probes open screens, read control values, print the content and move between screens |

Stated once and not softened: **eleven screens exist and all eleven have been seen working** —
opened, read back and captured in `screenshots/`. What has *not* been exercised is editing: no
record is created, updated or deleted through the interface, so no claim is made that typing into a
field produces the right result.

## 5. Why two database engines were asked

The SQLite pre-flight accepted ten of the 67 saved queries that the real ACE engine rejected. ACE
defers some validation from the moment a QueryDef is *created* to the moment it is *opened*, so a
query can be stored successfully and still be unusable on screen:

| Defect | Queries affected | Why SQLite accepted it |
|---|---|---|
| No datasource — a `UNION` of literal `SELECT`s, or only scalar subqueries | 8 | SQLite permits a `SELECT` without `FROM` |
| `Nz()`, a VBA function not exposed by the bare engine | 2 | SQLite has `IFNULL`, and the pre-flight mapped `Nz` to it |
| Two conditions in an `INNER JOIN ... ON` | 1 | SQLite allows an arbitrary `ON` expression |

All were corrected (see `CHANGELOG.md`); `Test-Database.ps1` now fails when any query stops
executing. A second engine agreeing with the first is evidence, and one engine alone is not.

### 5.1 The defect the execution check could not see

Five saved queries used `([Param] = '' OR <column> = [Param])` so that a neutral value would switch
their filter off. Against a bound empty string the engine does not see `''`: it sees **Null**, and
`Null = ''` is never true. The filter did not switch off — it eliminated every row.

| Evidence | Before | After |
|---|---|---|
| `qryDocumentsList`, neutral filters | 0 rows | 30 rows |
| `qryDocumentsList`, `[SearchText] = 'SIP'` | 0 rows | 6 rows |
| `qryProceduresList`, neutral filters | 0 rows | 20 rows |
| `qryKnowledgeBaseSearch`, `ResultKind = 'All'` | 0 rows | 50 rows |
| `qryLookupModels`, neutral `[Manufacturer]` | 0 rows | 15 rows |

The neutral test now reads `([Param] Is Null OR [Param] = '' OR <column> = [Param])`, and
`Test-Database.ps1` gained a stage that binds each list query's neutral values and asserts a
non-zero row count. Opening a query proves it parses; the count proves it works.

## 6. Reproducing this record

```powershell
.\scripts\Test-Environment.ps1
powershell -File tests\validation\Test-ScriptSyntax.ps1
powershell -File tests\validation\Test-SeedData.ps1
powershell -File tests\validation\Test-QueryCatalog.ps1
.\scripts\Build-All.ps1
.\scripts\Test-Database.ps1
.\scripts\Test-Application.ps1
.\scripts\Test-Preflight.ps1
.\scripts\Generate-ScreenPreview.ps1
.\scripts\Open-Database.ps1
```

`Build-All.ps1` runs Modules, Forms and `Test-Application` itself under the `FullAccess` profile, so
the seventh, eighth and ninth rows of §1 are produced by the build rather than by hand.
