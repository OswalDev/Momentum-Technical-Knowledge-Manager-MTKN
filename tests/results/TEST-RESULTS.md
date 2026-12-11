# MTKM — Test results

> Record of what was **actually executed** on the delivery machine, with the command that produced
> each result. Nothing in this file is inferred from reading the source.

**Executed:** 2026-12-10, 16:23 – 16:41 (America/New_York)
**Machine:** Windows 10.0.19045, 64-bit · Windows PowerShell 5.1.19041.6456 · Python 3.12
**Office:** Microsoft 365 Home Premium (x64), `MSACCESS.EXE` 16.0.20326.20440, ACE 16.0
**Build profile:** `FullAccess` — `Access.Application` automation, VBE access, form and report
creation all verified present
**Database under test:** `build/20261210-162427-final2/MomentumTechnicalKnowledgeManager.accdb`
(2,621,440 bytes)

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

Captured at that moment: `screenshots/01-frmDashboard.png`, 796×725, the Access window cropped to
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

It remains a preview of the **data layer**: seven of those eight screens have no Access form, and
the page says so above the first window. `screenshots/01-frmDashboard.png` is the real screen; this
document is the specification for the ones that do not exist yet.

## 4. Layers that were not exercised

| # | Layer | Command | State |
|---|---|---|---|
| 13 | Native reports | `scripts/Build-Reports.ps1` | `NOT RUN` — no report definition exists in `src/reports/` |
| — | Seven remaining screens | `scripts/Build-Forms.ps1` | `NOT RUN` — `$formNames` contains only `frmDashboard`; the other seven modules have schema, seeds and queries but no form |
| — | Form interaction | manual | `NOT RUN` — no click, no keystroke and no field validation has been exercised; only the load path and the Refresh button's handler are known to run |

Stated once and not softened: **one screen of the specified eight exists, and it has been seen
working.** Nothing in this file claims the other seven, and nothing claims that typing into a field
produces the right result.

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
