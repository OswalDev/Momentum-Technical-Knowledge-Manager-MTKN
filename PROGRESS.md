# MTKM — Development Progress

> Living status document. Updated at every phase boundary and before every commit that changes
> scope. On an interrupted run, resume from the first unchecked task here, cross-checked against
> `git log --oneline`.

**Last updated:** 2026-12-10, 16:45
**Current phase:** Phase 2 complete. Phase 3 partially complete: four core VBA modules exist, are
imported by the build and **compile**. Phase 8 partially complete: `frmDashboard` is generated,
set as the startup form and has been seen running with real data. The other seven screens and the
reports do not exist.
**Branch:** `main`

---

## 1. Environment status (verified, not assumed)

Verification date: 2026-12-10 16:40. Evidence: `build/environment-report.json`, produced by
`scripts/Test-Environment.ps1`. Exit code `0`, zero failures, profile **`FullAccess`**.

| Capability | Status | Evidence |
|---|---|---|
| Windows 10.0.19045, 64-bit | PASS | `System.OSAndBitness` |
| Windows PowerShell 5.1.19041.6456 | PASS | `System.PowerShellVersion` |
| Git 2.46.0.windows.1 | PASS | found at `C:\Program Files\Git\cmd\git.exe`; **not on `PATH`** |
| Git identity configured | PASS | `Oswaldo Soto <HardCodedDev@protonmail.com>` |
| Microsoft 365 Home Premium, desktop Access | PASS | `ProductReleaseIds=O365HomePremRetail; Platform=x64`; `MSACCESS.EXE` 16.0.20326.20440 |
| `Access.Application` COM | **PASS** | created — Version 16.0, Build 20326 |
| ACE engine (`DAO.DBEngine.120`) | PASS | version 16.0 |
| VBE access (`VBProject`) | **PASS** | `VBProject: envcheck` |
| Programmatic `CreateForm` / `CreateReport` | **PASS** | `Form1` and `Report1` created, saved, verified and deleted |
| Full build, seven stages | **PASS** | `scripts/Build-All.ps1 -Label final2`: 7/7, 238.4 s, `BlockedStages` empty |
| VBA project compiles | **PASS** | `Build-Modules.ps1`: 4 modules imported, compilation clean |
| Built database verified | **PASS** | `Test-Database.ps1`: 25 checks; `Test-Application.ps1`: 14 checks |
| Dashboard screen at runtime | **PASS** | startup form loaded; 11 labels read back with the seeded values |
| SQL layer executed without Access (SQLite) | PASS | `Test-Preflight.ps1`: 94 checks, 0 failures |

### What this corrects

An earlier revision of this file recorded `Access.Application` as `FAIL 0x80080005` and concluded
the machine had only the Access Runtime, which would have left VBA, forms and reports as source
only. That conclusion was wrong. The COM class is registered and starts; the `0x80080005` was
raised while another Access instance was already running with a modal dialog open, which is what
that HRESULT reports for this server. Once the stray process was cleared, the server answered and
every capability behind it turned out to be present.

The lesson is recorded rather than quietly deleted: a `Server execution failed` from
`Access.Application` says something about the current state of the machine, not about what the
machine can do.

### Consequence for the delivery

* The ACCDB **is** built here, by `Build-All.ps1` running the `FullAccess` profile: 16 tables,
  69 indexes, 17 enforced relations, 67 saved queries and 398 seed rows into a 2.5 MB file, in
  238 seconds across seven stages.
* The four VBA modules **are** imported and the project **compiles**. This is a real compilation by
  the Access VBE, not a syntax check.
* `frmDashboard` **is** generated as a real Access form, set as the startup form, and has been
  opened and read back: nine indicator cards, the last-import line and the Refresh button, all
  filled by the application's own `Form_Load` → `LoadCounters` → `qryDashboardCounters` path.
  `screenshots/frmDashboard.png` is that screen.
* **Seven screens do not exist.** `Build-Forms.ps1` creates `frmDashboard` and nothing else. The
  other modules have schema, seeds and queries; they have no form.
* **No report exists.** `src/reports/` is empty and `Build-Reports.ps1` has not been run.

---

## 2. Phase tracking

### Phase 0 — Environment, repository, structure

- [x] Inspect workspace and operating system
- [x] Verify Git availability and repository state
- [x] Detect Microsoft Access installation, version, architecture — **desktop Access from Microsoft 365 Home Premium**, re-verified 2026-12-10 16:40
- [x] Verify `Access.Application` COM automation — **available**. The earlier `0x80080005` was the state of a machine with a stuck Access instance, not a missing capability; see §1
- [x] Verify DAO and ACCDB creation capability — available, `DAO.DBEngine.120` v16.0
- [x] Verify VBA / form / report creation capability — **available**: `VBProject` reachable, `CreateForm` and `CreateReport` succeed
- [x] `scripts/Test-Environment.ps1` with JSON report + exit codes
- [x] Repository structure (`config`, `database`, `src`, `scripts`, `data`, `tests`, `docs`, `screenshots`, `logs`, `build`, `dist`)
- [x] `.gitignore`, `.gitattributes`
- [x] Shared library `scripts/lib/Mtkm.Common.ps1` (tool discovery, logging, SQL splitter, COM session, palette, layout)
- [x] `config/build.config.psd1`, `config/appsettings.json`
- [x] `README.md`

### Phase 1 — Requirements, rules, architecture, use cases, traceability

- [ ] Objetivos del proyecto (`docs/academic/01-objetivos.md`)
- [ ] Diagnóstico de la situación actual (`docs/academic/02-diagnostico.md`)
- [ ] Requerimientos funcionales y no funcionales (`docs/academic/03-requerimientos.md`)
- [ ] Reglas de negocio (`docs/academic/04-reglas-negocio.md`)
- [ ] Casos de uso (`docs/academic/05-casos-uso.md`)
- [ ] Estudio de factibilidad (`docs/academic/06-estudio-factibilidad.md`)
- [ ] Arquitectura del sistema (`docs/technical/01-manual-tecnico.md`)
- [ ] Modelo entidad-relación + diagramas Mermaid (`docs/diagrams/`)
- [ ] Diccionario de datos (`docs/technical/04-diccionario-datos.md`)
- [ ] Matriz de trazabilidad (`docs/academic/10-matriz-trazabilidad.md`)

### Phase 2 — Database schema, relationships, indexes, queries, synthetic data

- [x] `database/schema/001_CreateTables.sql` — 16 tables
- [x] `database/schema/002_ColumnProperties.psd1` — DAO field properties (Access DDL cannot carry defaults or validation rules)
- [x] `database/indexes/001_CreateIndexes.sql` — 36 unique and composite indexes
- [x] `database/relationships/relationships.psd1` — 17 DAO relations, no cascading deletes
- [x] `database/queries/queries.json` + one `.sql` per saved query — 67 QueryDefs across 14 files
- [x] `database/seeds/*.psd1` — 398 rows across ten tables
- [x] Seed volume and referential guards — `tests/validation/Test-SeedData.ps1`
- [x] Database layer verified on the real engine — `scripts/Test-Database.ps1`, 25 checks
- [x] Database layer cross-checked without Access — `scripts/Test-Preflight.ps1`, 94 checks on SQLite
- [x] The list queries are run with neutral filters, not only opened: five of them returned zero rows because a bound empty string reaches ACE as Null. Fixed, and guarded by a row-count assertion
- [x] Ten saved queries corrected: ACE accepts them when stored and rejects them when opened (datasource-less UNION, `Nz()`, compound join predicate)
- [x] `Keywords TEXT(500)` corrected to `MEMO`

### Phase 3 — Core VBA modules

- [x] `modDataAccess.bas` — the only component that touches DAO. `OpenParameterisedQuery` builds and binds a parameter dictionary, returns `Nothing` and sets `LastDataAccessError` on failure, and never shows a modal `MsgBox` (which would block a hidden automation session)
- [x] `modBusinessRules.bas` — BR-01, BR-08, BR-10, BR-13, BR-14, BR-15, BR-16, BR-18 as functions a screen can call, each naming the rule it protects. `PromoteVersion` performs the BR-10 demote/promote inside one transaction
- [x] `modAudit.bas` — `WriteAuditEntry` appends to `tblAuditLog` and **never raises**: a failed audit write is reported to the Immediate window rather than rolled back over a change the user asked for
- [x] `modDashboard.bas` — `DashboardCounters` type, `LoadCounters`, `FormatLastImport`, with `LastDashboardError` carrying the reason the panel could not load
- [x] The project compiles: `Build-Modules.ps1` reports "The project compiled without error"
- [ ] `modConstants.bas`, `modDatabase.bas`, `modValidation.bas`, `modErrorHandler.bas`, `modUtils.bas`, `modSettings.bas`, `modFileManagement.bas` — none exists. The four modules above declare the constants they use, so nothing is dangling, but the file-management and validation layers the specification describes are not written

### Phase 4 — Document management

- [ ] `modDocuments.bas`, `modVersionControl.bas`
- [ ] `frmDocuments`, `frmDocumentDetails`, `frmVersionControl`

### Phase 5 — SOP management

- [ ] `modProcedures.bas`
- [ ] `frmProcedures`, `frmProcedureDetails`, `sfrmProcedureSteps`

### Phase 6 — Knowledge base

- [ ] `modKnowledgeBase.bas`, `frmKnowledgeBase`

### Phase 7 — Salesforce CSV integration

- [ ] `modCsvParser.bas`, `modSalesforceImport.bas`
- [ ] `frmReferenceCases`, `frmCaseDetails`, `frmImportSalesforce`, `frmImportHistory`
- [ ] CSV fixtures in `data/samples/`

### Phase 8 — Dashboard, navigation, settings, reports

- [x] `frmDashboard` — generated by `Build-Forms.ps1`: title, subtitle, nine indicator cards in three rows, last-import line, status line and Refresh button. Set as `StartupForm`, so the file opens on the panel
- [ ] `modNavigation.bas`, `modReports.bas`
- [ ] `frmReports`, `frmCategories`, `frmTechnicians`, `frmDevices`, `frmSettings`
- [ ] Native reports (`src/reports/`)

### Phase 9 — Build, compile, integration testing

- [x] The PowerShell script set, including `Build-All.ps1` orchestration with two build profiles
- [x] `Test-Database.ps1` — data-layer acceptance test, 25 checks
- [x] `Test-Application.ps1` — application acceptance test, 14 checks, writes `tests/results/application-tests.json`
- [x] Reproducibility on this machine: `Build-All.ps1 -Label final2` ran the seven stages end to end, twice, with the same result

### Phase 10 — Documentation, screenshots, release

- [ ] Spanish academic documentation complete
- [ ] Spanish technical, installation, maintenance, user manuals (the installation guide exists)
- [x] Test plan and actual results — `tests/results/TEST-RESULTS.md`, rewritten from this run
- [x] Eleven runtime screenshots, one per form — `screenshots/frmDashboard.png` … `screenshots/frmSettings.png`; the four screens that are not built stay marked as renderings in `screenshots/README.md`
- [ ] Release package + checksum
- [ ] Git tag decision

---

## 3. Implemented features

| # | Feature | Source | Status |
|---|---|---|---|
| — | Build library (tool discovery, logging, SQL splitter, COM lifecycle, palette, layout) | `scripts/lib/Mtkm.Common.ps1` | Implemented |
| — | Environment verification with JSON evidence | `scripts/Test-Environment.ps1` | Executed, exit 0, profile `FullAccess` |
| — | ACE/DAO data layer | `scripts/lib/Mtkm.Ace.ps1` | Executed |
| — | Access-free database verification | `scripts/lib/Mtkm.DatabaseTest.ps1`, `scripts/Test-Database.ps1` | 25 checks pass |
| — | VBA import and compilation | `scripts/Build-Modules.ps1` | 4 modules imported, project compiles |
| — | Form generation and startup properties | `scripts/Build-Forms.ps1` | `frmDashboard` built, `StartupForm` set |
| — | Application acceptance test | `scripts/Test-Application.ps1` | 14 checks pass, JSON evidence written |
| — | Dashboard module | `src/modules/modDashboard.bas` | Compiled, executed by the running form |
| — | Data access module | `src/modules/modDataAccess.bas` | Compiled, executed: the panel's counters come through it |
| — | Business rules module | `src/modules/modBusinessRules.bas` | Compiled; `PromoteVersion`, `CanApproveVersion` and the code guards are callable, not yet called by any screen |
| — | Audit module | `src/modules/modAudit.bas` | Compiled; `RecordDashboardView` runs on every dashboard load |
| — | 16-table Access schema with DAO field properties | `database/schema/` | Executes |
| — | 36 unique and composite indexes | `database/indexes/001_CreateIndexes.sql` | Executes |
| — | 17 DAO relations, no cascading deletes (BR-33) | `database/relationships/relationships.psd1` | Enforced by the engine |
| — | 67 saved QueryDefs across 14 files | `database/queries/` | All execute |
| — | Synthetic demonstration data | `database/seeds/` | Loads with zero foreign key violations |
| — | Access-free pre-flight over the whole database layer | `scripts/Test-Preflight.ps1`, `tests/preflight/` | 94 checks pass |
| — | Full build, `FullAccess` profile | `scripts/Build-All.ps1` | 7/7 stages, 238 s, ACCDB produced |
| — | Open the built database in Access | `scripts/Open-Database.ps1` | Executes; the file opens on `frmDashboard` |

---

## 4. Test results summary

Full detail: `tests/results/TEST-RESULTS.md` — a record of what was actually executed, with the
command behind each row.

| Category | PASS | FAIL | NOT RUN |
|---|---|---|---|
| Environment capabilities | 25 | 0 | — |
| Static validators (script parsing 28, seed rules 43, query catalogue 67) | all | 0 | — |
| Whole build, seven stages | 7 stages | 0 | — |
| Built ACCDB verified (ACE) | 25 | 0 | — |
| Application acceptance (`Test-Application.ps1`) | 14 | 0 | — |
| Screen at runtime (11 indicators + capture) | 11 | 0 | — |
| SQL against SQLite | 94 | 0 | — |
| Native reports | — | — | not attempted, no report exists |
| Seven remaining screens | — | — | not built |
| Form interaction (clicks, keystrokes, validation) | — | — | not exercised |

"all" means every rule in that validator passed. The two database rows are independent on purpose:
one asks SQLite whether the SQL is sound, the other asks the real ACE engine whether the assembled
file works. Both had to be asked — the answers disagreed until ten queries were fixed.

Status vocabulary is fixed: `PASS`, `FAIL`, `BLOCKED`, `NOT RUN`. A test that was not executed is
never recorded as `PASS`.

---

## 5. Known issues

| ID | Issue | Impact | State |
|---|---|---|---|
| B-02 | `git` is not on `PATH` | Naive scripts fail with "git is not recognized" | Mitigated: `Find-MtkmGit` searches well-known install roots |
| B-03 | VBA project object model access is a per-machine Office trust setting | `Build-Modules.ps1` / `Build-Forms.ps1` stop with an actionable message when it is off | Enabled on this machine. Documented as a manual step in the installation guide; the build never alters it |
| B-04 | `Write-MtkmLog` names its file with a per-second timestamp | Two stages starting in the same second collide: `Add-Content : The process cannot access the file …` | Open. Seen once during a build; the fix is a per-process suffix |
| B-05 | `Build-Modules.ps1` hung once for five minutes inside `CloseCurrentDatabase`, then completed in 28 s on an identical run | A build can appear to stall | Open. Reproduced as intermittent and independent of the input file; the stages after it were unaffected when re-run |

Resolved: the earlier B-01 ("only the Access Runtime is installed") is closed — the machine has
desktop Access and every design-time capability behind it.

---

## 6. Next implementation task

The dashboard is the only screen, and it is a read-only panel. The next step is the document
module, because every other screen depends on it:

1. `modDocuments.bas` — register, classify, search and logically archive a document, calling
   `modBusinessRules.IsDocumentCodeAvailable` (BR-01) and `WriteAuditEntry` on every state change.
2. `frmDocuments` — the register: `qryDocumentsList` in a continuous form, a search box bound to
   `[SearchText]`, and the archived filter defaulting to `False` (BR-18).
3. `frmDocumentDetails` and `modVersionControl.bas` — the version list and `PromoteVersion`, which
   already implements BR-10 and BR-15 but has no caller.

Add each new form to `$formNames` in `scripts/Build-Forms.ps1`; the script deletes and recreates
every form it owns on each run, so hand edits inside the ACCDB do not survive a build.

---

## 7. Recent commits

| Commit | Subject |
|---|---|
| `55a27d6` | feat(app): build frmDashboard, compile the VBA and verify the screen |
| `d0e1321` | docs(progress): record the pre-flight commit and the verified database layer |
| `3002134` | Add Access-free pre-flight: verify schema, relations, seeds and all 67 queries against SQLite |
| `5b18eb1` | test(dashboard): compute indicators from the seed without Microsoft Access |
| `fc4a39c` | docs(seed): state which case fields are stored and which are scenario annotations |
| `e7f3588` | feat(build): complete the thirteen build scripts and generated documentation |
| `c3d78fe` | chore: remove the temporary helper script from the tree |
| `f715e65` | Initial commit (workspace bootstrap) |

Regenerate with `git log --oneline -20`.
