# MTKM — Development Progress

> Living status document. Updated at every phase boundary and before every commit that changes
> scope. On an interrupted run, resume from the first unchecked task here, cross-checked against
> `git log --oneline`.

**Last updated:** 2026-12-06
**Current phase:** Phase 2 — Database schema, relationships, indexes, queries, synthetic data
**Branch:** `main`

---

## 1. Environment status (verified, not assumed)

Verification date: 2026-12-06. Evidence: `build/environment-report.json`, produced by
`scripts/Test-Environment.ps1`.

| Capability | Status | Evidence |
|---|---|---|
| Windows 10.0.19045, 64-bit | PASS | `System.OperatingSystem`, `System.ProcessBitness` |
| Windows PowerShell 5.1.19041.6456 | PASS | `System.PowerShellVersion` |
| Git 2.46.0.windows.1 | PASS | found at `C:\Program Files\Git\cmd\git.exe`; **not on `PATH`** |
| Git identity configured | PASS | `Oswaldo Soto <HardCodedDev@protonmail.com>` |
| Git repository | PASS | branch `main`, initial commit `f715e65` |
| Microsoft Access installed | **FAIL** | no `Access\InstallRoot` registry key, no `MSACCESS.EXE` |
| `Access.Application` COM | **FAIL** | `0x80040154 REGDB_E_CLASSNOTREG` |
| ACE / DAO / ACCDB creation | **BLOCKED** | dependent on the two rows above |
| VBA project object model access | **BLOCKED** | dependent on Access |
| Form / report generation | **BLOCKED** | dependent on Access |

### Consequence for the delivery

The delivery is **source-complete, runtime-unverified**. The ACCDB is *not* built here, VBA is
*not* compiled here, and the application is *not* screenshotted here. All of that is recorded as
`BLOCKED` in `tests/results/TEST-RESULTS.md` with the reproduction command that a machine with
Access must run.

The build system is written to work unchanged on a machine that has Access: it discovers
`git.exe` and `MSACCESS.EXE` by itself and never writes to Office security settings.

---

## 2. Phase tracking

### Phase 0 — Environment, repository, structure

- [x] Inspect workspace and operating system
- [x] Verify Git availability and repository state
- [x] Detect Microsoft Access installation, version, architecture
- [x] Verify `Access.Application` COM automation (result: not registered)
- [x] Verify DAO and ACCDB creation capability (result: blocked)
- [x] Verify VBA / form / report creation capability (result: blocked)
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

- [ ] `database/schema/001_CreateTables.sql` — 16 tables
- [ ] `database/schema/002_CreateValidationRules.sql`
- [ ] `database/indexes/001_CreateIndexes.sql` — unique + composite
- [ ] `database/relationships/relationships.psd1` — DAO relations
- [ ] `database/queries/queries.json` + one `.sql` per saved query
- [ ] `database/seeds/*.psd1` — synthetic demonstration data
- [ ] Seed volume and referential guards

### Phase 3 — Core VBA modules

- [ ] `modConstants.bas`, `modDatabase.bas`, `modValidation.bas`
- [ ] `modErrorHandler.bas`, `modUtils.bas`, `modAudit.bas`, `modSettings.bas`
- [ ] `modFileManagement.bas`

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

- [ ] `modNavigation.bas`, `modReports.bas`
- [ ] `frmDashboard`, `frmReports`, `frmCategories`, `frmTechnicians`, `frmDevices`, `frmSettings`
- [ ] Native reports (`src/reports/`)

### Phase 9 — Build, compile, integration testing

- [ ] All 13 PowerShell scripts
- [ ] `Build-AccessDatabase.ps1` orchestration
- [ ] `Test-Application.ps1` + results
- [ ] Reproducibility verification

### Phase 10 — Documentation, screenshots, release

- [ ] Spanish academic documentation complete
- [ ] Spanish technical, installation, maintenance, user manuals
- [ ] Test plan and actual results
- [ ] Release package + checksum
- [ ] Git tag decision (only after runtime acceptance)

---

## 3. Implemented features

| # | Feature | Source | Status |
|---|---|---|---|
| — | Build library (tool discovery, logging, SQL splitter, COM lifecycle, palette, layout) | `scripts/lib/Mtkm.Common.ps1` | Implemented, dot-source verified |
| — | Environment verification with JSON evidence | `scripts/Test-Environment.ps1` | Implemented, executed, exit code 1 (Access absent) |
| — | Build configuration | `config/build.config.psd1` | Implemented |
| — | Runtime settings template | `config/appsettings.json` | Implemented |

---

## 4. Test results summary

Full detail: `tests/results/TEST-RESULTS.md` (generated by `scripts/Test-Application.ps1`).

| Category | PASS | FAIL | BLOCKED | NOT RUN |
|---|---|---|---|---|
| Static / build-system | — | — | — | pending suite execution |
| Database schema | — | — | — | pending |
| VBA / forms / reports | 0 | 0 | all | — |

Status vocabulary is fixed: `PASS`, `FAIL`, `BLOCKED`, `NOT RUN`. A test that was not executed is
never recorded as `PASS`.

---

## 5. Known blockers

| ID | Blocker | Impact | Mitigation |
|---|---|---|---|
| B-01 | Microsoft Access is not installed on the delivery machine | ACCDB cannot be generated; VBA cannot be compiled; no runtime screenshots | Complete every independent artefact; mark runtime tests `BLOCKED`; provide a reproducible build a machine with Access can run unchanged |
| B-02 | `git` is not on `PATH` | Naive scripts fail with "git is not recognized" | `Find-MtkmGit` searches well-known install roots; all scripts use it |
| B-03 | VBA project object model access is controlled by a per-machine Office trust setting | `Build-Modules.ps1` / `Build-Forms.ps1` cannot inject code when it is off | Documented as a one-time manual step in the installation manual; the build detects it and stops with an actionable message instead of altering the registry |

---

## 6. Next implementation task

Write `database/schema/001_CreateTables.sql` (16 tables, Access data types, defaults, validation
rules) and `database/indexes/001_CreateIndexes.sql`.

---

## 7. Recent commits

| Commit | Subject |
|---|---|
| `f715e65` | Initial commit (workspace bootstrap) |

Regenerate with `git log --oneline -20`.
