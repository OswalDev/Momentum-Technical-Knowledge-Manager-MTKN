# MTKM — Development Progress

> Living status document. Updated at every phase boundary and before every commit that changes
> scope. On an interrupted run, resume from the first unchecked task here, cross-checked against
> `git log --oneline`.

**Last updated:** 2026-12-08
**Current phase:** Phase 2 complete — the database layer is verified end to end without Access
(`scripts/Test-Preflight.ps1`). Next: the core VBA module set (Phase 3).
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
| ACE / DAO / ACCDB creation | **BLOCKED** | `Microsoft.ACE.OLEDB.16.0` and `.12.0` unregistered; `ADOX.Catalog` creation fails with `Class not registered` |
| SQL layer executed without Access | **PASS** | `scripts/Test-Preflight.ps1`: 94 checks, 67/67 QueryDefs, 0 failures, exit code 0 |
| VBA project object model access | **BLOCKED** | dependent on Access |
| Form / report generation | **BLOCKED** | dependent on Access |

### Consequence for the delivery

The delivery is **source-complete, runtime-unverified**. The ACCDB is *not* built here, VBA is
*not* compiled here, and the application is *not* screenshotted here. All of that is recorded as
`BLOCKED` in `tests/results/TEST-RESULTS.md` with the reproduction command that a machine with
Access must run.

The build system is written to work unchanged on a machine that has Access: it discovers
`git.exe` and `MSACCESS.EXE` by itself and never writes to Office security settings.

The database layer is nevertheless verified here, not merely written. `scripts/Test-Preflight.ps1`
executes the real `001_CreateTables.sql`, `001_CreateIndexes.sql`, `relationships.psd1`, the seed
files and all 67 saved queries against SQLite, translating the Access dialect on the way in. It
enforces the 17 DAO relations as foreign keys, loads every seed row, and asserts the application
invariants (one published version per document, dense step numbers, balanced import buckets). That
leaves VBA, forms, reports and field-level validation rules as the only genuinely unverified
layers — see `tests/preflight/README.md` for exactly what is and is not covered.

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

- [x] `database/schema/001_CreateTables.sql` — 16 tables
- [x] `database/schema/002_ColumnProperties.psd1` — DAO field properties (replaces the originally
      planned `002_CreateValidationRules.sql`: Access DDL cannot carry defaults or validation rules,
      so they are declared as DAO field properties and applied by the build)
- [x] `database/indexes/001_CreateIndexes.sql` — 36 unique and composite indexes
- [x] `database/relationships/relationships.psd1` — 17 DAO relations, no cascading deletes
- [x] `database/queries/queries.json` + one `.sql` per saved query — 67 QueryDefs across 14 files
- [x] `database/seeds/*.psd1` — synthetic demonstration data (8/5/15/9 reference rows, 30 documents,
      40 versions, 20 procedures, 130 steps, 80 device links, 30 cases, 40 associations)
- [x] Seed volume and referential guards — `tests/validation/Test-SeedData.ps1`
- [x] Database layer verified end to end without Access — `scripts/Test-Preflight.ps1`, 94 checks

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
| — | 16-table Access schema with DAO field properties | `database/schema/` | Implemented, executes |
| — | 36 unique and composite indexes | `database/indexes/001_CreateIndexes.sql` | Implemented, executes |
| — | 17 DAO relations, no cascading deletes (BR-33) | `database/relationships/relationships.psd1` | Implemented, enforced as foreign keys in the pre-flight |
| — | 67 saved QueryDefs across 14 files | `database/queries/` | Implemented, all execute |
| — | Synthetic demonstration data | `database/seeds/` | Implemented, loads with zero foreign key violations |
| — | Access-free pre-flight over the whole database layer | `scripts/Test-Preflight.ps1`, `tests/preflight/` | Implemented, 94 checks pass |

---

## 4. Test results summary

Full detail: `tests/results/TEST-RESULTS.md` (generated by `scripts/Test-Application.ps1`).

| Category | PASS | FAIL | BLOCKED | NOT RUN |
|---|---|---|---|---|
| Static validators (script parsing, seed rules, query catalogue) | all | 0 | — | — |
| Database layer end to end (pre-flight) | 94 | 0 | — | — |
| VBA / forms / reports | 0 | 0 | all | — |

"all" means every rule in that validator passed; the individual rule counts are printed by
`tests/validation/Test-ScriptSyntax.ps1`, `Test-SeedData.ps1` and `Test-QueryCatalog.ps1`, and the
94 is the check count printed by `scripts/Test-Preflight.ps1`.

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

Complete the core VBA module set for Phase 3, in dependency order:

1. `modConstants.bas` — the named constants that `modDataAccess`, `modBusinessRules`,
   `modDashboard` and `modAudit` already reference.
2. `modDatabase.bas`, `modErrorHandler.bas`, `modUtils.bas`, `modSettings.bas`.
3. `modValidation.bas`, `modFileManagement.bas`.

Then Phase 4 (`modDocuments.bas`, `modVersionControl.bas`) and the first forms.

Compiling and running any of it still needs Microsoft Access or the ACE engine
(`winget install Microsoft.AccessDatabaseEngine2016`, elevated). The SQL layer needs neither: it is
already covered by `scripts\Test-Preflight.ps1`.

---

## 7. Recent commits

| Commit | Subject |
|---|---|
| `3002134` | Add Access-free pre-flight: verify schema, relations, seeds and all 67 queries against SQLite |
| `5b18eb1` | test(dashboard): compute indicators from the seed without Microsoft Access |
| `fc4a39c` | docs(seed): state which case fields are stored and which are scenario annotations |
| `e7f3588` | feat(build): complete the thirteen build scripts and generated documentation |
| `c3d78fe` | chore: remove the temporary helper script from the tree |
| `f715e65` | Initial commit (workspace bootstrap) |

Regenerate with `git log --oneline -20`.
