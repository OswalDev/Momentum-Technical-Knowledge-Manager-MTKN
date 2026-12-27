# Changelog

All notable changes to the Momentum Technical Knowledge Manager (MTKM) project are recorded here.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project uses
[Semantic Versioning](https://semver.org/spec/v2.0.0.html).

---

## [Unreleased]

### Added

- `src/launcher/` — the application as an executable. Nine C# 5 files and a manifest, compiled by
  `scripts/Build-Launcher.ps1` into `MTKM.exe` with the `csc.exe` that ships inside the .NET
  Framework: no SDK, no package restore, no installer. `MTKM.exe` finds the database beside itself
  (or the path given on the command line), finds `MSACCESS.EXE` through the registry App Paths,
  InstallRoot, click-to-run configuration or the default install folders, passes `/runtime` on a
  machine with only the Access Runtime, and starts Access on the database. Before starting it
  checks whether the database folder is an Access Trusted Location and, if not, asks once — a
  Yes/No dialog whose default is No — whether to add it to the current user's trusted locations;
  only an explicit Yes writes the `HKCU` entry, and the dialog says where the entry lives and how
  to remove it. `--check` reports what would run and exits without opening Access (0, 3 or 4),
  `--trust` performs the same registry write without asking, `--no-trust` skips the question and
  `--report <file>` writes the report to disk.
- `scripts/Build-Launcher.ps1` — compiles the launcher, refuses to compile if
  `LauncherConstants.cs` and `config\build.config.psd1` disagree on the database file name, and
  runs the result with `--check` twice (no database beside it: exit 3; the newest build: exit 0).
  A stage of `Build-All.ps1` (4.1 s), so `Test-Application.ps1` can run the executable as part of
  the gate.
- `scripts/New-MtkmIcon.ps1` — draws the launcher icon (navy rounded square, white M, blue band)
  with `System.Drawing` at 16–256 px into an `.ico`, because the repository stores no binary
  assets.
- `scripts/lib/Mtkm.Launcher.ps1` — `Invoke-MtkmLauncherCheck` and `Remove-MtkmFile`, shared by
  `Build-Launcher.ps1` and `Test-Application.ps1`.
- `scripts/New-Release.ps1` copies `MTKM.exe` into `dist\MTKM-v<version>\` next to the database and
  refuses to package a release without it; its README.txt opens with "Double-click MTKM.exe".
- `scripts/Test-Application.ps1` gained four launcher checks (18 in total): the executable exists,
  it accepts the built database in `--check`, it finds Microsoft Access, and its version matches
  the configuration.
- `src/forms/frmDocumentReader.bas` — the read-only document reader, the screen that answers "what
  does this document actually say?". It loads one document version through
  `qryDocumentVersionContent`, fills the header, version/status line and four metadata blocks
  (identity, people, dates, description), the summary and the keywords, and then presents the
  content according to how the document is stored: `InlineText` goes into the content box with
  **Open file** disabled; a `LocalFile` is resolved against `data\documents` and its text read into
  the same box with **Open file** enabled; an `ExternalLink` shows the URL. A stored file that is
  missing produces a message naming the resolved path and no runtime error, because the record and
  its version history still exist and the screen must not pretend otherwise. **Back** returns to
  whichever screen opened it.
- `modNavigation.OpenDocumentReader` and the two callers that use it — `cmdRead_Click` in
  `frmDocuments` and `cmdReadContent_Click` in `frmDocumentDetails` — so the reader is reachable
  from the register and from the details screen, not only from a test.
- `modUi.UiResolveDocumentFile`, `UiReadTextFile` and `UiOpenStoredFile` — one place that knows
  where the document repository lives and how a stored file is opened, shared by the reader and the
  details screen.
- `scripts/Build-OperationalForms.ps1` now builds the reader along with the other nine operational
  screens, and its layout constants were re-tightened so the content box and the command buttons fit
  in the window at 96 dpi.
- `docs/user/navegacion-y-uso-de-pantallas.md` gained the section *Leer el contenido de un
  documento*: how to reach the reader from both screens, what each block contains, how the three
  storage types are presented, and what happens when the stored file is not there.
- Repository skeleton: `config/`, `database/{schema,indexes,relationships,queries,seeds}/`,
  `src/{modules,forms,reports}/`, `scripts/lib/`, `data/{samples,documents}/`,
  `tests/{database,validation,import,forms,reports}/`,
  `docs/{academic,technical,user,diagrams}/`, `screenshots/`, `logs/`, `build/`, `dist/`.
- `scripts/lib/Mtkm.Common.ps1` — shared build library: repository path resolution, Git and
  Microsoft Access discovery on machines where they are absent from `PATH`, levelled logging with
  file output, quote- and comment-aware Access SQL batch splitter, SQL literal escaping,
  `Access.Application` COM session with deterministic release, MTKM colour palette converted to
  OLE BGR, and the twips layout constants for 1366×768 and 1440×900.
- `scripts/Test-Environment.ps1` — capability verification with a JSON evidence report
  (`build/environment-report.json`). It never modifies Office security settings.
- `config/build.config.psd1` — build inputs as a pure data file (paths, Access policy, document
  rules, CSV contract, field limits, accepted status/priority vocabularies, seed volumes).
- `config/appsettings.json` — runtime settings template seeded into `tblSettings`.
- `README.md` — scope, module map, build and test commands, repository layout, and the explicit
  statement of what this delivery does and does not verify.
- `ARCHITECTURE.md` — constraints, layer model, module responsibilities, versioning state machine,
  Salesforce import pipeline, cross-cutting concerns, build architecture, deliberate non-goals.
- `PROGRESS.md` — phase tracking, verified environment status, known blockers, next task.
- `.gitignore` — excludes generated ACCDB/MDB, Office lock files, build and release output, logs,
  environment files and secrets; keeps configuration templates.
- `.gitattributes` — CRLF for Windows-native sources, LF for Markdown, BOM-bearing CSV fixtures
  preserved, binary classification for Office and image artefacts.

- `scripts/lib/Mtkm.Ace.ps1` — ACE/DAO data layer. Creates the ACCDB, tables, indexes, DAO
  relations and saved QueryDefs through `DAO.DBEngine.120`, so the database can be built on a
  machine that has the Access Runtime or the standalone Access Database Engine but no
  `Access.Application` automation server.
- `scripts/lib/Mtkm.DatabaseTest.ps1` and `scripts/Test-Database.ps1` — data-layer acceptance test.
  Object counts against the source declarations, row counts against the seed files, BR-10 / BR-31 /
  BR-33 against the assembled file, and real execution of every saved QueryDef with neutral
  parameter values bound, and a row count asserted on every list query whose neutral filters must
  return everything. 25 checks.
- `scripts/Build-All.ps1` — two build profiles, detected rather than configured: `FullAccess` runs
  every stage; `DataOnly` runs the data layer and records modules, forms, reports and
  `Test-Application` as `BLOCKED` with the reason. `build/reports/build-report.json` states which
  profile ran.
- `scripts/Open-Database.ps1` — opens the newest build in Microsoft Access, resolving the file from
  `build/latest-build.json`, with `-Runtime` to reproduce what an end user who has only the Runtime
  sees and `-WhatIf` to print the command instead of running it. It exists because the Runtime has
  no start screen: launching `MSACCESS.EXE` on its own shows "The Microsoft Access Runtime is
  installed on this machine. You must start Microsoft Access by double-clicking a Microsoft Access
  file, or by running Microsoft Access from a command prompt with a database specified." Verified
  here: the window opens with the database loaded.
- `scripts/Generate-ScreenPreview.ps1` with `scripts/lib/Mtkm.ScreenPreview.ps1` and
  `scripts/lib/Mtkm.ScreenPreviewHtml.ps1` — renders the eight modules as a single self-contained
  HTML document filled with the rows their own saved QueryDefs return from the built database
  (`docs/generated/05-pantallas-preview.html`, 8 screens, 18 sections, 0 failures). Colours come
  from `New-MtkmPalette` and geometry from `Get-MtkmLayout` (twips converted at 96 dpi), so the
  preview and the form generators share one source. The page states above the first window that it
  is a rendering of the specification, not a screenshot: seven of the eight screens have no form.
  A section that fails to read is shown in the error colour rather than silently omitted, and an
  empty list query is flagged — the defect that emptied five screens would have been visible here
  immediately.
- `scripts/Generate-ScreenMockups.ps1` with `scripts/lib/Mtkm.Mockup.ps1`,
  `Mtkm.MockupControls.ps1`, `Mtkm.MockupData.ps1`, `Mtkm.MockupScreensLists.ps1`,
  `Mtkm.MockupScreensDetail.ps1` and `Mtkm.MockupScreensWork.ps1` — the thirteen screens the
  application does not have, drawn as PNGs into `screenshots/` in the visual language of
  `frmDashboard`. They are **renderings of the specification, not captures of a running
  application**: `Build-Forms.ps1` creates `frmDashboard` and nothing else, so there is no window to
  photograph, and `screenshots/README.md` says so next to the files. Every row is still real — the
  reader runs the saved QueryDef the screen would call against the built ACCDB (30 documents, 20
  SOPs, 30 cases, 9 settings, 8 categories, one import run, the version and steps of the first
  records) and draws what it returns, so a query that stops working is visible in the image. The
  knowledge base search binds all seven parameters: `ResultKind = 'All'` is not optional, because
  the query tests `[ResultKind] = 'All' OR [ResultKind] = 'Document'` and a null `ResultKind` matches
  neither branch — the same call with `SearchText` alone returned nothing.
  The renderer is split into six files by responsibility (canvas and window primitives, reusable
  controls, QueryDef data layer, list screens, detail screens, working screens) instead of one
  monolith, and each screen writes its own PNG. Empty panels state what is true — "No staging rows
  were retained for this run.", "This run rejected no rows: the import reported 0 errors and wrote
  every row it read." — rather than the grid's "No records match the current filters", which is
  false for a panel that has no filters. Status pills size themselves to the column, truncate
  instead of painting past their own box, and render `-` for an empty cell, so a missing value is
  stated rather than shown as a blank that reads as a rendering fault. The run is `EXIT=0` with
  13 screens and 0 failures, and each one was reviewed side by side with the others and corrected:
  overlapping filter controls and command buttons, clipped pills, duplicated empty-state messages,
  a version table column the QueryDef did not carry (`ApprovedByName` → `ReviewedByName`), dates
  printed with a clock time, a report footer claiming three pages for twenty rows that fit on one,
  and a U+2315 search glyph that Segoe UI renders as a vertical bar.
- `tests/results/TEST-RESULTS.md` — the record of what was actually executed on this machine, with
  the command behind each row: 25 environment checks, 28 scripts parsed, 43 seed rules, the query
  catalogue, the 7-stage `FullAccess` build, 25 checks against the built ACCDB, 14 application checks
  and 94 against SQLite. The seven screens and the reports that do not exist are marked `NOT RUN`,
  and one report definition would have to exist before they could be.
- `docs/technical/instalar-access-y-ejecutar-la-aplicacion.md` — the procedure that turns this
  repository into a running screen on a machine where that is possible: which licence installs full
  Microsoft Access and how to tell it apart from the Runtime, the exact Trust Center click path and
  why the build refuses to set that flag itself, what each exit code of `Test-Environment.ps1`
  means, which stages unlock, and what each failure message indicates. It states plainly that the
  result is one screen and not eight, because `Build-Forms.ps1` creates only `frmDashboard`.

### Changed

- `scripts/Build-All.ps1` builds the launcher as a stage (`Launcher`) in both profiles, because it
  is compiled from C# and not authored in Access. `README.md` and
  `docs/technical/instalar-access-y-ejecutar-la-aplicacion.md` describe `MTKM.exe` as the way in.
- `modUi.UiResolveDocumentFile` now normalises the path it returns before the reader displays it.
  The repository is two levels above the build folder, so the function used to hand back
  `…\build\<timestamp>\..\..\data\documents\<file>`: correct, and unreadable in a caption that is
  meant to tell a technician where the file lives. It now walks up with the file system object and
  returns `…\data\documents\<file>`, falling back to the old form only if that walk fails.
- `README.md`, `docs/technical/instalar-access-y-ejecutar-la-aplicacion.md`,
  `screenshots/README.md` and `tests/results/TEST-RESULTS.md` describe the application as it now is:
  eleven screens built by two stages, six VBA modules, 68 saved queries, three reports, a nine-stage
  build of 221.4 s, and the reader's verified behaviour. The earlier text claimed one screen and
  called the other seven "not written yet", which stopped being true when the operational forms
  stage landed.
- `README.md` replaced the placeholder description with the full project documentation.
- `Write-MtkmLog` passes `-WhatIf:$false` to `Add-Content`. Logging is bookkeeping, not the
  operation the caller asked to simulate; without it, running any script with `-WhatIf` printed a
  "What if: Performing the operation Add Content" line for every log entry and buried the one line
  the user wanted to see.
- `scripts/Build-Database.ps1`, `Build-Relationships.ps1`, `Build-Queries.ps1` and
  `Seed-Database.ps1` no longer require `Access.Application`. Each detects the available capability
  and drives DAO directly when automation is absent, holding one DAO `Database` object either way.
- `scripts/Test-Environment.ps1` probes ACE on its own instead of only from inside the
  `Access.Application` branch, and reports the two capabilities separately. Exit codes are now 0
  (`FullAccess`), 1 (mandatory tool missing), 2 (no database engine at all) and 3 (ACE only, i.e.
  profile `DataOnly`). It also discovers Git through `Find-MtkmGit` instead of assuming it is on
  `PATH`.
- `scripts/Build-All.ps1` serialises the stage results with `List.ToArray()` rather than `@(...)`:
  in Windows PowerShell 5.1 the array subexpression operator raises "Argument types do not match"
  on a `List[object]`, which made the report stage fail on every machine.
- `scripts/Build-Forms.ps1` now sets `StartupForm`, `StartupShowDBWindow` and
  `StartupShowStatusBar` on the built database. Before this the file it produced was a database with
  a form in it, not an application: opening it showed the Navigation Pane over a table list and the
  dashboard had to be found by hand. A new ACCDB does not carry those properties — Access adds them
  the first time the Options dialog is used — so `Set-MtkmStartupProperty` creates the property when
  it is absent and updates it when it is not. Verified here: the built file opens on `frmDashboard`
  rather than on the Navigation Pane, and its eleven labels carry the seeded values.

### Fixed

- `scripts/New-Release.ps1` wrote its manifest entries as `[ordered]` dictionaries, which made the
  closing `Measure-Object -Property Bytes` fail with "The property Bytes cannot be found in the
  input for any objects" on its first real run. The entries are `[pscustomobject]`s now; the JSON
  is unchanged.
- `scripts/Export-Artifacts.ps1` called `Close-MtkmAccessSession -DatabaseAction 'NoSave'`, a value
  that parameter's `ValidateSet` rejects (`Save|Discard`), and never created its own output
  directory (`-EnsureParent` creates the parent of a path). Fixed; it now exports 16 tables,
  17 relations and 68 queries and writes `inventory.json`.
- **List and search queries returned no rows with a neutral text filter.** Five saved queries
  (`qryDocumentsList`, `qryProceduresList`, `qryReferenceCasesList`, `qryKnowledgeBaseSearch`,
  `qryLookupModels`) switched a text filter off with the idiom `([Param] = '' OR <column> = [Param])`.
  A text parameter bound to an empty string reaches the ACE engine as **Null**, and `Null = ''` is
  never true, so instead of disabling the filter the predicate eliminated every row: the document
  register, the SOP register, the case register, the knowledge base and the device model combo all
  returned zero rows in their default state. The neutral test now reads
  `([Param] Is Null OR [Param] = '' OR <column> = [Param])`. Measured before and after on the built
  database: documents 0 → 30, SOPs 0 → 20, cases 0 → 30, knowledge base 0 → 50, models 0 → 15.
- **`Test-Database.ps1` gained a fifth stage** so this class of defect cannot return. *Neutral
  filters return rows* binds each list query's own neutral values and asserts a non-zero row count.
  The existing *every QueryDef executes* check passed throughout the defect, because an empty
  recordset opens perfectly well — opening a query proves it parses, not that it works. The run is
  now 25 checks.
- `Set-MtkmParameterValues` in `scripts/lib/Mtkm.DatabaseTest.ps1` centralises parameter binding for
  the checks, and documents the two engine behaviours that make the naive form fail: the value must
  be put through the `foreach` variable of a function that receives the QueryDef as a parameter, and
  it must already be the .NET type the parameter declares.
- `database/schema/001_CreateTables.sql`: `tblDocuments.Keywords TEXT(500)` → `MEMO`. ACE caps
  `TEXT` at 255 characters so the column could not be created; the 500-character limit is a
  `modValidation` rule, not a column width.
- `database/queries/qryDashboardCounters.sql`: the query selected only scalar subqueries and had no
  `FROM`. ACE accepts that when storing the query and rejects it with error 3012 when opening it;
  it now anchors on a single-row aggregate.
- `database/queries/lookups.sql` and `knowledgebase.sql`: six vocabulary queries built from
  `SELECT 'x' UNION ALL SELECT 'y'` had no datasource and failed the same way; every branch now
  carries the one-row anchor.
- `database/queries/qryDashboardStatusDistribution.sql`: same defect, same fix.
- `database/queries/cases.sql` (`qryImportSummary`) and `reports.sql` (`qryReportImportSummaries`):
  `Nz()` is a VBA function, not a Jet/ACE one, and is undefined when the engine runs without
  Access. Replaced with `IIf(x Is Null, 0, x)`, which behaves identically in both hosts.
- `database/queries/knowledgebase.sql` (`qryKnowledgeBaseSearch`): the procedure branch put two
  conditions in an `INNER JOIN ... ON`, which ACE rejects with "JOIN expression not supported". The
  published-version test moved to `WHERE`, equivalent for an inner join.
- `database/queries/documents.sql`, `qryDocumentsList.sql`, `qryDashboardDocumentsByCategory.sql`,
  `procedures.sql` and `reports.sql`: join chains re-parenthesised and the "published version"
  filter materialised as a derived table, because ACE allows only one equality in an outer join's
  `ON` clause and rejects the datasource-less alternatives.
- `scripts/Build-Database.ps1`: the baseline `tblSettings` insert named columns that do not exist
  (`DataType`, `Description`) and omitted the `NOT NULL` `UpdatedAt`; it now matches the schema.

### Notes

- Microsoft Access **is** installed on the machine used to prepare this delivery — Microsoft 365
  Home Premium, desktop Access 16.0.20326.20440, x64 — and `Access.Application` automation, the VBE,
  `CreateForm` and `CreateReport` all verified present. `Build-All.ps1` therefore runs the
  `FullAccess` profile: 9/9 stages in 221.4 s, six modules imported and compiled, `frmDashboard` and
  the ten operational screens generated, three reports created, and `Test-Application` run as the
  final stage. The file is 3.9 MB.

  An earlier version of this section recorded only the Access Runtime present, because
  `Access.Application` returned `0x80080005` while a second Access instance was running with a modal
  dialog open. That finding was wrong and the sentence built on it — "the VBA is not compiled and the
  forms are not generated" — was wrong with it. The stages are not `BLOCKED` on this machine; they
  ran.
- The reports **are** generated now: `Build-Reports.ps1` is a stage of `Build-All.ps1` and produces
  `rptDocumentCatalogue`, `rptSopRegister` and `rptReviewAgenda`. What remains unverified about
  them is the PDF export path, which no test drives.
- Ten of the 67 saved queries were accepted when created and rejected when executed. That is why
  `Test-Database.ps1` exists: the SQLite pre-flight accepted all ten shapes, so a second engine had
  to be asked before the query catalogue could honestly be called verified.
- Deleting a screen while the VBA project is paused leaves Access in break mode, and every later COM
  call into that database blocks. The build had to be restarted from a freshly built ACCDB to get
  out of it; the delivered file was checked afterwards to confirm that no probe module had been
  left behind (`modules=6`).

---

<!--
  Release history is appended below as the project progresses.
  Conventions used in this file:
    Added       new source files, modules, forms, reports, scripts, documentation
    Changed     changes to existing behaviour or structure
    Fixed       defect corrections
    Removed     deleted artefacts
    Security    changes affecting the security posture or its documentation
    Blocked     verified environment limitations affecting deliverability
-->
