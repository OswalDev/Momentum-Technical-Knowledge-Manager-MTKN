# Changelog

All notable changes to the Momentum Technical Knowledge Manager (MTKM) project are recorded here.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project uses
[Semantic Versioning](https://semver.org/spec/v2.0.0.html).

---

## [Unreleased]

### Added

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
  (`build/environment-report.json`) and exit codes 0 (`ok`), 1 (`mandatory tool missing`),
  2 (`Access/ACE/COM unavailable`). It never modifies Office security settings.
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

### Changed

- `README.md` replaced the placeholder description with the full project documentation.

### Notes

- Microsoft Access is **not installed** on the machine used to prepare this delivery, so the ACCDB
  was not generated and the VBA was not compiled here. Those outcomes are recorded as `BLOCKED`
  rather than assumed.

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
