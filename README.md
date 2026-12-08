# Momentum Technical Knowledge Manager (MTKM)

A Windows desktop **document management and process-standardisation system** for the technical
support department of a telecommunications service provider. Built with **Microsoft Access (ACCDB),
the ACE database engine, VBA, DAO and Access SQL**, packaged by a **PowerShell + Access COM**
build system, versioned with **Git**.

> **Academic prototype — synthetic data only.**
> This repository contains a *Proyecto Factible* (feasibility-study prototype) submitted as a
> professional-internship deliverable for *Ingeniería de Sistemas* at the *Instituto Universitario
> Politécnico Santiago Mariño, Extensión Valencia*.
> Every technician, device, document, procedure and Salesforce case in the demonstration data is
> **fictional**. Momentum Telecom is referenced only as the study's organisational context; this
> work is not sponsored, commissioned, endorsed or validated by that company. No interview,
> survey, real ticket, real customer or measured production improvement is claimed anywhere in
> this repository.

| | |
|---|---|
| **Project title (ES)** | Sistema de gestión documental y estandarización de procesos operativos para el área de soporte técnico de la empresa Momentum Telecom |
| **Application** | Momentum Technical Knowledge Manager (MTKM) |
| **Program** | Ingeniería de Sistemas |
| **Project type** | Pasantía profesional — Proyecto Factible |
| **Stack** | Microsoft Access · ACE · ACCDB · VBA · DAO · Access SQL · PowerShell · Access COM · Git |
| **Interface language** | English |
| **Documentation language** | Spanish (academic, technical and user manuals) |
| **Release target** | `dist/MTKM-v1.0.0/` |

---

## 1. What the application does

MTKM centralises the technical knowledge that a VoIP / UCaaS / SIP-trunking support desk uses to
resolve incidents, and it standardises the procedures those incidents are resolved with.

Eight functional modules:

| # | Module | Purpose |
|---|---|---|
| 1 | **Dashboard** | Live database-driven KPIs, category and status distribution, recent activity, upcoming reviews, navigation to every module |
| 2 | **Documents** | Registration, classification, search, revision, logical archiving of technical documents and their versions |
| 3 | **Standard Operating Procedures** | Structured SOPs with symptoms, causes, prerequisites, tools, ordered troubleshooting steps, escalation criteria, device coverage, approval workflow |
| 4 | **Knowledge Base** | One search surface across documents and procedures: code, title, keywords, symptoms, causes, instructions, category, service, protocol, manufacturer, model |
| 5 | **Salesforce References** | Transactional, read-only CSV import of synthetic Salesforce cases, duplicate detection, timestamp-based updates, case-to-procedure association |
| 6 | **Version Control** | `Major.Minor` revisions, `Draft → Under Review → Approved → Archived` workflow, one current published version per document, immutable approved content |
| 7 | **Reports** | Native Access reports with preview, filter, PDF export and XLSX export through saved queries |
| 8 | **Settings and Catalogs** | Categories, technicians, devices, repository and export configuration, review period, application information |

### What it deliberately does **not** do

* It does not replace Salesforce. Salesforce remains the authoritative incident platform; MTKM
  imports a read-only CSV extract. No case assignment, closure, SLA management or write-back.
* It does not replace Microsoft 365 or SharePoint. It stores authorised **HTTPS links** to
  documents that live there.
* It implements no custom authentication. Access control is inherited from Windows (NTFS
  permissions, domain accounts, organisational policy).
* It stores no passwords, SIP credentials, customer records or corporate tokens.
* It performs no real-time synchronisation and no production deployment.

---

## 2. Building the application

### Prerequisites

| Requirement | Version | Notes |
|---|---|---|
| Windows | 10 or 11 | Desktop Access only; Access Services / SharePoint lists are not used |
| Microsoft Access | 2016 / 2019 / 2021 / Microsoft 365 Apps (desktop) | 32-bit or 64-bit; the VBA is `#If VBA7` guarded for both |
| Windows PowerShell | 5.1 or later | Ships with Windows |
| Git | 2.x | Not required on `PATH`; the scripts discover it |

### One command

```powershell
.\scripts\Build-AccessDatabase.ps1
```

Produces `build/MomentumTechnicalKnowledgeManager.accdb` — a self-contained Access application that
runs after the build without PowerShell. With `-TimestampedOutput` (or when the configuration sets
`TimestampedBuildDirectory = $true`) the database is written to a fresh sub-directory so an existing
user database is never overwritten.

Full instructions, including the two manual steps that Microsoft requires, are in
[`docs/technical/02-manual-de-instalacion.md`](docs/technical/02-manual-de-instalacion.md).

### Verify the environment first

```powershell
.\scripts\Test-Environment.ps1
```

Exit codes: `0` everything available; `1` a mandatory tool is missing; `2` Access/ACE/COM is
missing, so the ACCDB cannot be generated on this machine (source-only delivery).

### Run the checks

```powershell
.\scripts\Test-Application.ps1
```

Produces `tests/results/tests.json` and `tests/results/TEST-RESULTS.md`.

### Verify the SQL without Microsoft Access

```powershell
.\scripts\Test-Preflight.ps1
```

Builds a SQLite database from the real schema, indexes, DAO relations, seed data and saved queries,
then executes all 67 QueryDefs against it. 94 checks; exit code `0` only when every one passes.

This is a pre-flight, not a substitute for `Build-All.ps1`. It proves that the DDL, the index
statements, the 17 relations, every seed row and all 67 saved queries are internally consistent and
actually execute — without the ACE engine. VBA, forms, reports and field validation rules still
need a machine with Access. See [`tests/preflight/README.md`](tests/preflight/README.md).

---

## 3. Repository layout

```
.
├── config/                  Build configuration and runtime settings templates
├── database/
│   ├── schema/              Canonical Access DDL (16 tables)
│   ├── indexes/             Unique and composite indexes
│   ├── relationships/       DAO relation definitions (declarative)
│   ├── queries/             Saved query definitions consumed by forms and reports
│   └── seeds/               Deterministic synthetic demonstration data
├── src/
│   ├── modules/             16 VBA standard modules (*.bas)
│   ├── forms/               Form definitions + form code-behind (*.vba)
│   └── reports/             Report definitions consumed by the report generator
├── scripts/                 PowerShell build, seed, test, export, install, release
│   └── lib/                 Shared build library
├── data/
│   ├── samples/             Salesforce CSV fixtures
│   └── documents/           Fictional demonstration documents
├── tests/                   database · validation · import · forms · reports
├── docs/
│   ├── academic/            Spanish academic documentation
│   ├── technical/           Spanish technical, installation, maintenance manuals
│   ├── user/                Spanish user manual
│   └── diagrams/            Mermaid sources for architecture, ER, use cases, workflows
├── screenshots/             Runtime screenshots (see the note below)
├── build/                   Generated ACCDB and build report (ignored by Git)
└── dist/                    Release packages (ignored by Git)
```

---

## 4. Documentation map

| Document | Language | Path |
|---|---|---|
| Objetivos, diagnóstico, requerimientos, reglas de negocio, casos de uso | ES | `docs/academic/` |
| Estudio de factibilidad | ES | `docs/academic/06-estudio-factibilidad.md` |
| Arquitectura, modelo E-R, diccionario de datos | ES | `docs/technical/01-manual-tecnico.md`, `docs/technical/04-diccionario-datos.md` |
| Matriz de trazabilidad | ES | `docs/academic/10-matriz-trazabilidad.md` |
| Manual de instalación | ES | `docs/technical/02-manual-de-instalacion.md` |
| Manual de mantenimiento | ES | `docs/technical/03-manual-mantenimiento.md` |
| Manual de usuario | ES | `docs/user/01-manual-usuario.md` |
| Plan de pruebas y resultados reales | ES | `docs/technical/05-plan-pruebas.md`, `tests/results/TEST-RESULTS.md` |
| Architecture decisions | EN | `ARCHITECTURE.md` |
| Build/test status and history | EN | `PROGRESS.md`, `CHANGELOG.md` |

---

## 5. Environment status of this delivery

Environment verification (`scripts/Test-Environment.ps1`) was executed on the delivery machine:

| Capability | Result |
|---|---|
| Windows 10 (10.0.19045), 64-bit | PASS |
| Windows PowerShell 5.1.19041 | PASS |
| Git 2.46.0 (`C:\Program Files\Git\cmd\git.exe`, not on `PATH`) | PASS (discovered by the scripts) |
| Microsoft Access installation | **NOT PRESENT** |
| `Access.Application` COM automation | **NOT REGISTERED** (`REGDB_E_CLASSNOTREG`) |
| ACE / DAO / ACCDB creation | **BLOCKED** (follows from the two rows above) |
| VBA project access, form/report generation | **BLOCKED** |

Consequences, stated plainly:

* Every SQL, VBA, form, report, seed, fixture, script and documentation artefact in this repository
  is complete and under version control.
* The ACCDB **was not generated** on this machine, and no claim is made that it was.
* VBA **was not compiled** here, and no claim is made that it compiles.
* Screenshots of the running application **do not exist**, because the application never ran here.
* Static verification that *is* real and reproducible on any machine (PowerShell script parsing,
  schema/specification consistency, CSV contract conformance, source completeness guards) is
  executed by `scripts/Test-Application.ps1` and recorded in `tests/results/`.
* The SQL is **not** merely static-checked: `scripts/Test-Preflight.ps1` executes the real DDL,
  indexes, relations, seeds and all 67 saved queries against SQLite, and passes 94 checks. That
  covers the database layer end to end without Access; the VBA, form and report layers remain
  unverified until `Build-All.ps1` runs on a machine with the ACE engine.

Everything above is reported again, per test, in `tests/results/TEST-RESULTS.md` with the status
`BLOCKED` and the exact reason.

---

## 6. Security and privacy posture

* **No credentials.** The ACCDB is generated without a database password for the prototype.
  Access control is delegated to Windows.
* **No secrets in the repository.** `.gitignore` excludes environment files, keys, logs and
  generated databases.
* **Path confinement.** Local document paths must resolve inside the configured repository;
  `..` traversal and absolute paths outside the root are rejected by `modFileManagement`.
* **Extension allow-list.** Only `.pdf`, `.docx`, `.xlsx`, `.txt` may be opened.
* **Link allow-list.** External links must be `https://` on an approved SharePoint/OneDrive host.
* **Parameterised SQL.** All runtime queries use DAO parameters.
* **Honest audit claims.** `tblAuditLog` records application-level actions. It is **not
  tamper-proof**, it is **not** an immutable ledger, and it implies **no** compliance
  certification.

---

## 7. Licence and academic use

Coursework deliverable. No open-source licence is asserted over the institutional or third-party
names referenced in the documentation; those names belong to their respective owners.

---

## 8. Resumen en español

**MTKM** es un sistema de escritorio para Windows, desarrollado en **Microsoft Access con VBA, DAO y
SQL de Access**, que centraliza la documentación técnica y estandariza los procedimientos operativos
del área de soporte técnico de una empresa de telecomunicaciones (VoIP, UCaaS, PBX hospedado,
troncal SIP, redes gestionadas y SD-WAN).

El sistema se organiza en ocho módulos: panel de control, gestión documental, procedimientos
operativos estandarizados, base de conocimientos, referencias de casos de Salesforce (importación
CSV de solo lectura), control de versiones, informes y configuración de catálogos.

Complementa —no sustituye— a Salesforce y a Microsoft 365. La autenticación se delega en Windows y
no se almacena ninguna credencial. Todos los datos de demostración son **sintéticos** y se
identifican como ejemplos académicos ficticios.

La documentación académica, técnica y de usuario está redactada en español en `docs/`.
La compilación se realiza con:

```powershell
.\scripts\Build-AccessDatabase.ps1
```

y el resultado esperado es `build/MomentumTechnicalKnowledgeManager.accdb`.

> **Estado de esta entrega:** el equipo donde se preparó esta entrega **no tiene Microsoft Access
> instalado**, por lo que el archivo ACCDB no pudo generarse ni el código VBA compilarse aquí. Todo
> el código fuente, el esquema, los datos sintéticos, los scripts y la documentación están
> completos y versionados; las pruebas que requieren Access figuran como **BLOCKED** con su causa
> exacta en `tests/results/TEST-RESULTS.md`.
