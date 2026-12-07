$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$git = 'C:\Program Files\Git\cmd\git.exe'

Write-Host '=== status before'
& $git -C $root status --short

& $git -C $root add -A
if ($LASTEXITCODE -ne 0) { throw 'git add failed' }

$message = @'
feat(build): complete vertical slice - build scripts, core VBA, frmDashboard

Adds the build system that assembles the application from versioned source and
the core VBA that the dashboard runs on. Microsoft Access is not installed on
this machine, so the stages that require it have not been executed here; they
fail with actionable messages rather than producing partial artefacts.

Build scripts
  Build-Database.ps1      16 tables + indexes into a timestamped build directory
  Build-Relationships.ps1 16 DAO relations, side inversion done in one place
  Build-Queries.ps1        installs all 67 QueryDefs from the manifest
  Seed-Database.ps1       loads the synthetic data, offsets resolved to dates
  Build-Modules.ps1       imports the .bas sources, then compiles
  Build-Forms.ps1         creates frmDashboard and attaches its code-behind
  Build-All.ps1           orchestrates the stages in dependency order
  Test-Application.ps1    opens the built ACCDB and checks it actually works

Core VBA
  modDataAccess     binds saved-QueryDef parameters; no SQL assembled from input
  modAudit          append-only trail, never aborts the operation being logged
  modBusinessRules  BR-01, BR-10, BR-13, BR-14, BR-15, BR-16, BR-18 enforced
  modDashboard      nine indicators from one query

Verification
  Test-ScriptSyntax.ps1  18 of 18 scripts parse, 0 errors
  Test-SeedData.ps1      43 of 43 seed checks pass
  Test-QueryCatalog.ps1  67 declared, 61 markers, no drift
'@

& $git -C $root commit -m $message
if ($LASTEXITCODE -ne 0) { throw 'git commit failed' }

Write-Host ''
Write-Host '=== log'
& $git -C $root log --oneline -5

Write-Host ''
Write-Host '=== status after'
& $git -C $root status --short
