$ErrorActionPreference = 'Stop'
$git = 'C:\Program Files\Git\cmd\git.exe'
$repo = Split-Path -Parent $PSScriptRoot

Write-Host '--- git add ---'
& $git -C $repo add -A

Write-Host '--- git status ---'
& $git -C $repo status --short

Write-Host '--- git commit ---'
& $git -C $repo commit -m "feat(seed): complete synthetic seed data with static validator" -m "Adds the remaining seed artefacts and the validator that guards them.

  database/seeds/030-procedures.psd1  20 SOPs, 130 ordered steps, device coverage
  database/seeds/040-cases.psd1       30 fictional Salesforce references, 40 links
  tests/validation/Test-SeedData.ps1  43 static checks, passes 43/43

Fixes a real BR-10 violation the validator caught: DOC-ESC-004, DOC-SIP-005
and DOC-NET-006 each had two versions flagged as the current publication.

The validator reads every seed file with Import-PowerShellDataFile and checks
volumes, uniqueness, foreign keys, status vocabularies, storage rules, step
numbering, Salesforce identifier shape and seed labelling. It needs no Access
installation, so seed regressions are caught on any machine."

Write-Host '--- git log ---'
& $git -C $repo log --oneline -4
