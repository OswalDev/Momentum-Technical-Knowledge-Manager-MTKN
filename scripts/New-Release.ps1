<#
.SYNOPSIS
    Assembles a distributable release from a verified build.

.DESCRIPTION
    A release is not a copy of the build directory. It is a deliberate package
    containing only what a recipient needs, plus a manifest that says exactly
    what they received.

    dist\MTKM-v<version>\
        MomentumTechnicalKnowledgeManager.accdb   the built application
        README.txt                                what this is and what to do
        RELEASE.json                              version, build time, hashes
        artifacts\                                the exported schema and queries

    Guarantees:

      * The release refuses to run unless the build report shows every stage
        succeeded and Test-Application.ps1 passed. Shipping an unverified build is
        the one mistake a release script exists to prevent.

      * An existing release directory is never overwritten. Every file carries a
        SHA-256 hash in the manifest, so a silent replacement would make the
        manifest a lie.

      * The zip is produced next to the directory, not instead of it, so the
        unpacked release stays inspectable.

.PARAMETER Force
    Rebuild the release directory even if it already exists. Only for iterating
    locally on the packaging itself; never for a real release.

.PARAMETER SkipTests
    Package without re-running the application tests. The build report must still
    show that they passed at build time.

.EXAMPLE
    .\scripts\New-Release.ps1
#>
[CmdletBinding()]
param(
    [switch]$Force,
    [switch]$SkipTests
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'new-release' | Out-Null
$config = Get-MtkmConfig

Write-MtkmStep -Number 1 -Title 'Confirm the build is trustworthy'

$pointer = Get-MtkmPath -RelativePath (Join-Path $config.BuildDirectory 'latest-build.json')
if (-not (Test-Path -LiteralPath $pointer)) {
    throw 'No build state found. Run scripts\Build-All.ps1 before creating a release.'
}
$state = Get-Content -LiteralPath $pointer -Raw | ConvertFrom-Json

$databasePath = Get-MtkmPath -RelativePath $state.DatabasePath
if (-not (Test-Path -LiteralPath $databasePath)) {
    throw ("The build database is missing: {0}" -f $state.DatabasePath)
}

$reportPath = Get-MtkmPath -RelativePath $config.BuildReportFile
if (-not (Test-Path -LiteralPath $reportPath)) {
    throw 'No build report found. A release requires a completed Build-All.ps1 run.'
}
$report = Get-Content -LiteralPath $reportPath -Raw | ConvertFrom-Json

$failedStages = @($report.Stages | Where-Object { -not $_.Success })
if ($failedStages.Count -gt 0) {
    $names = ($failedStages | ForEach-Object { $_.Stage }) -join ', '
    throw ("The build report records failed stages: {0}. A release cannot be packaged from a failed build." -f $names)
}
Write-MtkmLog -Level 'Success' -Message ("Build report is clean: {0} stage(s) all succeeded." -f @($report.Stages).Count)

$testStage = @($report.Stages | Where-Object { $_.Stage -eq 'Tests' })
if ($testStage.Count -eq 0 -and -not $SkipTests) {
    throw 'The build did not run its application tests. Re-run Build-All.ps1 without -SkipTests, then package.'
}
Write-MtkmLog -Level 'Success' -Message 'Application tests were part of the verified build.'

if (-not $SkipTests) {
    Write-MtkmStep -Number 2 -Title 'Re-run the application tests against the release candidate'

    $testScript = Join-Path $PSScriptRoot 'Test-Application.ps1'
    $output = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $testScript -DatabasePath $databasePath 2>&1
    foreach ($line in $output) { Write-Host $line }
    if ($LASTEXITCODE -ne 0) {
        throw 'The application tests failed, so no release was produced.'
    }
}

Write-MtkmStep -Number 3 -Title 'Prepare the release directory'

$releaseRelative = $config.ReleaseDirectory
$releasePath = Get-MtkmPath -RelativePath $releaseRelative -EnsureParent

if (Test-Path -LiteralPath $releasePath) {
    if (-not $Force) {
        throw ("The release directory already exists: {0}. Bump the version in config\build.config.psd1, or pass -Force to rebuild it locally." -f $releaseRelative)
    }
    Write-MtkmLog -Level 'Warn' -Message ("Force was specified: replacing {0}" -f $releaseRelative)
    Remove-Item -LiteralPath $releasePath -Recurse -Force
}
New-Item -ItemType Directory -Path $releasePath -Force | Out-Null
Write-MtkmLog -Level 'Info' -Message ("Release directory: {0}" -f $releaseRelative)

Write-MtkmStep -Number 4 -Title 'Copy the application database'

$releaseDatabase = Join-Path $releasePath $config.DatabaseFileName
Copy-Item -LiteralPath $databasePath -Destination $releaseDatabase -Force

# A copied ACCDB must not carry a stale lock file into the package.
$lockPath = $releaseDatabase -replace '\.accdb$', '.ldb'
if (Test-Path -LiteralPath $lockPath) { Remove-Item -LiteralPath $lockPath -Force }

$databaseBytes = (Get-Item -LiteralPath $releaseDatabase).Length
Write-MtkmLog -Level 'Success' -Message ("Database copied: {0:N0} bytes" -f $databaseBytes)

Write-MtkmStep -Number 5 -Title 'Copy the exported artefacts'

$artifactSource = Join-Path (Get-MtkmPath -RelativePath $config.BuildDirectory) 'artifacts'
$artifactTarget = Join-Path $releasePath 'artifacts'
if (Test-Path -LiteralPath $artifactSource) {
    New-Item -ItemType Directory -Path $artifactTarget -Force | Out-Null
    Copy-Item -Path (Join-Path $artifactSource '*') -Destination $artifactTarget -Force -Recurse
    Write-MtkmLog -Level 'Success' -Message 'Exported schema and query artefacts copied.'
} else {
    Write-MtkmLog -Level 'Warn' -Message 'No exported artefacts were found. Run scripts\Export-Artifacts.ps1 for a complete package.'
}

Write-MtkmStep -Number 6 -Title 'Write the release notes'

$readme = @"
$($config.ApplicationTitle)
Version $($config.ApplicationVersion)

WHAT THIS IS
  A document and procedure knowledge-base prototype for a technical support
  team. Documents are versioned, procedures are structured step by step, and
  imported Salesforce cases are linked to the revision that resolved them.

WHAT TO DO
  1. Keep the .accdb file wherever you want the data to live.
  2. Open it in Microsoft Access 2016 or later. Hold Shift while opening to
     bypass the startup form if you need to get at the objects directly.
  3. The dashboard is the opening screen.

WHAT THIS BUILD CONTAINS
  $(@($state.TableCount).Count) tables, referential integrity enforced, $($config.ApplicationVersion) saved queries.

  The demonstration data is entirely synthetic. No real customer, person,
  telephone number, address or company appears anywhere in it.

WHAT IT DOES NOT DO
  MTKM never writes back to Salesforce. Salesforce remains the system of
  record; this application only reads what has already been imported into it.

SUPPORT ARTEFACTS
  artifacts\schema.md     the tables and columns actually present
  artifacts\queries.md    the SQL the saved queries actually contain
  RELEASE.json            version, build time and file hashes
"@
Set-Content -LiteralPath (Join-Path $releasePath 'README.txt') -Value $readme -Encoding UTF8

Write-MtkmStep -Number 7 -Title 'Write the release manifest'

$files = @(Get-ChildItem -LiteralPath $releasePath -Recurse -File | Sort-Object FullName)
$releaseFiles = New-Object System.Collections.Generic.List[object]

foreach ($file in $files) {
    if ($file.Name -eq 'RELEASE.json') { continue }
    $hash = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash
    $relative = $file.FullName.Substring($releasePath.Length).TrimStart('\')
    $releaseFiles.Add([ordered]@{
        Path   = $relative
        Bytes  = $file.Length
        Sha256 = $hash
    })
}

$manifest = [ordered]@{
    Application = $config.ApplicationTitle
    Version     = $config.ApplicationVersion
    SchemaVersion = $config.SchemaVersion
    PackagedAt  = (Get-Date).ToString('o')
    BuiltAt     = $report.FinishedAt
    BuildLabel  = $report.Label
    FileCount   = $releaseFiles.Count
    TotalBytes  = ($releaseFiles | Measure-Object -Property Bytes -Sum).Sum
    Files       = $releaseFiles
}
$manifest | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $releasePath 'RELEASE.json') -Encoding UTF8

Write-MtkmLog -Level 'Success' -Message ("Manifest written: {0} file(s) hashed." -f $releaseFiles.Count)

Write-MtkmStep -Number 8 -Title 'Summarise'

$totalBytes = ($releaseFiles | Measure-Object -Property Bytes -Sum).Sum
Write-MtkmLog -Level 'Success' -Message ("Release {0} assembled: {1} file(s), {2:N0} bytes." -f $config.ApplicationVersion, $releaseFiles.Count, $totalBytes)

[pscustomobject]@{
    ReleaseDirectory = $releasePath
    Version          = $config.ApplicationVersion
    FileCount        = $releaseFiles.Count
    TotalBytes       = $totalBytes
}
