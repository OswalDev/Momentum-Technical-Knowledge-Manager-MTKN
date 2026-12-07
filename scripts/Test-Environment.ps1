<#
.SYNOPSIS
    MTKM environment verification script.

.DESCRIPTION
    Verifies the toolchain required to build the Momentum Technical Knowledge Manager
    (MTKM) Microsoft Access application:
      - Operating system and PowerShell version
      - Git availability and repository state
      - Microsoft Access installation, version and bitness
      - Access.Application COM automation
      - DAO / ACE availability and ACCDB creation capability
      - VBA project access (module, form and report creation capability)

    The script never modifies Office security settings. When a capability is blocked
    by policy the script reports the finding and exits with code 2 so the caller can
    decide whether to continue in "source-only" mode.

.PARAMETER OutputPath
    Optional path of the JSON report. Defaults to build/environment-report.json.

.PARAMETER Quiet
    Suppress the console table and only write the JSON report.

.EXAMPLE
    .\scripts\Test-Environment.ps1

.NOTES
    Exit codes:
      0 - All mandatory capabilities available.
      1 - Mandatory capability missing (Git or PowerShell or filesystem).
      2 - Access / ACE / COM capability missing (source-only build required).
#>
[CmdletBinding()]
param(
    [string]$OutputPath,
    [switch]$Quiet
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:RepoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $script:RepoRoot 'build\environment-report.json'
}

$results = New-Object System.Collections.Generic.List[object]

function Add-Result {
    param(
        [Parameter(Mandatory)][string]$Area,
        [Parameter(Mandatory)][string]$Check,
        [Parameter(Mandatory)][string]$Status,
        [string]$Detail = ''
    )
    $results.Add([pscustomobject]@{
        Area   = $Area
        Check  = $Check
        Status = $Status
        Detail = $Detail
    })
}

# ---------------------------------------------------------------------------
# 1. Operating system and PowerShell
# ---------------------------------------------------------------------------
Add-Result -Area 'System' -Check 'OperatingSystem' -Status 'INFO' `
    -Detail ([string][System.Environment]::OSVersion.VersionString)

$isWindows = $true
if (Get-Variable -Name IsWindows -Scope Global -ErrorAction SilentlyContinue) {
    $isWindows = [bool](Get-Variable -Name IsWindows -Scope Global).Value
}
if ($isWindows) {
    Add-Result -Area 'System' -Check 'WindowsHost' -Status 'PASS' -Detail 'Windows detected'
} else {
    Add-Result -Area 'System' -Check 'WindowsHost' -Status 'FAIL' -Detail 'Not running on Windows'
}

Add-Result -Area 'System' -Check 'PowerShellVersion' -Status 'INFO' `
    -Detail ('{0} ({1}-bit)' -f $PSVersionTable.PSVersion.ToString(), $(if ([Environment]::Is64BitProcess) { 64 } else { 32 }))

Add-Result -Area 'System' -Check 'ProcessBitness' -Status 'PASS' `
    -Detail ('{0}-bit process on {1}-bit OS' -f $(if ([Environment]::Is64BitProcess) { 64 } else { 32 }), $(if ([Environment]::Is64BitOperatingSystem) { 64 } else { 32 }))

Add-Result -Area 'System' -Check 'WorkingDirectory' -Status 'INFO' -Detail (Get-Location).Path

# ---------------------------------------------------------------------------
# 2. Git
# ---------------------------------------------------------------------------
try {
    $gitVersion = (& git --version 2>&1 | Out-String).Trim()
    if ($LASTEXITCODE -eq 0 -and $gitVersion) {
        Add-Result -Area 'Git' -Check 'GitAvailable' -Status 'PASS' -Detail $gitVersion

        Push-Location $script:RepoRoot
        try {
            $insideRepo = (& git rev-parse --is-inside-work-tree 2>&1 | Out-String).Trim()
            if ($LASTEXITCODE -eq 0 -and $insideRepo -eq 'true') {
                $branch = (& git rev-parse --abbrev-ref HEAD 2>&1 | Out-String).Trim()
                Add-Result -Area 'Git' -Check 'Repository' -Status 'PASS' -Detail ("Branch: {0}" -f $branch)

                $userName = (& git config user.name 2>&1 | Out-String).Trim()
                $userMail = (& git config user.email 2>&1 | Out-String).Trim()
                if ($userName -and $userMail) {
                    Add-Result -Area 'Git' -Check 'Identity' -Status 'PASS' -Detail ("{0} <{1}>" -f $userName, $userMail)
                } else {
                    Add-Result -Area 'Git' -Check 'Identity' -Status 'FAIL' `
                        -Detail 'git user.name / user.email not configured - commits will be blocked'
                }
            } else {
                Add-Result -Area 'Git' -Check 'Repository' -Status 'FAIL' -Detail 'Not a Git working tree'
            }
        } finally {
            Pop-Location
        }
    } else {
        Add-Result -Area 'Git' -Check 'GitAvailable' -Status 'FAIL' -Detail 'git executable not found'
    }
} catch {
    Add-Result -Area 'Git' -Check 'GitAvailable' -Status 'FAIL' -Detail $_.Exception.Message
}

# ---------------------------------------------------------------------------
# 3. Microsoft Access installation (registry probing, no COM yet)
# ---------------------------------------------------------------------------
$accessInstallations = @()
$officeRoots = @(
    'HKLM:\SOFTWARE\Microsoft\Office',
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office'
)

foreach ($root in $officeRoots) {
    if (-not (Test-Path $root)) { continue }
    $versions = Get-ChildItem -Path $root -ErrorAction SilentlyContinue |
        Where-Object { $_.PSChildName -match '^\d{2}\.\d$' }
    foreach ($versionKey in $versions) {
        $accessKey = Join-Path $versionKey.PSPath 'Access\InstallRoot'
        if (Test-Path $accessKey) {
            $path = (Get-ItemProperty -Path $accessKey -ErrorAction SilentlyContinue).Path
            $progId = Join-Path $versionKey.PSPath 'Access\InstallRoot'
            $bitness = if ($root -like '*WOW6432Node*') { 32 } else { 64 }
            $accessInstallations += [pscustomobject]@{
                Version = $versionKey.PSChildName
                Path    = $path
                Bitness = $bitness
            }
        }
    }
}

# Click-to-run installations register the executable under Office root\ClickToRun
$c2r = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
if (Test-Path $c2r) {
    $cfg = Get-ItemProperty -Path $c2r -ErrorAction SilentlyContinue
    Add-Result -Area 'Access' -Check 'ClickToRun' -Status 'INFO' `
        -Detail ('ProductReleaseIds={0}; Platform={1}' -f $cfg.ProductReleaseIds, $cfg.Platform)
}

if ($accessInstallations.Count -gt 0) {
    foreach ($install in $accessInstallations) {
        Add-Result -Area 'Access' -Check 'InstallRoot' -Status 'PASS' `
            -Detail ('Office {0} - {1}-bit - {2}' -f $install.Version, $install.Bitness, $install.Path)
    }
} else {
    Add-Result -Area 'Access' -Check 'InstallRoot' -Status 'FAIL' `
        -Detail 'No Microsoft Access InstallRoot registry key found'
}

# Access executable discovery
$msAccessExe = $null
$exeCandidates = @(
    (Join-Path $env:ProgramFiles 'Microsoft Office\root\Office16\MSACCESS.EXE'),
    (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Office\root\Office16\MSACCESS.EXE')
) | Where-Object { $_ -and (Test-Path $_) }

if (-not $exeCandidates) {
    $exeCandidates = @(Get-ChildItem -Path (Join-Path $env:ProgramFiles 'Microsoft Office') -Filter 'MSACCESS.EXE' -Recurse -ErrorAction SilentlyContinue |
        Select-Object -First 3 -ExpandProperty FullName)
}
if ($exeCandidates) {
    $msAccessExe = $exeCandidates[0]
    $exeInfo = Get-Item $msAccessExe
    Add-Result -Area 'Access' -Check 'Executable' -Status 'PASS' `
        -Detail ('{0} (FileVersion {1})' -f $msAccessExe, $exeInfo.VersionInfo.FileVersion)
} else {
    Add-Result -Area 'Access' -Check 'Executable' -Status 'FAIL' -Detail 'MSACCESS.EXE not located'
}

# ---------------------------------------------------------------------------
# 4. Access.Application COM automation + DAO + ACCDB creation
# ---------------------------------------------------------------------------
$script:accessApp = $null
$comAvailable = $false

try {
    $script:accessApp = New-Object -ComObject 'Access.Application'
    Add-Result -Area 'COM' -Check 'AccessApplication' -Status 'PASS' `
        -Detail ('Access.Application created - Version {0}, Build {1}' -f $script:accessApp.Version, $script:accessApp.Build)
    $comAvailable = $true
} catch {
    Add-Result -Area 'COM' -Check 'AccessApplication' -Status 'FAIL' -Detail $_.Exception.Message
}

if ($comAvailable) {
    try {
        $script:accessApp.Visible = $false
    } catch {
        Add-Result -Area 'COM' -Check 'HideWindow' -Status 'WARN' -Detail $_.Exception.Message
    }

    # AutomationSecurity: read only, never modify
    try {
        $autoSec = $script:accessApp.AutomationSecurity
        Add-Result -Area 'COM' -Check 'AutomationSecurity' -Status 'INFO' -Detail ([string]$autoSec)
    } catch {
        Add-Result -Area 'COM' -Check 'AutomationSecurity' -Status 'INFO' -Detail 'Not readable via automation'
    }

    # Sandbox ACCDB creation
    $sandboxDir = Join-Path $script:RepoRoot 'build\_envcheck'
    if (-not (Test-Path $sandboxDir)) { New-Item -ItemType Directory -Path $sandboxDir -Force | Out-Null }
    $sandboxDb = Join-Path $sandboxDir 'envcheck.accdb'
    if (Test-Path $sandboxDb) { Remove-Item $sandboxDb -Force -ErrorAction SilentlyContinue }

    try {
        $script:accessApp.NewCurrentDatabase($sandboxDb)
        Add-Result -Area 'ACE' -Check 'CreateAccdb' -Status 'PASS' -Detail $sandboxDb
    } catch {
        Add-Result -Area 'ACE' -Check 'CreateAccdb' -Status 'FAIL' -Detail $_.Exception.Message
    }

    if (Test-Path $sandboxDb) {
        try {
            $db = $script:accessApp.CurrentDb()
            Add-Result -Area 'ACE' -Check 'CurrentDb' -Status 'PASS' -Detail 'DAO Database object acquired'

            # DAO version / engine information
            try {
                $ws = $script:accessApp.DBEngine
                Add-Result -Area 'ACE' -Check 'DBEngine' -Status 'PASS' -Detail ('Version {0}' -f $ws.Version)
            } catch {
                Add-Result -Area 'ACE' -Check 'DBEngine' -Status 'WARN' -Detail $_.Exception.Message
            }

            # Table creation through DAO
            try {
                $tdef = $db.CreateTableDef('tblEnvCheck')
                $fld = $tdef.CreateField('EnvCheckID', 4)   # dbLong
                $fld.Attributes = 17                        # dbAutoIncrField + dbFixedField
                [void]$tdef.Fields.Append($fld)
                $fldText = $tdef.CreateField('EnvCheckNote', 10, 120)  # dbText
                [void]$tdef.Fields.Append($fldText)
                [void]$db.TableDefs.Append($tdef)
                Add-Result -Area 'DAO' -Check 'CreateTableDef' -Status 'PASS' -Detail 'tblEnvCheck created'
            } catch {
                Add-Result -Area 'DAO' -Check 'CreateTableDef' -Status 'FAIL' -Detail $_.Exception.Message
            }

            # SQL execution
            try {
                $db.Execute('INSERT INTO tblEnvCheck (EnvCheckNote) VALUES (''environment probe'')', 128)
                $rs = $db.OpenRecordset('SELECT COUNT(*) AS Cnt FROM tblEnvCheck', 4)
                $count = $rs.Fields.Item(0).Value
                $rs.Close()
                Add-Result -Area 'DAO' -Check 'ExecuteInsert' -Status 'PASS' -Detail ('Row count = {0}' -f $count)
            } catch {
                Add-Result -Area 'DAO' -Check 'ExecuteInsert' -Status 'FAIL' -Detail $_.Exception.Message
            }
        } catch {
            Add-Result -Area 'ACE' -Check 'CurrentDb' -Status 'FAIL' -Detail $_.Exception.Message
        }

        # VBA project access: module / form / report creation capability
        try {
            $vbe = $script:accessApp.VBE
            $vbp = $vbe.ActiveVBProject
            Add-Result -Area 'VBA' -Check 'VbeAccess' -Status 'PASS' -Detail ('VBProject: {0}' -f $vbp.Name)
        } catch {
            Add-Result -Area 'VBA' -Check 'VbeAccess' -Status 'FAIL' `
                -Detail ('Trust access to the VBA project object model is disabled: {0}' -f $_.Exception.Message)
        }

        try {
            $form = $script:accessApp.CreateForm()
            $form.Caption = 'MTKM Environment Probe'
            $script:accessApp.DoCmd.Save(0, 'frmEnvProbe')
            $script:accessApp.DoCmd.Close(2, 'frmEnvProbe', 2)   # acForm, acSaveNo
            Add-Result -Area 'VBA' -Check 'CreateForm' -Status 'PASS' -Detail 'frmEnvProbe created and closed'
        } catch {
            Add-Result -Area 'VBA' -Check 'CreateForm' -Status 'FAIL' -Detail $_.Exception.Message
        }

        try {
            $report = $script:accessApp.CreateReport()
            $report.Caption = 'MTKM Environment Probe'
            $script:accessApp.DoCmd.Save(3, 'rptEnvProbe')   # acReport = 3
            $script:accessApp.DoCmd.Close(3, 'rptEnvProbe', 2)
            Add-Result -Area 'VBA' -Check 'CreateReport' -Status 'PASS' -Detail 'rptEnvProbe created and closed'
        } catch {
            Add-Result -Area 'VBA' -Check 'CreateReport' -Status 'FAIL' -Detail $_.Exception.Message
        }

        # ACE provider / OLEDB availability
        try {
            $providers = @()
            $enum = [System.Data.OleDb.OleDbEnumerator]::GetRootEnumerator()
            $dt = New-Object System.Data.DataTable
            $dt.Load($enum)
            $providers = $dt | Where-Object { $_.PSObject.Properties['SOURCES_NAME'] -and $_.SOURCES_NAME -like '*ACE*' } | Select-Object -ExpandProperty SOURCES_NAME
            if ($providers) {
                Add-Result -Area 'OLEDB' -Check 'AceProvider' -Status 'PASS' -Detail ($providers -join '; ')
            } else {
                Add-Result -Area 'OLEDB' -Check 'AceProvider' -Status 'WARN' -Detail 'No ACE OLE DB provider enumerated'
            }
        } catch {
            Add-Result -Area 'OLEDB' -Check 'AceProvider' -Status 'WARN' -Detail $_.Exception.Message
        }
    }

    # Cleanup sandbox
    try {
        if ($sandboxDb -and (Test-Path $sandboxDb)) {
            $script:accessApp.CloseCurrentDatabase()
        }
    } catch {
        # ignored - the report already records the outcome
    }
}

if ($script:accessApp) {
    try {
        if ($script:accessApp.Visible) { $script:accessApp.Visible = $false }
        $script:accessApp.Quit(2)  # acQuitSaveNone
    } catch {
        # ignored
    } finally {
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:accessApp) } catch { }
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
        $script:accessApp = $null
    }
}

# ---------------------------------------------------------------------------
# 5. Supporting tools used by the build system
# ---------------------------------------------------------------------------
foreach ($tool in @('git', 'powershell')) {
    $cmd = Get-Command $tool -ErrorAction SilentlyContinue
    if ($cmd) {
        Add-Result -Area 'Tools' -Check $tool -Status 'PASS' -Detail $cmd.Source
    } else {
        Add-Result -Area 'Tools' -Check $tool -Status 'FAIL' -Detail "$tool not on PATH"
    }
}

# ---------------------------------------------------------------------------
# 6. Summary
# ---------------------------------------------------------------------------
$failures = @($results | Where-Object { $_.Status -eq 'FAIL' })
$warnings = @($results | Where-Object { $_.Status -eq 'WARN' })
$criticalFailures = @($failures | Where-Object { $_.Area -in @('System', 'Git', 'Tools') })
$accessFailures = @($failures | Where-Object { $_.Area -in @('Access', 'COM', 'ACE', 'DAO', 'VBA', 'OLEDB') })

$exitCode = 0
if ($criticalFailures.Count -gt 0) { $exitCode = 1 }
elseif ($accessFailures.Count -gt 0) { $exitCode = 2 }

$report = [pscustomobject]@{
    GeneratedAt        = (Get-Date).ToString('o')
    ComputerName       = $env:COMPUTERNAME
    RepositoryRoot     = $script:RepoRoot
    PowerShellVersion  = $PSVersionTable.PSVersion.ToString()
    AccessExecutable   = $msAccessExe
    ResultCount        = $results.Count
    FailureCount       = $failures.Count
    WarningCount       = $warnings.Count
    ExitCode           = $exitCode
    Checks             = $results
}

$dir = Split-Path -Parent $OutputPath
if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
$report | ConvertTo-Json -Depth 6 | Set-Content -Path $OutputPath -Encoding UTF8

if (-not $Quiet) {
    $results | Format-Table -AutoSize -Property Area, Check, Status, Detail | Out-String -Width 240 | Write-Host
    Write-Host ('Report written to {0}' -f $OutputPath)
    Write-Host ('Result: {0} failure(s), {1} warning(s), exit code {2}' -f $failures.Count, $warnings.Count, $exitCode)
}

exit $exitCode
