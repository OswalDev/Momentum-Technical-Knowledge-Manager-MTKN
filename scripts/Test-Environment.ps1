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

    The script never modifies Office security settings. It also distinguishes two
    capabilities that are easy to conflate: the Access automation object model,
    which authors forms, reports and VBA modules, and the ACE database engine,
    which creates and queries the ACCDB. A machine running the Access Runtime has
    the second and not the first, and can therefore build the entire data layer
    even though it cannot build the screens.

.PARAMETER OutputPath
    Optional path of the JSON report. Defaults to build/environment-report.json.

.PARAMETER Quiet
    Suppress the console table and only write the JSON report.

.EXAMPLE
    .\scripts\Test-Environment.ps1

.NOTES
    Exit codes:
      0 - Access automation and the ACE engine are both available. Every build
          stage can run here (profile FullAccess).
      1 - Mandatory capability missing (Git, PowerShell or filesystem). Nothing
          can be built.
      2 - No database engine (ACE / DAO). Not even the ACCDB can be produced, so
          the delivery is source-only.
      3 - The ACE engine is available but the Access automation object model is
          not, as on a machine running the Access Runtime. The data layer can be
          built and verified with Build-All.ps1 (profile DataOnly); forms,
          reports and VBA modules cannot.

    Exit code 3 is not a failure. It states precisely that this machine can
    produce everything except the design-time objects.
#>
[CmdletBinding()]
param(
    [string]$OutputPath,
    [switch]$Quiet
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# The shared library supplies tool discovery. Git is not required on PATH - the
# environment verification of this project found it installed at
# C:\Program Files\Git\cmd\git.exe but unresolvable from the shell, and a probe
# that only asks PATH therefore reports a missing tool that is in fact present.
. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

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
$gitExe = Find-MtkmGit

if ([string]::IsNullOrWhiteSpace($gitExe)) {
    Add-Result -Area 'Git' -Check 'GitAvailable' -Status 'FAIL' `
        -Detail 'git.exe not found on PATH or in any known installation root'
} else {
    try {
        $gitVersion = (& $gitExe --version 2>&1 | Out-String).Trim()
        Add-Result -Area 'Git' -Check 'GitAvailable' -Status 'PASS' `
            -Detail ("{0} ({1})" -f $gitVersion, $gitExe)

        Push-Location $script:RepoRoot
        try {
            $insideRepo = (& $gitExe rev-parse --is-inside-work-tree 2>&1 | Out-String).Trim()
            if ($LASTEXITCODE -eq 0 -and $insideRepo -eq 'true') {
                $branch = (& $gitExe rev-parse --abbrev-ref HEAD 2>&1 | Out-String).Trim()
                Add-Result -Area 'Git' -Check 'Repository' -Status 'PASS' -Detail ("Branch: {0}" -f $branch)

                $userName = (& $gitExe config user.name 2>&1 | Out-String).Trim()
                $userMail = (& $gitExe config user.email 2>&1 | Out-String).Trim()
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
    } catch {
        Add-Result -Area 'Git' -Check 'GitAvailable' -Status 'FAIL' -Detail $_.Exception.Message
    }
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
# The pipelines below are wrapped in @() on purpose: without it PowerShell
# unrolls a single surviving candidate into a scalar, and [0] then indexes the
# first character of the path instead of the first element.
$exeCandidates = @(@(
    (Join-Path $env:ProgramFiles 'Microsoft Office\root\Office16\MSACCESS.EXE'),
    (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Office\root\Office16\MSACCESS.EXE')
) | Where-Object { $_ -and (Test-Path -LiteralPath $_) })

if ($exeCandidates.Count -eq 0) {
    $officeRoot = Join-Path $env:ProgramFiles 'Microsoft Office'
    if (Test-Path -LiteralPath $officeRoot) {
        $exeCandidates = @(Get-ChildItem -LiteralPath $officeRoot -Filter 'MSACCESS.EXE' -Recurse -ErrorAction SilentlyContinue |
            Select-Object -First 3 -ExpandProperty FullName)
    }
}
if ($exeCandidates.Count -gt 0) {
    $msAccessExe = [string]$exeCandidates[0]
    $exeInfo = Get-Item -LiteralPath $msAccessExe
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

        # CreateForm() hands back a form that Access has already named - "Form1" on
        # a fresh database - and that is the name DoCmd.Save needs. An earlier
        # version of this check passed 'frmEnvProbe' to Save before any object
        # carried that name, so Access answered "The object 'frmEnvProbe' isn't
        # open" and the probe reported a missing capability that was in fact
        # present. It also passed 0 as the object type; acForm is 2. The check now
        # does what Build-Forms.ps1 does: create, save, confirm the object appears
        # in the project, then remove it so the sandbox is left clean.
        try {
            $form = $script:accessApp.CreateForm()
            $form.Caption = 'MTKM Environment Probe'
            $formName = [string]$form.Name
            $script:accessApp.DoCmd.Save(2, $formName)          # acForm = 2

            $formSaved = $false
            try {
                $null = $script:accessApp.CurrentProject.AllForms($formName).Name
                $formSaved = $true
            } catch {
                $formSaved = $false
            }

            $script:accessApp.DoCmd.Close(2, $formName, 2)      # acForm, acSaveNo
            $script:accessApp.DoCmd.DeleteObject(2, $formName)

            if (-not $formSaved) { throw ('the saved form did not appear in AllForms: ' + $formName) }
            Add-Result -Area 'VBA' -Check 'CreateForm' -Status 'PASS' -Detail ($formName + ' created, saved, verified and deleted')
        } catch {
            Add-Result -Area 'VBA' -Check 'CreateForm' -Status 'FAIL' -Detail $_.Exception.Message
        }

        try {
            $report = $script:accessApp.CreateReport()
            $report.Caption = 'MTKM Environment Probe'
            $reportName = [string]$report.Name
            $script:accessApp.DoCmd.Save(3, $reportName)         # acReport = 3

            $reportSaved = $false
            try {
                $null = $script:accessApp.CurrentProject.AllReports($reportName).Name
                $reportSaved = $true
            } catch {
                $reportSaved = $false
            }

            $script:accessApp.DoCmd.Close(3, $reportName, 2)
            $script:accessApp.DoCmd.DeleteObject(3, $reportName)

            if (-not $reportSaved) { throw ('the saved report did not appear in AllReports: ' + $reportName) }
            Add-Result -Area 'VBA' -Check 'CreateReport' -Status 'PASS' -Detail ($reportName + ' created, saved, verified and deleted')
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
} else {
    # -----------------------------------------------------------------------
    # No Access automation. Probe the database engine directly instead.
    #
    # The original version of this script tested ACE only inside the
    # Access.Application branch, so on a machine running the Access Runtime it
    # reported "no database capability" and returned exit code 2. That was
    # wrong: the Runtime ships the ACE engine, DAO reaches it, and the whole
    # data layer - file, tables, indexes, relations, saved queries, data - can
    # be built and verified there. Only the design-time objects need Access.
    #
    # DAO is therefore probed on its own, and its verdict is recorded
    # separately from the automation verdict.
    # -----------------------------------------------------------------------
    $daoProgId = $null
    $daoEngine = $null
    foreach ($candidate in @('DAO.DBEngine.120', 'DAO.DBEngine.36', 'DAO.DBEngine')) {
        try {
            $daoEngine = New-Object -ComObject $candidate
            $daoProgId = $candidate
            break
        } catch {
            $daoEngine = $null
        }
    }

    if ($daoEngine) {
        Add-Result -Area 'ACE' -Check 'DaoEngine' -Status 'PASS' `
            -Detail ('{0} version {1}' -f $daoProgId, $daoEngine.Version)

        $sandboxDir = Join-Path $script:RepoRoot 'build\_envcheck'
        if (-not (Test-Path $sandboxDir)) { New-Item -ItemType Directory -Path $sandboxDir -Force | Out-Null }
        $sandboxDb = Join-Path $sandboxDir 'envcheck-dao.accdb'
        if (Test-Path $sandboxDb) { Remove-Item $sandboxDb -Force -ErrorAction SilentlyContinue }

        $sandboxDatabase = $null
        try {
            $sandboxDatabase = $daoEngine.CreateDatabase($sandboxDb, ';LANGID=0x0409;CP=1252;COUNTRY=0')
            Add-Result -Area 'ACE' -Check 'CreateAccdb' -Status 'PASS' -Detail $sandboxDb

            try {
                $tableDefinition = $sandboxDatabase.CreateTableDef('tblEnvCheck')
                $identifier = $tableDefinition.CreateField('EnvCheckID', 4)    # dbLong
                $identifier.Attributes = 17                                   # dbAutoIncrField + dbFixedField
                [void]$tableDefinition.Fields.Append($identifier)
                $note = $tableDefinition.CreateField('EnvCheckNote', 10, 120) # dbText
                [void]$tableDefinition.Fields.Append($note)
                [void]$sandboxDatabase.TableDefs.Append($tableDefinition)
                Add-Result -Area 'DAO' -Check 'CreateTableDef' -Status 'PASS' -Detail 'tblEnvCheck created through DAO'
            } catch {
                Add-Result -Area 'DAO' -Check 'CreateTableDef' -Status 'FAIL' -Detail $_.Exception.Message
            }

            try {
                $sandboxDatabase.Execute("INSERT INTO tblEnvCheck (EnvCheckNote) VALUES ('environment probe')", 128)
                $probeSet = $sandboxDatabase.OpenRecordset('SELECT COUNT(*) AS Cnt FROM tblEnvCheck', 4)
                try { $probeCount = $probeSet.Fields.Item(0).Value } finally { $probeSet.Close() }
                Add-Result -Area 'DAO' -Check 'ExecuteInsert' -Status 'PASS' -Detail ('Row count = {0}' -f $probeCount)
            } catch {
                Add-Result -Area 'DAO' -Check 'ExecuteInsert' -Status 'FAIL' -Detail $_.Exception.Message
            }

            try {
                $probeDef = $sandboxDatabase.CreateQueryDef('qryEnvCheck', 'SELECT Count(*) AS Cnt FROM tblEnvCheck')
                $probeSet = $probeDef.OpenRecordset(4)
                try { $null = $probeSet.Fields.Count } finally { $probeSet.Close() }
                $probeDef.Close()
                Add-Result -Area 'DAO' -Check 'CreateQueryDef' -Status 'PASS' -Detail 'qryEnvCheck created and opened'
            } catch {
                Add-Result -Area 'DAO' -Check 'CreateQueryDef' -Status 'FAIL' -Detail $_.Exception.Message
            }
        } catch {
            Add-Result -Area 'ACE' -Check 'CreateAccdb' -Status 'FAIL' -Detail $_.Exception.Message
        } finally {
            if ($sandboxDatabase) {
                try { $sandboxDatabase.Close() } catch { }
                try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($sandboxDatabase) } catch { }
            }
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($daoEngine) } catch { }
            [System.GC]::Collect()
            [System.GC]::WaitForPendingFinalizers()
        }

        # Design-time objects are the one thing the engine cannot author.
        Add-Result -Area 'VBA' -Check 'VbeAccess' -Status 'BLOCKED' `
            -Detail 'The Access Runtime does not expose the VBA object model'
        Add-Result -Area 'VBA' -Check 'CreateForm' -Status 'BLOCKED' `
            -Detail 'Form authoring requires the Microsoft Access automation object model'
        Add-Result -Area 'VBA' -Check 'CreateReport' -Status 'BLOCKED' `
            -Detail 'Report authoring requires the Microsoft Access automation object model'
    } else {
        Add-Result -Area 'ACE' -Check 'DaoEngine' -Status 'FAIL' `
            -Detail 'No DAO engine ProgID could be created (DAO.DBEngine.120 / .36 / DAO.DBEngine)'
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
$gitStatus = if ([string]::IsNullOrWhiteSpace($gitExe)) { 'FAIL' } else { 'PASS' }
$gitDetail = if ([string]::IsNullOrWhiteSpace($gitExe)) { 'git.exe not discovered' } else { $gitExe }
Add-Result -Area 'Tools' -Check 'git' -Status $gitStatus -Detail $gitDetail

$powershellCommand = Get-Command 'powershell' -ErrorAction SilentlyContinue
if ($powershellCommand) {
    Add-Result -Area 'Tools' -Check 'powershell' -Status 'PASS' -Detail $powershellCommand.Source
} else {
    Add-Result -Area 'Tools' -Check 'powershell' -Status 'FAIL' -Detail 'powershell not on PATH'
}

# ---------------------------------------------------------------------------
# 6. Summary
# ---------------------------------------------------------------------------
$failures = @($results | Where-Object { $_.Status -eq 'FAIL' })
$warnings = @($results | Where-Object { $_.Status -eq 'WARN' })
$blocked = @($results | Where-Object { $_.Status -eq 'BLOCKED' })

$criticalFailures = @($failures | Where-Object { $_.Area -in @('System', 'Git', 'Tools') })

# Only the database engine is a build blocker. A missing Access installation, a
# missing MSACCESS.EXE and an unavailable automation server all matter for the
# form, report and module stages, but the data layer is provable without them.
$engineFailures = @($failures | Where-Object { $_.Area -in @('ACE', 'DAO') })
$automationFailures = @($failures | Where-Object { $_.Area -in @('COM', 'VBA', 'OLEDB', 'Access') })

$exitCode = 0
if ($criticalFailures.Count -gt 0) {
    $exitCode = 1
} elseif ($engineFailures.Count -gt 0) {
    $exitCode = 2
} elseif ($automationFailures.Count -gt 0) {
    $exitCode = 3
}

$report = [pscustomobject]@{
    GeneratedAt        = (Get-Date).ToString('o')
    ComputerName       = $env:COMPUTERNAME
    RepositoryRoot     = $script:RepoRoot
    PowerShellVersion  = $PSVersionTable.PSVersion.ToString()
    AccessExecutable   = $msAccessExe
    ResultCount        = $results.Count
    FailureCount       = $failures.Count
    WarningCount       = $warnings.Count
    BlockedCount       = $blocked.Count
    BuildProfile       = $(if ($exitCode -eq 0) { 'FullAccess' } elseif ($exitCode -eq 3) { 'DataOnly' } else { 'None' })
    ExitCode           = $exitCode
    Checks             = $results
}

$dir = Split-Path -Parent $OutputPath
if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
$report | ConvertTo-Json -Depth 6 | Set-Content -Path $OutputPath -Encoding UTF8

if (-not $Quiet) {
    $results | Format-Table -AutoSize -Property Area, Check, Status, Detail | Out-String -Width 240 | Write-Host
    Write-Host ('Report written to {0}' -f $OutputPath)
    Write-Host ('Result: {0} failure(s), {1} warning(s), {2} blocked, exit code {3}' -f $failures.Count, $warnings.Count, $blocked.Count, $exitCode)
    switch ($exitCode) {
        0 { Write-Host 'Build profile: FullAccess - every build stage can run on this machine.' }
        1 { Write-Host 'Build profile: none - a mandatory tool (Git, PowerShell, filesystem) is missing.' }
        2 { Write-Host 'Build profile: none - no database engine, so no ACCDB can be generated here.' }
        3 { Write-Host 'Build profile: DataOnly - the data layer can be built and verified; forms, reports and VBA modules need full Microsoft Access.' }
    }
}

exit $exitCode
