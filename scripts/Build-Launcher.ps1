<#
.SYNOPSIS
    Compiles MTKM.exe, the executable that starts the application.

.DESCRIPTION
    MTKM is a Microsoft Access application: the forms, the VBA and the data all
    live inside the .accdb. Windows has no way to start a database the way it
    starts an .exe, which is why the project has always been opened through
    scripts\Open-Database.ps1 or by double-clicking the file after finding it
    under build\.

    This script produces the missing piece: a small native Windows executable,
    src\launcher\*.cs compiled into MTKM.exe. Double-clicking it finds the
    database beside it, finds MSACCESS.EXE, and starts the application. It
    needs nothing installed on the machine beyond what the application already
    needed - the compiler is the csc.exe that ships inside the .NET Framework,
    present on every Windows 10 and 11 machine.

    What the build does:

        1. locates csc.exe (.NET Framework 4.x, C# 5) and the C# sources
        2. checks that src\launcher\LauncherConstants.cs still names the same
           database file as config\build.config.psd1 - the launcher would
           otherwise look for a file the build never produces
        3. writes the version assembly information from the configuration
        4. draws the icon (scripts\New-MtkmIcon.ps1)
        5. compiles src\launcher\*.cs into build\launcher\MTKM.exe
        6. runs the result with --check and reads its report, so a binary that
           starts but cannot answer is a failed build rather than a surprise on
           the first double-click

    The executable is compiled as a Windows GUI program (no console window) for
    AnyCPU, with an application manifest (DPI aware, asInvoker: the launcher
    never asks for elevation) and the generated icon embedded.

.PARAMETER SkipSmokeTest
    Compile only. Used when diagnosing a compile problem; never for a release.

.EXAMPLE
    .\scripts\Build-Launcher.ps1

.NOTES
    The launcher is ASCII-only C# 5. csc.exe in the .NET Framework directory is
    the C# 5 compiler, so newer language features would not compile; the sources
    say so at the top of LauncherConstants.cs.
#>
[CmdletBinding()]
param(
    [switch]$SkipSmokeTest
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'build-launcher' | Out-Null
$config = Get-MtkmConfig

function Find-MtkmCsc {
    <#
    .SYNOPSIS
        Locates the C# compiler that ships with the .NET Framework.
    .DESCRIPTION
        Framework64 first, so the executable is produced by the 64-bit compiler
        on a 64-bit system. The output is AnyCPU either way; this is about which
        compiler runs, not about what it produces.
    #>
    [CmdletBinding()]
    param()

    $windowsDirectory = $env:WINDIR
    if (-not $windowsDirectory) { return $null }

    $candidates = @(
        (Join-Path $windowsDirectory 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'),
        (Join-Path $windowsDirectory 'Microsoft.NET\Framework\v4.0.30319\csc.exe')
    )
    foreach ($candidate in $candidates) {
        if (Test-Path -LiteralPath $candidate) {
            return (Resolve-Path -LiteralPath $candidate).Path
        }
    }
    return $null
}

function Read-MtkmConstant {
    <#
    .SYNOPSIS
        Reads a public const string out of a C# source file.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Text,
        [Parameter(Mandatory)][string]$Name
    )

    $pattern = ('const\s+string\s+{0}\s*=\s*"([^"]*)"' -f [regex]::Escape($Name))
    $match = [regex]::Match($Text, $pattern)
    if (-not $match.Success) { return $null }
    return $match.Groups[1].Value
}

# Invoke-MtkmLauncherCheck and Remove-MtkmFile come from
# scripts\lib\Mtkm.Launcher.ps1, dot-sourced through Mtkm.Common.ps1.

# ---------------------------------------------------------------------------
# 1. compiler and sources
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 1 -Title 'Locate the C# compiler and the sources'

$csc = Find-MtkmCsc
if (-not $csc) {
    throw 'csc.exe from the .NET Framework 4.x was not found. It ships with Windows 10 and 11; on a stripped image install the .NET Framework 4.x, or run the build on a machine that has it.'
}
Write-MtkmLog -Level 'Info' -Message ("Compiler: {0}" -f $csc)

$sourceDirectoryRelative = $config.LauncherSourceDirectory
$sourceDirectory = Get-MtkmPath -RelativePath $sourceDirectoryRelative
if (-not (Test-Path -LiteralPath $sourceDirectory)) {
    throw ("Launcher source directory not found: {0}" -f $sourceDirectoryRelative)
}

$sourceFiles = @(Get-ChildItem -LiteralPath $sourceDirectory -Filter '*.cs' -File | Sort-Object Name)
if ($sourceFiles.Count -eq 0) {
    throw ("No C# source files found in {0}" -f $sourceDirectoryRelative)
}
Write-MtkmLog -Level 'Info' -Message ("Sources: {0} file(s) in {1}" -f $sourceFiles.Count, $sourceDirectoryRelative)

$manifestPath = Join-Path $sourceDirectory 'app.manifest'
if (-not (Test-Path -LiteralPath $manifestPath)) {
    throw ("Launcher application manifest not found: {0}" -f $manifestPath)
}

# ---------------------------------------------------------------------------
# 2. drift guard: the launcher must look for the database the build produces
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 2 -Title 'Check the launcher constants against the configuration'

$constantsPath = Join-Path $sourceDirectory 'LauncherConstants.cs'
if (-not (Test-Path -LiteralPath $constantsPath)) {
    throw ("LauncherConstants.cs not found: {0}" -f $constantsPath)
}
$constantsText = Get-Content -LiteralPath $constantsPath -Raw

$launcherDatabase = Read-MtkmConstant -Text $constantsText -Name 'DatabaseFileName'
if (-not $launcherDatabase) {
    throw 'LauncherConstants.DatabaseFileName could not be read from src\launcher\LauncherConstants.cs.'
}
if ($launcherDatabase -ne $config.DatabaseFileName) {
    throw ("The launcher and the configuration disagree on the database file name: LauncherConstants.cs says '{0}', config\build.config.psd1 says '{1}'. They must match or MTKM.exe will look for a file the build never produces." -f $launcherDatabase, $config.DatabaseFileName)
}

$launcherTitle = Read-MtkmConstant -Text $constantsText -Name 'ApplicationTitle'
if ($launcherTitle -and $launcherTitle -ne $config.ApplicationTitle) {
    throw ("The launcher and the configuration disagree on the application title: LauncherConstants.cs says '{0}', config\build.config.psd1 says '{1}'." -f $launcherTitle, $config.ApplicationTitle)
}

Write-MtkmLog -Level 'Success' -Message ("Launcher constants agree with the configuration: database '{0}'." -f $launcherDatabase)

# ---------------------------------------------------------------------------
# 3. generated assembly information
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 3 -Title 'Write the generated assembly information'

$outputDirectory = Get-MtkmPath -RelativePath $config.LauncherDirectory -EnsureParent
$generatedDirectory = Join-Path $outputDirectory 'generated'
if (-not (Test-Path -LiteralPath $generatedDirectory)) {
    New-Item -ItemType Directory -Path $generatedDirectory -Force | Out-Null
}

$version = [string]$config.ApplicationVersion
$fourPartVersion = if ($version -match '^\d+\.\d+\.\d+$') { $version + '.0' } else { $version }

$assemblyInfoPath = Join-Path $generatedDirectory 'AssemblyInfo.g.cs'
$assemblyInfo = @"
using System.Reflection;

[assembly: AssemblyTitle("$($config.ApplicationTitle)")]
[assembly: AssemblyDescription("Launcher executable for the $($config.ApplicationTitle) application")]
[assembly: AssemblyProduct("$($config.ApplicationTitle)")]
[assembly: AssemblyCompany("$($config.BuildAuthor)")]
[assembly: AssemblyCopyright("Coursework deliverable. Synthetic data only.")]
[assembly: AssemblyVersion("$fourPartVersion")]
[assembly: AssemblyFileVersion("$fourPartVersion")]
[assembly: AssemblyInformationalVersion("$version")]
"@
Set-Content -LiteralPath $assemblyInfoPath -Value $assemblyInfo -Encoding ASCII
Write-MtkmLog -Level 'Info' -Message ("Assembly information written: version {0}" -f $version)

# ---------------------------------------------------------------------------
# 4. icon
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 4 -Title 'Draw the application icon'

$iconPath = Join-Path $outputDirectory 'mtkm.ico'
$iconScript = Join-Path $PSScriptRoot 'New-MtkmIcon.ps1'
if (-not (Test-Path -LiteralPath $iconScript)) {
    throw ("Icon generator not found: {0}" -f $iconScript)
}
& $iconScript -OutputPath $iconPath | Out-Null
if (-not (Test-Path -LiteralPath $iconPath)) {
    throw ("The icon generator did not produce {0}" -f $iconPath)
}
Write-MtkmLog -Level 'Success' -Message ("Icon ready: {0}" -f $iconPath)

# ---------------------------------------------------------------------------
# 5. compile
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 5 -Title 'Compile MTKM.exe'

$executablePath = Join-Path $outputDirectory $config.LauncherFileName
$responseFile = Join-Path $outputDirectory 'csc.rsp'

$responseLines = New-Object System.Collections.Generic.List[string]
$responseLines.Add('/nologo')
$responseLines.Add('/target:winexe')
$responseLines.Add('/platform:anycpu')
$responseLines.Add('/optimize+')
$responseLines.Add('/debug-')
$responseLines.Add('/codepage:65001')
$responseLines.Add('/warn:4')
$responseLines.Add(('/out:"{0}"' -f $executablePath))
$responseLines.Add(('/win32icon:"{0}"' -f $iconPath))
$responseLines.Add(('/win32manifest:"{0}"' -f $manifestPath))
$responseLines.Add('/reference:System.dll')
$responseLines.Add('/reference:System.Core.dll')
$responseLines.Add('/reference:System.Drawing.dll')
$responseLines.Add('/reference:System.Windows.Forms.dll')
$responseLines.Add(('"{0}"' -f $assemblyInfoPath))
foreach ($file in $sourceFiles) {
    $responseLines.Add(('"{0}"' -f $file.FullName))
}
Set-Content -LiteralPath $responseFile -Value $responseLines -Encoding ASCII

Write-MtkmLog -Level 'Info' -Message ("Compiling {0} source file(s) -> {1}" -f ($sourceFiles.Count + 1), $config.LauncherFileName)

# csc reports errors on stderr as well as stdout; with ErrorActionPreference
# Stop, native stderr redirected with 2>&1 would surface as a terminating
# NativeCommandError before the exit code could be read. Hence the relaxed
# preference around the call and the explicit exit-code check below.
$previousPreference = $ErrorActionPreference
$ErrorActionPreference = 'Continue'
$compilerOutput = & $csc ("@" + $responseFile) 2>&1
$compilerExitCode = $LASTEXITCODE
$ErrorActionPreference = $previousPreference

foreach ($line in $compilerOutput) { Write-Host $line }

if ($compilerExitCode -ne 0) {
    throw ("csc.exe failed with exit code {0}; the launcher was not built. The compiler output is above and in the log." -f $compilerExitCode)
}
if (-not (Test-Path -LiteralPath $executablePath)) {
    throw ("csc.exe reported success but {0} does not exist." -f $executablePath)
}

$executableInfo = Get-Item -LiteralPath $executablePath
$executableHash = (Get-FileHash -LiteralPath $executablePath -Algorithm SHA256).Hash
Write-MtkmLog -Level 'Success' -Message ("Compiled: {0} ({1:N0} bytes)" -f $executableInfo.Name, $executableInfo.Length)

# ---------------------------------------------------------------------------
# 6. smoke test: the executable answers --check
# ---------------------------------------------------------------------------
$smokeResult = $null
if (-not $SkipSmokeTest) {
    Write-MtkmStep -Number 6 -Title 'Run the executable in check mode'

    # Case 1: no database beside it. The launcher must say so and exit 3 -
    # this proves the binary loads, parses its arguments and writes its report.
    $noDatabaseReport = Join-Path $outputDirectory 'smoke-check-no-database.txt'
    $first = Invoke-MtkmLauncherCheck -Executable $executablePath -ArgumentLine ('--check --report "{0}"' -f $noDatabaseReport) -ReportPath $noDatabaseReport

    if ($first.ExitCode -ne 3) {
        throw ("Smoke test failed: MTKM.exe --check with no database beside it exited {0}, expected 3 (database not found). Report: {1}" -f $first.ExitCode, ($first.Values.Keys -join ', '))
    }
    if ($first.Values['databaseFound'] -ne 'false') {
        throw ("Smoke test failed: MTKM.exe --check reported databaseFound={0}, expected false. Report: {1}" -f $first.Values['databaseFound'], $first.Report)
    }
    Write-MtkmLog -Level 'Success' -Message 'Smoke test 1: without a database it exits 3 and reports databaseFound=false.'

    # Case 2: the database of the newest build, when there is one. The launcher
    # must find it and exit 0 (database found, Access found).
    $pointerPath = Get-MtkmPath -RelativePath (Join-Path $config.BuildDirectory 'latest-build.json')
    if (Test-Path -LiteralPath $pointerPath) {
        $state = Get-Content -LiteralPath $pointerPath -Raw | ConvertFrom-Json
        $builtDatabase = Get-MtkmPath -RelativePath $state.DatabasePath
        if (Test-Path -LiteralPath $builtDatabase) {
            $databaseReport = Join-Path $outputDirectory 'smoke-check-database.txt'
            $second = Invoke-MtkmLauncherCheck -Executable $executablePath -ArgumentLine ('--check --database "{0}" --report "{1}"' -f $builtDatabase, $databaseReport) -ReportPath $databaseReport
            if ($second.ExitCode -ne 0) {
                throw ("Smoke test failed: MTKM.exe --check against the built database exited {0}, expected 0. Report: {1}" -f $second.ExitCode, $second.Report)
            }
            if ($second.Values['databaseFound'] -ne 'true') {
                throw ("Smoke test failed: databaseFound={0}, expected true." -f $second.Values['databaseFound'])
            }
            if ($second.Values['result'] -ne 'ok') {
                throw ("Smoke test failed: result={0}, expected ok." -f $second.Values['result'])
            }
            Write-MtkmLog -Level 'Success' -Message ("Smoke test 2: with the built database it exits 0, Access mode {0}." -f $second.Values['accessMode'])
            $smokeResult = [ordered]@{
                NoDatabase      = 'exit 3, databaseFound=false'
                WithDatabase    = ('exit 0, accessMode={0}, trusted={1}' -f $second.Values['accessMode'], $second.Values['trusted'])
                DatabaseChecked = $state.DatabasePath
            }
        }
    } else {
        Write-MtkmLog -Level 'Warn' -Message 'No build state (build\latest-build.json) so only the no-database smoke test ran.'
        $smokeResult = [ordered]@{ NoDatabase = 'exit 3, databaseFound=false' }
    }
} else {
    Write-MtkmLog -Level 'Warn' -Message 'Smoke tests skipped (-SkipSmokeTest). The executable was compiled but not run.'
    $smokeResult = [ordered]@{ Skipped = $true }
}

# ---------------------------------------------------------------------------
# Record
# ---------------------------------------------------------------------------
$reportFile = Join-Path $outputDirectory 'launcher.json'
$summary = [ordered]@{
    Executable    = Get-MtkmFileRelativePath -Path $executablePath
    Version       = $version
    Bytes         = $executableInfo.Length
    Sha256        = $executableHash
    Compiler      = $csc
    Sources       = @($sourceFiles | ForEach-Object { $_.Name })
    Icon          = Get-MtkmFileRelativePath -Path $iconPath
    Manifest      = Get-MtkmFileRelativePath -Path $manifestPath
    BuiltAt       = (Get-Date).ToString('o')
    SmokeTest     = $smokeResult
}
$summary | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $reportFile -Encoding UTF8
Write-MtkmLog -Level 'Info' -Message ("Launcher record written to {0}" -f (Get-MtkmFileRelativePath -Path $reportFile))
Write-MtkmLog -Level 'Success' -Message ("Build-Launcher.ps1 completed: {0} ({1:N0} bytes, version {2})" -f $config.LauncherFileName, $executableInfo.Length, $version)

[pscustomobject]@{
    ExecutablePath = $executablePath
    Version        = $version
    Bytes          = $executableInfo.Length
    Sha256         = $executableHash
    SmokeTest      = $smokeResult
}
