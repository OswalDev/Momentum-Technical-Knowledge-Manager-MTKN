<#
.SYNOPSIS
    Shared support library for the MTKM build system.

.DESCRIPTION
    Provides the primitives used by every script in scripts/:

      * Repository path resolution (never relies on the current directory).
      * Tool discovery: Git and Microsoft Access are located on disk even when
        they are absent from PATH (the situation found during environment
        verification of this project).
      * Consistent console/file logging with severity levels.
      * SQL script tokenising that respects Access SQL literals and comments.
      * Access COM session management with deterministic release.
      * Native colour palette and geometry constants used by the form and
        report generators, derived from the MTKM design specification.

    Every function is pure or explicitly scoped; no script should modify the
    user's registry, PATH, or Office security settings.

.NOTES
    Dot-source this file:

        . "$PSScriptRoot\lib\Mtkm.Common.ps1"

    The library targets Windows PowerShell 5.1 (shipped with Windows 10/11) and
    is also compatible with PowerShell 7.
#>

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# ============================================================================
# Repository geometry
# ============================================================================

# $PSScriptRoot of this file is <repo>/scripts/lib, so the repository root is
# two levels up. Compute it once and expose it as a script-scoped constant.
$script:MtkmLibDirectory = $PSScriptRoot
$script:MtkmScriptsDirectory = Split-Path -Parent $PSScriptRoot
$script:MtkmRepoRoot = Split-Path -Parent $script:MtkmScriptsDirectory

function Get-MtkmRepoRoot {
    <#
    .SYNOPSIS
        Returns the absolute path of the repository root.
    #>
    [CmdletBinding()]
    param()
    return $script:MtkmRepoRoot
}

function Get-MtkmPath {
    <#
    .SYNOPSIS
        Resolves a repository-relative path to an absolute path and creates the
        parent directory when requested.

    .PARAMETER RelativePath
        Path expressed relative to the repository root, using backslashes.

    .PARAMETER EnsureParent
        When set, the parent directory of the resolved path is created if it
        does not exist.

    .EXAMPLE
        Get-MtkmPath -RelativePath 'build\MomentumTechnicalKnowledgeManager.accdb'
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$RelativePath,
        [switch]$EnsureParent
    )

    $combined = Join-Path $script:MtkmRepoRoot $RelativePath
    $full = [System.IO.Path]::GetFullPath($combined)

    if ($EnsureParent) {
        $parent = Split-Path -Parent $full
        if ($parent -and -not (Test-Path -LiteralPath $parent)) {
            New-Item -ItemType Directory -Path $parent -Force | Out-Null
        }
    }
    return $full
}

function Get-MtkmConfig {
    <#
    .SYNOPSIS
        Loads config/build.config.psd1 into a hashtable.

    .DESCRIPTION
        The configuration file is a PowerShell data file (Import-PowerShellDataFile)
        so it can be parsed without executing code and read by both the build
        system and any future tooling.
    #>
    [CmdletBinding()]
    param(
        [string]$ConfigPath
    )

    if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
        $ConfigPath = Get-MtkmPath -RelativePath 'config\build.config.psd1'
    }
    if (-not (Test-Path -LiteralPath $ConfigPath)) {
        throw "Build configuration not found: $ConfigPath"
    }
    return Import-PowerShellDataFile -LiteralPath $ConfigPath
}

# ============================================================================
# Tool discovery
# ============================================================================

function Find-MtkmGit {
    <#
    .SYNOPSIS
        Locates git.exe, using PATH first and then well-known install roots.

    .DESCRIPTION
        Environment verification for this project found Git installed at
        C:\Program Files\Git\cmd\git.exe but absent from PATH. Build and release
        scripts must therefore not assume `git` resolves.

    .OUTPUTS
        Absolute path to git.exe, or $null when no installation is found.
    #>
    [CmdletBinding()]
    param()

    $onPath = Get-Command -Name 'git' -CommandType Application -ErrorAction SilentlyContinue |
        Select-Object -First 1
    if ($onPath) { return $onPath.Source }

    $candidates = @(
        (Join-Path ${env:ProgramFiles} 'Git\cmd\git.exe'),
        (Join-Path ${env:ProgramFiles} 'Git\bin\git.exe'),
        (Join-Path ${env:ProgramFiles(x86)} 'Git\cmd\git.exe'),
        (Join-Path $env:LOCALAPPDATA 'GitHubDesktop\bin\git.exe'),
        (Join-Path $env:LOCALAPPDATA 'Programs\Git\cmd\git.exe')
    )
    foreach ($candidate in $candidates) {
        if ($candidate -and (Test-Path -LiteralPath $candidate)) { return $candidate }
    }

    # Last resort: shallow recursive search of the two Program Files roots.
    foreach ($root in @(${env:ProgramFiles}, ${env:ProgramFiles(x86)})) {
        if (-not $root -or -not (Test-Path -LiteralPath $root)) { continue }
        $found = Get-ChildItem -LiteralPath $root -Filter 'git.exe' -Recurse -Depth 3 -ErrorAction SilentlyContinue |
            Where-Object { $_.DirectoryName -match '\\cmd$|\\bin$' } |
            Select-Object -First 1
        if ($found) { return $found.FullName }
    }
    return $null
}

function Find-MtkmAccessExecutable {
    <#
    .SYNOPSIS
        Locates MSACCESS.EXE for click-to-run and MSI installations.

    .OUTPUTS
        Absolute path to MSACCESS.EXE, or $null when Microsoft Access is absent.
    #>
    [CmdletBinding()]
    param()

    $candidates = New-Object System.Collections.Generic.List[string]

    $roots = @(${env:ProgramFiles}, ${env:ProgramFiles(x86)})
    foreach ($root in $roots) {
        if (-not $root) { continue }
        $officeRoot = Join-Path $root 'Microsoft Office'
        if (-not (Test-Path -LiteralPath $officeRoot)) { continue }
        # Click-to-run layout: root\Office16\MSACCESS.EXE
        foreach ($version in @('Office16', 'Office15', 'Office14', 'root\Office16')) {
            $candidates.Add((Join-Path $officeRoot "$version\MSACCESS.EXE"))
        }
    }

    # Registry InstallRoot values are authoritative when present.
    foreach ($regRoot in @('HKLM:\SOFTWARE\Microsoft\Office', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office')) {
        if (-not (Test-Path $regRoot)) { continue }
        Get-ChildItem -Path $regRoot -ErrorAction SilentlyContinue |
            Where-Object { $_.PSChildName -match '^\d{2}\.\d$' } |
            ForEach-Object {
                $installRoot = Join-Path $_.PSPath 'Access\InstallRoot'
                if (Test-Path $installRoot) {
                    $path = (Get-ItemProperty -Path $installRoot -ErrorAction SilentlyContinue).Path
                    if ($path) { $candidates.Add((Join-Path $path 'MSACCESS.EXE')) }
                }
            }
    }

    foreach ($candidate in $candidates) {
        if ($candidate -and (Test-Path -LiteralPath $candidate)) {
            return (Resolve-Path -LiteralPath $candidate).Path
        }
    }
    return $null
}

function Resolve-MtkmDaoLibraryPath {
    <#
    .SYNOPSIS
        Locates the ACE DAO type library that matches the installed Access.
    #>
    [CmdletBinding()]
    param()

    $access = Find-MtkmAccessExecutable
    if ($access) {
        $candidate = Join-Path (Split-Path -Parent $access) 'ACEDAO.DLL'
        if (Test-Path -LiteralPath $candidate) { return $candidate }
    }

    foreach ($registryPath in @(
        'HKLM:\SOFTWARE\Microsoft\Office\16.0\Access Connectivity Engine\Engines\ACE',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\16.0\Access Connectivity Engine\Engines\ACE'
    )) {
        if (-not (Test-Path $registryPath)) { continue }
        $enginePath = (Get-ItemProperty -Path $registryPath -ErrorAction SilentlyContinue).Path
        if ($enginePath) {
            $candidate = Join-Path $enginePath 'ACEDAO.DLL'
            if (Test-Path -LiteralPath $candidate) { return $candidate }
        }
    }

    throw 'ACEDAO.DLL was not found. The ACE database engine is required to compile the application.'
}

function Add-MtkmDaoReference {
    <#
    .SYNOPSIS
        Ensures an open Access application's VBA project can compile DAO types.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Application,
        [Parameter(Mandatory)][string]$DaoLibraryPath
    )

    if (-not (Test-Path -LiteralPath $DaoLibraryPath)) {
        throw "DAO library not found: $DaoLibraryPath"
    }

    $project = $Application.VBE.ActiveVBProject
    $existing = $project.References | Where-Object {
        $_.Name -eq 'DAO' -or $_.FullPath -ieq $DaoLibraryPath
    } | Select-Object -First 1

    if ($existing -and -not $existing.IsBroken) {
        Write-MtkmLog -Level 'Info' -Message 'The DAO reference is already present.'
        return
    }

    if ($existing) {
        $project.References.Remove($existing)
        Write-MtkmLog -Level 'Warn' -Message 'Removed a broken DAO reference before re-adding it.'
    }

    $project.References.AddFromFile($DaoLibraryPath) | Out-Null
    Write-MtkmLog -Level 'Success' -Message ('DAO reference added from {0}.' -f $DaoLibraryPath)
}

function Test-MtkmAccessAvailability {
    <#
    .SYNOPSIS
        Reports whether Microsoft Access and ACE are usable on this machine.

    .DESCRIPTION
        Combines an executable probe with a COM class-factory probe. The COM
        probe creates and immediately releases an instance, so it is safe to
        call repeatedly but not free; prefer a single call per script run.

    .OUTPUTS
        PSCustomObject with Available, Executable, Version, Bitness, ComRegistered,
        AceProviderRegistered and Reason.
    #>
    [CmdletBinding()]
    param()

    $result = [pscustomobject]@{
        Available            = $false
        Executable           = $null
        Version              = $null
        Bitness              = $null
        ComRegistered        = $false
        AceProviderRegistered = $false
        Reason               = ''
    }

    $exe = Find-MtkmAccessExecutable
    $result.Executable = $exe

    $app = $null
    try {
        $app = New-Object -ComObject 'Access.Application'
        $result.ComRegistered = $true
        $result.Version = [string]$app.Version
        $result.Bitness = if ([System.Environment]::Is64BitProcess) { 64 } else { 32 }
        $result.Available = $true
        $result.Reason = 'Microsoft Access COM automation is available.'
    } catch {
        $result.Reason = "Access.Application COM class is not registered: $($_.Exception.Message)"
    } finally {
        if ($app) {
            try { $app.Quit(2) } catch { }
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app)
            $app = $null
        }
    }

    # ACE OLE DB provider presence (used only for optional XLSX export checks).
    try {
        $enumerator = [System.Data.OleDb.OleDbEnumerator]::GetRootEnumerator()
        $table = New-Object System.Data.DataTable
        $table.Load($enumerator)
        foreach ($row in $table.Rows) {
            if ([string]$row['SOURCES_NAME'] -like '*ACE*') {
                $result.AceProviderRegistered = $true
                break
            }
        }
    } catch {
        # Non-fatal: the provider probe is informational.
    }

    if (-not $result.Available -and -not $exe) {
        $result.Reason = 'Microsoft Access is not installed on this machine (no MSACCESS.EXE, no COM class).'
    }
    return $result
}

# ============================================================================
# Logging
# ============================================================================

$script:MtkmLogFile = $null
$script:MtkmLogLevel = 'Info'

function Initialize-MtkmLog {
    <#
    .SYNOPSIS
        Starts a log file for the current script run.

    .PARAMETER Name
        Base file name (no extension) placed under logs/.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Name
    )

    $path = Get-MtkmPath -RelativePath ("logs\{0}-{1}.log" -f $Name, (Get-Date).ToString('yyyyMMdd-HHmmss')) -EnsureParent
    $script:MtkmLogFile = $path
    Write-MtkmLog -Level 'Info' -Message ("=" * 78)
    Write-MtkmLog -Level 'Info' -Message ("MTKM build log started {0}" -f (Get-Date).ToString('o'))
    Write-MtkmLog -Level 'Info' -Message ("Script host: {0} ({1}-bit)" -f $PSVersionTable.PSVersion.ToString(), $(if ([Environment]::Is64BitProcess) { 64 } else { 32 }))
    Write-MtkmLog -Level 'Info' -Message ("=" * 78)
    return $path
}

function Write-MtkmLog {
    <#
    .SYNOPSIS
        Writes a levelled message to the console and, when initialised, the log file.

    .PARAMETER Level
        Debug | Info | Warn | Error | Success.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet('Debug', 'Info', 'Warn', 'Error', 'Success')]
        [string]$Level = 'Info',
        [Parameter(Mandatory)][string]$Message,
        [switch]$NoConsole
    )

    $stamp = (Get-Date).ToString('HH:mm:ss')
    $line = "[{0}] {1,-7} {2}" -f $stamp, $Level.ToUpperInvariant(), $Message

    if (-not $NoConsole) {
        switch ($Level) {
            'Error'   { Write-Host $line -ForegroundColor Red }
            'Warn'    { Write-Host $line -ForegroundColor Yellow }
            'Success' { Write-Host $line -ForegroundColor Green }
            'Debug'   { Write-Host $line -ForegroundColor DarkGray }
            default   { Write-Host $line }
        }
    }
    if ($script:MtkmLogFile) {
        # -WhatIf:$false because this is bookkeeping, not the operation the
        # caller asked to simulate. Without it, a script invoked with -WhatIf
        # prints a "What if: Performing the operation Add Content" line for
        # every log entry and buries the one line the user wanted to see.
        Add-Content -LiteralPath $script:MtkmLogFile -Value $line -Encoding UTF8 -WhatIf:$false
    }
}

function Write-MtkmStep {
    <#
    .SYNOPSIS
        Writes a numbered section banner, used to structure long build output.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][int]$Number,
        [Parameter(Mandatory)][string]$Title
    )
    $banner = "--- Step {0:D2}: {1} " -f $Number, $Title
    $banner = $banner.PadRight(78, '-')
    Write-MtkmLog -Level 'Info' -Message $banner
}

# ============================================================================
# SQL handling
# ============================================================================

function Split-MtkmSqlBatch {
    <#
    .SYNOPSIS
        Splits a T-SQL/Access DDL script into executable statements.

    .DESCRIPTION
        Access SQL has no batch terminator, so scripts authored for this project
        separate statements with a line containing only `GO`, mirroring SQL Server
        convention. The splitter is quote-aware and comment-aware:

          * single-quoted string literals (with '' escapes) are never split
          * double-quoted identifiers are never split
          * [bracketed] identifiers may contain semicolons
          * -- line comments and /* block comments */ are ignored

        Semicolons at the end of a statement are stripped because the DAO
        Execute method rejects them in some constructs.

    .PARAMETER Content
        Full script text.

    .OUTPUTS
        String array of individual statements, comments preserved.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][AllowEmptyString()][string]$Content
    )

    $statements = New-Object System.Collections.Generic.List[string]
    $buffer = New-Object System.Text.StringBuilder

    $inSingleQuote = $false
    $inDoubleQuote = $false
    $inBracket = $false
    $inLineComment = $false
    $inBlockComment = $false

    $lines = $Content -split "`r?`n"
    foreach ($line in $lines) {
        $trimmed = $line.Trim()
        if ($trimmed -match '^GO\s*(--.*)?$' -and -not $inSingleQuote -and -not $inBlockComment) {
            $text = $buffer.ToString().Trim()
            if ($text.Length -gt 0) { $statements.Add($text) }
            [void]$buffer.Clear()
            continue
        }

        [void]$buffer.AppendLine($line)

        $index = 0
        while ($index -lt $line.Length) {
            $ch = $line[$index]
            $next = if ($index + 1 -lt $line.Length) { $line[$index + 1] } else { [char]0 }

            if ($inLineComment) { break }
            if ($inBlockComment) {
                if ($ch -eq '*' -and $next -eq '/') { $inBlockComment = $false; $index += 2; continue }
                $index++; continue
            }
            if ($inSingleQuote) {
                if ($ch -eq "'") {
                    if ($next -eq "'") { $index += 2; continue }
                    $inSingleQuote = $false
                }
                $index++; continue
            }
            if ($inDoubleQuote) {
                if ($ch -eq '"') { $inDoubleQuote = $false }
                $index++; continue
            }
            if ($inBracket) {
                if ($ch -eq ']') { $inBracket = $false }
                $index++; continue
            }

            switch ($ch) {
                "'" { $inSingleQuote = $true; $index++; continue }
                '"' { $inDoubleQuote = $true; $index++; continue }
                '[' { $inBracket = $true; $index++; continue }
                '-' {
                    if ($next -eq '-') { $inLineComment = $true; break }
                    $index++; continue
                }
                '/' {
                    if ($next -eq '*') { $inBlockComment = $true; $index += 2; continue }
                    $index++; continue
                }
                default { $index++; continue }
            }
        }
        $inLineComment = $false
    }

    $tail = $buffer.ToString().Trim()
    if ($tail.Length -gt 0) { $statements.Add($tail) }

    # Normalise: strip a single trailing semicolon per statement.
    $cleaned = New-Object System.Collections.Generic.List[string]
    foreach ($statement in $statements) {
        $normalised = $statement.TrimEnd()
        while ($normalised.EndsWith(';')) { $normalised = $normalised.Substring(0, $normalised.Length - 1).TrimEnd() }
        if ($normalised.Length -gt 0) { $cleaned.Add($normalised) }
    }
    return $cleaned.ToArray()
}

function Remove-MtkmSqlComments {
    <#
    .SYNOPSIS
        Strips -- line comments and /* */ block comments from a statement.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][AllowEmptyString()][string]$Sql
    )

    $output = New-Object System.Text.StringBuilder
    $inSingleQuote = $false
    $inLineComment = $false
    $inBlockComment = $false
    $index = 0
    while ($index -lt $Sql.Length) {
        $ch = $Sql[$index]
        $next = if ($index + 1 -lt $Sql.Length) { $Sql[$index + 1] } else { [char]0 }

        if ($inLineComment) {
            if ($ch -eq "`n") { $inLineComment = $false; [void]$output.Append($ch) }
            $index++; continue
        }
        if ($inBlockComment) {
            if ($ch -eq '*' -and $next -eq '/') { $inBlockComment = $false; $index += 2; continue }
            $index++; continue
        }
        if ($inSingleQuote) {
            [void]$output.Append($ch)
            if ($ch -eq "'") {
                if ($next -eq "'") { [void]$output.Append($next); $index += 2; continue }
                $inSingleQuote = $false
            }
            $index++; continue
        }

        if ($ch -eq "'") { $inSingleQuote = $true; [void]$output.Append($ch); $index++; continue }
        if ($ch -eq '-' -and $next -eq '-') { $inLineComment = $true; $index += 2; continue }
        if ($ch -eq '/' -and $next -eq '*') { $inBlockComment = $true; $index += 2; continue }

        [void]$output.Append($ch)
        $index++
    }
    return $output.ToString()
}

function ConvertTo-MtkmSqlLiteral {
    <#
    .SYNOPSIS
        Escapes a value for safe inclusion in an Access SQL string literal.

    .DESCRIPTION
        Doubles embedded apostrophes and wraps the value in single quotes.
        Returns the literal NULL keyword for $null. This is the only supported
        way for build scripts to embed data in DDL; runtime VBA uses DAO
        parameterised queries instead.
    #>
    [CmdletBinding()]
    param(
        [AllowNull()][AllowEmptyString()][object]$Value
    )

    if ($null -eq $Value) { return 'NULL' }
    if ($Value -is [bool]) { return $(if ($Value) { 'True' } else { 'False' }) }
    if ($Value -is [int] -or $Value -is [long] -or $Value -is [decimal] -or $Value -is [double]) {
        return [string]$Value
    }
    if ($Value -is [datetime]) {
        return "#" + $Value.ToString('yyyy-MM-dd HH:mm:ss') + "#"
    }

    $text = [string]$Value
    return "'" + $text.Replace("'", "''") + "'"
}

# ============================================================================
# Access COM session
# ============================================================================

function New-MtkmAccessSession {
    <#
    .SYNOPSIS
        Creates a headless Access.Application COM session.

    .DESCRIPTION
        Sets Visible=$false and requests the application not to show alerts.
        AutomationSecurity is read but never written: disabling macro or VBA
        security is a policy decision that belongs to the machine owner, and the
        build system must not silently weaken it.

    .OUTPUTS
        PSCustomObject wrapping the COM object with lifecycle helpers.
    #>
    [CmdletBinding()]
    param(
        [int]$RetryCount = 3,
        [int]$RetryDelaySeconds = 2
    )

    $lastError = $null
    for ($attempt = 1; $attempt -le $RetryCount; $attempt++) {
        try {
            $app = New-Object -ComObject 'Access.Application'
            try { $app.Visible = $false } catch { }

            $automationSecurity = 'unknown'
            try { $automationSecurity = [string]$app.AutomationSecurity } catch { }

            return [pscustomobject]@{
                Application       = $app
                IsOpenDatabase    = $false
                DatabasePath      = $null
                AutomationSecurity = $automationSecurity
                Platform          = if ([Environment]::Is64BitProcess) { 'x64' } else { 'x86' }
            }
        } catch {
            $lastError = $_
            if ($attempt -lt $RetryCount) {
                Write-MtkmLog -Level 'Warn' -Message ("Access COM attempt {0}/{1} failed: {2}" -f $attempt, $RetryCount, $_.Exception.Message)
                Start-Sleep -Seconds $RetryDelaySeconds
            }
        }
    }
    throw ("Unable to start Microsoft Access via COM. The application does not appear to be installed or the class is blocked by policy. Underlying error: {0}" -f $lastError.Exception.Message)
}

function Close-MtkmAccessSession {
    <#
    .SYNOPSIS
        Saves, closes and releases an Access COM session regardless of prior state.

    .DESCRIPTION
        Release must be deterministic: one leaked Access process holds the ACCDB
        open and blocks every later build. The function never throws; problems
        are logged because the caller is usually already unwinding.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][AllowNull()][object]$Session,
        [ValidateSet('Save', 'Discard')][string]$DatabaseAction = 'Save'
    )

    if (-not $Session) { return }

    $app = $Session.Application
    if (-not $app) { return }

    try {
        if ($Session.IsOpenDatabase) {
            try { $app.CloseCurrentDatabase() } catch { Write-MtkmLog -Level 'Debug' -Message ("CloseCurrentDatabase: {0}" -f $_.Exception.Message) }
        }
    } catch {
        Write-MtkmLog -Level 'Debug' -Message ("Session close: {0}" -f $_.Exception.Message)
    }

    try { $app.Quit(2) } catch { Write-MtkmLog -Level 'Debug' -Message ("Quit: {0}" -f $_.Exception.Message) }

    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch { }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()

    $Session.Application = $null
    $Session.IsOpenDatabase = $false
}

function Invoke-MtkmAccessSql {
    <#
    .SYNOPSIS
        Executes one or more Access SQL statements through DAO.

    .PARAMETER Session
        Session produced by New-MtkmAccessSession.

    .PARAMETER Sql
        A single statement, or several separated by a line containing GO.

    .PARAMETER ContinueOnError
        Collect failures instead of throwing. Returns the failure list.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Session,
        [Parameter(Mandatory)][string]$Sql,
        [switch]$ContinueOnError
    )

    $db = $Session.Application.CurrentDb()
    $failures = New-Object System.Collections.Generic.List[object]
    $executed = 0

    foreach ($statement in (Split-MtkmSqlBatch -Content $Sql)) {
        # Access SQL has no comment syntax: a leading "-- ..." line is parsed as
        # an object name, and the engine answers "cannot find the input table or
        # query '-- ====...'". The stripped text must therefore be what is
        # executed, not merely what is tested for emptiness. This path only runs
        # when Access automation is present, which is why the bug survived: on an
        # Access Runtime machine the DAO builder in Mtkm.Ace.ps1 handles the file
        # instead, and that one always stripped comments before executing.
        $effective = (Remove-MtkmSqlComments -Sql $statement).Trim()
        if ([string]::IsNullOrWhiteSpace($effective)) { continue }
        try {
            # dbFailOnError = 128
            $db.Execute($effective, 128)
            $executed++
        } catch {
            $failure = [pscustomobject]@{
                Statement = ($effective -replace '\s+', ' ')
                Message   = $_.Exception.Message
            }
            if ($ContinueOnError) {
                $failures.Add($failure)
                Write-MtkmLog -Level 'Warn' -Message ("SQL failed: {0}" -f $failure.Message)
            } else {
                throw ("SQL execution failed: {0}`nStatement: {1}" -f $_.Exception.Message, $failure.Statement)
            }
        }
    }

    Write-MtkmLog -Level 'Debug' -Message ("Executed {0} SQL statement(s)." -f $executed)
    return $failures
}

# ============================================================================
# Design palette (mirrors modConstants.bas)
# ============================================================================

function ConvertTo-AccessColor {
    <#
    .SYNOPSIS
        Converts #RRGGBB to the little-endian BGR long Access stores.

    .DESCRIPTION
        Access control colours are OLE_COLOR values: 0x00BBGGRR. Assigning the
        hexadecimal form directly swaps red and blue on screen, which is why every
        colour in this project goes through this function.

        It lives at module level rather than inside New-MtkmPalette because the
        form generators call it directly for colours that are not in the palette.
        While it was nested, those calls failed with "not recognized as the name of
        a cmdlet" - a nested function is only visible inside its parent.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Hex
    )

    $clean = $Hex.TrimStart('#')
    if ($clean.Length -ne 6) { throw "Colour must be #RRGGBB: $Hex" }
    $r = [Convert]::ToInt32($clean.Substring(0, 2), 16)
    $g = [Convert]::ToInt32($clean.Substring(2, 2), 16)
    $b = [Convert]::ToInt32($clean.Substring(4, 2), 16)
    return [int]($b * 65536 + $g * 256 + $r)
}

function New-MtkmPalette {
    <#
    .SYNOPSIS
        Returns the MTKM design palette as Access OLE colours.

    .DESCRIPTION
        Access stores control colours as a little-endian BGR long (OLE_COLOR).
        Colour literals in the hex form #RRGGBB must therefore be converted to
        BGR before assignment, otherwise red and blue swap on screen. The
        conversion is done once here so the form generators never repeat it.

        The palette matches the specification:
            PrimaryNavy    #102A43
            PrimaryBlue    #1769AA
            SecondaryBlue  #2684C7
            Background     #F4F6F9
            Surface        #FFFFFF
            TextPrimary    #172B4D
            TextSecondary  #64748B
            Success        #21875B
            Warning        #D97706
            Error          #B42318
            Border         #DCE3EB
    #>
    [CmdletBinding()]
    param()

    $hex = [ordered]@{
        PrimaryNavy   = '#102A43'
        PrimaryBlue   = '#1769AA'
        SecondaryBlue = '#2684C7'
        Background    = '#F4F6F9'
        Surface       = '#FFFFFF'
        TextPrimary   = '#172B4D'
        TextSecondary = '#64748B'
        Success       = '#21875B'
        Warning       = '#D97706'
        Error         = '#B42318'
        Border        = '#DCE3EB'
        SidebarActive = '#1C3D5A'
        DisabledText  = '#9AA5B1'
    }

    $palette = [ordered]@{ Hex = [ordered]@{}; Ole = [ordered]@{} }
    foreach ($key in $hex.Keys) {
        $value = $hex[$key]
        $palette.Hex[$key] = $value
        $palette.Ole[$key] = ConvertTo-AccessColor -Hex $value
    }
    return [pscustomobject]$palette
}

function Get-MtkmLayout {
    <#
    .SYNOPSIS
        Returns window geometry constants for the standard MTKM screen.

    .DESCRIPTION
        Target resolutions are 1366x768 and 1440x900. Twips are 1/1440 inch;
        Access positions controls in twips. The layout assumes a maximised
        Access window with no navigation pane and no ribbon, so the usable
        client area is at least 1366x700 pixels, i.e. 20490x10500 twips.
    #>
    [CmdletBinding()]
    param()

    return [pscustomobject]@{
        # Global window defaults
        FormWidth        = 20490
        FormHeight       = 10500
        DetailHeight     = 10300

        # Left navigation sidebar
        SidebarWidth     = 3120
        SidebarTop       = 0
        SidebarPadX      = 240
        NavButtonWidth   = 2640
        NavButtonHeight  = 560
        NavButtonGap     = 90
        NavStartTop      = 2400

        # Top header band
        HeaderHeight     = 1080
        HeaderTitleLeft  = 3360
        HeaderTitleTop   = 180
        HeaderSubLeft    = 3360
        HeaderSubTop     = 620

        # Content area
        ContentLeft      = 3360
        ContentTop       = 1320
        ContentWidth     = 16920
        ContentHeight    = 8880

        # KPI cards
        CardWidth        = 3120
        CardHeight       = 1320
        CardGap          = 300
        CardValueTop     = 420
        CardLabelTop     = 900

        # Generic controls
        ButtonHeight     = 480
        ButtonWidth      = 1800
        LabelHeight      = 300
        TextBoxHeight    = 330
        RowHeight        = 360
        Margin           = 180
        Gutter           = 240

        # Grid
        GridHeaderHeight = 360
        GridRowHeight    = 330
    }
}

function Get-MtkmFont {
    <#
    .SYNOPSIS
        Returns the canonical font descriptors used by the generators.
    #>
    [CmdletBinding()]
    param()

    return [pscustomobject]@{
        Family       = 'Segoe UI'
        Body         = 9
        BodyLarge    = 10
        Label        = 9
        Small        = 8
        Table        = 9
        SectionTitle = 12
        PageTitle    = 20
        Subtitle     = 10
        KpiValue     = 24
        KpiLabel     = 8
        Button       = 9
        SidebarItem  = 10
        Brand        = 14
    }
}

# ============================================================================
# Validation helpers reused by the guards in Test-Application.ps1
# ============================================================================

function Test-MtkmPowerShellSyntax {
    <#
    .SYNOPSIS
        Parses a PowerShell file and returns any syntax diagnostics.

    .DESCRIPTION
        Uses the real PowerShell parser, so this is an authoritative check that
        a script can be loaded, independent of whether it can be executed.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path
    )

    $tokens = $null
    $errors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile(
        (Resolve-Path -LiteralPath $Path).Path,
        [ref]$tokens,
        [ref]$errors)
    return @($errors)
}

function Test-MtkmPathExists {
    <#
    .SYNOPSIS
        Non-throwing existence test used by the guard scripts.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)

    return (Test-Path -LiteralPath $Path)
}

function Get-MtkmFileRelativePath {
    <#
    .SYNOPSIS
        Expresses a file path relative to the repository root using backslashes.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)

    $full = [System.IO.Path]::GetFullPath($Path)
    $root = $script:MtkmRepoRoot.TrimEnd('\') + '\'
    if ($full.StartsWith($root, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $full.Substring($root.Length)
    }
    return $full
}
# ============================================================================
# ACE / DAO data layer (Access-free build path)
# ============================================================================
# Dot-sourced here so every script that loads the common library also gains the
# data-layer primitives. See Mtkm.Ace.ps1 for why both a COM path and an ACE
# path exist: the Access Runtime ships the engine but not the automation server.
. (Join-Path $PSScriptRoot 'Mtkm.Ace.ps1')
# ============================================================================
# Post-build database verification
# ============================================================================
# The Access-free half of Test-Application.ps1: object counts, row volumes,
# business invariants and, most importantly, execution of every saved QueryDef.
. (Join-Path $PSScriptRoot 'Mtkm.DatabaseTest.ps1')
# ============================================================================
# Screen preview (what each module would show, read from the built database)
# ============================================================================
# The forms do not exist yet, but the queries behind them do. These turn the
# real rows into a document a reader can look at, labelled for what it is.
. (Join-Path $PSScriptRoot 'Mtkm.ScreenPreview.ps1')
. (Join-Path $PSScriptRoot 'Mtkm.ScreenPreviewHtml.ps1')
# ============================================================================
# Launcher (MTKM.exe) helpers
# ============================================================================
# Running the compiled executable in --check mode and reading its report, and
# the retrying file delete its report needs. Used by Build-Launcher.ps1 and
# Test-Application.ps1.
. (Join-Path $PSScriptRoot 'Mtkm.Launcher.ps1')
