<#
.SYNOPSIS
    Opens the most recently built MTKM database in Microsoft Access.

.DESCRIPTION
    The Access **Runtime** has no start screen. Launching MSACCESS.EXE with no
    argument produces:

        The Microsoft Access Runtime is installed on this machine. You must
        start Microsoft Access by double-clicking a Microsoft Access file, or
        by running Microsoft Access from a command prompt with a database
        specified.

    That is not a fault in the project: it is how the Runtime behaves. This
    script supplies the missing part — the database path — so the file opens in
    a single command instead of requiring the user to hunt for it under build\.

    It resolves the target in this order:

      1. -Path, when given.
      2. build\latest-build.json, written by Build-All.ps1, when it exists.
      3. The newest *.accdb under build\, by modification time.

    Nothing is modified: the database is opened for browsing only.

.PARAMETER Path
    Explicit path to an .accdb file. When omitted, the newest build is used.

.PARAMETER Runtime
    Passes the /runtime switch. Use it to check how the application behaves for
    a user who has only the Runtime; the design-time surface (Navigation Pane,
    VBE) is then hidden, which is exactly what end users see.

.PARAMETER WhatIf
    Prints the command that would run, without starting Access.

.EXAMPLE
    .\scripts\Open-Database.ps1

.EXAMPLE
    .\scripts\Open-Database.ps1 -Runtime

.NOTES
    This script cannot add what the Runtime lacks. Forms, reports and VBA
    modules are design-time objects of the full Microsoft Access automation
    object model; to author them you need Microsoft Access, not the Runtime.
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [string]$Path,
    [switch]$Runtime
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'open-database' | Out-Null

function Get-LatestBuildDatabase {
    <#
    .SYNOPSIS
        Returns the path of the newest built ACCDB, or $null.
    .DESCRIPTION
        Build-All.ps1 records its output in build\latest-build.json. That record
        is preferred because it is the build that was actually verified; the
        directory scan is a fallback for a tree where the record is absent.
    #>
    [CmdletBinding()]
    param()

    $pointer = Get-MtkmPath -RelativePath 'build\latest-build.json'
    if (Test-Path -LiteralPath $pointer) {
        $record = Get-Content -LiteralPath $pointer -Raw | ConvertFrom-Json
        if ($record.DatabasePath -and (Test-Path -LiteralPath $record.DatabasePath)) {
            return [string]$record.DatabasePath
        }
    }

    $buildRoot = Get-MtkmPath -RelativePath 'build'
    if (-not (Test-Path -LiteralPath $buildRoot)) { return $null }

    $candidate = Get-ChildItem -LiteralPath $buildRoot -Filter '*.accdb' -Recurse -ErrorAction SilentlyContinue |
        Sort-Object LastWriteTime -Descending |
        Select-Object -First 1

    if ($candidate) { return $candidate.FullName }
    return $null
}

# ---------------------------------------------------------------------------
# Resolve what to open
# ---------------------------------------------------------------------------

if ([string]::IsNullOrWhiteSpace($Path)) {
    $Path = Get-LatestBuildDatabase
}

if (-not $Path) {
    throw 'No .accdb found. Run scripts\Build-All.ps1 first, or pass -Path with an existing database.'
}

if (-not (Test-Path -LiteralPath $Path)) {
    throw ("Database not found: {0}" -f $Path)
}

$databasePath = (Resolve-Path -LiteralPath $Path).Path
$sizeMb = [math]::Round((Get-Item -LiteralPath $databasePath).Length / 1MB, 2)

Write-MtkmLog -Level 'Info' -Message ("Database : {0}" -f $databasePath)
Write-MtkmLog -Level 'Info' -Message ("Size     : {0} MB" -f $sizeMb)

# ---------------------------------------------------------------------------
# Locate Microsoft Access
# ---------------------------------------------------------------------------

$executable = Find-MtkmAccessExecutable
if (-not $executable) {
    throw 'MSACCESS.EXE was not found. Install Microsoft Access (or the Access Runtime) to open the database.'
}

$capability = Test-MtkmAccessAvailability
if ($capability.ComRegistered) {
    Write-MtkmLog -Level 'Info' -Message 'Access   : full Microsoft Access (automation available)'
} else {
    Write-MtkmLog -Level 'Info' -Message 'Access   : Access Runtime (databases open; VBA, forms and reports cannot be authored)'
}
Write-MtkmLog -Level 'Info' -Message ("Program  : {0}" -f $executable)

# ---------------------------------------------------------------------------
# Launch
# ---------------------------------------------------------------------------

# The database path is the argument the Runtime requires. It is quoted because
# the build directories contain no spaces today, but a user-supplied -Path may.
$arguments = @(('"{0}"' -f $databasePath))
if ($Runtime) { $arguments = @('/runtime') + $arguments }

$description = ("Open {0} in Microsoft Access{1}" -f (Split-Path $databasePath -Leaf), $(if ($Runtime) { ' (Runtime mode)' } else { '' }))

if ($PSCmdlet.ShouldProcess($executable, $description)) {
    Start-Process -FilePath $executable -ArgumentList $arguments | Out-Null
    Write-MtkmLog -Level 'Success' -Message ("Launched: {0} {1}" -f $executable, ($arguments -join ' '))
} else {
    Write-MtkmLog -Level 'Info' -Message ("Would run: {0} {1}" -f $executable, ($arguments -join ' '))
}
