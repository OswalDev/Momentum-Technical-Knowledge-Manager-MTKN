<#
.SYNOPSIS
    Imports the VBA standard modules from src\modules into the built ACCDB.

.DESCRIPTION
    Build-from-source for VBA: the .bas files under src\modules are the only
    source of truth for application logic, and this script is the only thing that
    puts them inside the database. The ACCDB is a build output.

    Import replaces as well as adds. A module already present is removed first so
    a renamed procedure cannot survive in the built copy after being deleted from
    source, which is the classic "the old code is still in there" bug.

    Requires "Trust access to the VBA project object model"
    ------------------------------------------------------------------
    Access refuses programmatic access to VBProject unless that option is on. The
    build configuration sets NeverModifyOfficeSecurity, so this script never
    changes the registry to force it: silently weakening a Trust Center setting is
    exactly the kind of side effect a build script must not have. When the option
    is off the script stops with the exact click path the user must follow.

.PARAMETER DatabasePath
    Full path to the ACCDB. Defaults to the database recorded by the most recent
    Build-Database.ps1 run.

.PARAMETER WhatIf
    List the modules that would be imported without touching the database.

.EXAMPLE
    .\scripts\Build-Modules.ps1
#>
[CmdletBinding()]
param(
    [string]$DatabasePath,
    [switch]$WhatIf
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'build-modules' | Out-Null
$config = Get-MtkmConfig

function Get-MtkmTargetDatabase {
    param(
        [string]$Explicit,
        [Parameter(Mandatory)][string]$BaseRelative
    )

    if (-not [string]::IsNullOrWhiteSpace($Explicit)) {
        if (-not (Test-Path -LiteralPath $Explicit)) { throw "Database not found: $Explicit" }
        # Access's OpenCurrentDatabase does not resolve repository-relative paths,
        # and a caller may pass either form.
        return (Resolve-Path -LiteralPath $Explicit).Path
    }

    $pointer = Get-MtkmPath -RelativePath (Join-Path $BaseRelative 'latest-build.json')
    if (-not (Test-Path -LiteralPath $pointer)) {
        throw "No build state at $pointer. Run scripts\Build-Database.ps1 first."
    }
    $state = Get-Content -LiteralPath $pointer -Raw | ConvertFrom-Json
    $resolved = Get-MtkmPath -RelativePath $state.DatabasePath
    if (-not (Test-Path -LiteralPath $resolved)) { throw "Database from build state not found: $resolved" }
    return $resolved
}

function Test-MtkmVbProjectAccess {
    <#
    .SYNOPSIS
        Reports whether the Access automation object model is trusted.

    .DESCRIPTION
        Reads the behaviour, never changes it. A refusal here is a machine
        configuration problem with a documented fix, not something the build
        should paper over.
    #>
    param([Parameter(Mandatory)][object]$Application)

    try {
        $null = $Application.VBE.ActiveVBProject.Name
        return [pscustomobject]@{ Trusted = $true; Reason = '' }
    } catch {
        return [pscustomobject]@{
            Trusted = $false
            Reason  = $_.Exception.Message
        }
    }
}

function Resolve-MtkmDaoLibraryPath {
    <#
    .SYNOPSIS
        Locates the ACE DAO type library that matches the installed Access.
    #>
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
        Ensures the VBA project can compile DAO declarations.

    .DESCRIPTION
        A fresh ACCDB has Access, VBA and stdole references but no DAO library.
        Every application module uses DAO types, so RunCommand(126) can report
        success while the compiled project still fails at runtime with
        "User-defined type not defined" on DAO.Recordset. Adding the ACE DAO
        reference makes the compile check meaningful and lets startup forms run.
    #>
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

# ---------------------------------------------------------------------------
# Discover source modules
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 1 -Title 'Discover the VBA source modules'

$moduleDirectory = Get-MtkmPath -RelativePath $config.ModuleDirectory
if (-not (Test-Path -LiteralPath $moduleDirectory)) {
    throw "Module directory not found: $moduleDirectory"
}

$sources = @(Get-ChildItem -LiteralPath $moduleDirectory -Filter '*.bas' -File | Sort-Object Name)
if ($sources.Count -eq 0) {
    throw "No .bas files found in $moduleDirectory. The build has nothing to import."
}

Write-MtkmLog -Level 'Info' -Message ("Standard modules to import: {0}" -f $sources.Count)
foreach ($source in $sources) {
    Write-MtkmLog -Level 'Debug' -Message ("  {0}" -f $source.Name)
}

# A .bas file begins with an attribute block that VBComponent.Import understands
# but a plain Get-Content does not. Confirm the header looks like an export so a
# hand-written fragment cannot be imported by accident.
$headerProblems = New-Object System.Collections.Generic.List[string]
foreach ($source in $sources) {
    $first = (Get-Content -LiteralPath $source.FullName -TotalCount 1)
    if ($first -notmatch '^Attribute\s+VB_Name\s*=') {
        $headerProblems.Add(("{0} does not start with an Attribute VB_Name line, so it is not a VBA module export." -f $source.Name))
    }
}
if ($headerProblems.Count -gt 0) {
    foreach ($problem in $headerProblems) { Write-MtkmLog -Level 'Error' -Message $problem }
    throw ("{0} module file(s) are not importable." -f $headerProblems.Count)
}
Write-MtkmLog -Level 'Success' -Message 'Every module carries a valid VB_Name header.'

if ($WhatIf) {
    foreach ($source in $sources) {
        Write-Host ("  {0,-40} {1,6} bytes" -f $source.Name, $source.Length)
    }
    Write-MtkmLog -Level 'Info' -Message 'WhatIf: no database change was made.'
    return
}
# ---------------------------------------------------------------------------
# Import
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 2 -Title 'Resolve the target database'

$DatabasePath = Get-MtkmTargetDatabase -Explicit $DatabasePath -BaseRelative $config.BuildDirectory
Write-MtkmLog -Level 'Info' -Message ("Target database: {0}" -f $DatabasePath)

Write-MtkmStep -Number 3 -Title 'Confirm the VBA project is accessible'

$access = Test-MtkmAccessAvailability
if (-not $access.Available) {
    Write-MtkmLog -Level 'Error' -Message $access.Reason
    throw 'Cannot import modules: Microsoft Access is not installed.'
}

$session = $null
$imported = New-Object System.Collections.Generic.List[string]
$replaced = New-Object System.Collections.Generic.List[string]
$failures = New-Object System.Collections.Generic.List[object]

try {
    $session = New-MtkmAccessSession
    $session.Application.OpenCurrentDatabase($DatabasePath)
    $session.IsOpenDatabase = $true
    $session.DatabasePath = $DatabasePath

    $daoLibraryPath = Resolve-MtkmDaoLibraryPath
    Add-MtkmDaoReference -Application $session.Application -DaoLibraryPath $daoLibraryPath

    $projectAccess = Test-MtkmVbProjectAccess -Application $session.Application
    if (-not $projectAccess.Trusted) {
        Write-MtkmLog -Level 'Error' -Message ('Access denied to the VBA project: ' + $projectAccess.Reason)
        Write-MtkmLog -Level 'Info' -Message 'This build step needs programmatic access to the VBA project object model.'
        Write-MtkmLog -Level 'Info' -Message 'Open Access, then File > Options > Trust Center > Trust Center Settings > Macro Settings,'
        Write-MtkmLog -Level 'Info' -Message 'and tick "Trust access to the VBA project object model". Close Access, then re-run this script.'
        Write-MtkmLog -Level 'Info' -Message 'The build deliberately does not change this setting for you.'
        throw 'The VBA project object model is not trusted on this machine.'
    }
    Write-MtkmLog -Level 'Success' -Message 'The VBA project object model is accessible.'

    Write-MtkmStep -Number 4 -Title 'Import the modules'

    $project = $session.Application.VBE.ActiveVBProject

    # Remove every existing standard module first. Leaving a stale module behind
    # would mean the built database runs code that no longer exists in source.
    $toRemove = @()
    foreach ($component in $project.VBComponents) {
        # vbext_ct_StdModule = 1
        if ([int]$component.Type -eq 1) { $toRemove += $component }
    }
    foreach ($component in $toRemove) {
        $name = [string]$component.Name
        $project.VBComponents.Remove($component)
        $replaced.Add($name)
    }
    if ($replaced.Count -gt 0) {
        Write-MtkmLog -Level 'Info' -Message ("Removed {0} pre-existing standard module(s)." -f $replaced.Count)
    }

    foreach ($source in $sources) {
        try {
            $component = $project.VBComponents.Import($source.FullName)
            $imported.Add([string]$component.Name)
            Write-MtkmLog -Level 'Debug' -Message ("imported {0} as {1}" -f $source.Name, $component.Name)
        } catch {
            $failures.Add([pscustomobject]@{
                File    = $source.Name
                Message = $_.Exception.Message
            })
            Write-MtkmLog -Level 'Error' -Message ("{0}: {1}" -f $source.Name, $_.Exception.Message)
        }
    }

    Write-MtkmLog -Level 'Success' -Message ("Modules imported: {0} of {1}" -f $imported.Count, $sources.Count)

    if ($failures.Count -gt 0) {
        throw ("{0} module(s) failed to import. The first failure was {1}: {2}" -f $failures.Count, $failures[0].File, $failures[0].Message)
    }

    Write-MtkmStep -Number 5 -Title 'Compile the project'

    # Compiling here is what turns a syntactically broken module into a build
    # failure instead of a runtime surprise on the user's first click.
    try {
        $session.Application.RunCommand(126)   # acCmdCompileAllModules
        Write-MtkmLog -Level 'Success' -Message 'The project compiled without error.'
    } catch {
        throw ("The VBA project did not compile: {0}" -f $_.Exception.Message)
    }

    Write-MtkmStep -Number 6 -Title 'Save and close'

    # Importing and compiling leaves each module with unsaved changes.
    # CloseCurrentDatabase then raises the VBE "Save As" dialog asking for a
    # module name. Saving every imported module with DoCmd.Save marks the
    # project clean, so the close does not prompt. acModule = 5.
    foreach ($component in @($project.VBComponents)) {
        if ([int]$component.Type -ne 1) { continue }   # vbext_ct_StdModule
        $moduleName = [string]$component.Name
        try {
            $session.Application.DoCmd.Save(5, $moduleName)
            Write-MtkmLog -Level 'Debug' -Message ("Saved module {0}." -f $moduleName)
        } catch {
            Write-MtkmLog -Level 'Warn' -Message ("Could not save module {0}: {1}" -f $moduleName, $_.Exception.Message)
        }
    }

    $session.Application.CloseCurrentDatabase()
    $session.IsOpenDatabase = $false

} finally {
    if ($session) { Close-MtkmAccessSession -Session $session -DatabaseAction 'Save' }
}

Write-MtkmLog -Level 'Success' -Message 'Build-Modules.ps1 completed.'

[pscustomobject]@{
    DatabasePath = $DatabasePath
    SourceCount  = $sources.Count
    Imported     = $imported.Count
    Removed      = $replaced.Count
    Failed       = $failures.Count
}
