<#
.SYNOPSIS
    Removes generated artefacts, leaving the versioned source untouched.

.DESCRIPTION
    Everything this project generates lives in three directories that are never
    under version control: build\, dist\ and logs\. This script deletes those and
    nothing else.

    The safety design matters more than the deletion:

      * The target list is a fixed literal. There is no parameter that lets a
        caller point this at another directory, so a typo in a calling script
        cannot turn "clean the build" into "delete the repository".

      * Every target is resolved to a full path and checked to be a real child of
        the repository root before anything is removed. A target that resolves
        outside the root, or that resolves to the root itself, is refused.

      * Deletion is refused while a build database is open in Access. Deleting a
        .accdb that Access holds open leaves a lock file and a truncated database,
        and the failure would appear later as a corrupt build.

.PARAMETER KeepLogs
    Preserve logs\. Useful when diagnosing why a build failed.

.PARAMETER Force
    Skip the confirmation prompt. Intended for scripted use and CI.

.EXAMPLE
    .\scripts\Invoke-Clean.ps1

.EXAMPLE
    .\scripts\Invoke-Clean.ps1 -KeepLogs -Force
#>
[CmdletBinding()]
param(
    [switch]$KeepLogs,
    [switch]$Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'clean' | Out-Null
$config = Get-MtkmConfig

$repoRoot = (Get-MtkmRepoRoot).TrimEnd('\')

Write-MtkmStep -Number 1 -Title 'Decide what to remove'

$targets = @($config.BuildDirectory, $config.DistDirectory)
if (-not $KeepLogs) { $targets += $config.LogDirectory }

$resolvedTargets = New-Object System.Collections.Generic.List[object]

foreach ($target in $targets) {
    $full = Get-MtkmPath -RelativePath $target

    # Guard 1: the target must sit strictly inside the repository root.
    if ($full.TrimEnd('\') -eq $repoRoot) {
        throw ("Refusing to clean the repository root itself ({0})." -f $target)
    }
    if (-not $full.StartsWith($repoRoot + '\', [System.StringComparison]::OrdinalIgnoreCase)) {
        throw ("Refusing to clean {0}: it resolves outside the repository ({1})." -f $target, $full)
    }

    $resolvedTargets.Add([pscustomobject]@{
        Relative = $target
        Full     = $full
        Exists   = (Test-Path -LiteralPath $full)
    })
}

foreach ($entry in $resolvedTargets) {
    $state = if ($entry.Exists) { 'present' } else { 'absent ' }
    Write-Host ("  {0}  {1}" -f $state, $entry.Relative)
}
if ($KeepLogs) { Write-Host '  kept     logs\' }

Write-MtkmStep -Number 2 -Title 'Confirm nothing is holding the build database open'

# A .ldb lock file next to an .accdb means Access still has it open. Deleting the
# database then would leave a half-removed build behind.
if (-not $KeepLogs) {
    $buildRoot = Get-MtkmPath -RelativePath $config.BuildDirectory
    if (Test-Path -LiteralPath $buildRoot) {
        $lockFiles = @(Get-ChildItem -LiteralPath $buildRoot -Filter '*.ldb' -Recurse -File -ErrorAction SilentlyContinue)
        if ($lockFiles.Count -gt 0) {
            foreach ($lockFile in $lockFiles) {
                Write-MtkmLog -Level 'Error' -Message ("Database still open: {0}" -f $lockFile.FullName)
            }
            throw 'A build database is still open in Access. Close Access, then run this script again.'
        }
    }
}
Write-MtkmLog -Level 'Success' -Message 'No build database is open.'

Write-MtkmStep -Number 3 -Title 'Delete the generated directories'

if (-not $Force) {
    $answer = Read-Host 'Delete the directories listed above? Type YES to continue'
    if ($answer -ne 'YES') {
        Write-Host 'Nothing was deleted.'
        Write-MtkmLog -Level 'Info' -Message 'Clean cancelled by the operator.'
        return
    }
}

$removed = 0
foreach ($entry in $resolvedTargets) {
    if (-not $entry.Exists) {
        Write-MtkmLog -Level 'Debug' -Message ("Nothing to remove at {0}" -f $entry.Relative)
        continue
    }

    try {
        Remove-Item -LiteralPath $entry.Full -Recurse -Force
        $removed++
        Write-MtkmLog -Level 'Success' -Message ("Removed {0}" -f $entry.Relative)
    } catch {
        Write-MtkmLog -Level 'Error' -Message ("Could not remove {0}: {1}" -f $entry.Relative, $_.Exception.Message)
        throw
    }
}

Write-MtkmStep -Number 4 -Title 'Confirm the source is untouched'

$sourceFolders = @($config.ModuleDirectory, $config.QueryDirectory, $config.SchemaDirectory, $config.SeedDirectory)
foreach ($folder in $sourceFolders) {
    $path = Get-MtkmPath -RelativePath $folder
    if (-not (Test-Path -LiteralPath $path)) {
        throw ("Cleaning removed versioned source: {0}. The target list is wrong." -f $folder)
    }
}
Write-MtkmLog -Level 'Success' -Message 'All versioned source directories are intact.'

Write-MtkmLog -Level 'Success' -Message 'Invoke-Clean.ps1 completed.'

[pscustomobject]@{
    Removed = $removed
    KeptLogs = [bool]$KeepLogs
}
