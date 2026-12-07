<#
.SYNOPSIS
    Parses every PowerShell script in the repository with the real PowerShell
    parser and reports syntax diagnostics.

.DESCRIPTION
    A script that does not parse cannot be reviewed, reviewed code is the point of
    keeping the build system in version control, and a broken build script is
    usually discovered at the worst possible moment. This check runs in a second,
    needs no Microsoft Access, and is therefore part of the default test pass.

    The PowerShell parser is authoritative: when it reports no errors the file is
    syntactically valid PowerShell, even if it would still fail at run time.

.PARAMETER RepoRoot
    Repository root. Defaults to two levels above this script.

.OUTPUTS
    PSCustomObject with Success, FileCount, ErrorCount and per-file results.
#>
[CmdletBinding()]
param(
    [string]$RepoRoot
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ([string]::IsNullOrWhiteSpace($RepoRoot)) {
    $RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
}

$results = New-Object System.Collections.Generic.List[object]
$errorCount = 0

$scripts = @(Get-ChildItem -LiteralPath $RepoRoot -Filter '*.ps1' -Recurse -File |
    Where-Object { $_.FullName -notmatch '\\build\\|\\dist\\|\\logs\\' })

foreach ($script in $scripts) {
    $tokens = $null
    $parseErrors = $null

    [void][System.Management.Automation.Language.Parser]::ParseFile(
        $script.FullName,
        [ref]$tokens,
        [ref]$parseErrors)

    $relative = $script.FullName.Substring($RepoRoot.TrimEnd('\').Length).TrimStart('\')
    $count = @($parseErrors).Count
    $lineCount = @(Get-Content -LiteralPath $script.FullName).Count

    $results.Add([pscustomobject]@{
        File       = $relative
        LineCount  = $lineCount
        ErrorCount = $count
        Errors     = @($parseErrors)
    })

    if ($count -eq 0) {
        Write-Host ("PASS  {0,-52} {1,4} lines" -f $relative, $lineCount)
    } else {
        $errorCount += $count
        Write-Host ("FAIL  {0,-52} {1} error(s)" -f $relative, $count) -ForegroundColor Red
        foreach ($parseError in $parseErrors) {
            Write-Host ("        line {0}: {1}" -f $parseError.Extent.StartLineNumber, $parseError.Message) -ForegroundColor Red
        }
    }
}

Write-Host ''
if ($errorCount -eq 0) {
    Write-Host ("Script syntax: {0} file(s) parsed, no errors." -f $scripts.Count) -ForegroundColor Green
} else {
    Write-Host ("Script syntax: {0} error(s) across {1} file(s)." -f $errorCount, $scripts.Count) -ForegroundColor Red
}

[pscustomobject]@{
    Success    = ($errorCount -eq 0)
    FileCount  = $scripts.Count
    ErrorCount = $errorCount
    Results    = $results
}
