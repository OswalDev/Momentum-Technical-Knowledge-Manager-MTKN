$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$logPath = Join-Path $root 'accde-inspect-log.txt'
if (Test-Path -LiteralPath $logPath) { Remove-Item -LiteralPath $logPath -Force }
function Note([string]$t) {
    $line = '[{0:HH:mm:ss}] {1}' -f (Get-Date), $t
    [System.IO.File]::AppendAllText($logPath, $line + [Environment]::NewLine)
}

$state = Get-Content (Join-Path $root 'build\latest-build.json') -Raw | ConvertFrom-Json
[string]$source = (Join-Path $root $state.DatabasePath)
Note ('source ' + $source)

Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 800

$app = $null
try {
    $app = New-Object -ComObject Access.Application
    $app.AutomationSecurity = 1
    $app.Visible = $false
    $app.OpenCurrentDatabase($source)
    Note 'opened'

    $project = $app.VBE.ActiveVBProject
    foreach ($reference in $project.References) {
        Note ('ref ' + $reference.Name + ' | broken=' + $reference.IsBroken + ' | path=' + $reference.FullPath)
    }

    Note 'components:'
    foreach ($component in $project.VBComponents) {
        Note ('  ' + $component.Name + ' type=' + $component.Type + ' lines=' + $component.CodeModule.CountOfLines)
    }

    # Empty procedure scan: a header line immediately followed by End Sub/Function
    foreach ($component in $project.VBComponents) {
        if ([int]$component.Type -ne 1) { continue }
        $moduleCode = $component.CodeModule
        $count = $moduleCode.CountOfLines
        if ($count -lt 2) { continue }
        $text = $moduleCode.Lines(1, $count)
        $moduleLines = $text -split "`r?`n"
        for ($i = 0; $i -lt $moduleLines.Count - 1; $i++) {
            if ($moduleLines[$i] -match '^\s*(Public\s+|Private\s+|Friend\s+)?(Sub|Function)\s+\w+' -and
                $moduleLines[$i + 1] -match '^\s*End\s+(Sub|Function)\b') {
                Note ('EMPTY proc in ' + $component.Name + ': ' + $moduleLines[$i].Trim())
            }
        }
    }
    Note 'scan done'

    try {
        $app.RunCommand(126)
        Note 'compile command returned'
    } catch {
        Note ('compile ERROR: ' + $_.Exception.Message)
    }

    $app.CloseCurrentDatabase()
    $app.Quit(2)
    Note 'quit'
} catch {
    Note ('ERROR: ' + $_.Exception.Message)
} finally {
    if ($app) {
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch { }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
    Start-Sleep -Seconds 1
    Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
}
Note 'done'
