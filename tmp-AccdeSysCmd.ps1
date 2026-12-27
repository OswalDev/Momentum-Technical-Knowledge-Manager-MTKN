$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$lines = New-Object System.Collections.Generic.List[string]
function Note([string]$t) { $lines.Add($t) }

$state = Get-Content (Join-Path $root 'build\latest-build.json') -Raw | ConvertFrom-Json
$source = Join-Path $root $state.DatabasePath
$targetDir = Join-Path $root 'build\accde-probe'
New-Item -ItemType Directory -Path $targetDir -Force | Out-Null
$target = Join-Path $targetDir 'probe.accde'
if (Test-Path -LiteralPath $target) { Remove-Item -LiteralPath $target -Force }

Note ("source: " + $source)
Note ("target: " + $target)

Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 800

$app = $null
try {
    $app = New-Object -ComObject Access.Application
    $app.AutomationSecurity = 1        # msoAutomationSecurityLow
    Note 'access application created (no database open)'

    # The Access primary interop assembly types SysCmd's first argument as the
    # AcSysCmdAction enum, which does not declare 603, so a plain 603 is refused.
    # An enum value can still be built for an undeclared number: AcSysCmdAction
    # 603 is the undocumented "create mde/accde" action.
    $actionType = $null
    try { $actionType = [Microsoft.Office.Interop.Access.AcSysCmdAction] }
    catch {
        try { Add-Type -AssemblyName 'Microsoft.Office.Interop.Access'; $actionType = [Microsoft.Office.Interop.Access.AcSysCmdAction] }
        catch { Note ('interop type unavailable: ' + $_.Exception.Message) }
    }

    if ($actionType) {
        $action = [Enum]::ToObject($actionType, 603)
        Note ('action value: ' + [int]$action)
        $result = $app.SysCmd($action, $source, $target)
    } else {
        $result = $app.SysCmd(603, $source, $target)
    }
    Note ("SysCmd(603) returned: " + $result)
    Start-Sleep -Seconds 3
    try { $app.Quit(2) } catch { Note ('quit: ' + $_.Exception.Message) }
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

$exists = Test-Path -LiteralPath $target
Note ("target exists: " + $exists)
if ($exists) { Note ("target size: " + (Get-Item -LiteralPath $target).Length) }

$lines | Set-Content -LiteralPath (Join-Path $root 'accde-result.txt') -Encoding UTF8
$lines | ForEach-Object { Write-Output $_ }
