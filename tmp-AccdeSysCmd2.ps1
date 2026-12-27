$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$logPath = Join-Path $root 'accde-syscmd2-log.txt'
if (Test-Path -LiteralPath $logPath) { Remove-Item -LiteralPath $logPath -Force }
function Note([string]$t) {
    $line = '[{0:HH:mm:ss}] {1}' -f (Get-Date), $t
    [System.IO.File]::AppendAllText($logPath, $line + [Environment]::NewLine)
}

$state = Get-Content (Join-Path $root 'build\latest-build.json') -Raw | ConvertFrom-Json
[string]$source = (Join-Path $root $state.DatabasePath)
$folder = Split-Path -Parent $source
[string]$inPlace = (Join-Path $folder ([System.IO.Path]::GetFileNameWithoutExtension($source) + '-probe.accde'))
$targetFolder = Join-Path $root 'build\accde-probe'
New-Item -ItemType Directory -Path $targetFolder -Force | Out-Null
[string]$target = (Join-Path $targetFolder 'probe.accde')

foreach ($path in @($inPlace, $target)) {
    if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force }
}

Note ("source " + $source)
Note ("compiled " + $inPlace)
Note ("target " + $target)

Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 800

# msaccess-vcs-build's proven approach: SysCmd through IDispatch (InvokeMember)
# with the arguments typed as strings. Through the Access interop assembly the
# call fails with 7952 "illegal function call".
$access = $null
try {
    $access = New-Object -ComObject Access.Application
    try { $access.AutomationSecurity = 1 } catch { Note ('AutomationSecurity: ' + $_.Exception.Message) }
    Note 'access created'
    $result = $access.GetType().InvokeMember(
        'SysCmd',
        ([System.Reflection.BindingFlags]::InvokeMethod),
        $null,
        $access,
        @(603, $source, $inPlace)
    )
    Note ('SysCmd returned: ' + $result)
    Start-Sleep -Seconds 3
    Note ('compiled exists: ' + (Test-Path -LiteralPath $inPlace))
    if (Test-Path -LiteralPath $inPlace) {
        Note ('compiled size: ' + (Get-Item -LiteralPath $inPlace).Length)
        Move-Item -LiteralPath $inPlace -Destination $target -Force
        Note ('moved to target: ' + (Test-Path -LiteralPath $target))
    }
} catch {
    Note ('ERROR: ' + $_.Exception.Message)
} finally {
    if ($access) {
        try { $access.Quit(2) } catch { }
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($access) } catch { }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
    Start-Sleep -Seconds 1
    Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
}
Note 'done'
