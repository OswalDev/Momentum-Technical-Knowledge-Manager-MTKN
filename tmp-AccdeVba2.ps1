$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$logPath = Join-Path $root 'accde-vba2-log.txt'
if (Test-Path -LiteralPath $logPath) { Remove-Item -LiteralPath $logPath -Force }
function Note([string]$t) {
    $line = '[{0:HH:mm:ss}] {1}' -f (Get-Date), $t
    [System.IO.File]::AppendAllText($logPath, $line + [Environment]::NewLine)
}

$state = Get-Content (Join-Path $root 'build\latest-build.json') -Raw | ConvertFrom-Json
$source = Join-Path $root $state.DatabasePath
$target = Join-Path $root 'build\accde-probe\probe.accde'
New-Item -ItemType Directory -Path (Split-Path -Parent $target) -Force | Out-Null
if (Test-Path -LiteralPath $target) { Remove-Item -LiteralPath $target -Force }
$worker = Join-Path (Split-Path -Parent $source) 'accde-worker.accdb'
if (Test-Path -LiteralPath $worker) { Remove-Item -LiteralPath $worker -Force }

Note ("source " + $source)
Note ("target " + $target)
Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 800

$engine = $null
$db = $null
try {
    $engine = New-Object -ComObject DAO.DBEngine.120
    $db = $engine.Workspaces.Item(0).CreateDatabase($worker, ';LANGID=0x0409;CP=1252;COUNTRY=0')
    $db.Close()
    Note 'worker created'
} catch { Note ('create ERROR: ' + $_.Exception.Message) }
finally {
    if ($db) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($db) }
    if ($engine) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($engine) }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# The paths are baked into the VBA instead of passed as arguments:
# Application.Run with arguments through COM fails with
# DISP_E_TYPEMISMATCH (its parameters are `ref object`).
$codeTemplate = @'
Public Function Ping() As String
    Ping = "pong"
End Function

Public Function MakeAccde() As Boolean
    On Error GoTo Failed
    Dim other As Object
    Set other = CreateObject("Access.Application")
    other.AutomationSecurity = 1
    other.SysCmd 603, "{SOURCE}", "{TARGET}"
    other.Quit 2
    Set other = Nothing
    MakeAccde = True
    Exit Function
Failed:
    MakeAccde = False
End Function
'@

$code = $codeTemplate.Replace('{SOURCE}', $source).Replace('{TARGET}', $target)

$app = $null
try {
    $app = New-Object -ComObject Access.Application
    $app.AutomationSecurity = 1
    $app.Visible = $false
    $app.OpenCurrentDatabase($worker)
    Note 'worker open'

    $component = $app.VBE.ActiveVBProject.VBComponents.Add(1)
    $component.Name = 'modAccde'
    $component.CodeModule.AddFromString($code)
    Note ('module added, lines=' + $component.CodeModule.CountOfLines)

    $app.RunCommand(126)
    Note 'compile command sent'

    try { $pong = $app.Eval('Ping()'); Note ('Eval Ping() -> ' + $pong) }
    catch { Note ('Eval Ping() error: ' + $_.Exception.Message) }

    Note 'calling MakeAccde'
    $result = $app.Eval('MakeAccde()')
    Note ('MakeAccde returned: ' + $result)
    Start-Sleep -Seconds 2
    Note ('target exists: ' + (Test-Path -LiteralPath $target))
    if (Test-Path -LiteralPath $target) { Note ('target size: ' + (Get-Item -LiteralPath $target).Length) }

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
