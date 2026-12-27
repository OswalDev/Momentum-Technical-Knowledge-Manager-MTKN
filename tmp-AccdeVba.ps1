$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$lines = New-Object System.Collections.Generic.List[string]
function Note([string]$t) { $lines.Add($t) }

$state = Get-Content (Join-Path $root 'build\latest-build.json') -Raw | ConvertFrom-Json
$source = Join-Path $root $state.DatabasePath
$probeDir = Join-Path $root 'build\accde-probe'
New-Item -ItemType Directory -Path $probeDir -Force | Out-Null
$target = Join-Path $probeDir 'probe.accde'
if (Test-Path -LiteralPath $target) { Remove-Item -LiteralPath $target -Force }

# The worker must sit in a folder Access trusts: in an untrusted folder Access
# disables the VBA, and Application.Run then reports "cannot find the
# procedure 'MakeAccde.'". The folder of the build being converted was made a
# trusted location before this probe ran.
$workerFolder = Split-Path -Parent $source
$worker = Join-Path $workerFolder 'accde-worker.accdb'
if (Test-Path -LiteralPath $worker) { Remove-Item -LiteralPath $worker -Force }

Note ("source: " + $source)
Note ("target: " + $target)
Note ("worker: " + $worker)

Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 800

# 1. an empty ACCDB for the worker module (DAO, no Access UI)
$engine = $null
$db = $null
try {
    $engine = New-Object -ComObject DAO.DBEngine.120
    $db = $engine.Workspaces.Item(0).CreateDatabase($worker, ';LANGID=0x0409;CP=1252;COUNTRY=0')
    $db.Close()
    Note 'worker database created'
} catch {
    Note ('worker create ERROR: ' + $_.Exception.Message)
} finally {
    if ($db) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($db) }
    if ($engine) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($engine) }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# No Option Compare / Option Explicit here: a new standard module created
# through the VBE already begins with those two lines, and adding them twice
# does not compile ("There was an error compiling this function").
$code = @'
Public Function Ping() As String
    Ping = "pong"
End Function

Public Function MakeAccde(ByVal sourcePath As String, ByVal targetPath As String) As Boolean
    On Error GoTo Failed
    Dim other As Object
    Set other = CreateObject("Access.Application")
    other.AutomationSecurity = 1
    other.SysCmd 603, sourcePath, targetPath
    other.Quit 2
    Set other = Nothing
    MakeAccde = True
    Exit Function
Failed:
    MakeAccde = False
End Function
'@

$app = $null
try {
    $app = New-Object -ComObject Access.Application
    $app.AutomationSecurity = 1
    $app.Visible = $false
    $app.OpenCurrentDatabase($worker)
    Note 'worker database open in Access'

    $component = $app.VBE.ActiveVBProject.VBComponents.Add(1)
    $component.Name = 'modAccde'
    $component.CodeModule.AddFromString($code)
    Note 'module added'

    foreach ($c in $app.VBE.ActiveVBProject.VBComponents) {
        Note ('  component ' + $c.Name + ' type=' + $c.Type + ' lines=' + $c.CodeModule.CountOfLines)
    }

    # 126 = acCmdCompileAndSaveAllModules, the same command Build-Modules.ps1
    # uses.
    try { $app.RunCommand(126); Note 'compile command sent' }
    catch { Note ('compile: ' + $_.Exception.Message) }

    # Save and reopen: a module added through the VBE is in memory only until
    # the database is saved.
    try { $app.CloseCurrentDatabase() } catch { Note ('close: ' + $_.Exception.Message) }
    $app.OpenCurrentDatabase($worker)
    Note 'worker reopened'

    try { $pong = $app.Eval('Ping()'); Note ('Eval Ping() -> ' + $pong) }
    catch { Note ('Eval Ping() error: ' + $_.Exception.Message) }

    # The Access PIA declares Application.Run's arguments as `ref object`, so
    # PowerShell requires [ref] for them.
    $runSource = $source
    $runTarget = $target
    $result = $app.Run('MakeAccde', [ref]$runSource, [ref]$runTarget)
    Note ('Application.Run returned: ' + $result)
    Start-Sleep -Seconds 3

    try { $app.CloseCurrentDatabase() } catch { Note ('close: ' + $_.Exception.Message) }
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

$resultPath = Join-Path $root ('accde-vba-result-' + (Get-Date -Format 'HHmmss') + '.txt')
$lines | Set-Content -LiteralPath $resultPath -Encoding UTF8
$lines | ForEach-Object { Write-Output $_ }
