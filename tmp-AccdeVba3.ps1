$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$logPath = Join-Path $root 'accde-vba3-log.txt'
if (Test-Path -LiteralPath $logPath) { Remove-Item -LiteralPath $logPath -Force }
function Note([string]$t) {
    $line = '[{0:HH:mm:ss}] {1}' -f (Get-Date), $t
    [System.IO.File]::AppendAllText($logPath, $line + [Environment]::NewLine)
}

$state = Get-Content (Join-Path $root 'build\latest-build.json') -Raw | ConvertFrom-Json
$source = Join-Path $root $state.DatabasePath
$sourceFolder = Split-Path -Parent $source
$baseName = [System.IO.Path]::GetFileNameWithoutExtension($source)
$tempCopy = Join-Path $sourceFolder ($baseName + '-Temp.accdb')
$compiledInPlace = Join-Path $sourceFolder ($baseName + '-probe.accde')
$targetFolder = Join-Path $root 'build\accde-probe'
New-Item -ItemType Directory -Path $targetFolder -Force | Out-Null
$target = Join-Path $targetFolder 'probe.accde'
$worker = Join-Path $sourceFolder 'accde-worker.accdb'

foreach ($path in @($tempCopy, $compiledInPlace, $target, $worker)) {
    if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force }
}

Note ("source      " + $source)
Note ("temp copy   " + $tempCopy)
Note ("compiled    " + $compiledInPlace)
Note ("target      " + $target)
Note ("worker      " + $worker)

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

# DevHut recipe: the database being converted is a throw-away copy in the same
# folder as the result, and SysCmd 603 runs on a fresh Access instance.
$codeTemplate = @'
Public Function Ping() As String
    Ping = "pong"
End Function

Public Function MakeAccde() As Boolean
    On Error GoTo Failed
    Dim fso As Object
    Dim other As Object
    Const msoAutomationSecurityLow = 1
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists("{TEMPSOURCE}") Then fso.DeleteFile "{TEMPSOURCE}"
    fso.CopyFile "{SOURCE}", "{TEMPSOURCE}", True
    Set other = CreateObject("Access.Application")
    other.AutomationSecurity = msoAutomationSecurityLow
    other.SysCmd 603, "{TEMPSOURCE}", "{COMPILED}"
    DoEvents
    other.Quit 2
    Set other = Nothing
    On Error Resume Next
    If fso.FileExists("{TEMPSOURCE}") Then fso.DeleteFile "{TEMPSOURCE}"
    On Error GoTo 0
    MakeAccde = fso.FileExists("{COMPILED}")
    Exit Function
Failed:
    MakeAccde = False
End Function
'@

$code = $codeTemplate.
    Replace('{SOURCE}', $source).
    Replace('{TEMPSOURCE}', $tempCopy).
    Replace('{COMPILED}', $compiledInPlace)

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
    Note ('compiled exists: ' + (Test-Path -LiteralPath $compiledInPlace))
    Note ('temp copy exists: ' + (Test-Path -LiteralPath $tempCopy))
    if (Test-Path -LiteralPath $compiledInPlace) {
        Note ('compiled size: ' + (Get-Item -LiteralPath $compiledInPlace).Length)
        Move-Item -LiteralPath $compiledInPlace -Destination $target -Force
        Note ('moved to target: ' + (Test-Path -LiteralPath $target))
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
