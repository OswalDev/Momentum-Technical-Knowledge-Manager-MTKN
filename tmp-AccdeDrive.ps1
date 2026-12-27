param(
    [Parameter(Mandatory)][string]$DatabasePath,
    [Parameter(Mandatory)][string]$TargetPath,
    [Parameter(Mandatory)][string]$LogFile
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$ready = Join-Path $root 'build\accde-probe\ready.txt'

function Write-DriveLog([string]$text) {
    Add-Content -LiteralPath $LogFile -Value ('[drive {0:HH:mm:ss}] {1}' -f (Get-Date), $text)
}

Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
$AE = [System.Windows.Automation.AutomationElement]
$TS = [System.Windows.Automation.TreeScope]
$ValuePattern = [System.Windows.Automation.ValuePattern]
$InvokePattern = [System.Windows.Automation.InvokePattern]

if (Test-Path -LiteralPath $TargetPath) { Remove-Item -LiteralPath $TargetPath -Force }
if (Test-Path -LiteralPath $ready) { Remove-Item -LiteralPath $ready -Force }
Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 800

$child = Join-Path $root 'tmp-AccdeMake.ps1'
$childProcess = Start-Process -FilePath 'powershell.exe' -WindowStyle Hidden -PassThru -ArgumentList @(
    '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $child,
    '-DatabasePath', $DatabasePath, '-ReadyFile', $ready, '-LogFile', $LogFile
)
Write-DriveLog ('child started pid=' + $childProcess.Id)

# wait for the child to open the database
$deadline = (Get-Date).AddSeconds(40)
while ((Get-Date) -lt $deadline -and -not (Test-Path -LiteralPath $ready)) { Start-Sleep -Milliseconds 400 }
if (-not (Test-Path -LiteralPath $ready)) { Write-DriveLog 'ready file never appeared'; exit 1 }
Write-DriveLog 'child reports the database is open'

$access = $null
$deadline = (Get-Date).AddSeconds(30)
while ((Get-Date) -lt $deadline -and -not $access) {
    $access = Get-Process MSACCESS -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $access) { Start-Sleep -Milliseconds 400 }
}
if (-not $access) { Write-DriveLog 'MSACCESS not running'; exit 1 }
Write-DriveLog ('MSACCESS pid=' + $access.Id)

# wait for a visible #32770 dialog owned by Access
$dialog = $null
$deadline = (Get-Date).AddSeconds(30)
while ((Get-Date) -lt $deadline -and -not $dialog) {
    $condition = New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, [int]$access.Id)
    $windows = $AE::RootElement.FindAll($TS::Children, $condition)
    foreach ($window in $windows) {
        $class = ''
        try { $class = [string]$window.Current.ClassName } catch { }
        if ($class -eq '#32770') { $dialog = $window; break }
    }
    if (-not $dialog) { Start-Sleep -Milliseconds 400 }
}
if (-not $dialog) { Write-DriveLog 'no #32770 dialog appeared'; exit 1 }

Write-DriveLog ('dialog: name=[' + $dialog.Current.Name + '] class=[' + $dialog.Current.ClassName + ']')

$descendants = $dialog.FindAll($TS::Descendants, [System.Windows.Automation.Condition]::TrueCondition)
Write-DriveLog ('descendants: ' + $descendants.Count)
$edits = New-Object System.Collections.Generic.List[object]
$buttons = New-Object System.Collections.Generic.List[object]
foreach ($element in $descendants) {
    $type = ''
    $name = ''
    $automationId = ''
    $class = ''
    try { $type = [string]$element.Current.ControlType.ProgrammaticName } catch { }
    try { $name = [string]$element.Current.Name } catch { }
    try { $automationId = [string]$element.Current.AutomationId } catch { }
    try { $class = [string]$element.Current.ClassName } catch { }
    $patterns = ''
    try { $patterns = (($element.GetSupportedPatterns() | ForEach-Object { $_.ProgrammaticName -replace 'PatternIdentifiers\.Pattern', '' }) -join ',') } catch { }
    Write-DriveLog ('  ' + $type + ' name=[' + $name + '] id=[' + $automationId + '] class=[' + $class + '] patterns=[' + $patterns + ']')
    if ($type -match 'Edit') { $edits.Add($element) }
    if ($type -match 'Button') { $buttons.Add($element) }
}

# set the file name
$edit = $null
foreach ($candidate in $edits) {
    if ($candidate.Current.AutomationId -eq '1001') { $edit = $candidate; break }
}
if (-not $edit -and $edits.Count -gt 0) { $edit = $edits[$edits.Count - 1] }

if (-not $edit) {
    Write-DriveLog 'no edit control found - dialog left open'
} else {
    $valuePattern = $null
    if ($edit.TryGetCurrentPattern($ValuePattern::Pattern, [ref]$valuePattern)) {
        $valuePattern.SetValue($TargetPath)
        Write-DriveLog ('file name set to ' + $TargetPath)
    } else {
        Write-DriveLog 'edit has no ValuePattern'
    }
}

$saveButton = $null
foreach ($button in $buttons) {
    $buttonName = [string]$button.Current.Name
    if ($buttonName -match 'save' -or $buttonName -match 'guardar') { $saveButton = $button; break }
}
if (-not $saveButton) {
    Write-DriveLog 'no Save button found - dialog left open'
} else {
    $invokePattern = $null
    if ($saveButton.TryGetCurrentPattern($InvokePattern::Pattern, [ref]$invokePattern)) {
        $invokePattern.Invoke()
        Write-DriveLog ('clicked [' + $saveButton.Current.Name + ']')
    } else {
        Write-DriveLog 'Save button has no InvokePattern'
    }
}

# wait for the file and for the child to finish
$deadline = (Get-Date).AddSeconds(60)
while ((Get-Date) -lt $deadline -and -not (Test-Path -LiteralPath $TargetPath)) { Start-Sleep -Milliseconds 500 }
Write-DriveLog ('target exists: ' + (Test-Path -LiteralPath $TargetPath))
if (Test-Path -LiteralPath $TargetPath) {
    $item = Get-Item -LiteralPath $TargetPath
    Write-DriveLog ('target size: ' + $item.Length)
}

if (-not $childProcess.WaitForExit(15000)) {
    Write-DriveLog 'child still running after 15 s - stopping it'
    try { Stop-Process -Id $childProcess.Id -Force } catch { }
}
Start-Sleep -Seconds 2
Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Write-DriveLog 'done'
