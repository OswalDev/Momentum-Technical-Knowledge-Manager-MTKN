$ErrorActionPreference = 'Continue'
$outputFile = Join-Path (Get-Location) 'access-failure-state.tmp.txt'
$lines = New-Object System.Collections.Generic.List[string]
function Add-Line([string]$text) { $lines.Add($text) }

Add-Line '=== WINDOWS ==='
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
$root = [System.Windows.Automation.AutomationElement]::RootElement
$condition = New-Object System.Windows.Automation.PropertyCondition(
    [System.Windows.Automation.AutomationElement]::ControlTypeProperty,
    [System.Windows.Automation.ControlType]::Window)
$windows = $root.FindAll([System.Windows.Automation.TreeScope]::Children, $condition)
foreach ($window in $windows) {
    $windowPid = $window.Current.ProcessId
    if (-not (Get-Process -Id $windowPid -ErrorAction SilentlyContinue)) { continue }
    Add-Line ('WINDOW PID=' + $windowPid + ' NAME=' + $window.Current.Name)
    $descendants = $window.FindAll(
        [System.Windows.Automation.TreeScope]::Descendants,
        [System.Windows.Automation.Condition]::TrueCondition)
    foreach ($element in $descendants) {
        $text = [string]$element.Current.Name
        if ($text.Length -gt 0) {
            Add-Line ('  ' + $element.Current.ControlType.ProgrammaticName + ' | ' + $text)
        }
    }
}

Add-Line '=== REFERENCES ==='
try {
    $access = [Runtime.InteropServices.Marshal]::GetActiveObject('Access.Application')
    foreach ($reference in $access.VBE.ActiveVBProject.References) {
        Add-Line ($reference.Name + ' | Broken=' + $reference.IsBroken + ' | ' + $reference.FullPath)
    }
} catch {
    Add-Line ('Reference inspection failed: ' + $_.Exception.Message)
}

$lines | Set-Content -LiteralPath $outputFile -Encoding UTF8
