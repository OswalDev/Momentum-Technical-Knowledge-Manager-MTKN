$ErrorActionPreference = 'Continue'
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
$log = New-Object System.Collections.Generic.List[string]
function Add-Line([string]$text) { $log.Add($text) }

$root = [System.Windows.Automation.AutomationElement]::RootElement
$condition = New-Object System.Windows.Automation.PropertyCondition(
    [System.Windows.Automation.AutomationElement]::ControlTypeProperty,
    [System.Windows.Automation.ControlType]::Window)
$windows = $root.FindAll([System.Windows.Automation.TreeScope]::Children, $condition)
foreach ($window in $windows) {
    $pidValue = $window.Current.ProcessId
    $proc = Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $_.Id -eq $pidValue }
    if (-not $proc) { continue }
    Add-Line ('WINDOW PID=' + $pidValue + ' NAME=' + $window.Current.Name)
    $desc = $window.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition)
    foreach ($e in $desc) {
        $name = [string]$e.Current.Name
        if ($name) {
            Add-Line ('  [' + $e.Current.ControlType.ProgrammaticName + '] ' + $name)
        }
    }
}
$log | Set-Content -LiteralPath 'save-as-dialog.tmp.txt' -Encoding UTF8
