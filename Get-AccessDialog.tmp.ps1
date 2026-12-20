$ErrorActionPreference = 'Continue'
Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Seconds 2

$db = Join-Path (Get-Location) 'build\20261219-113609-run\MomentumTechnicalKnowledgeManager.accdb'
$app = New-Object -ComObject Access.Application
$app.Visible = $true
$app.OpenCurrentDatabase($db)
Start-Sleep -Seconds 8

Write-Host ('Access PID=' + (Get-Process MSACCESS | Select-Object -First 1 -ExpandProperty Id))
Write-Host ('Main title=' + (Get-Process MSACCESS | Select-Object -First 1 -ExpandProperty MainWindowTitle))

Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
$root = [System.Windows.Automation.AutomationElement]::RootElement
$condition = New-Object System.Windows.Automation.PropertyCondition(
    [System.Windows.Automation.AutomationElement]::ControlTypeProperty,
    [System.Windows.Automation.ControlType]::Window)
$windows = $root.FindAll([System.Windows.Automation.TreeScope]::Children, $condition)
foreach ($window in $windows) {
    $pidValue = $window.Current.ProcessId
    $accessProcess = Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $_.Id -eq $pidValue }
    if (-not $accessProcess) { continue }
    Write-Host ('WINDOW: ' + $window.Current.Name)
    $all = $window.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition)
    foreach ($element in $all) {
        $name = $element.Current.Name
        if ($name) {
            Write-Host ('  [' + $element.Current.ControlType.ProgrammaticName + '] ' + $name)
        }
    }
}
