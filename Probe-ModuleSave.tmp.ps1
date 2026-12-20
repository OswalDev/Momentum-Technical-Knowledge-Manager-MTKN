$ErrorActionPreference = 'Continue'
$out = New-Object System.Collections.Generic.List[string]
function Add-Line([string]$text) { $out.Add($text) }

$watcherJob = Start-Job -ScriptBlock {
    Add-Type -AssemblyName UIAutomationClient
    Add-Type -AssemblyName UIAutomationTypes
    $log = New-Object System.Collections.Generic.List[string]
    $root = [System.Windows.Automation.AutomationElement]::RootElement
    $end = (Get-Date).AddSeconds(120)
    while ((Get-Date) -lt $end) {
        $found = $false
        $windows = $root.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)
        foreach ($window in $windows) {
            if ([string]$window.Current.Name -ne 'Save As') { continue }
            $proc = Get-Process -Id $window.Current.ProcessId -ErrorAction SilentlyContinue
            if (-not $proc -or $proc.ProcessName -ne 'MSACCESS') { continue }
            $found = $true
            $log.Add(('Seen Save As at ' + (Get-Date).ToString('HH:mm:ss')))
            $cancel = $window.FindFirst(
                [System.Windows.Automation.TreeScope]::Descendants,
                (New-Object System.Windows.Automation.PropertyCondition(
                    [System.Windows.Automation.AutomationElement]::NameProperty, 'Cancel')))
            if ($cancel) {
                $pattern = $null
                if ($cancel.TryGetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern, [ref]$pattern)) {
                    $pattern.Invoke()
                    $log.Add('Clicked Cancel')
                }
            }
        }
        if ($found) { break }
        Start-Sleep -Milliseconds 500
    }
    $log
}

$source = Join-Path (Get-Location) 'build\20261220-113735-run\MomentumTechnicalKnowledgeManager.accdb'
$scratch = Join-Path (Get-Location) 'scratch-module-save.accdb'
Copy-Item -LiteralPath $source -Destination $scratch -Force
Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Seconds 2

$app = $null
try {
    $app = New-Object -ComObject Access.Application
    $app.Visible = $false
    $app.OpenCurrentDatabase($scratch)
    $project = $app.VBE.ActiveVBProject
    Add-Line ('Project=' + $project.Name)

    $removed = 0
    foreach ($component in @($project.VBComponents)) {
        if ([int]$component.Type -eq 1) { $project.VBComponents.Remove($component); $removed++ }
    }
    Add-Line ('Removed ' + $removed)

    foreach ($file in @(Get-ChildItem 'src\modules\*.bas' | Sort-Object Name)) {
        $c = $project.VBComponents.Import($file.FullName)
        Add-Line ('Imported ' + $c.Name)
    }

    $app.RunCommand(126)
    Add-Line 'Compiled'

    # acModule = 5. Save each imported module explicitly so VBE marks it clean.
    foreach ($component in @($project.VBComponents)) {
        if ([int]$component.Type -ne 1) { continue }
        $name = [string]$component.Name
        try {
            $app.DoCmd.Save(5, $name)
            Add-Line ('Saved module ' + $name)
        } catch {
            Add-Line ('Save module ' + $name + ' error=' + $_.Exception.Message)
        }
    }

    Add-Line 'Calling CloseCurrentDatabase'
    $app.CloseCurrentDatabase()
    Add-Line 'Closed database'
    $app.Quit()
    $app = $null
    Add-Line 'Quit'
} catch {
    Add-Line ('ERROR=' + $_.Exception.Message)
} finally {
    if ($app) { try { $app.Quit(2) } catch {} }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    Start-Sleep -Seconds 2
    $remaining = @(Get-Process MSACCESS -ErrorAction SilentlyContinue)
    Add-Line ('Remaining Access=' + $remaining.Count)
}
$out | Set-Content -LiteralPath 'probe-module-save.tmp.txt' -Encoding UTF8

$watcher = Receive-Job -Job $watcherJob -Wait -AutoRemoveJob
$watcher | Set-Content -LiteralPath 'probe-module-watcher.tmp.txt' -Encoding UTF8
