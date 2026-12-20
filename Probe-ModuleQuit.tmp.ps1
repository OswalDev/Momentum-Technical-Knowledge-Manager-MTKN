$ErrorActionPreference = 'Continue'
$out = New-Object System.Collections.Generic.List[string]
function Add-Line([string]$text) { $out.Add($text) }

$source = Join-Path (Get-Location) 'build\20261220-113735-run\MomentumTechnicalKnowledgeManager.accdb'
$scratch = Join-Path (Get-Location) 'scratch-module-quit.accdb'
Copy-Item -LiteralPath $source -Destination $scratch -Force
Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Seconds 2

$app = $null
try {
    $app = New-Object -ComObject Access.Application
    $app.Visible = $false
    $app.OpenCurrentDatabase($scratch)
    $project = $app.VBE.ActiveVBProject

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

    $app.DoCmd.RunCommand(321)
    Add-Line 'Ran acCmdSaveAllModules'

    # Skip CloseCurrentDatabase: it is the call that raises the VBE Save As
    # dialog. Quit with save-none after the explicit module save.
    $app.Quit(2)
    $app = $null
    Add-Line 'Quit without CloseCurrentDatabase'
} catch {
    Add-Line ('ERROR=' + $_.Exception.Message)
} finally {
    if ($app) { try { $app.Quit(2) } catch {} }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    Start-Sleep -Seconds 3
    $remaining = @(Get-Process MSACCESS -ErrorAction SilentlyContinue)
    Add-Line ('Remaining Access=' + $remaining.Count)
    foreach ($p in $remaining) { Add-Line ('  title=' + $p.MainWindowTitle) }
}
$out | Set-Content -LiteralPath 'probe-module-quit.tmp.txt' -Encoding UTF8
