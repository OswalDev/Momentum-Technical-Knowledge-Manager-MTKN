. (Join-Path $PSScriptRoot 'scripts\lib\Mtkm.Common.ps1')
foreach ($file in @('scripts\Build-All.ps1', 'scripts\Build-Modules.ps1', 'scripts\Build-Reports.ps1', 'scripts\Build-ReportWorker.ps1', 'scripts\Test-Application.ps1')) {
    $errors = @(Test-MtkmPowerShellSyntax -Path (Join-Path $PSScriptRoot $file))
    Write-Host ('{0}: {1} error(s)' -f $file, $errors.Count)
foreach ($parseError in $errors) { Write-Host ('  ' + $parseError.Message) }
}
