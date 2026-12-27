param(
    [Parameter(Mandatory)][string]$DatabasePath,
    [Parameter(Mandatory)][string]$ReadyFile,
    [Parameter(Mandatory)][string]$LogFile
)
$ErrorActionPreference = 'Stop'

function Write-MakeLog([string]$text) {
    Add-Content -LiteralPath $LogFile -Value ('[make {0:HH:mm:ss}] {1}' -f (Get-Date), $text)
}

$app = $null
try {
    $app = New-Object -ComObject Access.Application
    $app.Visible = $true
    $app.OpenCurrentDatabase($DatabasePath)
    Write-MakeLog 'database open'

    Set-Content -LiteralPath $ReadyFile -Value 'ready'
    Write-MakeLog 'calling RunCommand(7) - will block until the dialog is answered'
    $app.DoCmd.RunCommand(7)
    Write-MakeLog 'RunCommand returned'

    try { $app.CloseCurrentDatabase() } catch { Write-MakeLog ('close: ' + $_.Exception.Message) }
    try { $app.Quit(2) } catch { Write-MakeLog ('quit: ' + $_.Exception.Message) }
    Write-MakeLog 'access quit'
} catch {
    Write-MakeLog ('ERROR: ' + $_.Exception.Message)
} finally {
    if ($app) {
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch { }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}
