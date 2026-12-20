$ErrorActionPreference = 'Continue'
$log = New-Object System.Collections.Generic.List[string]
function Add-Line([string]$text) { $log.Add($text) }

$source = Join-Path (Get-Location) 'build\20261219-184816-run\MomentumTechnicalKnowledgeManager.accdb'
$scratch = Join-Path (Get-Location) 'scratch-per-report-cleanup.accdb'
Copy-Item -LiteralPath $source -Destination $scratch -Force
Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Seconds 2

function Release-Com([object]$ComObject) {
    if ($null -ne $ComObject -and [System.Runtime.InteropServices.Marshal]::IsComObject($ComObject)) {
        try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($ComObject) } catch {}
    }
}

for ($i = 1; $i -le 3; $i++) {
    Add-Line ('Iteration ' + $i)
    $app = $null
    $db = $null
    $report = $null
    try {
        $app = New-Object -ComObject Access.Application
        $app.Visible = $false
        $app.OpenCurrentDatabase($scratch)
        Add-Line ('  opened; app pid=' + (Get-Process MSACCESS | Select-Object -First 1 -ExpandProperty Id))
        $db = $app.CurrentDb()
        $report = $app.CreateReport()
        $defaultName = [string]$report.Name
        $report.Caption = ('Probe ' + $i)
        $report.RecordSource = 'qryReportDocumentsPendingReview'
        $app.DoCmd.Save(3, $defaultName)
        $app.DoCmd.Close(3, $defaultName, 2)
        $app.DoCmd.Rename(('probeCleanup' + $i), 3, $defaultName)
        Add-Line ('  created ' + $defaultName)
        $app.CloseCurrentDatabase()
        $app.Quit()
    } catch {
        Add-Line ('  ERROR=' + $_.Exception.Message)
    } finally {
        Release-Com $report
        Release-Com $db
        if ($app) {
            try { $app.Quit() } catch {}
            Release-Com $app
        }
        $report = $null
        $db = $null
        $app = $null
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
        Start-Sleep -Seconds 3
        $remaining = @(Get-Process MSACCESS -ErrorAction SilentlyContinue)
        Add-Line ('  remaining Access processes=' + $remaining.Count)
        if ($remaining.Count -gt 0) {
            $remaining | Stop-Process -Force -ErrorAction SilentlyContinue
            Start-Sleep -Seconds 2
            Add-Line '  killed lingering Access processes'
        }
    }
}
$log | Set-Content -LiteralPath 'probe-per-report-cleanup.tmp.txt' -Encoding UTF8
