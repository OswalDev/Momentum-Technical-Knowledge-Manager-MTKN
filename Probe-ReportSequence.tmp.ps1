$ErrorActionPreference = 'Continue'
$log = New-Object System.Collections.Generic.List[string]
function Add-Line([string]$text) { $log.Add($text) }

Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Seconds 2

$dbPath = Join-Path (Get-Location) 'build\20261219-184816-run\MomentumTechnicalKnowledgeManager.accdb'
$app = $null
try {
    $app = New-Object -ComObject Access.Application
    $app.Visible = $false
    $app.OpenCurrentDatabase($dbPath)
    Add-Line 'Opened database'

    $db = $app.CurrentDb()
    Add-Line ('db null=' + ($null -eq $db))
    if ($null -eq $db) { throw 'CurrentDb is null' }

    Add-Line '=== Probe A: 5 blank reports ==='
    for ($i = 1; $i -le 5; $i++) {
        $report = $app.CreateReport()
        $name = [string]$report.Name
        Add-Line ('A' + $i + ': created ' + $name)
        $app.DoCmd.Save(3, $name)
        $app.DoCmd.Close(3, $name, 2)
        $app.DoCmd.Rename(('probeBlank' + $i), 3, $name)
        $app.DoCmd.DeleteObject(3, ('probeBlank' + $i))
        Add-Line ('A' + $i + ': saved/renamed/deleted')
    }

    Add-Line '=== Probe B: record sources only ==='
    $sources = @('qryReportDocumentCatalog', 'qryReportSopRegister', 'qryReportDocumentsPendingReview', 'qryReportDocumentsPendingReview', 'qryReportDocumentCatalog')
    for ($i = 0; $i -lt $sources.Count; $i++) {
        $source = $sources[$i]
        $report = $app.CreateReport()
        $name = [string]$report.Name
        Add-Line ('B' + $i + ': created ' + $name + ' for ' + $source)
        $report.RecordSource = $source
        $report.Caption = 'Probe'
        $app.DoCmd.Save(3, $name)
        Add-Line ('B' + $i + ': saved')
        $app.DoCmd.Close(3, $name, 2)
        $app.DoCmd.Rename(('probeSource' + $i), 3, $name)
        $app.DoCmd.DeleteObject(3, ('probeSource' + $i))
        Add-Line ('B' + $i + ': done')
    }

    Add-Line '=== Probe C: full third report ==='
    $rs = $db.QueryDefs('qryReportDocumentsPendingReview').OpenRecordset(4)
    $fields = @()
    foreach ($f in $rs.Fields) { $fields += [string]$f.Name }
    $rs.Close()
    Add-Line ('Fields: ' + ($fields -join ', '))

    $report = $app.CreateReport()
    $name = [string]$report.Name
    Add-Line ('C: created ' + $name)
    $report.Caption = 'Review agenda'
    $report.RecordSource = 'qryReportDocumentsPendingReview'
    $report.Width = 15000
    $report.PageHeader = 1
    $report.Section(3).Height = 1260
    $report.Section(0).Height = 360
    Add-Line 'C: bands set'

    $left = 360
    $columnWidth = 1500
    foreach ($fieldName in $fields) {
        Add-Line ('C: controls for ' + $fieldName)
        $caption = $app.CreateReportControl($name, 100, 3, '', ("lblHead_{0}" -f $fieldName), $left, 900, $columnWidth, 240)
        $caption.Name = ("lblHead_{0}" -f $fieldName)
        $caption.Caption = $fieldName
        $caption.FontName = 'Segoe UI'
        $caption.FontSize = 8
        $caption.FontBold = $true

        $value = $app.CreateReportControl($name, 109, 0, '', ("txt_{0}" -f $fieldName), $left, 60, $columnWidth, 240)
        $value.Name = ("txt_{0}" -f $fieldName)
        $value.ControlSource = $fieldName
        $value.FontName = 'Segoe UI'
        $value.FontSize = 9
        $left += ($columnWidth + 60)
    }
    Add-Line 'C: all controls added'
    $app.DoCmd.Save(3, $name)
    Add-Line 'C: saved'
} catch {
    Add-Line ('ERROR=' + $_.Exception.Message)
    Add-Line ('ERROR TYPE=' + $_.Exception.GetType().FullName)
} finally {
    if ($app) {
        try { $app.CloseCurrentDatabase() } catch { Add-Line ('close error=' + $_.Exception.Message) }
        try { $app.Quit() } catch { Add-Line ('quit error=' + $_.Exception.Message) }
    }
}
$log | Set-Content -LiteralPath 'probe-report-sequence.tmp.txt' -Encoding UTF8
