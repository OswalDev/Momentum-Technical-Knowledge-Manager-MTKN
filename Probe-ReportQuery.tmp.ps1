$ErrorActionPreference = 'Stop'
$dbPath = Join-Path (Get-Location) 'build\20261219-184816-run\MomentumTechnicalKnowledgeManager.accdb'
$log = New-Object System.Collections.Generic.List[string]
function Add-Line([string]$text) { $log.Add($text) }

$app = $null
try {
    $app = New-Object -ComObject Access.Application
    $app.Visible = $false
    $app.OpenCurrentDatabase($dbPath)
    $db = $app.CurrentDb()

    Add-Line '=== Query fields ==='
    $rs = $db.QueryDefs('qryReportDocumentsPendingReview').OpenRecordset(4)
    try {
        Add-Line ('Fields.Count=' + $rs.Fields.Count)
        foreach ($f in $rs.Fields) { Add-Line ('  ' + $f.Name + ' type=' + $f.Type + ' size=' + $f.Size) }
        Add-Line ('EOF=' + $rs.EOF)
        if (-not $rs.EOF) {
            Add-Line ('First row values:')
            foreach ($f in $rs.Fields) { Add-Line ('  ' + $f.Name + '=' + [string]$f.Value) }
        }
    } finally { $rs.Close() }

    Add-Line '=== Report creation steps ==='
    $report = $app.CreateReport()
    $name = [string]$report.Name
    Add-Line ('Created report ' + $name)
    $report.Caption = 'Review agenda'
    $report.RecordSource = 'qryReportDocumentsPendingReview'
    $report.Width = 15000
    Add-Line 'Set caption, record source, width'

    $report.PageHeader = 1
    $report.Section(3).Height = 1260
    $report.Section(0).Height = 360
    Add-Line 'Set bands'

    $title = $app.CreateReportControl($name, 100, 3, '', 'lblReportTitle', 360, 120, 9000, 360)
    $title.Name = 'lblReportTitle'
    $title.Caption = 'Review agenda'
    $title.FontName = 'Segoe UI'
    $title.FontSize = 16
    $title.FontBold = $true
    Add-Line 'Added title'

    $note = $app.CreateReportControl($name, 100, 3, '', 'lblReportNote', 360, 520, 9000, 260)
    $note.Name = 'lblReportNote'
    $note.Caption = 'Source note'
    $note.FontName = 'Segoe UI'
    $note.FontSize = 8
    Add-Line 'Added note'

    $fields = @($db.QueryDefs('qryReportDocumentsPendingReview').OpenRecordset(4).Fields | ForEach-Object { $_.Name })
    Add-Line ('Field names: ' + ($fields -join ', '))
    $left = 360
    $columnWidth = 1500
    foreach ($fieldName in $fields) {
        Add-Line ('Adding controls for field: ' + $fieldName)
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
    Add-Line 'All controls added'
    $app.DoCmd.Save(3, $name)
    $app.DoCmd.Close(3, $name, 2)
    $app.DoCmd.DeleteObject(3, $name)
    Add-Line 'Saved and deleted probe report'
} catch {
    Add-Line ('ERROR=' + $_.Exception.Message)
} finally {
    if ($app) { try { $app.CloseCurrentDatabase() } catch {}; try { $app.Quit() } catch {} }
}
$log | Set-Content -LiteralPath 'probe-report-query.tmp.txt' -Encoding UTF8
