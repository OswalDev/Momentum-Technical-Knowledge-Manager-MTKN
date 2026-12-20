$ErrorActionPreference = 'Continue'
$log = New-Object System.Collections.Generic.List[string]
function Add-Line([string]$text) { $log.Add($text) }
$app = $null
try {
    $dbPath = Join-Path (Get-Location) 'build\20261219-184816-run\MomentumTechnicalKnowledgeManager.accdb'
    Add-Line ('dbPath=' + $dbPath + ' exists=' + (Test-Path $dbPath))
    $app = New-Object -ComObject Access.Application
    $app.Visible = $false
    Add-Line 'Created Access'
    $app.OpenCurrentDatabase($dbPath)
    Add-Line 'Opened database'
    $db = $app.CurrentDb()
    Add-Line ('db null=' + ($null -eq $db))
    foreach ($q in $db.QueryDefs) {
        if ($q.Name -like '*Pending*' -or $q.Name -like '*Report*') {
            Add-Line $q.Name
        }
    }
    Add-Line ('Target query lookup: ' + ($db.QueryDefs | Where-Object { $_.Name -eq 'qryReportDocumentsPendingReview' }).Name)
} catch {
    Add-Line ('ERROR=' + $_.Exception.Message)
} finally {
    if ($app) { try { $app.Quit() } catch {} }
}
$log | Set-Content -LiteralPath 'query-names.tmp.txt' -Encoding UTF8
