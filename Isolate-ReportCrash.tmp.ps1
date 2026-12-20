param(
    [ValidateSet('blank', 'sources', 'fullThird', 'pendingOnly', 'definitions')][string]$Probe = 'blank'
)
$ErrorActionPreference = 'Continue'
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$outFile = "isolate-$Probe-$stamp.tmp.txt"
$log = New-Object System.Collections.Generic.List[string]
function Add-Line([string]$text) { $log.Add($text) }

$sourceDb = Join-Path (Get-Location) 'build\20261219-184816-run\MomentumTechnicalKnowledgeManager.accdb'
$scratchDb = Join-Path (Get-Location) ("scratch-report-{0}.accdb" -f $Probe)
Copy-Item -LiteralPath $sourceDb -Destination $scratchDb -Force
Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Seconds 2

$app = $null
try {
    $app = New-Object -ComObject Access.Application
    $app.Visible = $false
    $app.OpenCurrentDatabase($scratchDb)
    Add-Line 'Opened scratch database'
    $db = $app.CurrentDb()
    if ($null -eq $db) { throw 'CurrentDb is null' }

    switch ($Probe) {
        'blank' {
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
        }
        'sources' {
            $sources = @('qryReportDocumentCatalog', 'qryReportSopRegister', 'qryReportDocumentsPendingReview')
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
        }
        'fullThird' {
            $defs = @(
                @{ Name = 'rptDocumentCatalogue'; Source = 'qryReportDocumentCatalog' },
                @{ Name = 'rptSopRegister'; Source = 'qryReportSopRegister' },
                @{ Name = 'rptReviewAgenda'; Source = 'qryReportDocumentsPendingReview' }
            )
            foreach ($def in $defs) {
                Add-Line ('C: creating ' + $def.Name)
                New-ProbeReport -App $app -Db $db -Name $def.Name -Source $def.Source -Log $log
            }
        }
        'pendingOnly' {
            New-ProbeReport -App $app -Db $db -Name 'rptPendingOnly' -Source 'qryReportDocumentsPendingReview' -Log $log
        }
        'definitions' {
            Add-Line 'QueryDef check'
            foreach ($q in $db.QueryDefs) {
                if ($q.Name -like 'qryReport*') { Add-Line ($q.Name + ' SQL length=' + $q.SQL.Length) }
            }
        }
    }
} catch {
    Add-Line ('ERROR=' + $_.Exception.Message)
} finally {
    if ($app) {
        try { $app.CloseCurrentDatabase() } catch { Add-Line ('close error=' + $_.Exception.Message) }
        try { $app.Quit() } catch { Add-Line ('quit error=' + $_.Exception.Message) }
    }
}
$log | Set-Content -LiteralPath $outFile -Encoding UTF8
Write-Host ('OUTPUT=' + $outFile)

function New-ProbeReport {
    param([object]$App, [object]$Db, [string]$Name, [string]$Source, [object]$Log)
    $Log.Add('  creating raw report for ' + $Name)
    $report = $App.CreateReport()
    $defaultName = [string]$report.Name
    $Log.Add('  raw name=' + $defaultName)
    $report.Caption = $Name
    $report.RecordSource = $Source
    $report.Width = 15000
    $report.PageHeader = 1
    $report.Section(3).Height = 1260
    $report.Section(0).Height = 360
    $rs = $Db.QueryDefs($Source).OpenRecordset(4)
    $fields = @()
    foreach ($f in $rs.Fields) { $fields += [string]$f.Name }
    $rs.Close()
    $Log.Add('  fields=' + ($fields -join ', '))
    $left = 360
    foreach ($fieldName in $fields) {
        $caption = $App.CreateReportControl($defaultName, 100, 3, '', ("lblHead_{0}" -f $fieldName), $left, 900, 1500, 240)
        $caption.Name = ("lblHead_{0}" -f $fieldName)
        $caption.Caption = $fieldName
        $value = $App.CreateReportControl($defaultName, 109, 0, '', ("txt_{0}" -f $fieldName), $left, 60, 1500, 240)
        $value.Name = ("txt_{0}" -f $fieldName)
        $value.ControlSource = $fieldName
        $left += 1560
    }
    $App.DoCmd.Save(3, $defaultName)
    $App.DoCmd.Close(3, $defaultName, 2)
    $App.DoCmd.Rename($Name, 3, $defaultName)
    $Log.Add('  finished ' + $Name)
}
