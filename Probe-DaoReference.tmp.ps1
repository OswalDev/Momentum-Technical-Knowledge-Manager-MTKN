$ErrorActionPreference = 'Continue'
$log = New-Object System.Collections.Generic.List[string]
function Add-Line([string]$text) { $log.Add($text) }

$dbPath = Join-Path (Get-Location) 'scratch-dao-probe.accdb'
Remove-Item -LiteralPath $dbPath -Force -ErrorAction SilentlyContinue
$app = $null
try {
    $app = New-Object -ComObject Access.Application
    $app.Visible = $false
    $app.NewCurrentDatabase($dbPath)
    Add-Line 'Created scratch database'

    try { Add-Line ('IsCompiled property=' + $app.IsCompiled) } catch { Add-Line ('IsCompiled error=' + $_.Exception.Message) }

    Add-Line 'References before:'
    foreach ($r in $app.VBE.ActiveVBProject.References) {
        Add-Line ('  ' + $r.Name + ' | Broken=' + $r.IsBroken + ' | ' + $r.FullPath)
    }

    $daoPath = Join-Path (Split-Path -Parent $app.Path) 'ACEDAO.DLL'
    Add-Line ('DAO candidate=' + $daoPath + ' exists=' + (Test-Path -LiteralPath $daoPath))
    $app.VBE.ActiveVBProject.References.AddFromFile($daoPath) | Out-Null
    Add-Line 'References after:'
    foreach ($r in $app.VBE.ActiveVBProject.References) {
        Add-Line ('  ' + $r.Name + ' | Broken=' + $r.IsBroken + ' | ' + $r.FullPath)
    }

    $mod = $app.VBE.ActiveVBProject.VBComponents.Add(1)
    $mod.Name = 'modDaoProbe'
    $mod.CodeModule.AddFromString("Option Explicit`r`nPublic Function Probe() As DAO.Recordset`r`nEnd Function`r`n")
    $app.RunCommand(126)
    Start-Sleep -Seconds 1
    try { Add-Line ('IsCompiled after=' + $app.IsCompiled) } catch { Add-Line ('IsCompiled after error=' + $_.Exception.Message) }
    $app.CloseCurrentDatabase()
    $app.Quit()
} catch {
    Add-Line ('ERROR=' + $_.Exception.Message)
    if ($app) { try { $app.Quit() } catch {} }
}
$log | Set-Content -LiteralPath 'probe-dao-reference.tmp.txt' -Encoding UTF8
