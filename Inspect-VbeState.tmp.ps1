$ErrorActionPreference = 'Continue'
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$out = New-Object System.Collections.Generic.List[string]
function Add-Line([string]$line) { $out.Add($line) }

try {
    $app = [Runtime.InteropServices.Marshal]::GetActiveObject('Access.Application')
    $pane = $app.VBE.ActiveCodePane
    $module = $pane.CodeModule
    [int]$startLine = 0
    [int]$startColumn = 0
    [int]$endLine = 0
    [int]$endColumn = 0
    $pane.GetSelection([ref]$startLine, [ref]$startColumn, [ref]$endLine, [ref]$endColumn)
    Add-Line ('Component=' + $module.Name)
    Add-Line ('Selection=' + $startLine + ':' + $startColumn + '-' + $endLine + ':' + $endColumn)
    Add-Line ('TopLine=' + $pane.TopLine)
    try { Add-Line ('Procedure=' + $module.ProcOfLine($startLine, 0)) } catch { Add-Line ('ProcOfLine error=' + $_.Exception.Message) }
    $first = [Math]::Max(1, $startLine - 8)
    $last = [Math]::Min($module.CountOfLines, $startLine + 8)
    for ($line = $first; $line -le $last; $line++) {
        Add-Line ($line.ToString() + ': ' + $module.Lines($line, 1))
    }
} catch {
    Add-Line ('ERROR=' + $_.Exception.Message)
}
$out | Set-Content -LiteralPath ("vbe-state-$stamp.tmp.txt") -Encoding UTF8
Write-Host ("Captured vbe-state-$stamp.tmp.txt")
