<#
.SYNOPSIS
    Generates an HTML preview of the eight MTKM screens from the built database.

.DESCRIPTION
    The forms are specified but not built. What exists is the data behind them: 67 saved
    QueryDefs over 16 tables. This script reads every screen's queries from the ACCDB the
    build produced and writes a single self-contained HTML document showing what each
    screen would display.

    It is a preview of the **data layer**, not a screenshot of the application. The page
    says so at the top, in the document, in the same size type as everything else — a
    reader must not mistake it for evidence that the interface runs.

.PARAMETER Database
    Path to an .accdb. Defaults to the newest build, resolved from build\latest-build.json.

.PARAMETER OutputPath
    Where to write the HTML. Defaults to docs\generated\05-pantallas-preview.html.

.PARAMETER Open
    Opens the generated file in the default browser when it is done.

.EXAMPLE
    .\scripts\Generate-ScreenPreview.ps1 -Open

.NOTES
    Requires the ACE engine (the Access Runtime provides it). Does not require
    Access.Application; nothing here creates a form.
#>
[CmdletBinding()]
param(
    [string]$Database,
    [string]$OutputPath,
    [switch]$Open
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'screen-preview' | Out-Null
Write-MtkmStep -Number 1 -Title 'Resolve the target database'

if ([string]::IsNullOrWhiteSpace($Database)) {
    $pointer = Get-MtkmPath -RelativePath 'build\latest-build.json'
    if (Test-Path -LiteralPath $pointer) {
        $Database = [string](Get-Content -LiteralPath $pointer -Raw | ConvertFrom-Json).DatabasePath
    }
}
if (-not $Database -or -not (Test-Path -LiteralPath $Database)) {
    throw 'No built database found. Run scripts\Build-All.ps1 first, or pass -Database with an existing file.'
}
$databasePath = (Resolve-Path -LiteralPath $Database).Path
Write-MtkmLog -Level 'Info' -Message ("Target database: {0}" -f $databasePath)

Write-MtkmStep -Number 2 -Title 'Read every screen from the database'

$appTitle = 'MTKM'
$screens = @()
$sectionCount = 0
$failedSections = 0

$session = New-MtkmAceSession
try {
    $db = Open-MtkmAceDatabase -Session $session -Path $databasePath

    # The application title lives in tblSettings; read it rather than hard-coding it.
    $settings = $db.QueryDefs('qrySettingsList').OpenRecordset(4)
    try {
        while (-not $settings.EOF) {
            if ([string]$settings.Fields('SettingKey').Value -eq 'ApplicationTitle') {
                $appTitle = [string]$settings.Fields('SettingValue').Value
                break
            }
            $settings.MoveNext()
        }
    } finally {
        $settings.Close()
    }

    foreach ($definition in (Get-MtkmScreenDefinition)) {
        $sections = @()
        foreach ($section in $definition.Sections) {
            $result = Get-MtkmScreenSection -Database $db -Section $section
            if ($result.Error) { $failedSections++ }
            $sectionCount++
            Write-MtkmLog -Level $(if ($result.Error) { 'Warn' } else { 'Info' }) `
                -Message ("  {0,-24} {1,-32} {2} row(s) {3}" -f
                    $definition.Key, $result.Query, $result.TotalRows, $result.Error)
            $sections += $result
        }
        $screens += [pscustomobject]@{
            Definition = $definition
            Sections   = $sections
        }
    }

    Close-MtkmAceSession -Session $session
    $session = $null
} finally {
    if ($session) { Close-MtkmAceSession -Session $session }
}

Write-MtkmStep -Number 3 -Title 'Render the document'

$html = New-MtkmScreenPreviewHtml -Screens $screens -DatabasePath $databasePath `
    -GeneratedAt (Get-Date) -AppTitle $appTitle

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Get-MtkmPath -RelativePath 'docs\generated\05-pantallas-preview.html' -EnsureParent
}
$outputFull = [System.IO.Path]::GetFullPath($OutputPath)
$outputParent = Split-Path -Parent $outputFull
if (-not (Test-Path -LiteralPath $outputParent)) { New-Item -ItemType Directory -Path $outputParent -Force | Out-Null }

# UTF8 without a BOM: the file declares its charset, and a BOM confuses some browsers
# when the document is served rather than opened from disk.
$encoding = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText($outputFull, $html, $encoding)

$sizeKb = [math]::Round((Get-Item -LiteralPath $outputFull).Length / 1KB, 1)
Write-MtkmLog -Level 'Info' -Message ("Screens rendered : {0}" -f $screens.Count)
Write-MtkmLog -Level 'Info' -Message ("Sections         : {0} ({1} failed)" -f $sectionCount, $failedSections)
Write-MtkmLog -Level 'Info' -Message ("Written          : {0} ({1} KB)" -f $outputFull, $sizeKb)

if ($failedSections -gt 0) {
    Write-MtkmLog -Level 'Warn' -Message ("{0} section(s) could not be read; they are marked on the page." -f $failedSections)
}

if ($Open) {
    Start-Process -FilePath $outputFull | Out-Null
    Write-MtkmLog -Level 'Success' -Message 'Opened in the default browser.'
} else {
    Write-MtkmLog -Level 'Success' -Message 'Done. Pass -Open to view it, or open the file directly.'
}

[pscustomobject]@{
    Screens        = $screens.Count
    Sections       = $sectionCount
    FailedSections = $failedSections
    OutputPath     = $outputFull
    SizeKb         = $sizeKb
}
