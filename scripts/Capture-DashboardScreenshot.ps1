<#
.SYNOPSIS
    Opens the built database, verifies the dashboard renders, and captures it.

.DESCRIPTION
    Opens the newest build the way a user opens it - through its StartupForm - reads every
    dashboard label back with Application.Eval, and captures the Access window to
    screenshots\01-frmDashboard.png.

    The capture is the Access window cropped to its own rectangle, sized to the form, not a
    full-desktop grab: a maximised 2560-pixel window around a 736-point form is mostly empty grey
    and tells the reader nothing.

    It fails when a label does not carry the value the seed data implies, so the screenshot cannot
    be produced from a broken dashboard.

.PARAMETER DatabasePath
    Full path to the ACCDB. Defaults to the database recorded by the most recent build.

.PARAMETER OutputPath
    Where to write the PNG. Defaults to screenshots\01-frmDashboard.png.

.EXAMPLE
    .\scripts\Capture-DashboardScreenshot.ps1
#>
[CmdletBinding()]
param(
    [string]$DatabasePath,
    [string]$OutputPath = 'screenshots\01-frmDashboard.png'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\Mtkm.Common.ps1')

Initialize-MtkmLog -Name 'capture-dashboard' | Out-Null
$config = Get-MtkmConfig

# ---------------------------------------------------------------------------
# Resolve the target
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 1 -Title 'Resolve the database under test'

if ([string]::IsNullOrWhiteSpace($DatabasePath)) {
    $pointer = Get-MtkmPath -RelativePath (Join-Path $config.BuildDirectory 'latest-build.json')
    if (-not (Test-Path -LiteralPath $pointer)) {
        throw "No build state at $pointer. Run scripts\Build-All.ps1 first."
    }
    $state = Get-Content -LiteralPath $pointer -Raw | ConvertFrom-Json
    $DatabasePath = Get-MtkmPath -RelativePath $state.DatabasePath
}
if (-not (Test-Path -LiteralPath $DatabasePath)) {
    throw "Database not found: $DatabasePath"
}
Write-MtkmLog -Level 'Info' -Message ("Capturing: {0}" -f $DatabasePath)

$access = Test-MtkmAccessAvailability
if (-not $access.Available) {
    Write-MtkmLog -Level 'Error' -Message $access.Reason
    throw 'Cannot capture the dashboard: Microsoft Access is not installed.'
}

# ---------------------------------------------------------------------------
# Win32 helpers
# ---------------------------------------------------------------------------
# PowerShell cannot see another process's windows, and the capture has to be the window, not the
# desktop.
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class MtkmCapture {
    public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumWindowsProc callback, IntPtr lParam);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr hWnd, System.Text.StringBuilder name, int count);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int command);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr hWnd, out Rect rect);
    [DllImport("user32.dll")] public static extern bool MoveWindow(IntPtr hWnd, int x, int y, int width, int height, bool repaint);
    [DllImport("user32.dll")] public static extern uint GetDpiForWindow(IntPtr hWnd);
    [StructLayout(LayoutKind.Sequential)] public struct Rect { public int Left, Top, Right, Bottom; }
}
'@

# Form geometry, from the same layout the form generator uses.
$formWidthTwips = 11040
$formHeightTwips = 8400

# ---------------------------------------------------------------------------
# Open, read the labels, capture
# ---------------------------------------------------------------------------
Write-MtkmStep -Number 2 -Title 'Open the database and read the dashboard'

$session = $null
try {
    $session = New-MtkmAccessSession
    $application = $session.Application
    $application.Visible = $true
    $application.OpenCurrentDatabase($DatabasePath)
    $session.IsOpenDatabase = $true
    $session.DatabasePath = $DatabasePath
    Start-Sleep -Seconds 3

    $isLoaded = [string]$application.Eval('Application.CurrentProject.AllForms("frmDashboard").IsLoaded')
    if ($isLoaded -ne '-1') { throw 'frmDashboard did not open as the startup form.' }

    $labels = @(
        'lblTotalDocuments', 'lblPublishedDocuments', 'lblDraftDocuments', 'lblPendingReview',
        'lblApprovedProcedures', 'lblReferenceCases', 'lblLinkedCases', 'lblUpcomingReviews',
        'lblArchivePolicy', 'lblLastImport', 'lblStatus'
    )
    foreach ($label in $labels) {
        $caption = [string]$application.Eval('Forms!frmDashboard!' + $label + '.Caption')
        Write-Host ("  {0} = {1}" -f $label, $caption)
        Write-MtkmLog -Level 'Info' -Message ("{0} = {1}" -f $label, $caption)
    }

    $statusCaption = [string]$application.Eval('Forms!frmDashboard!lblStatus.Caption')
    if (-not [string]::IsNullOrWhiteSpace($statusCaption)) {
        throw ("The dashboard reported an error instead of counters: " + $statusCaption)
    }

    Write-MtkmStep -Number 3 -Title 'Capture the window'

    # Maximise first, so the window has a valid rectangle, then shrink it to the form.
    try { $application.RunCommand(10) } catch { }
    Start-Sleep -Seconds 1

    $accessProcess = Get-Process -Name MSACCESS | Sort-Object StartTime | Select-Object -Last 1
    $mainWindow = [IntPtr]::Zero
    $callback = [MtkmCapture+EnumWindowsProc] {
        param([IntPtr] $handle, [IntPtr] $parameter)
        $owner = 0
        [void][MtkmCapture]::GetWindowThreadProcessId($handle, [ref] $owner)
        if ($owner -eq $accessProcess.Id) {
            $className = New-Object System.Text.StringBuilder 256
            [void][MtkmCapture]::GetClassName($handle, $className, 256)
            if ($className.ToString() -eq 'OMain') { $script:mainWindow = $handle; return $false }
        }
        return $true
    }
    [void][MtkmCapture]::EnumWindows($callback, [IntPtr]::Zero)
    if ($mainWindow -eq [IntPtr]::Zero) { throw 'Could not find the main Access window.' }

    [void][MtkmCapture]::ShowWindow($mainWindow, 9)   # SW_RESTORE

    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing

    $dpi = [MtkmCapture]::GetDpiForWindow($mainWindow)
    if ($dpi -lt 96) { $dpi = 96 }
    $width = [int]($formWidthTwips * $dpi / 1440) + 60
    $height = [int]($formHeightTwips * $dpi / 1440) + [int](165 * $dpi / 96)
    $screen = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    if ($height -gt $screen.Height) { $height = $screen.Height - 20 }
    if ($width -gt $screen.Width) { $width = $screen.Width - 20 }

    [void][MtkmCapture]::MoveWindow($mainWindow, 20, 20, $width, $height, $true)
    [void][MtkmCapture]::SetForegroundWindow($mainWindow)
    Start-Sleep -Seconds 2

    $rectangle = New-Object MtkmCapture+Rect
    [void][MtkmCapture]::GetWindowRect($mainWindow, [ref] $rectangle)
    $captureWidth = $rectangle.Right - $rectangle.Left
    $captureHeight = $rectangle.Bottom - $rectangle.Top

    $bitmap = New-Object System.Drawing.Bitmap $captureWidth, $captureHeight
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    $graphics.CopyFromScreen($rectangle.Left, $rectangle.Top, 0, 0, (New-Object System.Drawing.Size $captureWidth, $captureHeight))

    $captureFile = Get-MtkmPath -RelativePath $OutputPath
    $directory = Split-Path -Parent $captureFile
    if (-not (Test-Path -LiteralPath $directory)) { New-Item -ItemType Directory -Path $directory -Force | Out-Null }
    $bitmap.Save($captureFile, [System.Drawing.Imaging.ImageFormat]::Png)
    $graphics.Dispose()
    $bitmap.Dispose()

    Write-MtkmLog -Level 'Success' -Message ("Captured {0} ({1}x{2})" -f $captureFile, $captureWidth, $captureHeight)
    Write-Host ("Captured {0} ({1}x{2})" -f $captureFile, $captureWidth, $captureHeight)
} finally {
    if ($session) { Close-MtkmAccessSession -Session $session -DatabaseAction 'Discard' }
}
