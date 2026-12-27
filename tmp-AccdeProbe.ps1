$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$state = Get-Content (Join-Path $root 'build\latest-build.json') -Raw | ConvertFrom-Json
$accdb = Join-Path $root $state.DatabasePath
$probeDir = Join-Path $root 'build\accde-probe'
New-Item -ItemType Directory -Path $probeDir -Force | Out-Null
$target = Join-Path $probeDir 'probe.accde'
if (Test-Path $target) { Remove-Item $target -Force }
$out = Join-Path $root 'accde-probe.tmp.txt'
$lines = New-Object System.Collections.Generic.List[string]
function Note([string]$t) { $lines.Add(('[{0:HH:mm:ss}] {1}' -f (Get-Date), $t)) ; $lines | Set-Content -LiteralPath $out -Encoding UTF8 }

Add-Type @"
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public static class WinEnum {
    public delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr parent, EnumProc cb, IntPtr lParam);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr hWnd, StringBuilder sb, int max);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr hWnd, StringBuilder sb, int max);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern int GetDlgCtrlID(IntPtr hWnd);
    public static List<IntPtr> TopHandles(uint pid) {
        var list = new List<IntPtr>();
        EnumWindows((h, l) => {
            uint p; GetWindowThreadProcessId(h, out p);
            if (p == pid && IsWindowVisible(h)) list.Add(h);
            return true;
        }, IntPtr.Zero);
        return list;
    }
    public static List<IntPtr> ChildHandles(IntPtr parent) {
        var list = new List<IntPtr>();
        EnumChildWindows(parent, (h, l) => { list.Add(h); return true; }, IntPtr.Zero);
        return list;
    }
    public static string Describe(IntPtr h) {
        var t = new StringBuilder(512); GetWindowText(h, t, 512);
        var c = new StringBuilder(256); GetClassName(h, c, 256);
        return "0x" + h.ToInt64().ToString("X") + " id=" + GetDlgCtrlID(h) + " class=" + c + " text=" + t;
    }
}
"@

Note ("accdb: " + $accdb)
Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue

$app = $null
try {
    $app = New-Object -ComObject Access.Application
    $app.Visible = $true
    $app.OpenCurrentDatabase($accdb)
    Note 'database open'
    # acCmdMakeMDEFile = 7 (AcCommand enumeration, Access 97..365).
    $cmd = 7
    Note ("acCmdMakeMDEFile = " + $cmd)

    $accessProcess = Get-Process MSACCESS -ErrorAction SilentlyContinue | Select-Object -First 1
    Note ("access pid=" + $accessProcess.Id)

    $app.DoCmd.RunCommand([int]$cmd)
    Start-Sleep -Seconds 4

    foreach ($h in [WinEnum]::TopHandles([uint32]$accessProcess.Id)) {
        Note ("TOP " + [WinEnum]::Describe($h))
        if ([WinEnum]::Describe($h) -match 'class=#32770') {
            foreach ($c in [WinEnum]::ChildHandles($h)) {
                Note ("   CHILD " + [WinEnum]::Describe($c))
            }
        }
    }

    Note ("target exists after RunCommand: " + (Test-Path -LiteralPath $target))
    Note ("target: " + $target)
} catch {
    Note ("ERROR: " + $_.Exception.Message)
} finally {
    if ($app) {
        try { $app.Quit(2) } catch { Note ("quit: " + $_.Exception.Message) }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app)
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
    Start-Sleep -Seconds 2
    Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
}
