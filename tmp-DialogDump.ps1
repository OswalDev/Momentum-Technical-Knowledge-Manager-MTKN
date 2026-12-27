$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$out = Join-Path $root 'dialog-dump.tmp.txt'

Add-Type @"
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public static class WinDump {
    public delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr parent, EnumProc cb, IntPtr lParam);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr hWnd, StringBuilder sb, int max);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr hWnd, StringBuilder sb, int max);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern int GetDlgCtrlID(IntPtr hWnd);
    public static List<IntPtr> Tops(uint pid) {
        var list = new List<IntPtr>();
        EnumWindows((h, l) => {
            uint p; GetWindowThreadProcessId(h, out p);
            if (p == pid) list.Add(h);
            return true;
        }, IntPtr.Zero);
        return list;
    }
    public static List<IntPtr> Children(IntPtr parent) {
        var list = new List<IntPtr>();
        EnumChildWindows(parent, (h, l) => { list.Add(h); return true; }, IntPtr.Zero);
        return list;
    }
    public static string Describe(IntPtr h) {
        var t = new StringBuilder(1024); GetWindowText(h, t, 1024);
        var c = new StringBuilder(256); GetClassName(h, c, 256);
        return "0x" + h.ToInt64().ToString("X") + " visible=" + IsWindowVisible(h) + " id=" + GetDlgCtrlID(h) + " class=[" + c + "] text=[" + t + "]";
    }
}
"@

$lines = New-Object System.Collections.Generic.List[string]
foreach ($process in (Get-Process MSACCESS -ErrorAction SilentlyContinue)) {
    $lines.Add('MSACCESS pid=' + $process.Id)
    foreach ($h in [WinDump]::Tops([uint32]$process.Id)) {
        $desc = [WinDump]::Describe($h)
        if ($desc -notmatch 'visible=True') { continue }
        $lines.Add('TOP   ' + $desc)
        foreach ($c in [WinDump]::Children($h)) {
            $cd = [WinDump]::Describe($c)
            $lines.Add('   ' + $cd)
        }
    }
}
if ($lines.Count -eq 0) { $lines.Add('no MSACCESS process') }
$lines | Set-Content -LiteralPath $out -Encoding UTF8
