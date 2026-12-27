$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$out = Join-Path $root 'answer-dialog.txt'
$lines = New-Object System.Collections.Generic.List[string]

Add-Type @"
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public static class DlgDriver {
    public delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr parent, EnumProc cb, IntPtr lParam);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr hWnd, StringBuilder sb, int max);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr hWnd, StringBuilder sb, int max);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern int GetDlgCtrlID(IntPtr hWnd);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern IntPtr SendMessage(IntPtr hWnd, uint msg, IntPtr wParam, string lParam);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);

    public static List<IntPtr> Tops(uint pid) {
        var list = new List<IntPtr>();
        EnumWindows((h, l) => {
            uint p; GetWindowThreadProcessId(h, out p);
            if (p == pid && IsWindowVisible(h)) list.Add(h);
            return true;
        }, IntPtr.Zero);
        return list;
    }
    public static List<IntPtr> Children(IntPtr parent) {
        var list = new List<IntPtr>();
        EnumChildWindows(parent, (h, l) => { list.Add(h); return true; }, IntPtr.Zero);
        return list;
    }
    public static string ClassOf(IntPtr h) {
        var c = new StringBuilder(256); GetClassName(h, c, 256); return c.ToString();
    }
    public static string TextOf(IntPtr h) {
        var t = new StringBuilder(512); GetWindowText(h, t, 512); return t.ToString();
    }
}
"@

$access = Get-Process MSACCESS -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $access) { $lines.Add('no MSACCESS'); $lines | Set-Content $out -Encoding UTF8; exit 1 }

$dialog = [IntPtr]::Zero
foreach ($h in [DlgDriver]::Tops([uint32]$access.Id)) {
    if ([DlgDriver]::ClassOf($h) -eq '#32770') { $dialog = $h; break }
}
if ($dialog -eq [IntPtr]::Zero) { $lines.Add('no #32770 dialog'); $lines | Set-Content $out -Encoding UTF8; exit 1 }
$lines.Add('dialog: ' + [DlgDriver]::TextOf($dialog))

$nameField = [IntPtr]::Zero
$okButton = [IntPtr]::Zero
foreach ($c in [DlgDriver]::Children($dialog)) {
    $class = [DlgDriver]::ClassOf($c)
    $id = [DlgDriver]::GetDlgCtrlID($c)
    $text = [DlgDriver]::TextOf($c)
    $lines.Add('  child id=' + $id + ' class=' + $class + ' text=[' + $text + ']')
    if ($class -eq 'RichEdit20W' -and $id -eq 2020) { $nameField = $c }
    if ($class -eq 'Button' -and $id -eq 1) { $okButton = $c }
}

if ($nameField -ne [IntPtr]::Zero) {
    [void][DlgDriver]::SendMessage($nameField, 0x000C, [IntPtr]::Zero, 'modAccde')   # WM_SETTEXT
    $lines.Add('module name set to modAccde')
} else { $lines.Add('name field not found') }

if ($okButton -ne [IntPtr]::Zero) {
    [void][DlgDriver]::PostMessage($okButton, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)  # BM_CLICK
    $lines.Add('OK clicked')
} else { $lines.Add('OK button not found') }

$lines | Set-Content -LiteralPath $out -Encoding UTF8
