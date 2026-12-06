# Watches the build's own Excel process. If a VBA error dialog appears (it would block the build
# forever in a hidden Excel), it records the dialog text and ends that one process.
param([int]$ProcessId, [string]$FlagFile, [string]$LogFile, [int]$MaxSeconds = 1500)

Add-Type @"
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public static class DialogSniffer {
    public delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
    public static List<string> Dialogs(uint pid) {
        var found = new List<string>();
        EnumWindows(delegate (IntPtr h, IntPtr l) {
            uint p; GetWindowThreadProcessId(h, out p);
            if (p != pid || !IsWindowVisible(h)) return true;
            var cls = new StringBuilder(256); GetClassName(h, cls, 256);
            if (cls.ToString() != "#32770") return true;
            var sb = new StringBuilder();
            var t = new StringBuilder(1024); GetWindowText(h, t, 1024);
            sb.Append("[" + t.ToString() + "] ");
            EnumChildWindows(h, delegate (IntPtr c, IntPtr l2) {
                var ct = new StringBuilder(4096); GetWindowText(c, ct, 4096);
                if (ct.Length > 0) sb.Append(ct.ToString() + " | ");
                return true;
            }, IntPtr.Zero);
            found.Add(sb.ToString());
            return true;
        }, IntPtr.Zero);
        return found;
    }
}
"@

$start = Get-Date
while ($true) {
    Start-Sleep -Seconds 2
    if (Test-Path $FlagFile) { break }
    if (-not (Get-Process -Id $ProcessId -ErrorAction SilentlyContinue)) { break }
    $dialogs = [DialogSniffer]::Dialogs([uint32]$ProcessId)
    if ($dialogs.Count -gt 0) {
        Start-Sleep -Seconds 2
        if (Test-Path $FlagFile) { break }
        $dialogs = [DialogSniffer]::Dialogs([uint32]$ProcessId)
        if ($dialogs.Count -gt 0) {
            Add-Content -Path $LogFile -Value ("DIALOG: " + ($dialogs -join "`r`n"))
            Stop-Process -Id $ProcessId -Force
            break
        }
    }
    if (((Get-Date) - $start).TotalSeconds -gt $MaxSeconds) {
        Add-Content -Path $LogFile -Value "TIMEOUT after $MaxSeconds seconds"
        Stop-Process -Id $ProcessId -Force
        break
    }
}
