# 撮影用 Win32 補助: ウィンドウ列挙・テキスト設定・ボタン押下・撮影
Add-Type -AssemblyName System.Drawing
Add-Type @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
public static class W32c {
    public delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc f, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc f, IntPtr l);
    [DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode, EntryPoint = "SendMessageW")] public static extern IntPtr SendMessageStr(IntPtr h, uint m, IntPtr w, string l);
    [DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint f);
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] public static extern IntPtr GetParent(IntPtr h);
    public struct RECT { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll", CharSet = CharSet.Unicode, EntryPoint = "SendMessageW")] public static extern IntPtr SendMessageSb(IntPtr h, uint m, IntPtr w, StringBuilder l);
    public static string GetText(IntPtr h) { var s = new StringBuilder(1024); SendMessageSb(h, 0x000D, (IntPtr)1024, s); return s.ToString(); }
    public static string Text(IntPtr h) { var s = new StringBuilder(512); GetWindowText(h, s, 512); return s.ToString(); }
    public static string Cls(IntPtr h) { var s = new StringBuilder(256); GetClassName(h, s, 256); return s.ToString(); }
    public static List<IntPtr> Tops(int pid) {
        var l = new List<IntPtr>();
        EnumWindows((h, x) => { int p; GetWindowThreadProcessId(h, out p); if (p == pid && IsWindowVisible(h)) l.Add(h); return true; }, IntPtr.Zero);
        return l;
    }
    public static List<IntPtr> Children(IntPtr parent) {
        var l = new List<IntPtr>();
        EnumChildWindows(parent, (h, x) => { l.Add(h); return true; }, IntPtr.Zero);
        return l;
    }
}
'@
function Save-Win([IntPtr]$h, [string]$path) {
    $r = New-Object W32c+RECT
    [W32c]::GetWindowRect($h, [ref]$r) | Out-Null
    $bmp = New-Object System.Drawing.Bitmap(($r.Right - $r.Left), ($r.Bottom - $r.Top))
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $hdc = $g.GetHdc(); [W32c]::PrintWindow($h, $hdc, 2) | Out-Null; $g.ReleaseHdc($hdc); $g.Dispose()
    $bmp.Save($path, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
    Write-Host "saved: $path"
}
function Wait-Top([int]$procId, [string]$titleLike, [int]$sec = 30) {
    $end = [DateTime]::Now.AddSeconds($sec)
    while ([DateTime]::Now -lt $end) {
        foreach ($h in [W32c]::Tops($procId)) { if ([W32c]::Text($h) -like $titleLike) { return $h } }
        Start-Sleep -Milliseconds 300
    }
    return [IntPtr]::Zero
}
# 子ウィンドウをテキスト (& を除いて比較) で探す
function Find-Child([IntPtr]$parent, [string]$text) {
    foreach ($c in [W32c]::Children($parent)) { if (([W32c]::Text($c) -replace '&', '') -eq ($text -replace '&', '')) { return $c } }
    return [IntPtr]::Zero
}
function Find-ChildLike([IntPtr]$parent, [string]$pattern) {
    foreach ($c in [W32c]::Children($parent)) { if (([W32c]::Text($c) -replace '&', '') -like $pattern) { return $c } }
    return [IntPtr]::Zero
}
function Click([IntPtr]$h) { [W32c]::PostMessage($h, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero) | Out-Null }
function Set-Text([IntPtr]$h, [string]$t) { [W32c]::SendMessageStr($h, 0x000C, [IntPtr]::Zero, $t) | Out-Null }
function Set-ComboIndex([IntPtr]$h, [int]$i) { [W32c]::SendMessage($h, 0x014E, [IntPtr]$i, [IntPtr]::Zero) | Out-Null }
function Wait-Dialog([int]$procId, [IntPtr]$main, [int]$sec = 8) {
    $end = [DateTime]::Now.AddSeconds($sec)
    while ([DateTime]::Now -lt $end) {
        foreach ($h in [W32c]::Tops($procId)) { if ($h -ne $main -and [W32c]::Cls($h) -eq '#32770') { return $h } }
        Start-Sleep -Milliseconds 300
    }
    return [IntPtr]::Zero
}
function Wait-Gone([IntPtr]$h, [int]$sec = 5) {
    $end = [DateTime]::Now.AddSeconds($sec)
    while ([DateTime]::Now -lt $end -and [W32c]::IsWindowVisible($h)) { Start-Sleep -Milliseconds 200 }
}
