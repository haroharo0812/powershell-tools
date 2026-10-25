# 撮影用の UI オートメーション補助 (WinForms ツールを起動して操作・撮影する)
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
Add-Type -Namespace PsT -Name N -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool PrintWindow(System.IntPtr h, System.IntPtr hdc, uint f);
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool GetWindowRect(System.IntPtr h, out RECT r);
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool SetForegroundWindow(System.IntPtr h);
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool PostMessage(System.IntPtr h, uint m, System.IntPtr w, System.IntPtr l);
public struct RECT { public int Left, Top, Right, Bottom; }
'@
$AE = [System.Windows.Automation.AutomationElement]
$TS = [System.Windows.Automation.TreeScope]
$CT = [System.Windows.Automation.ControlType]

function Save-Win([IntPtr]$h, [string]$path) {
    $r = New-Object PsT.N+RECT
    [PsT.N]::GetWindowRect($h, [ref]$r) | Out-Null
    $w = $r.Right - $r.Left; $hh = $r.Bottom - $r.Top
    $bmp = New-Object System.Drawing.Bitmap($w, $hh)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $hdc = $g.GetHdc(); [PsT.N]::PrintWindow($h, $hdc, 2) | Out-Null; $g.ReleaseHdc($hdc); $g.Dispose()
    $bmp.Save($path, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
    Write-Host "saved: $path"
}
function Top-Wins([int]$procId) {
    $cond = New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, $procId)
    return @($AE::RootElement.FindAll($TS::Children, $cond))
}
function Wait-Main([int]$procId, [string]$titleLike, [int]$sec = 30) {
    $end = [DateTime]::Now.AddSeconds($sec)
    while ([DateTime]::Now -lt $end) {
        foreach ($w in (Top-Wins $procId)) { try { if ($w.Current.Name -like $titleLike) { return $w } } catch {} }
        Start-Sleep -Milliseconds 400
    }
    throw "window not found: $titleLike"
}
function Find-ByName($root, [string]$name) {
    $cond = New-Object System.Windows.Automation.PropertyCondition($AE::NameProperty, $name)
    return $root.FindFirst($TS::Descendants, $cond)
}
function Find-AllType($root, $type) {
    $cond = New-Object System.Windows.Automation.PropertyCondition($AE::ControlTypeProperty, $type)
    return @($root.FindAll($TS::Descendants, $cond))
}
function Invoke-El($el) {
    try { $el.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke(); return }
    catch { $el.GetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern).Toggle() }
}
# Invoke はモーダルが開くと戻らないため、別スレッド的に PostMessage(BM_CLICK) で押す
function Click-Async($el) {
    $h = [IntPtr]$el.Current.NativeWindowHandle
    [PsT.N]::PostMessage($h, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero) | Out-Null
}
function Set-Val($el, [string]$text) {
    $el.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern).SetValue($text)
}
function Select-Combo($combo, [string]$item) {
    $ec = $combo.GetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern)
    $ec.Expand(); Start-Sleep -Milliseconds 300
    $li = Find-ByName $combo $item
    $li.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select()
    $ec.Collapse(); Start-Sleep -Milliseconds 200
}
function Wait-NewWin([int]$procId, $before, [int]$sec = 10) {
    $end = [DateTime]::Now.AddSeconds($sec)
    while ([DateTime]::Now -lt $end) {
        foreach ($w in (Top-Wins $procId)) { try { $hw = $w.Current.NativeWindowHandle; if ($before -notcontains $hw) { return $w } } catch {} }
        # 所有ダイアログがメイン配下に出る場合
        Start-Sleep -Milliseconds 300
    }
    return $null
}
function Handles([int]$procId) { $l = @(); foreach ($w in (Top-Wins $procId)) { try { $l += $w.Current.NativeWindowHandle } catch {} }; return $l }
function Find-Dialog($main, [int]$procId, $before) {
    $d = Wait-NewWin $procId $before 6
    if ($d) { return $d }
    $cond = New-Object System.Windows.Automation.PropertyCondition($AE::ControlTypeProperty, $CT::Window)
    return $main.FindFirst($TS::Children, $cond)
}
function Press-InDialog($dlg, [string]$name) {
    $b = Find-ByName $dlg $name
    if ($b) { Invoke-El $b } else { Write-Host "button not found in dialog: $name" }
    Start-Sleep -Milliseconds 600
}
