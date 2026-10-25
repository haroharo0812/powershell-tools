# PC診断ツール / Entra ID情報収集ツール の撮影 (出力先は撮影用フォルダー)
param([string]$Out, [ValidateSet('pc', 'entra')][string]$Tool, [string]$Folder)
. (Join-Path $PSScriptRoot 'w32.ps1')
New-Item -ItemType Directory -Force -Path $Out | Out-Null
if ($Tool -eq 'pc') {
    $script = 'C:\Users\HideoA\Desktop\Calude\powershell-tools\pc-diagnostic-tool\PcDiagnosticTool.ps1'; $title = 'PC診断ツール'; $pre = 'p'
    $runText = '診断を実行'; $doneText = 'レポートを開く'
} else {
    $script = 'C:\Users\HideoA\Desktop\Calude\powershell-tools\entra-report-tool\EntraReportTool.ps1'; $title = 'Entra ID情報収集ツール'; $pre = 'e'
    $runText = '収集を実行'; $doneText = '出力フォルダを開く'
}
function Get-Status([IntPtr]$main) {
    foreach ($c in [W32c]::Children($main)) { if ([W32c]::Cls($c) -like '*STATUS*' -or [W32c]::Cls($c) -like '*Window.8*') { } }
}
$p = Start-Process powershell.exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$script`"" -PassThru
try {
    $main = Wait-Top $p.Id $title
    if ($main -eq [IntPtr]::Zero) { throw 'no main' }
    Start-Sleep 2
    $folderBox = [IntPtr]::Zero; $logBox = [IntPtr]::Zero
    foreach ($c in [W32c]::Children($main)) {
        if ([W32c]::Cls($c) -like '*EDIT*') {
            $r = New-Object W32c+RECT; [W32c]::GetWindowRect($c, [ref]$r) | Out-Null
            if (($r.Bottom - $r.Top) -lt 40 -and ($r.Right - $r.Left) -gt 300) { $folderBox = $c } elseif (($r.Bottom - $r.Top) -ge 40) { $logBox = $c }
        }
    }
    $btnRun = Find-Child $main $runText; $btnBrowse = Find-Child $main '参照...'
    Save-Win $main "$Out\${pre}01_初期画面.png"

    # 出力先が空のときの警告
    if ([W32c]::GetText($folderBox) -notlike '*powershell-tools*') { throw ('folder box not found: ' + [W32c]::GetText($folderBox)) }
    Set-Text $folderBox ''
    if ([W32c]::GetText($folderBox) -ne '') { throw 'clear failed' }
    Click $btnRun; $d = Wait-Dialog $p.Id $main
    Save-Win $d "$Out\${pre}02_出力先未指定.png"; Click (Find-Child $d 'OK'); Wait-Gone $d

    # 参照ダイアログ (キャンセルで閉じる)
    Set-Text $folderBox $Folder
    Click $btnBrowse; $d = Wait-Dialog $p.Id $main 10
    Start-Sleep 2
    Save-Win $d "$Out\${pre}03_フォルダー選択.png"
    $cancel = Find-Child $d 'キャンセル'; if ($cancel -eq [IntPtr]::Zero) { $cancel = Find-Child $d 'Cancel' }
    Click $cancel; Wait-Gone $d

    if ($Tool -eq 'entra') {
        # デモモード未指定で実行 → 接続案内 (OK を押すと接続処理に進むため、撮影後にツールごと終了する)
        Click $btnRun; $d = Wait-Dialog $p.Id $main
        Save-Win $d "$Out\${pre}04_接続の案内.png"
        Stop-Process -Id $p.Id -Force
        Start-Sleep 1
        $p = Start-Process powershell.exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$script`"" -PassThru
        $main = Wait-Top $p.Id $title; Start-Sleep 2
        foreach ($c in [W32c]::Children($main)) {
            if ([W32c]::Cls($c) -like '*EDIT*') { $r = New-Object W32c+RECT; [W32c]::GetWindowRect($c, [ref]$r) | Out-Null; if (($r.Bottom - $r.Top) -lt 40 -and ($r.Right - $r.Left) -gt 300) { $folderBox = $c; break } }
        }
        $btnRun = Find-Child $main $runText
        Set-Text $folderBox $Folder
        $chk = Find-ChildLike $main 'デモモード*'
        Click $chk; Start-Sleep -Milliseconds 500
    }

    if ([W32c]::GetText($folderBox) -ne $Folder) { throw ('folder box mismatch: ' + [W32c]::GetText($folderBox)) }
    Click $btnRun
    Start-Sleep -Milliseconds 2500
    Save-Win $main "$Out\${pre}05_実行中.png"
    $btnDone = Find-Child $main $doneText
    $end = [DateTime]::Now.AddSeconds(240)
    while ([DateTime]::Now -lt $end) {
        Start-Sleep 2
        $st = [W32c]::SendMessage($btnDone, 0x0000, [IntPtr]::Zero, [IntPtr]::Zero) # no-op
        Add-Type -Namespace X -Name E -MemberDefinition '[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool IsWindowEnabled(System.IntPtr h);' -ErrorAction SilentlyContinue
        if ([X.E]::IsWindowEnabled($btnDone)) { break }
    }
    Start-Sleep 2
    Save-Win $main "$Out\${pre}06_完了.png"
}
finally {
    Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue
}
