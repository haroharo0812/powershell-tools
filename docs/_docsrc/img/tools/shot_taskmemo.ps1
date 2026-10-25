param([string]$Out)
. (Join-Path $PSScriptRoot 'w32.ps1')
New-Item -ItemType Directory -Force -Path $Out | Out-Null
$tool = 'C:\Users\HideoA\Desktop\Calude\powershell-tools\task-memo-tool\TaskMemoTool.ps1'
$p = Start-Process powershell.exe -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$tool`" -OutputFolder `"$Out`"" -PassThru
try {
    $main = Wait-Top $p.Id 'タスクメモ管理*'
    if ($main -eq [IntPtr]::Zero) { throw 'no main' }
    Start-Sleep 2
    $mr = New-Object W32c+RECT; [W32c]::GetWindowRect($main, [ref]$mr) | Out-Null
    $ctl = @{}
    foreach ($c in [W32c]::Children($main)) {
        $r = New-Object W32c+RECT; [W32c]::GetWindowRect($c, [ref]$r) | Out-Null
        $x = $r.Left - $mr.Left; $y = $r.Top - $mr.Top; $cls = [W32c]::Cls($c)
        if ($cls -like '*EDIT*' -and $y -lt 80 -and [W32c]::GetParent($c) -eq $main) { $ctl.Name = $c }
        elseif ($cls -like '*EDIT*' -and $y -ge 80 -and $y -lt 150 -and [W32c]::GetParent($c) -eq $main) { $ctl.Memo = $c }
        elseif ($cls -like '*COMBOBOX*') {
            if ($x -lt 120) { $ctl.Start = $c } elseif ($x -lt 250) { $ctl.End = $c } elseif ($x -lt 400) { $ctl.Pri = $c } else { $ctl.Cat = $c }
        }
    }
    $btnAdd = Find-Child $main '追加(A)'; $btnDel = Find-Child $main '選択行を削除(D)'
    $btnClr = Find-Child $main 'クリア(C)'; $btnCsv = Find-Child $main 'CSV出力(S)'
    Save-Win $main "$Out\t01_初期画面.png"

    # 出力するタスクが無いときの警告
    Click $btnCsv; $d = Wait-Dialog $p.Id $main
    Save-Win $d "$Out\t02_出力対象なし.png"; Click (Find-Child $d 'OK'); Wait-Gone $d
    # 削除対象が無いときの案内
    Click $btnDel; $d = Wait-Dialog $p.Id $main
    Save-Win $d "$Out\t03_削除行未選択.png"; Click (Find-Child $d 'OK'); Wait-Gone $d
    # タスク名なしで追加 → 入力エラー
    Click $btnAdd; $d = Wait-Dialog $p.Id $main
    Save-Win $d "$Out\t04_入力エラー.png"; Click (Find-Child $d 'OK'); Wait-Gone $d

    $tasks = @(
        @{ N = '朝会(チーム定例)'; S = 18; E = 19; P = 0; C = '会議'; M = '進捗と課題を共有する' },
        @{ N = '操作手順書ドラフト作成'; S = 20; E = 24; P = 1; C = '資料作成'; M = '参照資料: 資料A,資料B' },
        @{ N = '問い合わせ対応状況の確認'; S = 26; E = 27; P = 2; C = '確認'; M = 'ステータスを"完了"へ更新する' },
        @{ N = '見積書の作成'; S = 28; E = 31; P = 1; C = '作業'; M = '' }
    )
    $i = 0
    foreach ($t in $tasks) {
        $i++
        Set-Text $ctl.Name $t.N; Set-ComboIndex $ctl.Start $t.S; Set-ComboIndex $ctl.End $t.E
        Set-ComboIndex $ctl.Pri $t.P; Set-Text $ctl.Cat $t.C; Set-Text $ctl.Memo $t.M
        if ($i -eq 4) { Start-Sleep 1; Save-Win $main "$Out\t05_入力中.png" }
        Click $btnAdd; Start-Sleep -Milliseconds 900
    }
    Save-Win $main "$Out\t06_登録後.png"

    # 時間帯の重複 → いいえ
    Set-Text $ctl.Name '電話会議'; Set-ComboIndex $ctl.Start 22; Set-ComboIndex $ctl.End 23; Set-ComboIndex $ctl.Pri 1; Set-Text $ctl.Cat '会議'; Set-Text $ctl.Memo ''
    Click $btnAdd; $d = Wait-Dialog $p.Id $main
    Save-Win $d "$Out\t07_時間帯の重複.png"; Click (Find-ChildLike $d 'いいえ*'); Wait-Gone $d
    Set-Text $ctl.Name ''

    # 終了が開始以前 → 入力エラー
    Set-Text $ctl.Name '終了が開始より前の例'; Set-ComboIndex $ctl.Start 30; Set-ComboIndex $ctl.End 29
    Click $btnAdd; $d = Wait-Dialog $p.Id $main
    Save-Win $d "$Out\t08_入力エラー_時刻.png"; Click (Find-Child $d 'OK'); Wait-Gone $d
    Set-Text $ctl.Name ''

    # クリアの確認 → いいえ
    Click $btnClr; $d = Wait-Dialog $p.Id $main
    Save-Win $d "$Out\t09_クリアの確認.png"; Click (Find-ChildLike $d 'いいえ*'); Wait-Gone $d

    # CSV出力 → 保存ダイアログ → キャンセル
    Click $btnCsv; $d = Wait-Dialog $p.Id $main 10
    Start-Sleep 2
    Save-Win $d "$Out\t10_保存ダイアログ.png"
    [W32c]::PostMessage($d, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) | Out-Null; Wait-Gone $d
    Start-Sleep 1
    Save-Win $main "$Out\t11_最終状態.png"
}
finally {
    Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue
}
