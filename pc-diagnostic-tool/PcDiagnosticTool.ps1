<#
.SYNOPSIS
    PC診断ツール - トラブルが起きているPCを19項目で自動診断し、判定付きHTMLレポートを出力するツール。

.DESCRIPTION
    「PCの動作が遅い」などのトラブルが起きているPC上で実行すると、以下の19項目を
    自動診断し、OK・注意・警告の判定と改善のヒント付きのHTMLレポートを出力します。
      1. OS基本情報とOS起動からの経過時間 / 2. 再起動保留状態 / 3. CPU負荷と上位プロセス /
      4. メモリ使用率と上位プロセス / 5. ディスク空き容量 / 6. 物理ディスク健全性 /
      7. スタートアップ登録数 / 8. 自動開始なのに停止中のサービス /
      9. システムイベントログ / 10. アプリケーションイベントログ /
     11. Windows Update適用状況 / 12. Windows Defender状態 / 13. ネットワーク /
     14. 電源プラン / 15. バッテリー状態 / 16. BIOS/UEFI情報と設定 /
     17. デバイスドライバーとファームウェア / 18. TEMPフォルダサイズ / 19. ページファイル設定
    各診断は独立しており、一部が失敗しても「取得不可」として記録し全体は継続します。
    バッテリー非搭載機(デスクトップPC等)ではバッテリー状態は「対象外」として記録します。
    管理者権限がなくても大半の項目が動作します。情報の読み取りのみを行い、
    システム設定の変更は行いません。

    引数なしで実行するとGUIが起動します。-RunPcDiagnosis を指定するとGUIを表示せずに
    診断を直接実行します(タスクスケジューラ等の自動実行向け)。

.PARAMETER RunPcDiagnosis
    PC診断をGUIなしで実行します。

.PARAMETER ReportPath
    レポートHTMLの出力先パス。省略時はツールと同じフォルダーに
    「PC診断レポート_yyyyMMdd_HHmmss.html」の名前で出力します。

.PARAMETER EventLogDays
    イベントログを集計する日数(1〜30)。既定値は 7。

.PARAMETER TopProcessCount
    CPU・メモリの上位プロセス表示件数(1〜20)。既定値は 5。

.PARAMETER LogFile
    進捗ログの追記先ファイルパス。GUIからの実行時に進捗表示用として使用します。
    コマンドライン実行時も実行記録として指定できます。

.EXAMPLE
    .\PcDiagnosticTool.ps1

    GUIを起動します。

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\PcDiagnosticTool.ps1 -RunPcDiagnosis -ReportPath C:\Reports\diag.html

    PC診断をGUIなしで実行し、指定パスへHTMLレポートを出力します。

.NOTES
    対象      : Windows PowerShell 5.1 / PowerShell 7
    権限      : 管理者権限は不要(あれば一部項目でより多くの情報を取得できる)。
    文字コード : このファイルは UTF-8 (BOM付き) で保存すること。BOMが無いと
                Windows PowerShell 5.1 が日本語を Shift_JIS として誤解釈し、
                文字化けや構文エラーの原因になる。
    免責      : 診断結果は自動収集情報に基づく簡易診断であり確定診断ではない。
#>

#Requires -Version 5.1

[CmdletBinding(DefaultParameterSetName = 'Gui')]
param(
    [Parameter(ParameterSetName = 'PcEngine', Mandatory = $true)]
    [switch]$RunPcDiagnosis,

    # 既定値の組み立ては本文側で行う(PS 5.1では[CmdletBinding()]付きスクリプトの
    # param既定値評価時点で$PSScriptRootが未設定のため)
    [Parameter(ParameterSetName = 'PcEngine')]
    [string]$ReportPath = '',

    [Parameter(ParameterSetName = 'PcEngine')]
    [ValidateRange(1, 30)]
    [int]$EventLogDays = 7,

    [Parameter(ParameterSetName = 'PcEngine')]
    [ValidateRange(1, 20)]
    [int]$TopProcessCount = 5,

    [Parameter(ParameterSetName = 'PcEngine')]
    [string]$LogFile = ''
)

#region 共通基盤 ====================================================================

# ツール自身の設置フォルダー。
# PS 5.1では[CmdletBinding()]付きスクリプトのparam既定値評価時点で$PSScriptRootが
# 未設定のため、既定値には使わず本文側でフォールバック付きで解決する。
$script:ToolRoot = $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($script:ToolRoot)) {
    if (-not [string]::IsNullOrWhiteSpace($PSCommandPath)) {
        $script:ToolRoot = Split-Path -Parent $PSCommandPath
    }
    else {
        $script:ToolRoot = (Get-Location).Path
    }
}

# エンジンモードの進捗ログ出力先(-LogFile)。空文字列の場合はファイル追記を行わない。
$script:EngineLogFile = $LogFile

function Write-EngineLog {
    <#
    .SYNOPSIS
        進捗メッセージをコンソールへ表示し、-LogFile指定時はファイルへも追記する。
    .NOTES
        追記はファイルを毎回開いて閉じる方式(AppendAllText)。書き込み側がロックを
        保持し続けないため、GUI側が同じファイルを共有読み取りで随時読み出せる。
    #>
    [CmdletBinding()]
    param([string]$Message)

    $line = ('[{0}] {1}' -f (Get-Date -Format 'HH:mm:ss'), $Message)
    Write-Host $line
    if (-not [string]::IsNullOrEmpty($script:EngineLogFile)) {
        try {
            $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
            [System.IO.File]::AppendAllText($script:EngineLogFile, $line + [Environment]::NewLine, $utf8NoBom)
        }
        catch {
            Write-Verbose ('進捗ログの追記に失敗しました: {0}' -f $_.Exception.Message)
        }
    }
}
#endregion 共通基盤

#region PC診断エンジン: 共通ヘルパー関数 ============================================

function Test-IsAdministrator {
    <#
    .SYNOPSIS
        現在のユーザーが管理者権限(昇格済み)で実行しているかを判定する。
    #>
    [CmdletBinding()]
    param()
    $identity  = [System.Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object System.Security.Principal.WindowsPrincipal($identity)
    return $principal.IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)
}

function New-DiagnosisResult {
    <#
    .SYNOPSIS
        全診断関数が返す統一形式のオブジェクトを生成する。
    .DESCRIPTION
        診断結果を「項目名/判定/測定値/判定理由/改善のヒント/詳細」の同一構造に
        揃えることで、後段のレポート生成処理が全項目を同じロジックで扱える。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Name,

        [Parameter(Mandatory = $true)]
        [ValidateSet('OK', '注意', '警告', 'スキップ', '取得不可', '対象外')]
        [string]$Judgment,

        [string]$Value = '',
        [string]$Reason = '',
        [string]$Hint = '',
        [object[]]$Detail = @()
    )
    return [PSCustomObject]@{
        項目名       = $Name
        判定         = $Judgment
        測定値       = $Value
        判定理由     = $Reason
        改善のヒント = $Hint
        詳細         = $Detail
    }
}

function Get-WorseJudgment {
    <#
    .SYNOPSIS
        2つの判定を比較して悪い方を返す(複数チェック結果の集約用)。
    #>
    [CmdletBinding()]
    param(
        [string]$Current,
        [string]$Candidate
    )
    $rank = @{ 'OK' = 0; '注意' = 1; '警告' = 2 }
    if (-not $rank.ContainsKey($Current))   { return $Candidate }
    if (-not $rank.ContainsKey($Candidate)) { return $Current }
    if ($rank[$Candidate] -gt $rank[$Current]) { return $Candidate }
    return $Current
}

function Format-ByteSize {
    <#
    .SYNOPSIS
        バイト数を読みやすい単位(GB/MB/KB)の文字列へ変換する。
    #>
    [CmdletBinding()]
    param([double]$Bytes)
    if ($Bytes -ge 1GB) {
        return ('{0:N2} GB' -f ($Bytes / 1GB))
    }
    elseif ($Bytes -ge 1MB) {
        return ('{0:N1} MB' -f ($Bytes / 1MB))
    }
    elseif ($Bytes -ge 1KB) {
        return ('{0:N0} KB' -f ($Bytes / 1KB))
    }
    else {
        return ('{0:N0} バイト' -f $Bytes)
    }
}
#endregion PC診断エンジン: 共通ヘルパー関数

#region PC診断エンジン: 診断関数(システム基本情報) =================================

function Get-OsInfoDiagnosis {
    <#
    .SYNOPSIS
        診断1: OS基本情報とOS起動からの経過時間。
    .NOTES
        高速スタートアップ有効時、「シャットダウン→電源ON」ではカーネルが休止状態から
        復帰するため LastBootUpTime はリセットされない。長期間「再起動」していないPCは
        メモリリークやドライバの不調が蓄積しやすい。
    #>
    [CmdletBinding()]
    param()
    $itemName = 'OS基本情報と起動経過時間'
    try {
        $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop
        $uptime     = (Get-Date) - $os.LastBootUpTime
        $uptimeDays = [math]::Floor($uptime.TotalDays)

        $judgment = 'OK'
        switch ($uptimeDays) {
            { $_ -ge 30 } { $judgment = '警告'; break }
            { $_ -ge 7 }  { $judgment = '注意'; break }
            default       { $judgment = 'OK' }
        }

        $reasonMap = @{
            'OK'   = '前回起動から7日未満のため問題なし'
            '注意' = '前回起動から7日以上経過。高速スタートアップ環境では「シャットダウン」では起動時間がリセットされない'
            '警告' = '前回起動から30日以上経過。メモリリーク等の蓄積による動作不安定の可能性がある'
        }
        $hintMap = @{
            'OK'   = ''
            '注意' = '「再起動」(シャットダウンではなく)を実行すると改善する可能性がある'
            '警告' = 'まず「再起動」を実行して改善するか確認する。シャットダウンと再起動は別物である点に注意'
        }

        $detail = @(
            [PSCustomObject]@{ 項目 = 'OS名';           値 = $os.Caption }
            [PSCustomObject]@{ 項目 = 'バージョン';     値 = ('{0} (ビルド {1})' -f $os.Version, $os.BuildNumber) }
            [PSCustomObject]@{ 項目 = '前回起動日時';   値 = $os.LastBootUpTime.ToString('yyyy/MM/dd HH:mm:ss') }
            [PSCustomObject]@{ 項目 = '起動からの経過'; 値 = ('{0}日 {1}時間 {2}分' -f $uptime.Days, $uptime.Hours, $uptime.Minutes) }
            [PSCustomObject]@{ 項目 = '搭載メモリ';     値 = (Format-ByteSize ($os.TotalVisibleMemorySize * 1KB)) }
        )

        $resultParams = @{
            Name     = $itemName
            Judgment = $judgment
            Value    = ('起動から {0} 日経過' -f $uptimeDays)
            Reason   = $reasonMap[$judgment]
            Hint     = $hintMap[$judgment]
            Detail   = $detail
        }
        return New-DiagnosisResult @resultParams
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason $_.Exception.Message
    }
}

function Get-RebootPendingDiagnosis {
    <#
    .SYNOPSIS
        診断2: 再起動保留状態(レジストリ3箇所を確認)。
    #>
    [CmdletBinding()]
    param()
    $itemName = '再起動保留状態'
    try {
        $cbsPath = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending'
        $wuPath  = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired'
        $smPath  = 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager'

        # PendingFileRenameOperations は「値」の存在確認のため Get-ItemProperty を使う。
        # 存在しない値の読み取りはエラーになるため SilentlyContinue + $null 判定で扱う。
        $pfro = Get-ItemProperty -Path $smPath -Name 'PendingFileRenameOperations' -ErrorAction SilentlyContinue

        $checks = [ordered]@{
            'Component Based Servicing (CBS)' = (Test-Path -Path $cbsPath)
            'Windows Update (再起動要求)'      = (Test-Path -Path $wuPath)
            'ファイル名変更の保留 (PFRO)'      = ($null -ne $pfro)
        }

        $detail = @()
        foreach ($key in $checks.Keys) {
            $stateText = '保留なし'
            if ($checks[$key]) { $stateText = '保留あり' }
            $detail += [PSCustomObject]@{ チェック箇所 = $key; 状態 = $stateText }
        }

        # CBS/WUの保留は再起動必須のサイン。PFROは一時ファイル削除等でも立つ軽微な
        # フラグのため、単独の場合はOK扱いとする(判定理由に明記)。
        $strongPending = ($checks['Component Based Servicing (CBS)'] -or $checks['Windows Update (再起動要求)'])

        if ($strongPending) {
            return New-DiagnosisResult -Name $itemName -Judgment '注意' `
                -Value '再起動の保留あり' `
                -Reason '更新適用のための再起動が保留されている(CBSまたはWindows Update)' `
                -Hint 'PCを再起動して更新の適用を完了させる' `
                -Detail $detail
        }
        elseif ($checks['ファイル名変更の保留 (PFRO)']) {
            return New-DiagnosisResult -Name $itemName -Judgment 'OK' `
                -Value 'ファイル名変更の保留のみ' `
                -Reason 'PFROは一時ファイルの差し替え待ちでも記録される軽微なフラグのため単独ではOK扱い' `
                -Hint '' -Detail $detail
        }
        else {
            return New-DiagnosisResult -Name $itemName -Judgment 'OK' `
                -Value '保留なし' -Reason '再起動を必要とする保留は見つからなかった' -Detail $detail
        }
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason $_.Exception.Message
    }
}
#endregion PC診断エンジン: 診断関数(システム基本情報)

#region PC診断エンジン: 診断関数(CPU・メモリ) ======================================

function Get-CpuLoadDiagnosis {
    <#
    .SYNOPSIS
        診断3: CPU負荷と上位プロセス。
    .NOTES
        Get-Counter のカウンターパスはOSの表示言語に依存するため使用しない。
        Win32_Processor の LoadPercentage は言語非依存で取得できる。
    #>
    [CmdletBinding()]
    param(
        [ValidateRange(1, 20)]
        [int]$TopCount = 5
    )
    $itemName = 'CPU負荷'
    try {
        $processors = @(Get-CimInstance -ClassName Win32_Processor -ErrorAction Stop)
        $loadValues = @($processors | Where-Object { $null -ne $_.LoadPercentage } |
            Select-Object -ExpandProperty LoadPercentage)

        if ($loadValues.Count -eq 0) {
            return New-DiagnosisResult -Name $itemName -Judgment '取得不可' `
                -Reason 'LoadPercentage が取得できなかった(仮想環境などで発生することがある)'
        }

        $avgLoad = [math]::Round(($loadValues | Measure-Object -Average).Average, 0)

        # Get-Process の CPU プロパティは「累積CPU時間(秒)」であり現在の使用率ではない。
        # 起動からCPUを多く使ってきたプロセスの特定に使う(レポートにも明記)。
        $topProcesses = @(Get-Process |
            Where-Object { $_.CPU -gt 0 } |
            Sort-Object -Property CPU -Descending |
            Select-Object -First $TopCount -Property @(
                @{ Name = 'プロセス名';        Expression = { $_.ProcessName } }
                @{ Name = 'PID';               Expression = { $_.Id } }
                @{ Name = '累積CPU時間(秒)';   Expression = { [math]::Round($_.CPU, 1) } }
                @{ Name = 'メモリ(MB)';        Expression = { [math]::Round($_.WorkingSet64 / 1MB, 1) } }
            ))

        $judgment = 'OK'
        $reason   = ('CPU使用率 {0}% は正常範囲' -f $avgLoad)
        $hint     = ''
        if ($avgLoad -ge 90) {
            $judgment = '警告'
            $reason   = ('CPU使用率 {0}% と非常に高い。処理が追いつかず全体が遅くなる状態' -f $avgLoad)
            $hint     = '下表の累積CPU時間が大きいプロセスを確認する。不要な常駐アプリの終了、ブラウザのタブ整理を試す'
        }
        elseif ($avgLoad -ge 70) {
            $judgment = '注意'
            $reason   = ('CPU使用率 {0}% とやや高い(瞬間値のため、繰り返し実行して傾向を見るのが望ましい)' -f $avgLoad)
            $hint     = 'タスクマネージャーでCPU使用率の推移を確認する。特定アプリが常に高い場合はそのアプリを調査する'
        }

        return New-DiagnosisResult -Name $itemName -Judgment $judgment `
            -Value ('使用率 {0}% (瞬間値)' -f $avgLoad) -Reason $reason -Hint $hint -Detail $topProcesses
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason $_.Exception.Message
    }
}

function Get-MemoryDiagnosis {
    <#
    .SYNOPSIS
        診断4: メモリ使用率と上位プロセス。
    .NOTES
        Win32_OperatingSystem の TotalVisibleMemorySize / FreePhysicalMemory の単位はKB。
        使用率 90%以上=警告 / 80%以上=注意。
    #>
    [CmdletBinding()]
    param(
        [ValidateRange(1, 20)]
        [int]$TopCount = 5
    )
    $itemName = 'メモリ使用率'
    try {
        $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop
        $totalKB = [double]$os.TotalVisibleMemorySize   # 単位: KB
        $freeKB  = [double]$os.FreePhysicalMemory       # 単位: KB
        $usedPct = [math]::Round((($totalKB - $freeKB) / $totalKB) * 100, 1)

        # WorkingSet64 = プロセスが使用中の物理メモリ(バイト)
        $topProcesses = @(Get-Process |
            Sort-Object -Property WorkingSet64 -Descending |
            Select-Object -First $TopCount -Property @(
                @{ Name = 'プロセス名';   Expression = { $_.ProcessName } }
                @{ Name = 'PID';          Expression = { $_.Id } }
                @{ Name = 'メモリ(MB)';   Expression = { [math]::Round($_.WorkingSet64 / 1MB, 1) } }
            ))

        $judgment = 'OK'
        $reason   = ('使用率 {0}% は正常範囲' -f $usedPct)
        $hint     = ''
        if ($usedPct -ge 90) {
            $judgment = '警告'
            $reason   = ('メモリ使用率 {0}% と逼迫している。ページファイルへの退避が多発し全体が遅くなる状態' -f $usedPct)
            $hint     = '使っていないアプリ・ブラウザのタブを閉じる。恒常的に90%を超える場合はメモリ増設を検討する'
        }
        elseif ($usedPct -ge 80) {
            $judgment = '注意'
            $reason   = ('メモリ使用率 {0}% とやや高い' -f $usedPct)
            $hint     = '下表のメモリ使用量が大きいプロセスを確認し、不要なものを終了する'
        }

        $valueText = ('{0}% 使用 ({1} / {2})' -f $usedPct,
            (Format-ByteSize (($totalKB - $freeKB) * 1KB)),
            (Format-ByteSize ($totalKB * 1KB)))

        return New-DiagnosisResult -Name $itemName -Judgment $judgment `
            -Value $valueText -Reason $reason -Hint $hint -Detail $topProcesses
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason $_.Exception.Message
    }
}
#endregion PC診断エンジン: 診断関数(CPU・メモリ)

#region PC診断エンジン: 診断関数(ストレージ) =======================================

function Get-DiskSpaceDiagnosis {
    <#
    .SYNOPSIS
        診断5: ディスク空き容量(DriveType=3 のローカル固定ディスクが対象)。
    .NOTES
        空き10%未満=警告 / 20%未満=注意。
    #>
    [CmdletBinding()]
    param()
    $itemName = 'ディスク空き容量'
    try {
        $disks = @(Get-CimInstance -ClassName Win32_LogicalDisk -Filter 'DriveType = 3' -ErrorAction Stop)
        if ($disks.Count -eq 0) {
            return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason 'ローカル固定ディスクが見つからなかった'
        }

        $detail = @()
        $judgment = 'OK'
        $worstText = @()
        foreach ($disk in $disks) {
            $freePct = 0.0
            if ([double]$disk.Size -gt 0) {
                $freePct = [math]::Round(([double]$disk.FreeSpace / [double]$disk.Size) * 100, 1)
            }
            $detail += [PSCustomObject]@{
                ドライブ    = $disk.DeviceID
                合計容量    = (Format-ByteSize ([double]$disk.Size))
                空き容量    = (Format-ByteSize ([double]$disk.FreeSpace))
                '空き率(%)' = $freePct
            }
            if ($freePct -lt 10) {
                $judgment = Get-WorseJudgment -Current $judgment -Candidate '警告'
                $worstText += ('{0} 空き{1}%' -f $disk.DeviceID, $freePct)
            }
            elseif ($freePct -lt 20) {
                $judgment = Get-WorseJudgment -Current $judgment -Candidate '注意'
                $worstText += ('{0} 空き{1}%' -f $disk.DeviceID, $freePct)
            }
        }

        $reason = '全ドライブで空き20%以上を確保できている'
        $hint   = ''
        if ($judgment -eq '警告') {
            $reason = ('空き容量が10%を下回るドライブがある: {0}' -f ($worstText -join ', '))
            $hint   = 'ディスククリーンアップ(cleanmgr)や「ストレージセンサー」で不要ファイルを削除する。大きなファイルの移動・アプリのアンインストールも検討'
        }
        elseif ($judgment -eq '注意') {
            $reason = ('空き容量が20%を下回るドライブがある: {0}' -f ($worstText -join ', '))
            $hint   = '不要ファイルの削除やダウンロードフォルダの整理で空きを確保する'
        }

        $valueText = ($detail | ForEach-Object { ('{0} 空き{1}%' -f $_.ドライブ, $_.'空き率(%)') }) -join ' / '
        return New-DiagnosisResult -Name $itemName -Judgment $judgment `
            -Value $valueText -Reason $reason -Hint $hint -Detail $detail
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason $_.Exception.Message
    }
}

function Get-PhysicalDiskDiagnosis {
    <#
    .SYNOPSIS
        診断6: 物理ディスク健全性(MediaType と HealthStatus)。
    .NOTES
        古いOSや一部仮想環境ではコマンド自体が失敗するため、その場合はスキップ扱い。
    #>
    [CmdletBinding()]
    param()
    $itemName = '物理ディスク健全性'
    try {
        $disks = @(Get-PhysicalDisk -ErrorAction Stop)
        if ($disks.Count -eq 0) {
            return New-DiagnosisResult -Name $itemName -Judgment 'スキップ' -Reason '物理ディスク情報が取得できなかった(仮想環境の可能性)'
        }

        $detail = @($disks | Select-Object -Property @(
            @{ Name = 'ディスク名'; Expression = { $_.FriendlyName } }
            @{ Name = '種別';       Expression = { [string]$_.MediaType } }
            @{ Name = '接続方式';   Expression = { [string]$_.BusType } }
            @{ Name = '健全性';     Expression = { [string]$_.HealthStatus } }
            @{ Name = '容量';       Expression = { Format-ByteSize ([double]$_.Size) } }
        ))

        # HealthStatus は環境により日本語表示となる場合があるため両方を正常として扱う
        $unhealthy = @($disks | Where-Object { @('Healthy', '正常') -notcontains [string]$_.HealthStatus })
        $hddCount  = @($disks | Where-Object { [string]$_.MediaType -eq 'HDD' }).Count

        if ($unhealthy.Count -gt 0) {
            $names = ($unhealthy | ForEach-Object { $_.FriendlyName }) -join ', '
            return New-DiagnosisResult -Name $itemName -Judgment '警告' `
                -Value ('異常あり: {0}' -f $names) `
                -Reason 'HealthStatusがHealthy以外のディスクがある。故障の予兆の可能性' `
                -Hint '至急、重要データのバックアップを取得する。ディスク交換を含めて専門部署やメーカーに相談する' `
                -Detail $detail
        }

        $hint = ''
        $valueText = ('全{0}台 正常' -f $disks.Count)
        if ($hddCount -gt 0) {
            $hint = ('HDDが{0}台搭載されている。体感速度の改善にはSSDへの換装が最も効果が大きい(要ハードウェア変更のため管理部門に相談)' -f $hddCount)
            $valueText = ('全{0}台 正常 (うちHDD {1}台)' -f $disks.Count, $hddCount)
        }
        return New-DiagnosisResult -Name $itemName -Judgment 'OK' `
            -Value $valueText -Reason '全ディスクのHealthStatusが正常' -Hint $hint -Detail $detail
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment 'スキップ' `
            -Reason ('物理ディスク情報を取得できない環境: {0}' -f $_.Exception.Message)
    }
}

function Get-TempFolderDiagnosis {
    <#
    .SYNOPSIS
        診断18: TEMPフォルダサイズ(1GB以上で注意)。
    #>
    [CmdletBinding()]
    param()
    $itemName = 'TEMPフォルダサイズ'
    try {
        # -Force で隠しファイルも対象にし、使用中ファイルのアクセスエラーは無視して続行する
        $tempPath = $env:TEMP
        $files = @(Get-ChildItem -LiteralPath $tempPath -Recurse -Force -File -ErrorAction SilentlyContinue)

        $totalBytes = 0.0
        $measured = $files | Measure-Object -Property Length -Sum
        if ($measured -and $measured.Sum) { $totalBytes = [double]$measured.Sum }

        $detail = @($files |
            Sort-Object -Property Length -Descending |
            Select-Object -First 5 -Property @(
                @{ Name = 'ファイル名';   Expression = { $_.Name } }
                @{ Name = 'サイズ';       Expression = { Format-ByteSize ([double]$_.Length) } }
                @{ Name = '最終更新日時'; Expression = { $_.LastWriteTime.ToString('yyyy/MM/dd HH:mm') } }
            ))

        $judgment = 'OK'
        $reason   = 'TEMPフォルダは1GB未満で問題なし'
        $hint     = ''
        if ($totalBytes -ge 1GB) {
            $judgment = '注意'
            $reason   = '一時ファイルが1GB以上蓄積している'
            $hint     = '「ディスククリーンアップ(cleanmgr)」または「設定 > システム > ストレージ」の一時ファイル削除を実行する。使用中のファイルは削除されないため実行中アプリを閉じてから行う'
        }

        return New-DiagnosisResult -Name $itemName -Judgment $judgment `
            -Value ('{0} ({1}ファイル)' -f (Format-ByteSize $totalBytes), $files.Count) `
            -Reason $reason -Hint $hint -Detail $detail
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason $_.Exception.Message
    }
}
#endregion PC診断エンジン: 診断関数(ストレージ)

#region PC診断エンジン: 診断関数(スタートアップ・サービス) =========================

function Get-StartupDiagnosis {
    <#
    .SYNOPSIS
        診断7: スタートアップ登録(WMI横断+レジストリRunキー直接列挙)。
    #>
    [CmdletBinding()]
    param()
    $itemName = 'スタートアップ登録'
    try {
        $entries = @()

        # (1) WMIによる横断取得(スタートアップフォルダ+主要Runキー)
        $wmiItems = @(Get-CimInstance -ClassName Win32_StartupCommand -ErrorAction SilentlyContinue)
        foreach ($item in $wmiItems) {
            $entries += [PSCustomObject]@{
                名前     = $item.Name
                取得元   = ('WMI: {0}' -f $item.Location)
                コマンド = $item.Command
            }
        }

        # (2) レジストリRunキーの直接列挙(WMIで拾えない場合の保険)
        $runKeys = @(
            @{ Path = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run';             Source = 'HKLM Run' }
            @{ Path = 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Run'; Source = 'HKLM Run (32bit)' }
            @{ Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run';             Source = 'HKCU Run' }
        )
        # Get-ItemProperty の結果に自動付与されるPowerShell管理用プロパティは除外する
        $systemProps = @('PSPath', 'PSParentPath', 'PSChildName', 'PSDrive', 'PSProvider')
        foreach ($key in $runKeys) {
            $props = Get-ItemProperty -Path $key.Path -ErrorAction SilentlyContinue
            if ($null -eq $props) { continue }
            foreach ($prop in $props.PSObject.Properties) {
                if ($systemProps -contains $prop.Name) { continue }
                # レジストリのREG_SZ値は最初のNUL文字までが本来の文字列だが、終端NULの
                # 後ろにゴミデータが残っている実例があるため、NULで分割し先頭のみ採用する。
                $commandText = ([string]$prop.Value -split "`0")[0]
                $entries += [PSCustomObject]@{
                    名前     = $prop.Name
                    取得元   = $key.Source
                    コマンド = $commandText
                }
            }
        }

        # WMIとレジストリで同じ項目が二重に取れるため、名前ベースでユニーク件数を数える
        $uniqueNames = @($entries | Select-Object -ExpandProperty 名前 | Sort-Object -Unique)
        $count = $uniqueNames.Count

        $judgment = 'OK'
        $reason   = ('スタートアップ登録 {0}件は一般的な範囲' -f $count)
        $hint     = ''
        if ($count -ge 15) {
            $judgment = '注意'
            $reason   = ('スタートアップ登録が{0}件と多い。サインイン直後の動作が重くなる一因' -f $count)
            $hint     = 'タスクマネージャーの「スタートアップアプリ」タブで、不要なアプリを「無効化」する(削除ではないためいつでも戻せる)'
        }

        return New-DiagnosisResult -Name $itemName -Judgment $judgment `
            -Value ('{0}件 (重複除去後)' -f $count) -Reason $reason -Hint $hint `
            -Detail @($entries | Sort-Object -Property 名前)
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason $_.Exception.Message
    }
}

function Get-StoppedAutoServiceDiagnosis {
    <#
    .SYNOPSIS
        診断8: 「自動」開始設定なのに停止しているサービス。
    .NOTES
        「自動(遅延開始)」や、処理完了後に自ら停止する仕様のサービスがあるため、
        遅延開始は除外し、少数ならOK扱いとする。
    #>
    [CmdletBinding()]
    param()
    $itemName = '自動開始サービスの停止'
    try {
        # WQLフィルタでWMI側から絞り込んで受け取る
        $stopped = @(Get-CimInstance -ClassName Win32_Service `
            -Filter "StartMode = 'Auto' AND State <> 'Running'" -ErrorAction Stop)

        # DelayedAutoStart(自動・遅延開始)は起動直後に停止していても正常なので除外する。
        # 古いOSではこのプロパティが存在しない($null)ため -ne $true で比較する。
        $targets = @($stopped | Where-Object { $_.DelayedAutoStart -ne $true })

        $detail = @($targets | Select-Object -Property @(
            @{ Name = 'サービス名'; Expression = { $_.Name } }
            @{ Name = '表示名';     Expression = { $_.DisplayName } }
            @{ Name = '状態';       Expression = { $_.State } }
            @{ Name = '終了コード'; Expression = { $_.ExitCode } }
        ))

        if ($targets.Count -eq 0) {
            return New-DiagnosisResult -Name $itemName -Judgment 'OK' `
                -Value '該当なし' -Reason '自動開始設定で停止中のサービスはない(遅延開始を除く)'
        }
        elseif ($targets.Count -le 2) {
            return New-DiagnosisResult -Name $itemName -Judgment 'OK' `
                -Value ('{0}件' -f $targets.Count) `
                -Reason '少数のみ。処理完了後に自ら停止する仕様のサービス(ライセンス認証等)の可能性が高い' `
                -Detail $detail
        }
        else {
            return New-DiagnosisResult -Name $itemName -Judgment '注意' `
                -Value ('{0}件' -f $targets.Count) `
                -Reason '自動開始のはずのサービスが複数停止している。必要な機能が動いていない可能性' `
                -Hint 'services.msc で該当サービスの状態を確認する。業務システム関連のサービスが含まれる場合は手動開始を試し、繰り返し停止するならイベントログを確認する' `
                -Detail $detail
        }
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason $_.Exception.Message
    }
}
#endregion PC診断エンジン: 診断関数(スタートアップ・サービス)

#region PC診断エンジン: 診断関数(イベントログ) =====================================

function Get-SystemEventLogDiagnosis {
    <#
    .SYNOPSIS
        診断9: システムイベントログ(Critical/Error集計と重要イベント検出)。
    #>
    [CmdletBinding()]
    param(
        [int]$Days = 7,
        [int]$MaxEvents = 300
    )
    $itemName = 'システムイベントログ'
    try {
        $startTime = (Get-Date).AddDays(-1 * $Days)

        # FilterHashtable はログ側で絞り込むため高速。-MaxEvents で実行時間の上限を抑える。
        # 該当0件のとき Get-WinEvent はエラーを出すため SilentlyContinue で空配列扱いにする。
        $winEventParams = @{
            FilterHashtable = @{ LogName = 'System'; Level = @(1, 2); StartTime = $startTime }
            MaxEvents       = $MaxEvents
            ErrorAction     = 'SilentlyContinue'
        }
        $events = @(Get-WinEvent @winEventParams)

        # 重要イベントの定義表(定義を追加すれば検出対象を拡張できる)
        $importantDefs = @(
            @{
                Label    = 'ストレージ関連エラー'
                Pattern  = 'disk|Ntfs|volmgr|storahci|stornvme|storport'
                Ids      = @(7, 51, 129, 153)
                Meaning  = '不良セクタ(7)・ページング エラー(51)・デバイス応答なしリセット(129)・I/O再試行(153)。ディスク故障の予兆の可能性'
                Judgment = '警告'
            }
            @{
                Label    = '予期しないシャットダウン (Kernel-Power 41)'
                Pattern  = 'Kernel-Power'
                Ids      = @(41)
                Meaning  = '正常終了せずに電源が切れた記録。電源断・強制電源OFF・ブルースクリーンの後に記録される'
                Judgment = '注意'
            }
            @{
                Label    = 'ハードウェアエラー (WHEA-Logger)'
                Pattern  = 'WHEA-Logger'
                Ids      = @()   # 空配列 = イベントID不問
                Meaning  = 'CPU・メモリ・PCIeなどハードウェア自体のエラー検出。繰り返し出る場合は機器故障の可能性'
                Judgment = '警告'
            }
        )

        $judgment = 'OK'
        $detail = @()
        foreach ($def in $importantDefs) {
            $hits = @($events | Where-Object {
                ($_.ProviderName -match $def.Pattern) -and
                ($def.Ids.Count -eq 0 -or $def.Ids -contains $_.Id)
            })
            if ($hits.Count -gt 0) {
                $judgment = Get-WorseJudgment -Current $judgment -Candidate $def.Judgment
                $detail += [PSCustomObject]@{
                    種別 = '重要イベント検出'
                    内容 = $def.Label
                    件数 = $hits.Count
                    補足 = $def.Meaning
                }
            }
        }

        $byProvider = @($events | Group-Object -Property ProviderName |
            Sort-Object -Property Count -Descending | Select-Object -First 5)
        foreach ($group in $byProvider) {
            $detail += [PSCustomObject]@{
                種別 = 'プロバイダ別件数(上位)'
                内容 = $group.Name
                件数 = $group.Count
                補足 = ''
            }
        }

        $reason = ('直近{0}日のCritical/Errorは{1}件' -f $Days, $events.Count)
        $hint = ''
        if ($judgment -eq '警告') {
            $reason = ('ハードウェア障害の予兆となる重要イベントを検出(直近{0}日 全{1}件中)' -f $Days, $events.Count)
            $hint   = '重要イベント検出行の内容を確認する。ストレージ/WHEA系はデータバックアップを最優先し、専門部署やメーカー診断に相談する'
        }
        elseif ($judgment -eq '注意') {
            $reason = ('予期しないシャットダウンの記録あり(直近{0}日 全{1}件中)' -f $Days, $events.Count)
            $hint   = '電源ボタン長押しでの強制終了を避ける。心当たりがない場合は電源ユニット・バッテリー・熱の問題も疑う'
        }
        elseif ($events.Count -ge 30) {
            $judgment = '注意'
            $reason   = ('直近{0}日でCritical/Errorが{1}件と多め' -f $Days, $events.Count)
            $hint     = 'イベントビューアーで件数上位のプロバイダのエラー内容を確認する'
        }

        return New-DiagnosisResult -Name $itemName -Judgment $judgment `
            -Value ('Critical/Error {0}件 / 直近{1}日' -f $events.Count, $Days) `
            -Reason $reason -Hint $hint -Detail $detail
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason $_.Exception.Message
    }
}

function Get-AppEventLogDiagnosis {
    <#
    .SYNOPSIS
        診断10: アプリケーションイベントログ(Error集計とクラッシュ検出)。
    #>
    [CmdletBinding()]
    param(
        [int]$Days = 7,
        [int]$MaxEvents = 300
    )
    $itemName = 'アプリケーションイベントログ'
    try {
        $startTime = (Get-Date).AddDays(-1 * $Days)
        $winEventParams = @{
            FilterHashtable = @{ LogName = 'Application'; Level = @(1, 2); StartTime = $startTime }
            MaxEvents       = $MaxEvents
            ErrorAction     = 'SilentlyContinue'
        }
        $events = @(Get-WinEvent @winEventParams)

        # クラッシュ検出: Application Error (ID 1000) がアプリ異常終了の代表イベント
        $crashes = @($events | Where-Object { $_.ProviderName -eq 'Application Error' -and $_.Id -eq 1000 })
        $werRecords = @($events | Where-Object { $_.ProviderName -match 'Windows Error Reporting' })

        # クラッシュしたアプリ名の抽出: ID1000 はイベントデータの先頭(Properties[0])がアプリ名
        $crashApps = @()
        foreach ($ev in $crashes) {
            try {
                if ($ev.Properties.Count -gt 0) { $crashApps += [string]$ev.Properties[0].Value }
            }
            catch {
                # イベントデータが読めない個体はスキップ(全体を止めない)
            }
        }
        $topCrashApps = @($crashApps | Group-Object | Sort-Object -Property Count -Descending | Select-Object -First 3)

        $detail = @()
        foreach ($group in $topCrashApps) {
            $detail += [PSCustomObject]@{
                種別 = 'クラッシュしたアプリ'
                内容 = $group.Name
                件数 = $group.Count
                補足 = 'Application Error (ID 1000) の記録より'
            }
        }
        $byProvider = @($events | Group-Object -Property ProviderName |
            Sort-Object -Property Count -Descending | Select-Object -First 5)
        foreach ($group in $byProvider) {
            $detail += [PSCustomObject]@{
                種別 = 'プロバイダ別件数(上位)'
                内容 = $group.Name
                件数 = $group.Count
                補足 = ''
            }
        }

        $judgment = 'OK'
        $reason   = ('直近{0}日のErrorは{1}件、うちクラッシュ{2}件' -f $Days, $events.Count, $crashes.Count)
        $hint     = ''
        if ($crashes.Count -ge 15) {
            $judgment = '警告'
            $reason   = ('アプリのクラッシュが直近{0}日で{1}件と多発している' -f $Days, $crashes.Count)
            $hint     = 'クラッシュしたアプリ欄を確認する。特定アプリに集中している場合は、そのアプリの更新・修復インストール・再インストールを試す'
        }
        elseif ($crashes.Count -ge 5) {
            $judgment = '注意'
            $reason   = ('アプリのクラッシュが直近{0}日で{1}件記録されている' -f $Days, $crashes.Count)
            $hint     = 'クラッシュしたアプリ欄を確認し、頻発するアプリは更新や修復を試す'
        }
        elseif ($events.Count -ge 30) {
            $judgment = '注意'
            $reason   = ('直近{0}日でErrorが{1}件と多め(クラッシュは少数)' -f $Days, $events.Count)
            $hint     = 'イベントビューアーで件数上位プロバイダのエラー内容を確認する'
        }

        return New-DiagnosisResult -Name $itemName -Judgment $judgment `
            -Value ('Error {0}件 / クラッシュ {1}件 / WER {2}件' -f $events.Count, $crashes.Count, $werRecords.Count) `
            -Reason $reason -Hint $hint -Detail $detail
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason $_.Exception.Message
    }
}
#endregion PC診断エンジン: 診断関数(イベントログ)

#region PC診断エンジン: 診断関数(更新・セキュリティ・ネットワーク) =================

function Get-WindowsUpdateDiagnosis {
    <#
    .SYNOPSIS
        診断11: Windows Update適用状況(最終適用が90日以上前なら注意)。
    .NOTES
        Get-HotFix はOS品質更新の一部のみが対象で、ストアアプリ更新などは含まれない。
    #>
    [CmdletBinding()]
    param()
    $itemName = 'Windows Update適用状況'
    try {
        $hotfixes = @(Get-HotFix -ErrorAction Stop |
            Where-Object { $null -ne $_.InstalledOn } |
            Sort-Object -Property InstalledOn -Descending)

        if ($hotfixes.Count -eq 0) {
            return New-DiagnosisResult -Name $itemName -Judgment '取得不可' `
                -Reason '適用日付付きの更新履歴が取得できなかった'
        }

        $latest = $hotfixes[0]
        $daysSince = [int]((Get-Date) - $latest.InstalledOn).TotalDays

        $detail = @($hotfixes | Select-Object -First 5 -Property @(
            @{ Name = '更新プログラム'; Expression = { $_.HotFixID } }
            @{ Name = '種類';           Expression = { $_.Description } }
            @{ Name = '適用日';         Expression = { $_.InstalledOn.ToString('yyyy/MM/dd') } }
        ))

        $judgment = 'OK'
        $reason   = ('最終適用が{0}日前で更新は比較的最近行われている' -f $daysSince)
        $hint     = ''
        if ($daysSince -ge 90) {
            $judgment = '注意'
            $reason   = ('最後の更新適用から{0}日経過している。セキュリティ修正や不具合修正が長期間当たっていない可能性' -f $daysSince)
            $hint     = '「設定 > Windows Update」で更新プログラムのチェックを実行する。組織の更新管理下にある場合は管理部門の配信スケジュールを確認する'
        }

        return New-DiagnosisResult -Name $itemName -Judgment $judgment `
            -Value ('最終適用 {0} ({1}日前 / {2})' -f $latest.InstalledOn.ToString('yyyy/MM/dd'), $daysSince, $latest.HotFixID) `
            -Reason $reason -Hint $hint -Detail $detail
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason $_.Exception.Message
    }
}

function Get-DefenderDiagnosis {
    <#
    .SYNOPSIS
        診断12: Windows Defender状態(保護有効性・定義鮮度・スキャン実行中の推定)。
    .NOTES
        他社製セキュリティ製品導入時などコマンドレット不在環境ではスキップする。
    #>
    [CmdletBinding()]
    param()
    $itemName = 'Windows Defender状態'

    # 環境依存コマンドレットは存在確認してから呼び出す
    if (-not (Get-Command -Name Get-MpComputerStatus -ErrorAction SilentlyContinue)) {
        return New-DiagnosisResult -Name $itemName -Judgment 'スキップ' `
            -Reason 'Get-MpComputerStatus が存在しない環境(他社製セキュリティ製品を使用中の可能性)' `
            -Hint '導入されているセキュリティ製品の管理画面で保護状態を確認する'
    }

    try {
        $status = Get-MpComputerStatus -ErrorAction Stop

        # スキャン実行中の推定: 開始時刻が終了時刻より新しい(=開始したがまだ終わっていない)
        $fullScanRunning = $false
        if ($status.FullScanStartTime) {
            if (-not $status.FullScanEndTime) { $fullScanRunning = $true }
            elseif ($status.FullScanEndTime -lt $status.FullScanStartTime) { $fullScanRunning = $true }
        }
        $quickScanRunning = $false
        if ($status.QuickScanStartTime) {
            if (-not $status.QuickScanEndTime) { $quickScanRunning = $true }
            elseif ($status.QuickScanEndTime -lt $status.QuickScanStartTime) { $quickScanRunning = $true }
        }

        $rtText = '無効'
        if ($status.RealTimeProtectionEnabled) { $rtText = '有効' }
        $sigDate = ''
        if ($status.AntivirusSignatureLastUpdated) {
            $sigDate = $status.AntivirusSignatureLastUpdated.ToString('yyyy/MM/dd HH:mm')
        }
        $scanText = 'なし'
        if ($fullScanRunning) { $scanText = 'フルスキャン実行中の可能性' }
        elseif ($quickScanRunning) { $scanText = 'クイックスキャン実行中の可能性' }

        $detail = @(
            [PSCustomObject]@{ 項目 = 'リアルタイム保護';          値 = $rtText }
            [PSCustomObject]@{ 項目 = 'ウイルス対策エンジン';      値 = [string]$status.AMRunningMode }
            [PSCustomObject]@{ 項目 = '定義ファイル最終更新';      値 = $sigDate }
            [PSCustomObject]@{ 項目 = '定義ファイル経過日数';      値 = ('{0}日' -f $status.AntivirusSignatureAge) }
            [PSCustomObject]@{ 項目 = 'スキャン実行中(推定)';      値 = $scanText }
        )

        if (-not $status.RealTimeProtectionEnabled) {
            return New-DiagnosisResult -Name $itemName -Judgment '警告' `
                -Value 'リアルタイム保護: 無効' `
                -Reason 'リアルタイム保護が無効。マルウェア感染リスクが高い状態(他社製品が保護している場合を除く)' `
                -Hint 'Windowsセキュリティの画面で保護状態を確認する。組織のポリシーで他社製品が有効な場合は問題ないこともあるため管理部門に確認する' `
                -Detail $detail
        }

        $judgment = 'OK'
        $reason   = 'リアルタイム保護が有効で定義ファイルも新しい'
        $hint     = ''
        if ($fullScanRunning -or $quickScanRunning) {
            $judgment = '注意'
            $reason   = 'ウイルススキャンが実行中の可能性がある。スキャン中はディスク・CPU負荷で一時的に動作が遅くなる'
            $hint     = 'スキャン完了まで待ってから速度を再確認する。業務時間帯とスキャンスケジュールが重なる場合は時間帯変更を管理部門に相談する'
        }
        elseif ($status.AntivirusSignatureAge -gt 7) {
            $judgment = '注意'
            $reason   = ('定義ファイルが{0}日間更新されていない' -f $status.AntivirusSignatureAge)
            $hint     = 'Windowsセキュリティで「保護の更新」を手動実行する。繰り返し失敗する場合はネットワークや更新配信の問題を疑う'
        }

        return New-DiagnosisResult -Name $itemName -Judgment $judgment `
            -Value ('リアルタイム保護: {0} / 定義 {1}日前' -f $rtText, $status.AntivirusSignatureAge) `
            -Reason $reason -Hint $hint -Detail $detail
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment 'スキップ' `
            -Reason ('Defender状態を取得できなかった: {0}' -f $_.Exception.Message)
    }
}

function Get-NetworkDiagnosis {
    <#
    .SYNOPSIS
        診断13: ネットワーク基本診断(アダプタ→既定ゲートウェイ疎通→DNS→プロキシ)。
    #>
    [CmdletBinding()]
    param()
    $itemName = 'ネットワーク'
    try {
        $detail = @()
        $judgment = 'OK'
        $reasons = @()

        # (1) 有効なネットワークアダプタ
        $adapters = @(Get-NetAdapter -ErrorAction Stop | Where-Object { $_.Status -eq 'Up' })
        foreach ($adapter in $adapters) {
            $detail += [PSCustomObject]@{
                確認内容 = '有効なアダプタ'
                結果     = ('{0} ({1})' -f $adapter.Name, $adapter.InterfaceDescription)
                補足     = ('リンク速度: {0}' -f $adapter.LinkSpeed)
            }
        }
        if ($adapters.Count -eq 0) {
            $detail += [PSCustomObject]@{ 確認内容 = '有効なアダプタ'; 結果 = 'なし'; 補足 = '' }
            return New-DiagnosisResult -Name $itemName -Judgment '警告' `
                -Value '有効なアダプタなし' `
                -Reason '動作中のネットワークアダプタがない。ケーブル抜け・Wi-Fi無効・機内モードの可能性' `
                -Hint 'LANケーブルの接続、Wi-Fiスイッチ、機内モードのON/OFFを確認する' -Detail $detail
        }

        # (2) 既定ゲートウェイへの疎通確認
        $gwConfig = Get-NetIPConfiguration -ErrorAction SilentlyContinue |
            Where-Object { $null -ne $_.IPv4DefaultGateway } | Select-Object -First 1
        $gatewayAddr = ''
        if ($gwConfig) {
            $gatewayAddr = ($gwConfig.IPv4DefaultGateway | Select-Object -First 1).NextHop
        }

        if ([string]::IsNullOrEmpty($gatewayAddr)) {
            $judgment = Get-WorseJudgment -Current $judgment -Candidate '警告'
            $reasons += '既定ゲートウェイが設定されていない(IPアドレス取得失敗の可能性)'
            $detail += [PSCustomObject]@{ 確認内容 = '既定ゲートウェイ'; 結果 = '未設定'; 補足 = 'DHCPからのアドレス取得に失敗している可能性' }
        }
        else {
            $pingOk = Test-Connection -ComputerName $gatewayAddr -Count 1 -Quiet -ErrorAction SilentlyContinue
            if ($pingOk) {
                $detail += [PSCustomObject]@{ 確認内容 = '既定ゲートウェイ疎通'; 結果 = ('OK ({0})' -f $gatewayAddr); 補足 = 'ping応答あり' }
            }
            else {
                $judgment = Get-WorseJudgment -Current $judgment -Candidate '注意'
                $reasons += ('既定ゲートウェイ {0} からping応答がない' -f $gatewayAddr)
                $detail += [PSCustomObject]@{ 確認内容 = '既定ゲートウェイ疎通'; 結果 = ('応答なし ({0})' -f $gatewayAddr); 補足 = 'ルーター側がICMP応答を無効にしている場合もあるため単独では故障と断定できない' }
            }
        }

        # (3) DNS名前解決(example.com はテスト用に予約された実在ドメイン)
        try {
            $dnsResult = Resolve-DnsName -Name 'example.com' -Type A -ErrorAction Stop | Select-Object -First 1
            $detail += [PSCustomObject]@{ 確認内容 = 'DNS名前解決'; 結果 = ('OK (example.com -> {0})' -f $dnsResult.IPAddress); 補足 = '' }
        }
        catch {
            $judgment = Get-WorseJudgment -Current $judgment -Candidate '警告'
            $reasons += 'DNS名前解決に失敗した(名前解決できないとWebやサーバーへ接続できない)'
            $detail += [PSCustomObject]@{ 確認内容 = 'DNS名前解決'; 結果 = '失敗'; 補足 = $_.Exception.Message }
        }

        # (4) プロキシ設定(HKCU の Internet Settings)
        $proxyReg = Get-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Internet Settings' -ErrorAction SilentlyContinue
        $proxyText = '無効'
        if ($proxyReg -and $proxyReg.ProxyEnable -eq 1) {
            $proxyText = ('有効: {0}' -f $proxyReg.ProxyServer)
        }
        if ($proxyReg -and $proxyReg.AutoConfigURL) {
            $proxyText = ('{0} / 自動構成(PAC): {1}' -f $proxyText, $proxyReg.AutoConfigURL)
        }
        $detail += [PSCustomObject]@{ 確認内容 = 'プロキシ設定'; 結果 = $proxyText; 補足 = '意図しないプロキシ設定は「Webだけ繋がらない」原因になる' }

        $reason = 'アダプタ・ゲートウェイ疎通・DNSのいずれも正常'
        $hint = ''
        if ($reasons.Count -gt 0) {
            $reason = $reasons -join ' / '
            $hint   = 'ルーターの再起動、LANケーブル・Wi-Fi接続先の確認を行う。社内ネットワークの場合はネットワーク管理者に切り分け結果(この表)を伝えると調査が早い'
        }

        return New-DiagnosisResult -Name $itemName -Judgment $judgment `
            -Value ('アダプタ{0}件 / GW疎通・DNSは詳細参照' -f $adapters.Count) `
            -Reason $reason -Hint $hint -Detail $detail
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason $_.Exception.Message
    }
}
#endregion PC診断エンジン: 診断関数(更新・セキュリティ・ネットワーク)

#region PC診断エンジン: 診断関数(電源・バッテリー・BIOS/UEFI・ドライバー・ページファイル) ======

function Get-PowerPlanDiagnosis {
    <#
    .SYNOPSIS
        診断14: 電源プラン(省電力プランは体感の遅さの原因になり得る)。
    .NOTES
        powercfg /getactivescheme の出力文言はOS言語で変わるが、プランのGUIDは
        全言語共通のため、プラン名ではなくGUIDで判定する(言語非依存)。
    #>
    [CmdletBinding()]
    param()
    $itemName = '電源プラン'
    try {
        # 外部コマンドの出力は文字列配列で返る。2>&1 でエラー出力も含めて受け取る。
        $rawOutput = powercfg /getactivescheme 2>&1
        $text = [string]::Join(' ', @($rawOutput | ForEach-Object { [string]$_ }))

        $guid = ''
        $planName = '(名称不明)'
        if ($text -match '(?i)([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})') {
            $guid = $Matches[1].ToLower()
        }
        if ($text -match '\(([^\)]+)\)') {
            $planName = $Matches[1]
        }

        if ([string]::IsNullOrEmpty($guid)) {
            return New-DiagnosisResult -Name $itemName -Judgment '取得不可' `
                -Reason 'powercfg の出力から電源プランGUIDを特定できなかった'
        }

        $detail = @(
            [PSCustomObject]@{ 項目 = 'アクティブなプラン'; 値 = $planName }
            [PSCustomObject]@{ 項目 = 'GUID';               値 = $guid }
        )

        # 既知のプランGUID(全言語共通)で判定
        $judgment = 'OK'
        $reason   = ''
        $hint     = ''
        switch ($guid) {
            'a1841308-3541-4fab-bc81-f71556f20b4a' {
                $judgment = '注意'
                $reason   = '「省電力」プランが有効。CPU性能を意図的に抑えるため動作が遅く感じる原因になる'
                $hint     = '「コントロールパネル > 電源オプション」または「設定 > 電源」でバランス以上のプランに変更する(バッテリー駆動時間とのトレードオフに留意)'
                break
            }
            '381b4222-f694-41f0-9685-ff5bb260df2e' {
                $reason = '「バランス」プランが有効。標準的な設定で問題なし'
                break
            }
            '8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c' {
                $reason = '「高パフォーマンス」プランが有効。性能面の問題なし'
                break
            }
            'e9a42b02-d5df-448d-aa00-03f14749eb61' {
                $reason = '「究極のパフォーマンス」プランが有効。性能面の問題なし'
                break
            }
            default {
                $reason = 'メーカー独自またはカスタムの電源プラン。既知の省電力プランではないためOK扱い'
            }
        }

        return New-DiagnosisResult -Name $itemName -Judgment $judgment `
            -Value $planName -Reason $reason -Hint $hint -Detail $detail
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason $_.Exception.Message
    }
}

function Get-BatteryDiagnosis {
    <#
    .SYNOPSIS
        診断15: バッテリー状態(搭載判定・劣化度・充電率・電源状態・サイクル数)。
    .NOTES
        劣化度は「満充電容量/設計容量」で判定する(80%以上=OK / 60〜80%未満=注意 /
        60%未満=警告)。容量は ROOT\WMI のバッテリークラスを第一手段とし、取得できない
        機種は powercfg /batteryreport のXML出力で代替する(一時XMLは必ず削除する)。
        複数バッテリー搭載機は容量を合算して判定する。バッテリー非搭載機
        (デスクトップPC等)は異常ではないため「対象外」として記録する。
    #>
    [CmdletBinding()]
    param()
    $itemName = 'バッテリー状態'
    try {
        $batteries = @(Get-CimInstance -ClassName Win32_Battery -ErrorAction SilentlyContinue)
        if ($batteries.Count -eq 0) {
            return New-DiagnosisResult -Name $itemName -Judgment '対象外' `
                -Value 'バッテリー非搭載' `
                -Reason 'バッテリーが搭載されていない(デスクトップPC等)。ノートPC向けの診断項目のため対象外'
        }

        # 電源状態: BatteryStatus は数値コードで返るため言語非依存で判定できる
        $statusMap = @{
            1  = '放電中(バッテリー駆動)'; 2 = 'AC接続';           3 = 'AC接続(満充電)'
            4  = '放電中(残量低)';         5 = '放電中(残量危険)'; 6 = '充電中'
            7  = '充電中(残量高)';         8 = '充電中(残量低)';   9 = '充電中(残量危険)'
            10 = '不明';                   11 = '部分充電'
        }
        $statusTexts = @()
        $chargeTexts = @()
        $onBattery = $false
        foreach ($battery in $batteries) {
            $code = [int]$battery.BatteryStatus
            $statusText = ('コード {0}' -f $code)
            if ($statusMap.ContainsKey($code)) { $statusText = $statusMap[$code] }
            $statusTexts += $statusText
            if (@(1, 4, 5) -contains $code) { $onBattery = $true }
            if ($null -ne $battery.EstimatedChargeRemaining) {
                $chargeTexts += ('{0}%' -f $battery.EstimatedChargeRemaining)
            }
        }
        $chargeText = '不明'
        if ($chargeTexts.Count -gt 0) { $chargeText = $chargeTexts -join ' / ' }
        $powerStateText = $statusTexts -join ' / '

        # 容量の第一手段: ROOT\WMI のバッテリークラス(複数搭載機は合算)
        $designCapacity = 0.0
        $fullCapacity   = 0.0
        $capacitySource = ''
        try {
            $staticItems = @(Get-CimInstance -Namespace 'ROOT\WMI' -ClassName 'BatteryStaticData' -ErrorAction Stop)
            $fullItems   = @(Get-CimInstance -Namespace 'ROOT\WMI' -ClassName 'BatteryFullChargedCapacity' -ErrorAction Stop)
            foreach ($item in $staticItems) {
                if ([double]$item.DesignedCapacity -gt 0) { $designCapacity += [double]$item.DesignedCapacity }
            }
            foreach ($item in $fullItems) {
                if ([double]$item.FullChargedCapacity -gt 0) { $fullCapacity += [double]$item.FullChargedCapacity }
            }
            if ($designCapacity -gt 0 -and $fullCapacity -gt 0) { $capacitySource = 'WMI (ROOT\WMI)' }
        }
        catch {
            # ドライバがこれらのクラスを公開しない機種があるため powercfg で代替する
        }

        # サイクル数(対応機種のみ。クラス不在・0のままは「未対応」表示)
        $cycleText = '未対応'
        try {
            $cycleItems = @(Get-CimInstance -Namespace 'ROOT\WMI' -ClassName 'BatteryCycleCount' -ErrorAction Stop)
            $cycleSum = 0
            foreach ($item in $cycleItems) { $cycleSum += [int]$item.CycleCount }
            if ($cycleSum -gt 0) { $cycleText = ('{0} 回' -f $cycleSum) }
        }
        catch {
            # 未対応機種はクラス自体が存在しない
        }

        # 代替手段: powercfg /batteryreport のXML出力(一時XMLは必ず削除する)
        if ($designCapacity -le 0 -or $fullCapacity -le 0) {
            $xmlPath = Join-Path -Path $env:TEMP -ChildPath ('BatteryReport_{0}.xml' -f (Get-Date -Format 'yyyyMMddHHmmssfff'))
            try {
                $null = powercfg /batteryreport /xml /output "$xmlPath" 2>&1
                if (Test-Path -LiteralPath $xmlPath) {
                    # XmlDocument.Load はXML宣言のエンコーディングに従って読み込む。
                    # PowerShellのプロパティアクセスは既定名前空間を無視できるため、
                    # 名前空間マネージャなしで要素を辿れる。
                    $reportXml = New-Object System.Xml.XmlDocument
                    $reportXml.Load($xmlPath)
                    $xmlDesign = 0.0
                    $xmlFull   = 0.0
                    $xmlCycle  = 0
                    foreach ($batteryNode in @($reportXml.BatteryReport.Batteries.Battery)) {
                        if ($null -eq $batteryNode) { continue }
                        $xmlDesign += [double]$batteryNode.DesignCapacity
                        $xmlFull   += [double]$batteryNode.FullChargeCapacity
                        $xmlCycle  += [int]$batteryNode.CycleCount
                    }
                    if ($xmlDesign -gt 0 -and $xmlFull -gt 0) {
                        $designCapacity = $xmlDesign
                        $fullCapacity   = $xmlFull
                        $capacitySource = 'powercfg /batteryreport'
                    }
                    if ($cycleText -eq '未対応' -and $xmlCycle -gt 0) { $cycleText = ('{0} 回' -f $xmlCycle) }
                }
            }
            catch {
                # 代替手段も失敗した場合は容量なしのまま後段の「取得不可」判定に委ねる
            }
            finally {
                if (Test-Path -LiteralPath $xmlPath) {
                    Remove-Item -LiteralPath $xmlPath -Force -ErrorAction SilentlyContinue
                }
            }
        }

        $detail = @(
            [PSCustomObject]@{ 項目 = 'バッテリー本数'; 値 = ('{0} 本' -f $batteries.Count) }
            [PSCustomObject]@{ 項目 = '電源状態';       値 = $powerStateText }
            [PSCustomObject]@{ 項目 = '現在の充電率';   値 = $chargeText }
            [PSCustomObject]@{ 項目 = 'サイクル数';     値 = $cycleText }
        )

        # 設計容量・満充電容量の両方が取れない機種では劣化度を判定できないため、
        # 状態のみ記録して「取得不可」とする(OK扱いにはしない)
        if ($designCapacity -le 0 -or $fullCapacity -le 0) {
            return New-DiagnosisResult -Name $itemName -Judgment '取得不可' `
                -Value ('充電 {0} / {1}' -f $chargeText, $powerStateText) `
                -Reason '設計容量・満充電容量が取得できず、劣化度(容量比較)を判定できない機種' `
                -Hint '詳細レポートは powercfg /batteryreport で生成できる。劣化が気になる場合はメーカー提供の診断ツールを確認する' `
                -Detail $detail
        }

        $healthPct = [math]::Round(($fullCapacity / $designCapacity) * 100, 1)
        $detail += [PSCustomObject]@{ 項目 = '設計容量';     値 = ('{0:N0} mWh' -f $designCapacity) }
        $detail += [PSCustomObject]@{ 項目 = '満充電容量';   値 = ('{0:N0} mWh' -f $fullCapacity) }
        $detail += [PSCustomObject]@{ 項目 = '容量維持率';   値 = ('{0}%' -f $healthPct) }
        $detail += [PSCustomObject]@{ 項目 = '容量の取得元'; 値 = $capacitySource }

        $judgment = 'OK'
        $reason   = ('満充電容量が設計容量の{0}%を維持している' -f $healthPct)
        $hint     = ''
        if ($healthPct -lt 60) {
            $judgment = '警告'
            $reason   = ('満充電容量が設計容量の{0}%まで低下している。駆動時間が大幅に短くなっている状態' -f $healthPct)
            $hint     = 'バッテリー交換の検討を推奨する(交換可否・費用はメーカーや管理部門に相談)。メーカー提供の診断ツールがあれば併せて確認する。詳細レポートは powercfg /batteryreport でも生成できる'
        }
        elseif ($healthPct -lt 80) {
            $judgment = '注意'
            $reason   = ('満充電容量が設計容量の{0}%まで低下しており劣化が進行している' -f $healthPct)
            $hint     = '駆動時間が短いと感じる場合はメーカー提供の診断ツールでの確認や交換の検討を始める。詳細レポートは powercfg /batteryreport でも生成できる'
        }
        elseif ($onBattery) {
            $hint = 'バッテリー駆動中はWindowsが性能を抑える場合がある。動作が遅いと感じる場合はAC接続の状態で再確認する'
        }

        return New-DiagnosisResult -Name $itemName -Judgment $judgment `
            -Value ('容量維持率 {0}% / 充電 {1} / {2}' -f $healthPct, $chargeText, $powerStateText) `
            -Reason $reason -Hint $hint -Detail $detail
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason $_.Exception.Message
    }
}

function Get-BiosUefiDiagnosis {
    <#
    .SYNOPSIS
        診断16: BIOS/UEFI情報と設定(バージョン・ファームウェア種別・セキュアブート・TPM)。
    .NOTES
        ファームウェア種別とセキュアブートは、表示文字列に依存しないレジストリ数値
        (PEFirmwareType: 1=レガシーBIOS/2=UEFI、UEFISecureBootEnabled: 1=有効/0=無効)で
        判定する(言語非依存・一般ユーザーで読み取り可)。
        判定条件は「BIOSリリースから5年超=注意」「UEFI環境でセキュアブート無効=注意」のみ。
        TPM・仮想化支援・メーカー製BIOS設定一覧は情報表示であり判定には使わない。
        BIOS設定一覧は対応WMIクラスを公開する機種(Lenovo/HP/Dell Command Monitor導入機)
        のみ取得できる。
    #>
    [CmdletBinding()]
    param()
    $itemName = 'BIOS/UEFI情報と設定'
    try {
        $judgment = 'OK'
        $reasons  = @()
        $hints    = @()
        $detail   = @()

        # (1) BIOS基本情報(Win32_BIOS)。リリース日から5年超経過で注意
        $releaseText = '(不明)'
        $bios = Get-CimInstance -ClassName Win32_BIOS -ErrorAction SilentlyContinue
        if ($bios) {
            $detail += [PSCustomObject]@{ 区分 = '基本情報'; 項目 = 'メーカー';       値 = [string]$bios.Manufacturer }
            $detail += [PSCustomObject]@{ 区分 = '基本情報'; 項目 = 'BIOSバージョン'; 値 = [string]$bios.SMBIOSBIOSVersion }
            if ($bios.ReleaseDate -is [datetime]) {
                $releaseText = $bios.ReleaseDate.ToString('yyyy/MM/dd')
                $ageYears = ((Get-Date) - $bios.ReleaseDate).TotalDays / 365.25
                if ($ageYears -gt 5) {
                    $judgment = Get-WorseJudgment -Current $judgment -Candidate '注意'
                    $reasons += ('BIOSのリリース({0})から5年超が経過している' -f $releaseText)
                    $hints   += 'メーカーサイトで新しいBIOSの提供有無を確認する。BIOS更新は失敗すると起動不能になるおそれがあるため、実施する場合はメーカーの手順を厳守し、組織配布のPCでは管理部門に相談してから行う'
                }
            }
            $detail += [PSCustomObject]@{ 区分 = '基本情報'; 項目 = 'リリース日'; 値 = $releaseText }
        }
        else {
            $detail += [PSCustomObject]@{ 区分 = '基本情報'; 項目 = 'BIOS情報'; 値 = '取得不可' }
        }

        # (2) ファームウェア種別(PEFirmwareType: 1=レガシーBIOS / 2=UEFI。言語非依存)。
        #     この値が存在しない環境があるため、その場合は SecureBoot\State キーの有無で
        #     補完する(同キーはUEFI環境にのみ作られるため、存在すればUEFIと推定できる)
        $firmwareType = 0
        $firmwareText = '不明'
        $peReg = Get-ItemProperty -Path 'HKLM:\SYSTEM\CurrentControlSet\Control' -Name 'PEFirmwareType' -ErrorAction SilentlyContinue
        if ($peReg) {
            $firmwareType = [int]$peReg.PEFirmwareType
            if ($firmwareType -eq 2)     { $firmwareText = 'UEFI' }
            elseif ($firmwareType -eq 1) { $firmwareText = 'レガシーBIOS' }
        }

        # (3) セキュアブート(一般ユーザーで読めるレジストリ値。キー不在=レガシー環境等の非対応)
        $secureBootText = '非対応/不明'
        $sbReg = Get-ItemProperty -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\SecureBoot\State' -Name 'UEFISecureBootEnabled' -ErrorAction SilentlyContinue
        $isUefi = ($firmwareType -eq 2)
        if ($sbReg -and $firmwareType -eq 0) {
            $firmwareText = 'UEFI(推定)'
            $isUefi = $true
        }
        $detail += [PSCustomObject]@{ 区分 = '基本情報'; 項目 = 'ファームウェア種別'; 値 = $firmwareText }
        if ($sbReg) {
            if ([int]$sbReg.UEFISecureBootEnabled -eq 1) { $secureBootText = '有効' }
            else {
                $secureBootText = '無効'
                if ($isUefi) {
                    $judgment = Get-WorseJudgment -Current $judgment -Candidate '注意'
                    $reasons += 'UEFI環境でセキュアブートが無効になっている(起動時の改ざん防止機能が働いていない状態)'
                    $hints   += 'セキュアブートの変更はUEFI(BIOS)設定画面での操作が必要。意図して無効にしている場合を除き、有効化の可否を管理部門やメーカーに相談する'
                }
            }
        }
        $detail += [PSCustomObject]@{ 区分 = '基本情報'; 項目 = 'セキュアブート'; 値 = $secureBootText }

        # (4) 仮想化支援のファームウェア有効状態(情報表示のみ。判定には使わない)
        $vtText = '不明'
        $processor = Get-CimInstance -ClassName Win32_Processor -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($processor -and $null -ne $processor.VirtualizationFirmwareEnabled) {
            if ($processor.VirtualizationFirmwareEnabled) { $vtText = '有効' } else { $vtText = '無効' }
        }
        $hvText = '不明'
        $cs = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction SilentlyContinue
        if ($cs -and $null -ne $cs.HypervisorPresent) {
            if ($cs.HypervisorPresent) { $hvText = '動作中' } else { $hvText = 'なし' }
        }
        # Hypervisor動作中はOSからファームウェア設定が直接見えず False 表示になり得る
        $vtNote = ''
        if ($hvText -eq '動作中') { $vtNote = ' (Hypervisor動作中のためFalse表示になり得る)' }
        $detail += [PSCustomObject]@{ 区分 = '基本情報'; 項目 = '仮想化支援(ファームウェア)'; 値 = ($vtText + $vtNote) }
        $detail += [PSCustomObject]@{ 区分 = '基本情報'; 項目 = 'Hypervisor'; 値 = $hvText }

        # (5) TPM(非管理者はアクセス拒否になるため取得不可として続行。判定は下げない)
        $tpmText = ''
        try {
            $tpm = @(Get-CimInstance -Namespace 'root\cimv2\Security\MicrosoftTpm' -ClassName 'Win32_Tpm' -ErrorAction Stop) | Select-Object -First 1
            if ($null -eq $tpm) {
                $tpmText = 'TPMなし/無効'
            }
            else {
                $enabledText = '無効'
                if ($tpm.IsEnabled_InitialValue) { $enabledText = '有効' }
                $tpmText = ('{0} (仕様バージョン: {1})' -f $enabledText, [string]$tpm.SpecVersion)
            }
        }
        catch {
            $tpmText = '取得不可(要管理者)'
        }
        $detail += [PSCustomObject]@{ 区分 = '基本情報'; 項目 = 'TPM'; 値 = $tpmText }

        # (6) メーカー製BIOS設定一覧(対応WMIクラスを公開する機種のみ。非対応でも判定は下げない)
        $settingRows = New-Object 'System.Collections.Generic.List[object]'
        $settingSource = ''

        # Lenovo: CurrentSetting は「設定名,現在値」形式の1文字列
        try {
            $lenovoItems = @(Get-CimInstance -Namespace 'root\wmi' -ClassName 'Lenovo_BiosSetting' -ErrorAction Stop)
            foreach ($item in $lenovoItems) {
                $settingText = [string]$item.CurrentSetting
                if ([string]::IsNullOrWhiteSpace($settingText)) { continue }
                $parts = $settingText.Split(',', 2)
                $settingValue = ''
                if ($parts.Length -ge 2) { $settingValue = $parts[1] }
                $settingRows.Add([PSCustomObject]@{ 区分 = 'BIOS設定'; 項目 = $parts[0]; 値 = $settingValue })
            }
            if ($settingRows.Count -gt 0) { $settingSource = 'Lenovo (root\wmi)' }
        }
        catch {
            # 非対応機種はクラス自体が存在しない
        }

        # HP: 世代によりクラス名が異なるため両方を試行する
        if ($settingRows.Count -eq 0) {
            foreach ($hpClass in @('HP_BIOSEnumeration', 'HPBIOS_BIOSEnumeration')) {
                try {
                    $hpItems = @(Get-CimInstance -Namespace 'root\HP\InstrumentedBIOS' -ClassName $hpClass -ErrorAction Stop)
                    foreach ($item in $hpItems) {
                        if ([string]::IsNullOrWhiteSpace([string]$item.Name)) { continue }
                        # CurrentValue は機種により配列で返るため結合して1文字列にする
                        $currentValue = (@($item.CurrentValue) | ForEach-Object { [string]$_ }) -join ', '
                        $settingRows.Add([PSCustomObject]@{ 区分 = 'BIOS設定'; 項目 = [string]$item.Name; 値 = $currentValue })
                    }
                    if ($settingRows.Count -gt 0) {
                        $settingSource = ('HP (root\HP\InstrumentedBIOS: {0})' -f $hpClass)
                        break
                    }
                }
                catch {
                    # 非対応機種は名前空間・クラス自体が存在しない
                }
            }
        }

        # Dell: Dell Command Monitor 導入機のみ名前空間が存在する
        if ($settingRows.Count -eq 0) {
            try {
                $dellItems = @(Get-CimInstance -Namespace 'root\dcim\sysman' -ClassName 'DCIM_BIOSEnumeration' -ErrorAction Stop)
                foreach ($item in $dellItems) {
                    $settingName = [string]$item.AttributeName
                    if ([string]::IsNullOrWhiteSpace($settingName)) { continue }
                    $currentValue = (@($item.CurrentValue) | ForEach-Object { [string]$_ }) -join ', '
                    $settingRows.Add([PSCustomObject]@{ 区分 = 'BIOS設定'; 項目 = $settingName; 値 = $currentValue })
                }
                if ($settingRows.Count -gt 0) { $settingSource = 'Dell (root\dcim\sysman)' }
            }
            catch {
                # Dell Command Monitor 未導入・非Dell機は名前空間自体が存在しない
            }
        }

        $settingCountText = '非対応'
        if ($settingRows.Count -gt 0) {
            $settingCountText = ('{0}件' -f $settingRows.Count)
            $detail += [PSCustomObject]@{ 区分 = 'BIOS設定'; 項目 = '(取得元)'; 値 = $settingSource }
            # 詳細表の肥大化を防ぐため表示は40行まで(超過分は件数のみ表示)
            $maxRows = 40
            $shown = 0
            foreach ($row in $settingRows) {
                if ($shown -ge $maxRows) { break }
                $detail += $row
                $shown++
            }
            if ($settingRows.Count -gt $maxRows) {
                $detail += [PSCustomObject]@{ 区分 = 'BIOS設定'; 項目 = '(表示省略)'; 値 = ('他{0}件' -f ($settingRows.Count - $maxRows)) }
            }
        }
        else {
            $detail += [PSCustomObject]@{ 区分 = 'BIOS設定'; 項目 = '設定一覧'; 値 = 'この機種はOS標準の手段によるBIOS設定一覧の取得に非対応(メーカー製ツールが必要)' }
        }

        $reason = '注意に該当する条件(BIOSリリース5年超・UEFI環境でのセキュアブート無効)はない'
        $hint   = ''
        if ($reasons.Count -gt 0) {
            $reason = $reasons -join ' / '
            $hint   = $hints -join ' / '
        }

        return New-DiagnosisResult -Name $itemName -Judgment $judgment `
            -Value ('{0} / セキュアブート: {1} / BIOS {2} / 設定一覧 {3}' -f $firmwareText, $secureBootText, $releaseText, $settingCountText) `
            -Reason $reason -Hint $hint -Detail $detail
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason $_.Exception.Message
    }
}

function Get-DriverFirmwareDiagnosis {
    <#
    .SYNOPSIS
        診断17: デバイスドライバーとファームウェア(問題デバイス・主要ドライバー・
        ディスクファームウェア)。
    .NOTES
        問題デバイスは Win32_PnPEntity をWQLのWHERE句(ConfigManagerErrorCode <> 0)で
        WMI側から絞り込んで検出する。コード22(無効化)は利用者や管理部門が意図的に
        無効にしている場合があるため判定対象から除外し、件数のみ情報表示する。
        ドライバー一覧は Win32_PnPSignedDriver の全件走査が遅いため、主要クラス
        (DISPLAY/NET/HDC/SCSIADAPTER/MEDIA)をOR結合したWQLのWHERE句で限定して取得する。
        ネットワークカード単体やバッテリー等、個別部品のファームウェアバージョンは
        OS標準の手段では取得できないため対象外(BIOS/UEFIバージョンは診断16、
        ディスクのファームウェアリビジョンは本項目で取得する)。
        判定条件は「問題デバイス(コード22除く)1件以上=注意」「問題デバイス0件で
        ディスプレイ(GPU)ドライバーの日付から5年超=注意」のみ。
        3系統(問題デバイス/ドライバー/ディスク)は個別にtry/catchし、一部が失敗しても
        残りの結果で継続する(全系統失敗時のみ「取得不可」)。
    #>
    [CmdletBinding()]
    param()
    $itemName = 'デバイスドライバーとファームウェア'
    try {
        $detail       = @()
        $failureNotes = @()

        # (1) 問題のあるデバイス。主要エラーコードの意味(その他は「コード N」表示)
        $errorCodeMap = @{
            1  = '未構成';               3  = 'ドライバー破損または不足'
            10 = '開始できない';         12 = 'リソース不足'
            14 = '再起動が必要';         18 = 'ドライバーの再インストールが必要'
            28 = 'ドライバー未導入';     31 = '正常動作していない'
            37 = 'ドライバー初期化失敗'; 39 = 'ドライバー破損または欠落'
            43 = '問題が報告され停止';   52 = 'ドライバー署名を検証できない'
        }
        $pnpOk          = $false
        $problemDevices = @()
        $disabledCount  = 0
        try {
            $errorEntities = @(Get-CimInstance -ClassName Win32_PnPEntity `
                -Filter 'ConfigManagerErrorCode <> 0' -ErrorAction Stop)
            $pnpOk = $true
            $disabledCount  = @($errorEntities | Where-Object { [int]$_.ConfigManagerErrorCode -eq 22 }).Count
            $problemDevices = @($errorEntities | Where-Object { [int]$_.ConfigManagerErrorCode -ne 22 })
            foreach ($device in $problemDevices) {
                $code = [int]$device.ConfigManagerErrorCode
                $codeText = ('コード {0}' -f $code)
                if ($errorCodeMap.ContainsKey($code)) { $codeText = ('{0} (コード {1})' -f $errorCodeMap[$code], $code) }
                $deviceName = [string]$device.Name
                if ([string]::IsNullOrWhiteSpace($deviceName)) { $deviceName = [string]$device.DeviceID }
                $detail += [PSCustomObject]@{
                    区分 = '問題デバイス'; 種別 = [string]$device.PNPClass; 名称 = $deviceName
                    バージョン = ''; 日付 = ''; '提供元・状態' = $codeText
                }
            }
            if ($disabledCount -gt 0) {
                $detail += [PSCustomObject]@{
                    区分 = '問題デバイス'; 種別 = '(参考)'
                    名称 = ('無効化されたデバイス {0}件' -f $disabledCount)
                    バージョン = ''; 日付 = ''
                    '提供元・状態' = '意図的に無効化されている場合があるため判定対象外'
                }
            }
        }
        catch {
            $failureNotes += ('問題デバイス: {0}' -f $_.Exception.Message)
        }

        # (2) 主要デバイスのドライバーバージョンと日付。
        #     Win32_PnPSignedDriver はプロバイダ内部で全ドライバーを列挙するため、
        #     WHERE句の内容によらずクエリ1回あたり約2秒かかる(実測)。クラス毎に
        #     5回発行すると約10秒になるため、対象クラスをOR結合した1回のWQLクエリで
        #     取得し(全件走査の回避は維持)、クラス毎の仕分けは取得後に行う。
        $driverClassDefs = @(
            @{ Class = 'DISPLAY';     Label = 'ディスプレイ' }
            @{ Class = 'NET';         Label = 'ネットワーク' }
            @{ Class = 'HDC';         Label = 'ストレージコントローラー' }
            @{ Class = 'SCSIADAPTER'; Label = 'ストレージコントローラー' }
            @{ Class = 'MEDIA';       Label = 'サウンド' }
        )
        $maxRowsPerClass = 8
        $gpuLatestDate   = $null
        $driverQueryOk   = $false
        try {
            $classFilter = (@($driverClassDefs | ForEach-Object { "DeviceClass = '{0}'" -f $_.Class }) -join ' OR ')
            $allDrivers = @(Get-CimInstance -ClassName Win32_PnPSignedDriver -Filter $classFilter -ErrorAction Stop |
                Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_.DeviceName) })
            $driverQueryOk = $true

            foreach ($classDef in $driverClassDefs) {
                $drivers = @($allDrivers | Where-Object { [string]$_.DeviceClass -eq $classDef.Class })

                # GPUの古さ判定用に、表示上限とは無関係に全行から最新日付を採る。
                # DriverDate はCIMクライアント側で[datetime]へ変換済みだがnullの行がある
                if ($classDef.Class -eq 'DISPLAY') {
                    foreach ($driver in $drivers) {
                        if ($driver.DriverDate -is [datetime]) {
                            if ($null -eq $gpuLatestDate -or $driver.DriverDate -gt $gpuLatestDate) {
                                $gpuLatestDate = $driver.DriverDate
                            }
                        }
                    }
                }

                # 仮想アダプタ等で行数が膨らむためクラス毎に表示上限を設ける
                foreach ($driver in @($drivers | Select-Object -First $maxRowsPerClass)) {
                    $dateText = '(不明)'
                    if ($driver.DriverDate -is [datetime]) { $dateText = $driver.DriverDate.ToString('yyyy/MM/dd') }
                    $detail += [PSCustomObject]@{
                        区分 = 'ドライバー'; 種別 = $classDef.Label; 名称 = [string]$driver.DeviceName
                        バージョン = [string]$driver.DriverVersion; 日付 = $dateText
                        '提供元・状態' = [string]$driver.DriverProviderName
                    }
                }
                if ($drivers.Count -gt $maxRowsPerClass) {
                    $detail += [PSCustomObject]@{
                        区分 = 'ドライバー'; 種別 = $classDef.Label
                        名称 = ('他{0}件' -f ($drivers.Count - $maxRowsPerClass))
                        バージョン = ''; 日付 = ''; '提供元・状態' = ''
                    }
                }
            }
        }
        catch {
            $failureNotes += ('ドライバー: {0}' -f $_.Exception.Message)
        }

        # (3) ディスクのファームウェアリビジョン
        $diskOk    = $false
        $diskCount = 0
        try {
            $diskDrives = @(Get-CimInstance -ClassName Win32_DiskDrive -ErrorAction Stop)
            $diskOk    = $true
            $diskCount = $diskDrives.Count
            foreach ($diskDrive in $diskDrives) {
                $sizeText = ''
                if ([double]$diskDrive.Size -gt 0) { $sizeText = (' ({0:N0} GB)' -f ([double]$diskDrive.Size / 1GB)) }
                $detail += [PSCustomObject]@{
                    区分 = 'ディスク'; 種別 = [string]$diskDrive.InterfaceType
                    名称 = ([string]$diskDrive.Model + $sizeText)
                    バージョン = [string]$diskDrive.FirmwareRevision; 日付 = ''; '提供元・状態' = ''
                }
            }
        }
        catch {
            $failureNotes += ('ディスク: {0}' -f $_.Exception.Message)
        }

        # 全系統失敗時のみ「取得不可」。一部失敗は詳細に記録して部分結果で継続する
        if (-not $pnpOk -and -not $driverQueryOk -and -not $diskOk) {
            return New-DiagnosisResult -Name $itemName -Judgment '取得不可' `
                -Reason ($failureNotes -join ' / ')
        }
        if ($failureNotes.Count -gt 0) {
            $detail += [PSCustomObject]@{
                区分 = '(取得失敗)'; 種別 = ''; 名称 = ($failureNotes -join ' / ')
                バージョン = ''; 日付 = ''; '提供元・状態' = ''
            }
        }

        # 取得範囲の明記(個別部品のファームウェアはOS標準の手段では取得できない)
        $detail += [PSCustomObject]@{
            区分 = '(取得範囲)'; 種別 = ''
            名称 = 'ネットワークカードやバッテリー等、個別部品のファームウェアバージョンはOS標準の手段では取得できないため対象外(BIOS/UEFIバージョンは「BIOS/UEFI情報と設定」、ディスクは本項目で取得)'
            バージョン = ''; 日付 = ''; '提供元・状態' = ''
        }

        $judgment = 'OK'
        $reasons  = @()
        $hints    = @()
        if ($problemDevices.Count -gt 0) {
            $judgment = Get-WorseJudgment -Current $judgment -Candidate '注意'
            $names = @($problemDevices | ForEach-Object { [string]$_.Name } |
                Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -First 3)
            $nameText = ''
            if ($names.Count -gt 0) { $nameText = (': {0}' -f ($names -join ', ')) }
            $reasons += ('問題が報告されているデバイスが{0}件ある{1}' -f $problemDevices.Count, $nameText)
            $hints   += 'デバイスマネージャーで該当デバイスの状態を確認する。再起動で解消する場合がある。組織配布のPCで解消しない場合は管理部門に相談する'
        }
        $gpuDateText = '(不明)'
        if ($null -ne $gpuLatestDate) {
            $gpuDateText = $gpuLatestDate.ToString('yyyy/MM/dd')
            $gpuAgeYears = ((Get-Date) - $gpuLatestDate).TotalDays / 365.25
            if ($problemDevices.Count -eq 0 -and $gpuAgeYears -gt 5) {
                $judgment = Get-WorseJudgment -Current $judgment -Candidate '注意'
                $reasons += ('ディスプレイ(GPU)ドライバーの日付({0})から5年超が経過している' -f $gpuDateText)
                $hints   += 'Windows Updateの「オプションの更新プログラム」でドライバーが配信されることがある。PCメーカーやGPUメーカーのサポートページでも最新版を確認できる。更新後に不具合が出た場合はデバイスマネージャーの「ドライバーを元に戻す」で戻せる'
            }
        }

        $problemText = '取得失敗'
        if ($pnpOk) { $problemText = ('{0}件 (無効化 {1}件は対象外)' -f $problemDevices.Count, $disabledCount) }

        $reason = '問題が報告されているデバイスはなく、ディスプレイ(GPU)ドライバーの日付も5年以内'
        if ($pnpOk -and $null -eq $gpuLatestDate) {
            $reason = '問題が報告されているデバイスはない(ディスプレイドライバーの日付は取得できず、古さの確認は対象外)'
        }
        elseif (-not $pnpOk) {
            $reason = '問題デバイスの検出には失敗したが、取得できた範囲のドライバー・ディスク情報を記録した'
        }
        $hint = ''
        if ($reasons.Count -gt 0) {
            $reason = $reasons -join ' / '
            $hint   = $hints -join ' / '
        }
        elseif ($diskCount -gt 0) {
            $hint = 'SSDのファームウェア更新の有無は、各ディスクメーカーが提供する管理ツールで確認できる(実施する場合はメーカーの手順に従い、組織配布のPCでは管理部門に相談してから行う)'
        }

        return New-DiagnosisResult -Name $itemName -Judgment $judgment `
            -Value ('問題デバイス {0} / GPUドライバー {1} / ディスク {2}台' -f $problemText, $gpuDateText, $diskCount) `
            -Reason $reason -Hint $hint -Detail $detail
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason $_.Exception.Message
    }
}

function Get-PageFileDiagnosis {
    <#
    .SYNOPSIS
        診断19: ページファイル設定(無効化はメモリ不足時の強制終了の原因になる)。
    #>
    [CmdletBinding()]
    param()
    $itemName = 'ページファイル設定'
    try {
        $cs = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
        $pageFiles = @(Get-CimInstance -ClassName Win32_PageFileUsage -ErrorAction Stop)

        $manageText = '手動管理'
        if ($cs.AutomaticManagedPagefile) { $manageText = '自動管理(推奨設定)' }

        if ($pageFiles.Count -eq 0) {
            return New-DiagnosisResult -Name $itemName -Judgment '注意' `
                -Value 'ページファイルなし' `
                -Reason 'ページファイルが構成されていない。メモリ不足時にアプリが強制終了しやすくなる' `
                -Hint '「システムの詳細設定 > パフォーマンス > 詳細設定 > 仮想メモリ」で自動管理を有効にする(設定変更は管理部門の方針に従う)'
        }

        $detail = @()
        $judgment = 'OK'
        $reason = ('ページファイル構成済み({0})' -f $manageText)
        $hint = ''
        foreach ($pf in $pageFiles) {
            # Win32_PageFileUsage の数値の単位はMB
            $usagePct = 0.0
            if ([double]$pf.AllocatedBaseSize -gt 0) {
                $usagePct = [math]::Round(([double]$pf.CurrentUsage / [double]$pf.AllocatedBaseSize) * 100, 1)
            }
            $detail += [PSCustomObject]@{
                ファイル       = $pf.Name
                '割当(MB)'     = $pf.AllocatedBaseSize
                '使用中(MB)'   = $pf.CurrentUsage
                'ピーク(MB)'   = $pf.PeakUsage
                '使用率(%)'    = $usagePct
            }
            if ($usagePct -ge 80) {
                $judgment = Get-WorseJudgment -Current $judgment -Candidate '注意'
                $reason   = ('ページファイル使用率が{0}%と高い。物理メモリ不足でスワップが多発している可能性' -f $usagePct)
                $hint     = 'メモリ使用率の項目と合わせて確認する。常時高いならメモリ増設が根本対策になる'
            }
        }
        $detail += [PSCustomObject]@{
            ファイル = '(管理方式)'; '割当(MB)' = $null; '使用中(MB)' = $null; 'ピーク(MB)' = $null; '使用率(%)' = $null
        }
        # 詳細表は数値列で統一するため、管理方式は末尾行の見出し列に記載する
        $detail[-1].ファイル = ('管理方式: {0}' -f $manageText)

        return New-DiagnosisResult -Name $itemName -Judgment $judgment `
            -Value ('{0} / {1}ファイル' -f $manageText, $pageFiles.Count) `
            -Reason $reason -Hint $hint -Detail $detail
    }
    catch {
        return New-DiagnosisResult -Name $itemName -Judgment '取得不可' -Reason $_.Exception.Message
    }
}
#endregion PC診断エンジン: 診断関数(電源・バッテリー・BIOS/UEFI・ドライバー・ページファイル)

#region PC診断エンジン: HTMLレポート生成 ===========================================

function ConvertTo-SafeHtml {
    <#
    .SYNOPSIS
        HTML特殊文字(< > & " ')をエスケープする。
    .NOTES
        HtmlEncode は制御文字をそのまま通す。制御文字はHTMLとして不正で、レジストリ値の
        ゴミデータ等から実際に混入し得るため、エンコード前に正規表現で除去する
        (タブ・改行・復帰は除く \x00-\x1F と \x7F)。
    #>
    [CmdletBinding()]
    param([object]$Text)
    if ($null -eq $Text) { return '' }
    $cleanText = [System.Text.RegularExpressions.Regex]::Replace([string]$Text, '[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]', '')
    return [System.Net.WebUtility]::HtmlEncode($cleanText)
}

function Get-JudgmentCssClass {
    <#
    .SYNOPSIS
        判定文字列をCSSクラス名に変換する。
    #>
    [CmdletBinding()]
    param([string]$Judgment)
    switch ($Judgment) {
        'OK'   { return 'ok' }
        '注意' { return 'caution' }
        '警告' { return 'warning' }
        default { return 'na' }   # 対象外・スキップ・取得不可はグレー表示
    }
}

function ConvertTo-DetailTableHtml {
    <#
    .SYNOPSIS
        詳細データ([PSCustomObject]の配列)をHTMLテーブルへ変換する。
    .DESCRIPTION
        PSObject.Properties でプロパティ名一覧を動的に取得するため、
        列構成が項目ごとに異なっても1つの関数で全詳細表を描画できる。
    #>
    [CmdletBinding()]
    param([object[]]$Rows)

    $rows = @($Rows | Where-Object { $null -ne $_ })
    if ($rows.Count -eq 0) { return '' }

    $props = @($rows[0].PSObject.Properties | Select-Object -ExpandProperty Name)

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<table class="detail-table"><thead><tr>')
    foreach ($prop in $props) {
        [void]$sb.AppendLine(('<th>{0}</th>' -f (ConvertTo-SafeHtml $prop)))
    }
    [void]$sb.AppendLine('</tr></thead><tbody>')
    foreach ($row in $rows) {
        [void]$sb.Append('<tr>')
        foreach ($prop in $props) {
            [void]$sb.Append(('<td>{0}</td>' -f (ConvertTo-SafeHtml $row.$prop)))
        }
        [void]$sb.AppendLine('</tr>')
    }
    [void]$sb.AppendLine('</tbody></table>')
    return $sb.ToString()
}

function New-HtmlReport {
    <#
    .SYNOPSIS
        診断結果一式からHTMLレポートを生成してファイルへ書き出し、フルパスを返す。
    .NOTES
        テンプレートの差し込みに -f 演算子を使わないのは、CSSの「{ }」が
        書式指定構文と衝突するため({{トークン}} を .Replace() で差し替える)。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object[]]$Results,

        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [System.Collections.Specialized.OrderedDictionary]$EnvironmentInfo
    )

    # --- 集計 -------------------------------------------------------------
    # Where-Object の結果は0件=null/1件=単体になり得るため @( ) で配列化してから数える
    $okCount      = @($Results | Where-Object { $_.判定 -eq 'OK' }).Count
    $cautionCount = @($Results | Where-Object { $_.判定 -eq '注意' }).Count
    $warningCount = @($Results | Where-Object { $_.判定 -eq '警告' }).Count
    $otherCount   = @($Results | Where-Object { @('OK', '注意', '警告') -notcontains $_.判定 }).Count

    # --- サマリー表の行 ---------------------------------------------------
    $sbSummary = New-Object System.Text.StringBuilder
    $index = 0
    foreach ($result in $Results) {
        $index++
        $cssClass = Get-JudgmentCssClass -Judgment $result.判定
        $rowHtml = ('<tr><td><a class="item-link" href="#item-{0}">{1}</a></td>' -f $index, (ConvertTo-SafeHtml $result.項目名)) +
                   ('<td><span class="badge badge-{0}">{1}</span></td>' -f $cssClass, (ConvertTo-SafeHtml $result.判定)) +
                   ('<td>{0}</td>' -f (ConvertTo-SafeHtml $result.測定値)) +
                   ('<td>{0}</td></tr>' -f (ConvertTo-SafeHtml $result.判定理由))
        [void]$sbSummary.AppendLine($rowHtml)
    }

    # --- 改善対処一覧(警告→注意の順) -----------------------------------
    $sbImprove = New-Object System.Text.StringBuilder
    $needsAction = @($Results | Where-Object { $_.判定 -eq '警告' }) + @($Results | Where-Object { $_.判定 -eq '注意' })
    if ($needsAction.Count -eq 0) {
        [void]$sbImprove.AppendLine('<p class="no-issue">現時点で「注意」「警告」に該当する項目はありませんでした。体感の遅さが続く場合は、時間帯を変えて再実行して傾向を確認してください。</p>')
    }
    else {
        foreach ($result in $needsAction) {
            $cssClass = Get-JudgmentCssClass -Judgment $result.判定
            $hintText = $result.改善のヒント
            if ([string]::IsNullOrEmpty($hintText)) { $hintText = $result.判定理由 }
            $itemHtml = ('<div class="improve-item improve-{0}">' -f $cssClass) +
                        ('<div class="improve-title"><span class="badge badge-{0}">{1}</span> {2}</div>' -f $cssClass, (ConvertTo-SafeHtml $result.判定), (ConvertTo-SafeHtml $result.項目名)) +
                        ('<div class="improve-body">{0}</div>' -f (ConvertTo-SafeHtml $hintText)) +
                        '</div>'
            [void]$sbImprove.AppendLine($itemHtml)
        }
    }

    # --- 項目別詳細 -------------------------------------------------------
    $sbDetail = New-Object System.Text.StringBuilder
    $index = 0
    foreach ($result in $Results) {
        $index++
        $cssClass = Get-JudgmentCssClass -Judgment $result.判定
        $detailTable = ConvertTo-DetailTableHtml -Rows $result.詳細
        $hintText = $result.改善のヒント
        if ([string]::IsNullOrEmpty($hintText)) { $hintText = '(特になし)' }
        $sectionHtml = ('<div class="detail-block" id="item-{0}">' -f $index) +
                       ('<h3>{0} <span class="badge badge-{1}">{2}</span></h3>' -f (ConvertTo-SafeHtml $result.項目名), $cssClass, (ConvertTo-SafeHtml $result.判定)) +
                       '<table class="kv-table"><tbody>' +
                       ('<tr><th>測定値</th><td>{0}</td></tr>' -f (ConvertTo-SafeHtml $result.測定値)) +
                       ('<tr><th>判定理由</th><td>{0}</td></tr>' -f (ConvertTo-SafeHtml $result.判定理由)) +
                       ('<tr><th>改善のヒント</th><td>{0}</td></tr>' -f (ConvertTo-SafeHtml $hintText)) +
                       '</tbody></table>' +
                       $detailTable +
                       '</div>'
        [void]$sbDetail.AppendLine($sectionHtml)
    }

    # --- 実行環境情報 -----------------------------------------------------
    $sbEnv = New-Object System.Text.StringBuilder
    foreach ($key in $EnvironmentInfo.Keys) {
        [void]$sbEnv.AppendLine(('<tr><th>{0}</th><td>{1}</td></tr>' -f (ConvertTo-SafeHtml $key), (ConvertTo-SafeHtml $EnvironmentInfo[$key])))
    }

    # --- HTMLテンプレート -------------------------------------------------
    $template = @'
<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>PC診断レポート - {{COMPUTER_NAME}}</title>
<style>
* { box-sizing: border-box; margin: 0; padding: 0; }
body { font-family: "Segoe UI","Yu Gothic UI",Meiryo,sans-serif; background: #f5f7fa; color: #2b3440; line-height: 1.7; }
.page-header { background: #0f4c81; color: #ffffff; padding: 22px 28px; }
.page-header h1 { font-size: 1.5rem; margin-bottom: 4px; }
.page-header .meta { font-size: 0.9rem; opacity: 0.9; }
main { max-width: 1080px; margin: 0 auto; padding: 20px 16px 40px; }
.card { background: #ffffff; border-radius: 10px; box-shadow: 0 2px 8px rgba(15,76,129,0.10); padding: 20px 24px; margin-top: 20px; }
.card h2 { color: #0f4c81; font-size: 1.15rem; border-left: 5px solid #0f4c81; padding-left: 10px; margin-bottom: 14px; }
.tiles { display: flex; flex-wrap: wrap; gap: 12px; margin-bottom: 16px; }
.tile { flex: 1 1 120px; border-radius: 8px; padding: 10px 14px; text-align: center; }
.tile-num { font-size: 1.7rem; font-weight: 700; }
.tile-label { font-size: 0.85rem; }
.tile-ok { background: #e8f5e9; color: #2e7d32; }
.tile-caution { background: #fff8e1; color: #8a5a00; }
.tile-warning { background: #ffebee; color: #c62828; }
.tile-na { background: #eceff1; color: #546e7a; }
table { border-collapse: collapse; width: 100%; font-size: 0.9rem; }
table.summary th, table.summary td, table.detail-table th, table.detail-table td, table.kv-table th, table.kv-table td { border: 1px solid #d5dde5; padding: 7px 10px; text-align: left; vertical-align: top; }
table.summary thead th, table.detail-table thead th { background: #0f4c81; color: #ffffff; font-weight: 600; }
table.summary tbody tr:nth-child(even), table.detail-table tbody tr:nth-child(even) { background: #eef2f7; }
table.kv-table th { background: #e3ebf3; color: #0f4c81; width: 9em; }
table.kv-table { margin-bottom: 10px; }
.badge { display: inline-block; padding: 2px 12px; border-radius: 999px; font-size: 0.8rem; font-weight: 700; white-space: nowrap; }
.badge-ok { background: #e8f5e9; color: #2e7d32; border: 1px solid #a5d6a7; }
.badge-caution { background: #fff8e1; color: #8a5a00; border: 1px solid #ffe082; }
.badge-warning { background: #ffebee; color: #c62828; border: 1px solid #ef9a9a; }
.badge-na { background: #eceff1; color: #546e7a; border: 1px solid #b0bec5; }
.item-link { color: #0f4c81; text-decoration: none; }
.item-link:hover { text-decoration: underline; }
.improve-item { border-left: 5px solid #b0bec5; background: #f8fafc; border-radius: 6px; padding: 10px 14px; margin-bottom: 10px; }
.improve-warning { border-left-color: #c62828; }
.improve-caution { border-left-color: #f9a825; }
.improve-title { font-weight: 700; margin-bottom: 4px; }
.improve-body { font-size: 0.92rem; }
.no-issue { color: #2e7d32; background: #e8f5e9; border-radius: 6px; padding: 10px 14px; }
.detail-block { border-top: 1px dashed #cfd8dc; padding-top: 16px; margin-top: 16px; }
.detail-block:first-child { border-top: none; margin-top: 0; padding-top: 0; }
.detail-block h3 { color: #0f4c81; font-size: 1.0rem; margin-bottom: 8px; }
.detail-table { margin-top: 4px; }
.disclaimer p { font-size: 0.88rem; color: #5a6673; }
.page-footer { text-align: center; font-size: 0.8rem; color: #78909c; padding: 14px 0 26px; }
@media (max-width: 640px) { .card { padding: 14px; } main { padding: 12px 8px 30px; } }
</style>
</head>
<body>
<header class="page-header">
  <h1>PC簡易診断レポート</h1>
  <p class="meta">コンピュータ名: {{COMPUTER_NAME}} ｜ 実行日時: {{GENERATED_AT}}</p>
</header>
<main>
  <section class="card">
    <h2>判定サマリー</h2>
    <div class="tiles">
      <div class="tile tile-ok"><div class="tile-num">{{OK_COUNT}}</div><div class="tile-label">OK</div></div>
      <div class="tile tile-caution"><div class="tile-num">{{CAUTION_COUNT}}</div><div class="tile-label">注意</div></div>
      <div class="tile tile-warning"><div class="tile-num">{{WARNING_COUNT}}</div><div class="tile-label">警告</div></div>
      <div class="tile tile-na"><div class="tile-num">{{OTHER_COUNT}}</div><div class="tile-label">対象外・スキップ・取得不可</div></div>
    </div>
    <table class="summary">
      <thead><tr><th style="width:20%">診断項目</th><th style="width:8%">判定</th><th style="width:30%">測定値</th><th>判定理由</th></tr></thead>
      <tbody>
{{SUMMARY_ROWS}}
      </tbody>
    </table>
  </section>
  <section class="card">
    <h2>改善できる可能性のある対処</h2>
{{IMPROVEMENT_ITEMS}}
  </section>
  <section class="card">
    <h2>項目別詳細</h2>
{{DETAIL_SECTIONS}}
  </section>
  <section class="card">
    <h2>実行環境情報</h2>
    <table class="kv-table"><tbody>
{{ENV_ROWS}}
    </tbody></table>
  </section>
  <section class="card disclaimer">
    <h2>免責事項</h2>
    <p>本レポートは実行時点のシステム情報を自動収集した簡易診断であり、確定診断ではありません。
    「警告」はあくまで可能性の指摘であり、ハードウェア故障などの最終判断はメーカー診断や専門部署の確認が必要です。
    また、設定変更やソフトウェアの削除を行う場合は、所属組織のルール・管理部門の方針に従ってください。</p>
  </section>
</main>
<footer class="page-footer">PC診断ツール (PcDiagnosticTool.ps1) により自動生成</footer>
</body>
</html>
'@

    # トークンを実データに差し替える(.Replace() のメソッドチェーン)
    $html = $template.Replace('{{COMPUTER_NAME}}', (ConvertTo-SafeHtml $env:COMPUTERNAME)).
        Replace('{{GENERATED_AT}}', (Get-Date -Format 'yyyy/MM/dd HH:mm:ss')).
        Replace('{{OK_COUNT}}', [string]$okCount).
        Replace('{{CAUTION_COUNT}}', [string]$cautionCount).
        Replace('{{WARNING_COUNT}}', [string]$warningCount).
        Replace('{{OTHER_COUNT}}', [string]$otherCount).
        Replace('{{SUMMARY_ROWS}}', $sbSummary.ToString()).
        Replace('{{IMPROVEMENT_ITEMS}}', $sbImprove.ToString()).
        Replace('{{DETAIL_SECTIONS}}', $sbDetail.ToString()).
        Replace('{{ENV_ROWS}}', $sbEnv.ToString())

    # --- ファイル書き出し(UTF-8 BOM付き) --------------------------------
    # PS 5.1 の Out-File には utf8BOM/utf8NoBOM の指定が存在しないため、
    # UTF8Encoding($true) + [System.IO.File] で両バージョン共通の「BOM付きUTF-8」で保存する。
    # .NETのファイルAPIはPowerShellのカレントロケーションと独立に相対パスを解釈するため、
    # GetUnresolvedProviderPathFromPSPath() でフルパスへ変換してから渡す。
    $fullPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    $utf8WithBom = New-Object System.Text.UTF8Encoding($true)
    [System.IO.File]::WriteAllText($fullPath, $html, $utf8WithBom)

    return $fullPath
}
#endregion PC診断エンジン: HTMLレポート生成

#region PC診断エンジン: 実行制御 ===================================================

function Invoke-PcDiagnosisEngine {
    <#
    .SYNOPSIS
        実行計画表に登録された全項目のPC診断を実行し、HTMLレポートを出力する
        (レポートは自動で開かない)。
    .OUTPUTS
        [bool] レポート生成に成功した場合は $true。
    #>
    [CmdletBinding()]
    param(
        [string]$ReportPath = '',
        [ValidateRange(1, 30)]
        [int]$EventLogDays = 7,
        [ValidateRange(1, 20)]
        [int]$TopProcessCount = 5
    )

    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $startedAt = Get-Date

    # 診断の実行計画表。処理をデータとして持つことで項目数・進捗表示・レポート集計・
    # エラー処理をこの配列への登録だけで追従させる(項目数のハードコードをしない)。
    $diagnosisSteps = @(
        @{ Name = 'OS基本情報と起動経過時間';       Script = { Get-OsInfoDiagnosis } }
        @{ Name = '再起動保留状態';                 Script = { Get-RebootPendingDiagnosis } }
        @{ Name = 'CPU負荷';                        Script = { Get-CpuLoadDiagnosis -TopCount $TopProcessCount } }
        @{ Name = 'メモリ使用率';                   Script = { Get-MemoryDiagnosis -TopCount $TopProcessCount } }
        @{ Name = 'ディスク空き容量';               Script = { Get-DiskSpaceDiagnosis } }
        @{ Name = '物理ディスク健全性';             Script = { Get-PhysicalDiskDiagnosis } }
        @{ Name = 'スタートアップ登録';             Script = { Get-StartupDiagnosis } }
        @{ Name = '自動開始サービスの停止';         Script = { Get-StoppedAutoServiceDiagnosis } }
        @{ Name = 'システムイベントログ';           Script = { Get-SystemEventLogDiagnosis -Days $EventLogDays } }
        @{ Name = 'アプリケーションイベントログ';   Script = { Get-AppEventLogDiagnosis -Days $EventLogDays } }
        @{ Name = 'Windows Update適用状況';         Script = { Get-WindowsUpdateDiagnosis } }
        @{ Name = 'Windows Defender状態';           Script = { Get-DefenderDiagnosis } }
        @{ Name = 'ネットワーク';                   Script = { Get-NetworkDiagnosis } }
        @{ Name = '電源プラン';                     Script = { Get-PowerPlanDiagnosis } }
        @{ Name = 'バッテリー状態';                 Script = { Get-BatteryDiagnosis } }
        @{ Name = 'BIOS/UEFI情報と設定';            Script = { Get-BiosUefiDiagnosis } }
        @{ Name = 'デバイスドライバーとファームウェア'; Script = { Get-DriverFirmwareDiagnosis } }
        @{ Name = 'TEMPフォルダサイズ';             Script = { Get-TempFolderDiagnosis } }
        @{ Name = 'ページファイル設定';             Script = { Get-PageFileDiagnosis } }
    )

    Write-EngineLog ('PC診断を開始します(全{0}項目)' -f $diagnosisSteps.Count)

    # レポート出力先の既定値(ツールと同じフォルダーへタイムスタンプ名で出力)
    if ([string]::IsNullOrWhiteSpace($ReportPath)) {
        $ReportPath = Join-Path -Path $script:ToolRoot -ChildPath ('PC診断レポート_{0}.html' -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
    }

    # 管理者権限の確認(非管理者でも続行する。取得内容が限定される旨のみ通知)
    $isAdmin = Test-IsAdministrator
    if (-not $isAdmin) {
        Write-EngineLog '管理者権限なしで実行中です(大半の項目は動作しますが、一部の情報が取得できない場合があります)'
    }

    $results = New-Object 'System.Collections.Generic.List[object]'

    $stepIndex = 0
    foreach ($step in $diagnosisSteps) {
        $stepIndex++
        Write-EngineLog ('[{0,2}/{1}] {2}' -f $stepIndex, $diagnosisSteps.Count, $step.Name)

        try {
            # 関数が複数結果を返す可能性に備えて配列化してから収集する
            $stepResults = @(& $step.Script)
            foreach ($r in $stepResults) { $results.Add($r) }
        }
        catch {
            # 個々の診断が失敗しても全体は続行し、失敗は「取得不可」として記録する
            Write-EngineLog ('診断「{0}」でエラー: {1}' -f $step.Name, $_.Exception.Message)
            $results.Add((New-DiagnosisResult -Name $step.Name -Judgment '取得不可' -Reason $_.Exception.Message))
        }
    }

    $stopwatch.Stop()

    # 実行環境情報([ordered]で表示順を固定)
    $adminText = 'なし(一部項目の情報が限定される場合があります)'
    if ($isAdmin) { $adminText = 'あり' }
    $osForEnv = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction SilentlyContinue
    $osText = '(取得失敗)'
    if ($osForEnv) { $osText = ('{0} (ビルド {1})' -f $osForEnv.Caption, $osForEnv.BuildNumber) }

    $environmentInfo = [ordered]@{
        'コンピュータ名'         = $env:COMPUTERNAME
        '実行ユーザー'           = ('{0}\{1}' -f $env:USERDOMAIN, $env:USERNAME)
        'OS'                     = $osText
        'PowerShellバージョン'   = $PSVersionTable.PSVersion.ToString()
        '管理者権限'             = $adminText
        '診断開始日時'           = $startedAt.ToString('yyyy/MM/dd HH:mm:ss')
        '診断所要時間'           = ('{0:N1} 秒' -f $stopwatch.Elapsed.TotalSeconds)
        'イベントログ集計期間'   = ('直近 {0} 日' -f $EventLogDays)
        '上位プロセス表示件数'   = ('{0} 件' -f $TopProcessCount)
    }

    # HTMLレポートを生成
    $reportFullPath = ''
    try {
        $reportFullPath = New-HtmlReport -Results $results.ToArray() -Path $ReportPath -EnvironmentInfo $environmentInfo
    }
    catch {
        Write-EngineLog ('レポートの生成に失敗しました: {0}' -f $_.Exception.Message)
        return $false
    }

    # 結果サマリー
    $warningTotal = @($results | Where-Object { $_.判定 -eq '警告' }).Count
    $cautionTotal = @($results | Where-Object { $_.判定 -eq '注意' }).Count
    $okTotal      = @($results | Where-Object { $_.判定 -eq 'OK' }).Count

    Write-EngineLog ('診断完了: OK {0}件 / 注意 {1}件 / 警告 {2}件 (所要 {3:N1} 秒)' -f $okTotal, $cautionTotal, $warningTotal, $stopwatch.Elapsed.TotalSeconds)
    if ($warningTotal -gt 0) {
        Write-EngineLog '警告項目があります。レポートの「改善できる可能性のある対処」を確認してください'
    }
    elseif ($cautionTotal -gt 0) {
        Write-EngineLog '注意項目があります。レポートで内容を確認してください'
    }
    else {
        Write-EngineLog '目立った問題は検出されませんでした'
    }
    Write-EngineLog ('レポート出力先: {0}' -f $reportFullPath)

    return $true
}
#endregion PC診断エンジン: 実行制御

#region GUI ========================================================================

function Initialize-GuiRuntime {
    <#
    .SYNOPSIS
        WinForms アセンブリを読み込み、ビジュアルスタイルを有効化する。
    #>
    [CmdletBinding()]
    param()
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()
}

function Get-PowerShellHostPath {
    <#
    .SYNOPSIS
        エンジン起動に使うPowerShellホスト実行ファイルのパスを返す。
    .NOTES
        自プロセスと同じホスト(powershell.exe / pwsh.exe)を優先する。
        別アプリへの埋め込みホスト等で判別できない場合は Windows PowerShell へ
        フォールバックする(-File 引数を確実に受け付けるホストを保証するため)。
    #>
    [CmdletBinding()]
    param()

    $hostPath = ''
    try {
        $hostPath = [System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
    }
    catch {
        $hostPath = ''
    }
    $baseName = ''
    if (-not [string]::IsNullOrEmpty($hostPath)) {
        $baseName = [System.IO.Path]::GetFileNameWithoutExtension($hostPath).ToLower()
    }
    if (@('powershell', 'pwsh') -notcontains $baseName) {
        $hostPath = Join-Path -Path $env:SystemRoot -ChildPath 'System32\WindowsPowerShell\v1.0\powershell.exe'
    }
    return $hostPath
}

function ConvertTo-SafeArgumentPath {
    <#
    .SYNOPSIS
        コマンドライン引数として二重引用符で囲んでも安全なパス表記へ変換する。
    .NOTES
        末尾が「\」のパス(ドライブルート等)を "C:\" のまま引用すると、\" が
        エスケープと解釈されて引数が壊れるため、末尾に「.」を補って回避する
        ("C:\." は "C:\" と同一フォルダーとして解決される)。
    #>
    [CmdletBinding()]
    param([string]$Path)

    if ($Path.EndsWith('\')) { return ($Path + '.') }
    return $Path
}

function Set-UiStatus {
    <#
    .SYNOPSIS
        ステータスバーの表示を更新する。
    #>
    [CmdletBinding()]
    param([string]$Text)
    $script:StatusLabel.Text = ('状態: ' + $Text)
}

function Set-UiRunningState {
    <#
    .SYNOPSIS
        実行中/待機中のUI状態(ボタン有効性・プログレスバー)を切り替える。
    #>
    [CmdletBinding()]
    param([bool]$Running)

    $script:BtnRun.Enabled = -not $Running

    if ($Running) {
        $script:PbProgress.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
        $script:PbProgress.MarqueeAnimationSpeed = 30
    }
    else {
        $script:PbProgress.MarqueeAnimationSpeed = 0
        $script:PbProgress.Style = [System.Windows.Forms.ProgressBarStyle]::Blocks
        $script:PbProgress.Value = 0
    }
}

function Read-EngineLogTail {
    <#
    .SYNOPSIS
        進捗ログファイルの前回読み取り位置以降(追記分)だけをTextBoxへ反映する。
    .NOTES
        エンジン側の追記(毎回開閉)をブロックしないよう、FileShare ReadWrite で開く。
    #>
    [CmdletBinding()]
    param()

    if ([string]::IsNullOrEmpty($script:CurrentLogFile)) { return }
    if (-not (Test-Path -LiteralPath $script:CurrentLogFile)) { return }

    try {
        $fs = New-Object System.IO.FileStream(
            $script:CurrentLogFile,
            [System.IO.FileMode]::Open,
            [System.IO.FileAccess]::Read,
            [System.IO.FileShare]::ReadWrite)
        try {
            if ($fs.Length -gt $script:LogReadPosition) {
                $null = $fs.Seek($script:LogReadPosition, [System.IO.SeekOrigin]::Begin)
                $size = [int]($fs.Length - $script:LogReadPosition)
                $buffer = New-Object byte[] $size
                $read = $fs.Read($buffer, 0, $size)
                if ($read -gt 0) {
                    $script:LogReadPosition = $script:LogReadPosition + $read
                    $text = [System.Text.Encoding]::UTF8.GetString($buffer, 0, $read)
                    $script:TxtLog.AppendText($text)
                }
            }
        }
        finally {
            $fs.Close()
        }
    }
    catch {
        # 読み取りに失敗しても次回のTickで再試行する
        Write-Verbose ('進捗ログの読み取りに失敗しました: {0}' -f $_.Exception.Message)
    }
}

function Confirm-OutputFolder {
    <#
    .SYNOPSIS
        出力先フォルダーの入力を検証し、必要なら作成する。有効なら $true を返す。
    #>
    [CmdletBinding()]
    param([string]$Folder)

    if ([string]::IsNullOrWhiteSpace($Folder)) {
        [void][System.Windows.Forms.MessageBox]::Show(
            '出力先フォルダを指定してください。', 'PC診断ツール',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning)
        return $false
    }
    try {
        if (-not (Test-Path -LiteralPath $Folder)) {
            $null = New-Item -ItemType Directory -Path $Folder -Force -ErrorAction Stop
        }
        return $true
    }
    catch {
        [void][System.Windows.Forms.MessageBox]::Show(
            ('出力先フォルダを作成できませんでした。' + [Environment]::NewLine + $_.Exception.Message),
            'PC診断ツール',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error)
        return $false
    }
}

function Select-OutputFolder {
    <#
    .SYNOPSIS
        フォルダー選択ダイアログを表示し、選択結果をTextBoxへ反映する。
    #>
    [CmdletBinding()]
    param([System.Windows.Forms.TextBox]$TargetTextBox)

    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    try {
        $dialog.Description = '出力先フォルダを選択してください'
        if (-not [string]::IsNullOrWhiteSpace($TargetTextBox.Text) -and (Test-Path -LiteralPath $TargetTextBox.Text)) {
            $dialog.SelectedPath = $TargetTextBox.Text
        }
        if ($dialog.ShowDialog($script:MainForm) -eq [System.Windows.Forms.DialogResult]::OK) {
            $TargetTextBox.Text = $dialog.SelectedPath
        }
    }
    finally {
        $dialog.Dispose()
    }
}

function Start-EngineProcess {
    <#
    .SYNOPSIS
        自スクリプトをエンジンモードで別プロセス起動し、進捗監視タイマーを開始する。
    .NOTES
        GUIスレッドで診断を実行するとウィンドウが応答なしになるため、自プロセスと
        同じホスト実行ファイルで自分自身($PSCommandPath)をエンジンモード起動し、
        進捗は一時ログファイル経由で受け取る(UIをフリーズさせない実行モデル)。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$EngineArgs,    # エンジン固有の引数文字列
        [Parameter(Mandatory = $true)][string]$LogPath
    )

    $script:CurrentLogFile  = $LogPath
    $script:LogReadPosition = 0
    $script:TxtLog.Clear()

    $argumentText = ('-NoProfile -ExecutionPolicy Bypass -File "{0}" {1} -LogFile "{2}"' -f `
        $script:ToolScriptPath, $EngineArgs, $LogPath)

    $startParams = @{
        FilePath     = (Get-PowerShellHostPath)
        ArgumentList = $argumentText
        WindowStyle  = 'Hidden'
        PassThru     = $true
    }
    $script:EngineProcess = Start-Process @startParams

    Set-UiRunningState -Running $true
    Set-UiStatus '実行中(PC診断)'
    $script:UiTimer.Start()
}

function New-MainWindow {
    <#
    .SYNOPSIS
        メインウィンドウ(全コントロール+イベント配線)を構築して返す。
    #>
    [CmdletBinding()]
    param()

    $form = New-Object System.Windows.Forms.Form
    $form.Text            = 'PC診断ツール'
    $form.Size            = New-Object System.Drawing.Size(780, 520)
    $form.StartPosition   = 'CenterScreen'
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedSingle
    $form.MaximizeBox     = $false
    $form.Font            = New-Object System.Drawing.Font('Yu Gothic UI', 9)

    # ---- ヘッダーパネル ----
    $headerPanel = New-Object System.Windows.Forms.Panel
    $headerPanel.Dock      = [System.Windows.Forms.DockStyle]::Top
    $headerPanel.Height    = 60
    $headerPanel.BackColor = [System.Drawing.Color]::FromArgb(15, 76, 129)   # #0F4C81

    $lblAppName = New-Object System.Windows.Forms.Label
    $lblAppName.Text      = 'PC診断ツール'
    $lblAppName.ForeColor = [System.Drawing.Color]::White
    $lblAppName.Font      = New-Object System.Drawing.Font('Yu Gothic UI', 13, [System.Drawing.FontStyle]::Bold)
    $lblAppName.AutoSize  = $true
    $lblAppName.Location  = New-Object System.Drawing.Point(16, 8)
    $headerPanel.Controls.Add($lblAppName)

    $lblAppDesc = New-Object System.Windows.Forms.Label
    $lblAppDesc.Text      = 'PCの調子が悪いときに実行すると、原因の手がかりと改善のヒントをレポートにまとめます'
    $lblAppDesc.ForeColor = [System.Drawing.Color]::White
    $lblAppDesc.AutoSize  = $true
    $lblAppDesc.Location  = New-Object System.Drawing.Point(18, 36)
    $headerPanel.Controls.Add($lblAppDesc)

    # ---- ステータスバー ----
    $statusStrip = New-Object System.Windows.Forms.StatusStrip
    $script:StatusLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
    $script:StatusLabel.Text = '状態: 待機中'
    [void]$statusStrip.Items.Add($script:StatusLabel)

    # ---- 設定グループ ----
    $grpSettings = New-Object System.Windows.Forms.GroupBox
    $grpSettings.Text     = '設定'
    $grpSettings.Location = New-Object System.Drawing.Point(14, 72)
    $grpSettings.Size     = New-Object System.Drawing.Size(736, 92)

    $lblDays = New-Object System.Windows.Forms.Label
    $lblDays.Text     = 'イベントログ調査日数(日):'
    $lblDays.AutoSize = $true
    $lblDays.Location = New-Object System.Drawing.Point(14, 28)
    $grpSettings.Controls.Add($lblDays)

    $script:NumDays = New-Object System.Windows.Forms.NumericUpDown
    $script:NumDays.Location = New-Object System.Drawing.Point(180, 24)
    $script:NumDays.Size     = New-Object System.Drawing.Size(64, 23)
    $script:NumDays.Minimum  = 1
    $script:NumDays.Maximum  = 30
    $script:NumDays.Value    = 7
    $grpSettings.Controls.Add($script:NumDays)

    $lblTop = New-Object System.Windows.Forms.Label
    $lblTop.Text     = '上位プロセス表示数(件):'
    $lblTop.AutoSize = $true
    $lblTop.Location = New-Object System.Drawing.Point(290, 28)
    $grpSettings.Controls.Add($lblTop)

    $script:NumTop = New-Object System.Windows.Forms.NumericUpDown
    $script:NumTop.Location = New-Object System.Drawing.Point(440, 24)
    $script:NumTop.Size     = New-Object System.Drawing.Size(64, 23)
    $script:NumTop.Minimum  = 1
    $script:NumTop.Maximum  = 20
    $script:NumTop.Value    = 5
    $grpSettings.Controls.Add($script:NumTop)

    $lblFolder = New-Object System.Windows.Forms.Label
    $lblFolder.Text     = '出力先フォルダ:'
    $lblFolder.AutoSize = $true
    $lblFolder.Location = New-Object System.Drawing.Point(14, 60)
    $grpSettings.Controls.Add($lblFolder)

    $script:TxtFolder = New-Object System.Windows.Forms.TextBox
    $script:TxtFolder.Location = New-Object System.Drawing.Point(180, 56)
    $script:TxtFolder.Size     = New-Object System.Drawing.Size(444, 23)
    $script:TxtFolder.Text     = $script:ToolRoot
    $grpSettings.Controls.Add($script:TxtFolder)

    $btnBrowse = New-Object System.Windows.Forms.Button
    $btnBrowse.Text     = '参照...'
    $btnBrowse.Location = New-Object System.Drawing.Point(634, 54)
    $btnBrowse.Size     = New-Object System.Drawing.Size(88, 26)
    $btnBrowse.Add_Click({ Select-OutputFolder -TargetTextBox $script:TxtFolder })
    $grpSettings.Controls.Add($btnBrowse)

    $form.Controls.Add($grpSettings)

    # ---- 実行ボタン+プログレスバー ----
    $script:BtnRun = New-Object System.Windows.Forms.Button
    $script:BtnRun.Text     = '診断を実行'
    $script:BtnRun.Location = New-Object System.Drawing.Point(14, 174)
    $script:BtnRun.Size     = New-Object System.Drawing.Size(140, 30)
    $form.Controls.Add($script:BtnRun)

    $script:PbProgress = New-Object System.Windows.Forms.ProgressBar
    $script:PbProgress.Location = New-Object System.Drawing.Point(162, 177)
    $script:PbProgress.Size     = New-Object System.Drawing.Size(588, 24)
    $form.Controls.Add($script:PbProgress)

    # ---- 進捗ログ ----
    $lblLog = New-Object System.Windows.Forms.Label
    $lblLog.Text     = '進捗ログ:'
    $lblLog.AutoSize = $true
    $lblLog.Location = New-Object System.Drawing.Point(14, 212)
    $form.Controls.Add($lblLog)

    $script:TxtLog = New-Object System.Windows.Forms.TextBox
    $script:TxtLog.Location   = New-Object System.Drawing.Point(14, 232)
    $script:TxtLog.Size       = New-Object System.Drawing.Size(736, 160)
    $script:TxtLog.Multiline  = $true
    $script:TxtLog.ReadOnly   = $true
    $script:TxtLog.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
    $script:TxtLog.Font       = New-Object System.Drawing.Font('Consolas', 9)
    $form.Controls.Add($script:TxtLog)

    # ---- 完了後ボタン ----
    $script:BtnOpenReport = New-Object System.Windows.Forms.Button
    $script:BtnOpenReport.Text     = 'レポートを開く'
    $script:BtnOpenReport.Location = New-Object System.Drawing.Point(14, 400)
    $script:BtnOpenReport.Size     = New-Object System.Drawing.Size(150, 30)
    $script:BtnOpenReport.Enabled  = $false
    $form.Controls.Add($script:BtnOpenReport)

    $form.Controls.Add($headerPanel)
    $form.Controls.Add($statusStrip)

    # ---- 進捗監視タイマー(500ms) ----
    # 追記分の読み取りと子プロセスの完了検知を行う。
    $script:UiTimer = New-Object System.Windows.Forms.Timer
    $script:UiTimer.Interval = 500
    $script:UiTimer.Add_Tick({
        Read-EngineLogTail

        if ($null -ne $script:EngineProcess -and $script:EngineProcess.HasExited) {
            $script:UiTimer.Stop()
            Read-EngineLogTail   # 終了直前の書き込みを取りこぼさないよう最後にもう一度読む

            $exitCode = -1
            try { $exitCode = $script:EngineProcess.ExitCode } catch { $exitCode = -1 }
            try { $script:EngineProcess.Dispose() } catch { Write-Verbose 'プロセスオブジェクトの破棄に失敗しました。' }
            $script:EngineProcess = $null

            Set-UiRunningState -Running $false

            if ($exitCode -eq 0) {
                Set-UiStatus '完了'
                $script:BtnOpenReport.Enabled = $true
                $script:TxtLog.AppendText('--- 処理が完了しました ---' + [Environment]::NewLine)
            }
            else {
                Set-UiStatus 'エラー'
                $script:TxtLog.AppendText(('--- 処理はエラーで終了しました(終了コード {0})。上記ログを確認してください ---' -f $exitCode) + [Environment]::NewLine)
            }

            # 一時ログファイルの後始末
            if (-not [string]::IsNullOrEmpty($script:CurrentLogFile)) {
                try {
                    if (Test-Path -LiteralPath $script:CurrentLogFile) {
                        Remove-Item -LiteralPath $script:CurrentLogFile -Force -ErrorAction SilentlyContinue
                    }
                }
                catch {
                    Write-Verbose '一時ログファイルの削除に失敗しました(次回のOS一時ファイル整理で削除されます)。'
                }
                $script:CurrentLogFile = ''
            }
        }
    })

    # ---- 実行ボタン ----
    $script:BtnRun.Add_Click({
        $folder = $script:TxtFolder.Text.Trim()
        if (-not (Confirm-OutputFolder -Folder $folder)) { return }

        # レポートのファイル名はGUI側で確定させ、完了後の「レポートを開く」で使用する
        $script:PcReportPath = Join-Path -Path $folder -ChildPath ('PC診断レポート_{0}.html' -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
        $script:BtnOpenReport.Enabled = $false

        $logPath = Join-Path -Path $env:TEMP -ChildPath ('PcDiagnosticTool_{0}.log' -f (Get-Date -Format 'yyyyMMddHHmmssfff'))
        $engineArgs = ('-RunPcDiagnosis -ReportPath "{0}" -EventLogDays {1} -TopProcessCount {2}' -f `
            (ConvertTo-SafeArgumentPath -Path $script:PcReportPath),
            [int]$script:NumDays.Value,
            [int]$script:NumTop.Value)

        Start-EngineProcess -EngineArgs $engineArgs -LogPath $logPath
    })

    # ---- 完了後ボタン ----
    $script:BtnOpenReport.Add_Click({
        if (-not [string]::IsNullOrEmpty($script:PcReportPath) -and (Test-Path -LiteralPath $script:PcReportPath)) {
            Start-Process -FilePath $script:PcReportPath
        }
        else {
            [void][System.Windows.Forms.MessageBox]::Show(
                'レポートファイルが見つかりません。', 'PC診断ツール',
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning)
        }
    })

    # ---- フォームを閉じる際の確認(実行中プロセスがある場合) ----
    $form.Add_FormClosing({
        param($sender, $e)
        if ($null -ne $script:EngineProcess -and -not $script:EngineProcess.HasExited) {
            $answer = [System.Windows.Forms.MessageBox]::Show(
                '処理が実行中です。実行中の処理を中止してツールを終了しますか?',
                'PC診断ツール',
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Warning)
            if ($answer -eq [System.Windows.Forms.DialogResult]::Yes) {
                try { $script:EngineProcess.Kill() } catch { Write-Verbose '実行中プロセスの停止に失敗しました。' }
                $script:UiTimer.Stop()
            }
            else {
                $e.Cancel = $true
            }
        }
    })

    return $form
}
#endregion GUI

#region メイン処理 ==================================================================

# GUI/エンジン間で共有する実行状態
$script:EngineProcess   = $null
$script:CurrentLogFile  = ''
$script:LogReadPosition = 0
$script:PcReportPath    = ''

switch ($PSCmdlet.ParameterSetName) {
    'PcEngine' {
        # エンジンモード(GUIなし)。終了コードで成否を返す(GUI側が判定に使用)。
        $engineOk = Invoke-PcDiagnosisEngine -ReportPath $ReportPath -EventLogDays $EventLogDays -TopProcessCount $TopProcessCount
        if ($engineOk -eq $true) { exit 0 }
        exit 1
    }
    default {
        # GUIモード(既定)
        Initialize-GuiRuntime
        $script:ToolScriptPath = $PSCommandPath
        $script:MainForm = New-MainWindow
        [void]$script:MainForm.ShowDialog()
    }
}
#endregion メイン処理
