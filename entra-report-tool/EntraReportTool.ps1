<#
.SYNOPSIS
    Entra ID情報収集ツール - Microsoft Graph で Entra ID の構成情報を収集し、テキストとWordのレポートを作成する管理者向けツール。

.DESCRIPTION
    Microsoft Graph PowerShell SDK で次の13カテゴリの情報を収集し、
    テキスト(.txt)と Word(.docx)の2形式のレポートを作成します。
      1. 組織情報 / 2. ドメイン一覧 / 3. ユーザー概況(+直近作成ユーザー) /
      4. グループ概況 / 5. ライセンス状況 / 6. ディレクトリロールと割当メンバー /
      7. アプリケーションとサービスプリンシパル(+直近作成アプリ) / 8. デバイス概況 /
      9. 条件付きアクセスポリシー / 10. ネームドロケーション / 11. セキュリティの既定値 /
     12. ディレクトリ監査ログ / 13. サインインログ
    グローバル閲覧者(Global Reader)以上のロールでの実行を想定した読み取り専用の処理です。
    各カテゴリは独立しており、一部が取得できなくても「取得不可(理由)」として記録し
    全体は継続します。
    -DemoMode を指定すると Microsoft Graph へ接続せず、組み込みのサンプルデータで
    出力レイアウトを確認できます。

    引数なしで実行するとGUIが起動します。-RunEntraReport を指定すると
    GUIを表示せずに収集エンジンを直接実行します。

.PARAMETER RunEntraReport
    収集エンジンをGUIなしで実行します。

.PARAMETER OutputFolder
    レポートの出力先フォルダー。省略時はツールと同じフォルダー。
    存在しない場合は自動作成します。

.PARAMETER MaxItems
    一覧系セクション(監査ログ・サインインログ・デバイス等)の取得上限件数(1〜999)。
    既定値は 200。

.PARAMETER DemoMode
    Microsoft Graph に接続せず、組み込みのサンプルデータでレポートを作成します。

.PARAMETER InstallModules
    不足している Microsoft Graph サブモジュールを
    Install-Module -Scope CurrentUser で自動導入します。

.PARAMETER LogFile
    進捗ログの追記先ファイルパス。GUIからの実行時に進捗表示用として
    使用します。コマンドライン実行時も実行記録として指定できます。

.EXAMPLE
    .\EntraReportTool.ps1

    GUIを起動します。

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\EntraReportTool.ps1 -RunEntraReport -DemoMode -OutputFolder C:\Reports

    Microsoft Graph に接続せず、サンプルデータで出力レイアウトを確認します。

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\EntraReportTool.ps1 -RunEntraReport -InstallModules -MaxItems 500 -OutputFolder C:\Reports

    不足モジュールを自動導入したうえで本番収集を実行します(ブラウザーで対話サインイン)。

.NOTES
    対象      : Windows PowerShell 5.1 / PowerShell 7
    権限      : グローバル閲覧者(Global Reader)以上のディレクトリロールを想定。
                収集はすべて読み取りのみで、テナント設定の変更は行わない。
    文字コード : このファイルは UTF-8 (BOM付き) で保存すること。BOMが無いと
                Windows PowerShell 5.1 が日本語を Shift_JIS として誤解釈し、
                文字化けや構文エラーの原因になる。
    Word出力  : Microsoft Word がインストールされている場合のみ .docx を作成します
                (未インストール時はテキストレポートのみ)。
#>

#Requires -Version 5.1

[CmdletBinding(DefaultParameterSetName = 'Gui')]
param(
    [Parameter(ParameterSetName = 'Engine', Mandatory = $true)]
    [switch]$RunEntraReport,

    # 既定値の組み立ては本文側で行う(PS 5.1では[CmdletBinding()]付きスクリプトの
    # param既定値評価時点で$PSScriptRootが未設定のため)
    [Parameter(ParameterSetName = 'Engine')]
    [string]$OutputFolder = '',

    [Parameter(ParameterSetName = 'Engine')]
    [ValidateRange(1, 999)]
    [int]$MaxItems = 200,

    [Parameter(ParameterSetName = 'Engine')]
    [switch]$DemoMode,

    [Parameter(ParameterSetName = 'Engine')]
    [switch]$InstallModules,

    [Parameter(ParameterSetName = 'Engine')]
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

#region 収集エンジン: 定数定義 ======================================================

# 必要な Microsoft Graph サブモジュール一覧。
# メタモジュール(Microsoft.Graph)全体ではなく、使用コマンドレットが属する
# サブモジュールに絞ることで導入時間とメモリ消費を抑える。
$script:RequiredModules = @(
    'Microsoft.Graph.Authentication'               # Connect-MgGraph / Disconnect-MgGraph / Get-MgContext
    'Microsoft.Graph.Users'                        # Get-MgUser
    'Microsoft.Graph.Groups'                       # Get-MgGroup
    'Microsoft.Graph.Applications'                 # Get-MgApplication / Get-MgServicePrincipal
    'Microsoft.Graph.Identity.DirectoryManagement' # Get-MgOrganization / Get-MgDomain / Get-MgSubscribedSku / Get-MgDirectoryRole / Get-MgDevice
    'Microsoft.Graph.Identity.SignIns'             # 条件付きアクセス / ネームドロケーション / セキュリティの既定値
    'Microsoft.Graph.Reports'                      # ディレクトリ監査ログ / サインインログ
)

# Connect-MgGraph に要求するスコープ(委任アクセス許可)。
# -Scopes はアプリ(Graph PowerShell)に許可する操作の上限であり、実際に取得できる
# 範囲はサインインユーザーのディレクトリロール(Global Reader等)で決まる。
# 初回接続時はテナント設定により同意(場合によって管理者の同意)が必要になる。
$script:GraphScopes = @(
    'Directory.Read.All'
    'Policy.Read.All'
    'AuditLog.Read.All'
    'Organization.Read.All'
)

# Word の組み込みスタイル/保存形式の列挙値。
# スタイルを「見出し 1」のような名前で指定すると日本語版Wordでしか動かないため、
# WdBuiltinStyle 列挙値の数値(負の値)で指定して言語非依存にする。
$script:WdStyleTitle    = -63   # wdStyleTitle    (表紙タイトル)
$script:WdStyleHeading1 = -2    # wdStyleHeading1 (見出し 1)
$script:WdStyleHeading2 = -3    # wdStyleHeading2 (見出し 2)
$script:WdStyleNormal   = -1    # wdStyleNormal   (標準)
$script:WdFormatDocx    = 16    # wdFormatDocumentDefault (.docx)
$script:WdStory         = 6     # wdStory   (EndKey で文書末尾へ移動)
$script:WdPageBreak     = 7     # wdPageBreak (改ページ)

# Word の色は「R + G*256 + B*65536」で1つの数値に詰める(HTMLの #RRGGBB とは並びが逆)。
# #0F4C81(濃紺) → 0x0F + 0x4C*0x100 + 0x81*0x10000 = 8473615
$script:WdColorHeader   = 8473615
$script:WdColorWhite    = 16777215  # 0xFFFFFF

# Word の表に載せる最大行数。COM経由のセル書き込みは1セルずつで遅いため、
# 大量データはテキストレポート側で確認する方針(超過時は表の下に注記を入れる)。
$script:WordTableMaxRows = 50

# 実行状態の共有フラグ
$script:GraphConnected    = $false
$script:TenantDisplayName = '(不明)'
#endregion 収集エンジン: 定数定義

#region 収集エンジン: 共通ユーティリティ関数 ========================================
# 日本語(全角)文字はテキスト上で半角2文字分の幅を取るため、String.Length や
# -f 書式演算子の桁揃えだけでは列がずれる。文字コード範囲から表示幅を自前計算して
# 桁を揃える(全角=2 / 半角=1)。

function Get-TextDisplayWidth {
    <#
    .SYNOPSIS
        文字列の表示幅(半角=1、全角=2)を計算する。
    #>
    [CmdletBinding()]
    param([string]$Text)

    if ([string]::IsNullOrEmpty($Text)) { return 0 }

    $width = 0
    foreach ($ch in $Text.ToCharArray()) {
        $code = [int]$ch
        # 全角とみなす主な Unicode 範囲(CJK統合漢字・ひらがな・カタカナ・ハングル・全角記号など)。
        # 「…」(U+2026) は曖昧幅(East Asian Ambiguous)だが、日本語等幅フォントでは全角表示
        # されるため 2 として扱う(切り詰め記号として本ツール自身が挿入する文字のため)。
        if (($code -eq 0x2026) -or
            ($code -ge 0x1100 -and $code -le 0x115F) -or
            ($code -ge 0x2E80 -and $code -le 0xA4CF) -or
            ($code -ge 0xAC00 -and $code -le 0xD7A3) -or
            ($code -ge 0xF900 -and $code -le 0xFAFF) -or
            ($code -ge 0xFE30 -and $code -le 0xFE4F) -or
            ($code -ge 0xFF00 -and $code -le 0xFF60) -or
            ($code -ge 0xFFE0 -and $code -le 0xFFE6)) {
            $width += 2
        }
        else {
            $width += 1
        }
    }
    return $width
}

function Add-DisplayPadding {
    <#
    .SYNOPSIS
        表示幅ベースで右側に半角スペースを詰めて桁を揃える(左寄せパディング)。
    #>
    [CmdletBinding()]
    param([string]$Text, [int]$Width)

    $pad = $Width - (Get-TextDisplayWidth -Text $Text)
    if ($pad -lt 0) { $pad = 0 }
    return $Text + (' ' * $pad)
}

function Limit-DisplayWidth {
    <#
    .SYNOPSIS
        表示幅が上限を超える文字列を切り詰め、末尾に「…」を付ける。
    #>
    [CmdletBinding()]
    param([string]$Text, [int]$MaxWidth)

    if ((Get-TextDisplayWidth -Text $Text) -le $MaxWidth) { return $Text }

    $builder = New-Object System.Text.StringBuilder
    $current = 0
    # 末尾に付ける「…」は表示幅2として扱うため、(MaxWidth - 2)までで打ち切る
    foreach ($ch in $Text.ToCharArray()) {
        $w = Get-TextDisplayWidth -Text ([string]$ch)
        if (($current + $w) -gt ($MaxWidth - 2)) { break }
        [void]$builder.Append($ch)
        $current += $w
    }
    return $builder.ToString() + '…'
}

function Format-CellValue {
    <#
    .SYNOPSIS
        セル値を読みやすい文字列へ変換する($null → '-'、真偽値 → はい/いいえ 等)。
    #>
    [CmdletBinding()]
    param($Value)

    if ($null -eq $Value) { return '-' }

    $text = ''
    switch ($Value.GetType().Name) {
        'Boolean'        { if ($Value) { $text = 'はい' } else { $text = 'いいえ' } }
        'DateTime'       { $text = $Value.ToString('yyyy-MM-dd HH:mm') }
        'DateTimeOffset' { $text = $Value.ToString('yyyy-MM-dd HH:mm') }
        default          { $text = [string]$Value }
    }

    if ([string]::IsNullOrWhiteSpace($text)) { return '-' }

    # セル内の改行はレイアウトを壊すためスペースへ置換する
    return ($text -replace "`r?`n", ' ')
}

function Get-ShortErrorMessage {
    <#
    .SYNOPSIS
        ErrorRecord から1行の短いエラーメッセージを取り出す(レポート記載用)。
    #>
    [CmdletBinding()]
    param($ErrorRecord)

    $message = ''
    if ($null -ne $ErrorRecord.Exception) {
        $message = $ErrorRecord.Exception.Message
    }
    else {
        $message = [string]$ErrorRecord
    }
    $message = ($message -replace "`r?`n", ' ').Trim()
    if ($message.Length -gt 100) { $message = $message.Substring(0, 100) + '...' }
    return $message
}

function New-ReportSection {
    <#
    .SYNOPSIS
        レポート1セクション分のデータ構造([PSCustomObject])を作る共通コンストラクタ。
    .DESCRIPTION
        本番の収集関数もデモデータ関数も必ずこの関数を通して同じ形のオブジェクトを返す。
        「収集」と「出力」の間のインターフェースを1つに固定することで、出力側
        (テキスト/Word)はデータの出所を意識せずに済む。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Title,
        [int]$Level = 1,                 # 1=見出し1、2=見出し2(サブセクション)
        [string[]]$Columns = @(),
        [object[]]$Rows = @(),
        [string]$Note = '',
        [string]$Status = '取得成功'
    )

    return [PSCustomObject]@{
        Title   = $Title
        Level   = $Level
        Columns = $Columns
        Rows    = @($Rows)   # @() で包み、要素1件でも必ず配列として保持する
        Note    = $Note
        Status  = $Status
    }
}

function ConvertTo-TextTableLines {
    <#
    .SYNOPSIS
        セクションの列定義と行データから、桁揃え済みのテキスト表(文字列配列)を作る。
    .DESCRIPTION
        Format-Table は画面幅に依存して列が省略されるため、ファイル出力には使わない。
        表示幅ベースの自前パディングで列を揃える(全角混在でもずれない)。
    #>
    [CmdletBinding()]
    param([string[]]$Columns, [object[]]$Rows)

    if ($null -eq $Rows -or $Rows.Count -eq 0) { return @('(データなし)') }

    # 1) 全セルを先に文字列へ整形する(整形は1回だけ行い、幅計算と出力で使い回す)
    $rendered = @()
    foreach ($row in $Rows) {
        $cells = @()
        foreach ($col in $Columns) {
            $value = Format-CellValue -Value $row.$col
            $cells += Limit-DisplayWidth -Text $value -MaxWidth 42
        }
        $rendered += , $cells   # 先頭の「,」で「配列を要素として」追加する(配列の配列)
    }

    # 2) 列ごとの最大表示幅を求める(ヘッダーとデータの広い方)
    $widths = @()
    for ($i = 0; $i -lt $Columns.Count; $i++) {
        $w = Get-TextDisplayWidth -Text $Columns[$i]
        foreach ($cells in $rendered) {
            $cw = Get-TextDisplayWidth -Text $cells[$i]
            if ($cw -gt $w) { $w = $cw }
        }
        $widths += $w
    }

    # 3) ヘッダー行 / 区切り線 / データ行を組み立てる
    $lines = @()

    $headerCells = @()
    for ($i = 0; $i -lt $Columns.Count; $i++) {
        $headerCells += Add-DisplayPadding -Text $Columns[$i] -Width $widths[$i]
    }
    $lines += ($headerCells -join ' | ')

    $separatorCells = @()
    for ($i = 0; $i -lt $Columns.Count; $i++) {
        $separatorCells += ('-' * $widths[$i])
    }
    $lines += ($separatorCells -join '-+-')

    foreach ($cells in $rendered) {
        $lineCells = @()
        for ($i = 0; $i -lt $Columns.Count; $i++) {
            $lineCells += Add-DisplayPadding -Text $cells[$i] -Width $widths[$i]
        }
        $lines += ($lineCells -join ' | ')
    }

    return $lines
}
#endregion 収集エンジン: 共通ユーティリティ関数

#region 収集エンジン: モジュール確認と導入 ==========================================

function Get-MissingModules {
    <#
    .SYNOPSIS
        未インストールのモジュール名の一覧を返す。
    .NOTES
        Get-Module -ListAvailable は「インストール済みか」の確認
        (Get-Module 単体は「現在のセッションに読み込み済みか」で意味が異なる)。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string[]]$ModuleNames)

    foreach ($name in $ModuleNames) {
        if (-not (Get-Module -ListAvailable -Name $name)) {
            $name
        }
    }
}

function Install-RequiredModules {
    <#
    .SYNOPSIS
        不足モジュールを CurrentUser スコープでインストールする(-InstallModules 指定時のみ)。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string[]]$ModuleNames)

    foreach ($name in $ModuleNames) {
        Write-EngineLog ('モジュールを導入中: {0} ...' -f $name)

        $installParams = @{
            Name        = $name
            Scope       = 'CurrentUser'   # 管理者権限なしで導入できるスコープ
            Repository  = 'PSGallery'
            Force       = $true
            ErrorAction = 'Stop'
        }
        Install-Module @installParams
        Write-EngineLog ('導入完了: {0}' -f $name)
    }
}
#endregion 収集エンジン: モジュール確認と導入

#region 収集エンジン: Microsoft Graph 接続 ==========================================

function Connect-GraphService {
    <#
    .SYNOPSIS
        Connect-MgGraph で対話サインインし、接続結果を記録する。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string[]]$Scopes)

    Write-EngineLog 'Microsoft Graph へ接続します(ブラウザーにサインイン画面が表示されます)...'

    $connectParams = @{
        Scopes      = $Scopes
        NoWelcome   = $true      # 接続時のウェルカムメッセージを抑止(SDK v2 以降)
        ErrorAction = 'Stop'
    }
    $null = Connect-MgGraph @connectParams

    $context = Get-MgContext
    if ($null -eq $context) {
        throw 'Microsoft Graph への接続に失敗しました(Get-MgContext が null)。'
    }

    $script:GraphConnected = $true
    Write-EngineLog ('接続完了: {0} / テナント ID: {1}' -f $context.Account, $context.TenantId)
    Write-Verbose ('許可済みスコープ: {0}' -f ($context.Scopes -join ', '))
}
#endregion 収集エンジン: Microsoft Graph 接続

#region 収集エンジン: 収集関数(本番: Microsoft Graph) =============================
# 各関数は Graph 呼び出しを try で包み、失敗したら New-ReportSection の Status に
# 「取得不可(理由)」を入れて返す。1カテゴリの失敗が処理全体を止めない設計。

function Get-OrganizationSection {
    [CmdletBinding()]
    param()
    $title = '1. 組織情報'
    try {
        $org = Get-MgOrganization -ErrorAction Stop | Select-Object -First 1

        $items = [ordered]@{
            'テナント表示名'   = $org.DisplayName
            'テナント ID'      = $org.Id
            '作成日時'         = $org.CreatedDateTime
            '国/地域コード'    = $org.CountryLetterCode
            'ディレクトリ同期' = $org.OnPremisesSyncEnabled
        }
        $rows = foreach ($key in $items.Keys) {
            [PSCustomObject]@{ '項目' = $key; '値' = $items[$key] }
        }

        # テナント名は表紙などでも使うため、スクリプトスコープの変数へ保存する
        $script:TenantDisplayName = $org.DisplayName

        New-ReportSection -Title $title -Columns @('項目', '値') -Rows $rows
    }
    catch {
        New-ReportSection -Title $title -Columns @('項目', '値') -Status ('取得不可(' + (Get-ShortErrorMessage $_) + ')')
    }
}

function Get-DomainSection {
    [CmdletBinding()]
    param()
    $title = '2. ドメイン一覧'
    try {
        $domains = Get-MgDomain -All -ErrorAction Stop

        $rows = $domains | Sort-Object -Property Id | Select-Object `
            @{ n = 'ドメイン名'; e = { $_.Id } },
            @{ n = '既定';       e = { $_.IsDefault } },
            @{ n = '検証済み';   e = { $_.IsVerified } },
            @{ n = '認証タイプ'; e = { $_.AuthenticationType } }

        New-ReportSection -Title $title -Columns @('ドメイン名', '既定', '検証済み', '認証タイプ') -Rows $rows
    }
    catch {
        New-ReportSection -Title $title -Columns @('ドメイン名', '既定', '検証済み', '認証タイプ') -Status ('取得不可(' + (Get-ShortErrorMessage $_) + ')')
    }
}

function Get-UserSection {
    [CmdletBinding()]
    param()
    $title = '3. ユーザー概況'
    try {
        # 高速カウント: -CountVariable と -ConsistencyLevel eventual(高度なクエリ)の
        # 組み合わせでサーバー側に件数のみを計算させる($null = で不要な戻りを捨てる)。
        $null = Get-MgUser -Top 1 -CountVariable cntTotal -ConsistencyLevel eventual -ErrorAction Stop
        $null = Get-MgUser -Top 1 -Filter 'accountEnabled eq true' -CountVariable cntEnabled -ConsistencyLevel eventual -ErrorAction Stop
        $null = Get-MgUser -Top 1 -Filter "userType eq 'Guest'" -CountVariable cntGuest -ConsistencyLevel eventual -ErrorAction Stop

        $items = [ordered]@{
            '総ユーザー数'     = $cntTotal
            '有効ユーザー数'   = $cntEnabled
            '無効ユーザー数'   = ($cntTotal - $cntEnabled)
            'ゲストユーザー数' = $cntGuest
        }
        $rows = foreach ($key in $items.Keys) {
            [PSCustomObject]@{ '項目' = $key; '件数' = $items[$key] }
        }

        New-ReportSection -Title $title -Columns @('項目', '件数') -Rows $rows
    }
    catch {
        New-ReportSection -Title $title -Columns @('項目', '件数') -Status ('取得不可(' + (Get-ShortErrorMessage $_) + ')')
    }
}

function Get-RecentUserSection {
    [CmdletBinding()]
    param()
    $title = '3-2. 直近作成ユーザー(上位 10 件)'
    try {
        # createdDateTime の並べ替えも高度なクエリのため -ConsistencyLevel eventual + Count が必要
        $recentParams = @{
            Top              = 10
            Sort             = 'createdDateTime desc'
            ConsistencyLevel = 'eventual'
            CountVariable    = 'cntSorted'
            Property         = @('displayName', 'userPrincipalName', 'createdDateTime', 'userType')
            ErrorAction      = 'Stop'
        }
        $recent = Get-MgUser @recentParams

        $rows = $recent | Select-Object `
            @{ n = '表示名';   e = { $_.DisplayName } },
            @{ n = 'UPN';      e = { $_.UserPrincipalName } },
            @{ n = '作成日時'; e = { $_.CreatedDateTime } },
            @{ n = '種別';     e = { $_.UserType } }

        New-ReportSection -Title $title -Level 2 -Columns @('表示名', 'UPN', '作成日時', '種別') -Rows $rows
    }
    catch {
        New-ReportSection -Title $title -Level 2 -Columns @('表示名', 'UPN', '作成日時', '種別') -Status ('取得不可(' + (Get-ShortErrorMessage $_) + ')')
    }
}

function Get-GroupSection {
    [CmdletBinding()]
    param()
    $title = '4. グループ概況'
    try {
        $null = Get-MgGroup -Top 1 -CountVariable cntGroup -ConsistencyLevel eventual -ErrorAction Stop
        $null = Get-MgGroup -Top 1 -Filter 'securityEnabled eq true' -CountVariable cntSecurity -ConsistencyLevel eventual -ErrorAction Stop
        # groupTypes コレクションに対する any 演算子(ODataフィルター構文)
        $null = Get-MgGroup -Top 1 -Filter "groupTypes/any(c:c eq 'Unified')" -CountVariable cntM365 -ConsistencyLevel eventual -ErrorAction Stop
        $null = Get-MgGroup -Top 1 -Filter "groupTypes/any(c:c eq 'DynamicMembership')" -CountVariable cntDynamic -ConsistencyLevel eventual -ErrorAction Stop

        $items = [ordered]@{
            '総グループ数'             = $cntGroup
            'セキュリティグループ数'   = $cntSecurity
            'Microsoft 365 グループ数' = $cntM365
            '動的メンバーシップ数'     = $cntDynamic
        }
        $rows = foreach ($key in $items.Keys) {
            [PSCustomObject]@{ '項目' = $key; '件数' = $items[$key] }
        }

        New-ReportSection -Title $title -Columns @('項目', '件数') -Rows $rows
    }
    catch {
        New-ReportSection -Title $title -Columns @('項目', '件数') -Status ('取得不可(' + (Get-ShortErrorMessage $_) + ')')
    }
}

function Get-LicenseSection {
    [CmdletBinding()]
    param()
    $title = '5. ライセンス状況'
    try {
        $skus = Get-MgSubscribedSku -ErrorAction Stop

        # 計算プロパティで「残数」を導出する(購入数 - 割当済み)
        $rows = $skus | Sort-Object -Property SkuPartNumber | Select-Object `
            @{ n = 'SKU 名(部品番号)'; e = { $_.SkuPartNumber } },
            @{ n = '購入数';   e = { $_.PrepaidUnits.Enabled } },
            @{ n = '割当済み'; e = { $_.ConsumedUnits } },
            @{ n = '残数';     e = { $_.PrepaidUnits.Enabled - $_.ConsumedUnits } }

        New-ReportSection -Title $title -Columns @('SKU 名(部品番号)', '購入数', '割当済み', '残数') -Rows $rows `
            -Note 'SKU 名は内部名です(例: ENTERPRISEPACK = Office 365 E3)。'
    }
    catch {
        New-ReportSection -Title $title -Columns @('SKU 名(部品番号)', '購入数', '割当済み', '残数') -Status ('取得不可(' + (Get-ShortErrorMessage $_) + ')')
    }
}

function Get-DirectoryRoleSection {
    [CmdletBinding()]
    param()
    $title = '6. ディレクトリロールと割当メンバー'
    try {
        $roles = Get-MgDirectoryRole -All -ErrorAction Stop

        $rows = foreach ($role in ($roles | Sort-Object -Property DisplayName)) {
            # ロールごとにメンバーを取得。個別の失敗は SilentlyContinue で0名扱いにする。
            $members = @(Get-MgDirectoryRoleMember -DirectoryRoleId $role.Id -All -ErrorAction SilentlyContinue)

            # メンバーは directoryObject 型で返るため、表示名は AdditionalProperties から取り出す
            $names = foreach ($member in $members) {
                $dn = $member.AdditionalProperties['displayName']
                if ([string]::IsNullOrEmpty($dn)) { $member.Id } else { $dn }
            }
            $topNames = @($names | Select-Object -First 5) -join '、'
            if ($members.Count -gt 5) { $topNames = $topNames + ' ほか' }

            [PSCustomObject]@{
                'ロール名'             = $role.DisplayName
                'メンバー数'           = $members.Count
                '主なメンバー(最大5名)' = $topNames
            }
        }

        New-ReportSection -Title $title -Columns @('ロール名', 'メンバー数', '主なメンバー(最大5名)') -Rows $rows `
            -Note 'Entra ID の仕様により、一度でも有効化(アクティブ化)されたロールのみが返ります。特権ロールの棚卸しに活用できます。'
    }
    catch {
        New-ReportSection -Title $title -Columns @('ロール名', 'メンバー数', '主なメンバー(最大5名)') -Status ('取得不可(' + (Get-ShortErrorMessage $_) + ')')
    }
}

function Get-ApplicationSection {
    [CmdletBinding()]
    param()
    $title = '7. アプリケーション/サービスプリンシパル概況'
    try {
        $null = Get-MgApplication -Top 1 -CountVariable cntApp -ConsistencyLevel eventual -ErrorAction Stop
        $null = Get-MgServicePrincipal -Top 1 -CountVariable cntSp -ConsistencyLevel eventual -ErrorAction Stop

        $items = [ordered]@{
            'アプリ登録数(自組織)'       = $cntApp
            'サービスプリンシパル数' = $cntSp
        }
        $rows = foreach ($key in $items.Keys) {
            [PSCustomObject]@{ '項目' = $key; '件数' = $items[$key] }
        }

        New-ReportSection -Title $title -Columns @('項目', '件数') -Rows $rows `
            -Note 'サービスプリンシパルには Microsoft 製・サードパーティ製アプリの実体も含まれるため、アプリ登録数より大幅に多いのが普通です。'
    }
    catch {
        New-ReportSection -Title $title -Columns @('項目', '件数') -Status ('取得不可(' + (Get-ShortErrorMessage $_) + ')')
    }
}

function Get-RecentApplicationSection {
    [CmdletBinding()]
    param()
    $title = '7-2. 直近作成アプリケーション(上位 10 件)'
    try {
        $recentParams = @{
            Top              = 10
            Sort             = 'createdDateTime desc'
            ConsistencyLevel = 'eventual'
            CountVariable    = 'cntSortedApp'
            Property         = @('displayName', 'appId', 'createdDateTime')
            ErrorAction      = 'Stop'
        }
        $apps = Get-MgApplication @recentParams

        $rows = $apps | Select-Object `
            @{ n = '表示名';   e = { $_.DisplayName } },
            @{ n = 'アプリ ID'; e = { $_.AppId } },
            @{ n = '作成日時'; e = { $_.CreatedDateTime } }

        New-ReportSection -Title $title -Level 2 -Columns @('表示名', 'アプリ ID', '作成日時') -Rows $rows
    }
    catch {
        New-ReportSection -Title $title -Level 2 -Columns @('表示名', 'アプリ ID', '作成日時') -Status ('取得不可(' + (Get-ShortErrorMessage $_) + ')')
    }
}

function Get-DeviceSection {
    [CmdletBinding()]
    param()
    $title = '8. デバイス概況'
    try {
        $null = Get-MgDevice -Top 1 -CountVariable cntDevice -ConsistencyLevel eventual -ErrorAction Stop

        # OS別内訳は取得上限($MaxItems)の範囲で集計する
        $devices = Get-MgDevice -Top $MaxItems -Property 'operatingSystem' -ErrorAction Stop
        $rows = $devices | Group-Object -Property OperatingSystem | Sort-Object -Property Count -Descending | Select-Object `
            @{ n = 'OS'; e = { if ([string]::IsNullOrEmpty($_.Name)) { '(不明)' } else { $_.Name } } },
            @{ n = '台数'; e = { $_.Count } }

        New-ReportSection -Title $title -Columns @('OS', '台数') -Rows $rows `
            -Note ('登録デバイス総数: {0} 台。OS 別内訳は取得上限 {1} 件の範囲での集計です。' -f $cntDevice, $MaxItems)
    }
    catch {
        New-ReportSection -Title $title -Columns @('OS', '台数') -Status ('取得不可(' + (Get-ShortErrorMessage $_) + ')')
    }
}

function Get-ConditionalAccessSection {
    [CmdletBinding()]
    param()
    $title = '9. 条件付きアクセスポリシー'
    try {
        $policies = Get-MgIdentityConditionalAccessPolicy -All -ErrorAction Stop

        $rows = foreach ($policy in ($policies | Sort-Object -Property DisplayName)) {
            # 状態コードを日本語ラベルへ変換する
            $stateLabel = switch ($policy.State) {
                'enabled'                            { '有効' }
                'disabled'                           { '無効' }
                'enabledForReportingButNotEnforced'  { 'レポート専用' }
                default                              { $policy.State }
            }
            [PSCustomObject]@{
                'ポリシー名' = $policy.DisplayName
                '状態'       = $stateLabel
                '作成日時'   = $policy.CreatedDateTime
            }
        }

        New-ReportSection -Title $title -Columns @('ポリシー名', '状態', '作成日時') -Rows $rows `
            -Note '「レポート専用」は適用せずログのみ記録するモードです。'
    }
    catch {
        New-ReportSection -Title $title -Columns @('ポリシー名', '状態', '作成日時') -Status ('取得不可(' + (Get-ShortErrorMessage $_) + ')')
    }
}

function Get-NamedLocationSection {
    [CmdletBinding()]
    param()
    $title = '10. ネームドロケーション'
    try {
        $locations = Get-MgIdentityConditionalAccessNamedLocation -All -ErrorAction Stop

        $rows = foreach ($location in ($locations | Sort-Object -Property DisplayName)) {
            # 実際の種類は OData 型名(@odata.type)で判別する
            $typeLabel = switch ($location.AdditionalProperties['@odata.type']) {
                '#microsoft.graph.ipNamedLocation'      { 'IP ロケーション' }
                '#microsoft.graph.countryNamedLocation' { '国/地域ロケーション' }
                default                                 { '不明' }
            }
            $trusted = $location.AdditionalProperties['isTrusted']
            [PSCustomObject]@{
                '名前'     = $location.DisplayName
                '種類'     = $typeLabel
                '信頼済み' = $trusted
            }
        }

        New-ReportSection -Title $title -Columns @('名前', '種類', '信頼済み') -Rows $rows `
            -Note '信頼済みは IP ロケーションのみ持つ属性です(国/地域は「-」)。'
    }
    catch {
        New-ReportSection -Title $title -Columns @('名前', '種類', '信頼済み') -Status ('取得不可(' + (Get-ShortErrorMessage $_) + ')')
    }
}

function Get-SecurityDefaultsSection {
    [CmdletBinding()]
    param()
    $title = '11. セキュリティの既定値'
    try {
        $policy = Get-MgPolicyIdentitySecurityDefaultEnforcementPolicy -ErrorAction Stop

        $rows = @(
            [PSCustomObject]@{ '項目' = 'セキュリティの既定値(Security Defaults)'; '状態' = $policy.IsEnabled }
        )

        New-ReportSection -Title $title -Columns @('項目', '状態') -Rows $rows `
            -Note '条件付きアクセスを利用しているテナントでは通常「いいえ(無効)」です(両者は併用不可)。'
    }
    catch {
        New-ReportSection -Title $title -Columns @('項目', '状態') -Status ('取得不可(' + (Get-ShortErrorMessage $_) + ')')
    }
}

function Get-AuditLogSection {
    [CmdletBinding()]
    param()
    $title = ('12. ディレクトリ監査ログ(直近 {0} 件)' -f $MaxItems)
    try {
        $logs = Get-MgAuditLogDirectoryAudit -Top $MaxItems -ErrorAction Stop

        $rows = foreach ($log in $logs) {
            # 実行者はユーザー UPN → アプリ名 → '-' の順で決める(null 安全な段階的フォールバック)
            $actor = '-'
            if ($null -ne $log.InitiatedBy -and $null -ne $log.InitiatedBy.User -and -not [string]::IsNullOrEmpty($log.InitiatedBy.User.UserPrincipalName)) {
                $actor = $log.InitiatedBy.User.UserPrincipalName
            }
            elseif ($null -ne $log.InitiatedBy -and $null -ne $log.InitiatedBy.App -and -not [string]::IsNullOrEmpty($log.InitiatedBy.App.DisplayName)) {
                $actor = $log.InitiatedBy.App.DisplayName
            }

            $resultLabel = switch ($log.Result) {
                'success' { '成功' }
                'failure' { '失敗' }
                default   { [string]$log.Result }
            }

            [PSCustomObject]@{
                '日時'         = $log.ActivityDateTime
                'アクティビティ' = $log.ActivityDisplayName
                '実行者'       = $actor
                '結果'         = $resultLabel
            }
        }

        New-ReportSection -Title $title -Columns @('日時', 'アクティビティ', '実行者', '結果') -Rows $rows
    }
    catch {
        New-ReportSection -Title $title -Columns @('日時', 'アクティビティ', '実行者', '結果') -Status ('取得不可(' + (Get-ShortErrorMessage $_) + ')')
    }
}

function Get-SignInLogSection {
    [CmdletBinding()]
    param()
    $title = ('13. サインインログ(直近 {0} 件)' -f $MaxItems)
    try {
        $logs = Get-MgAuditLogSignIn -Top $MaxItems -ErrorAction Stop

        $rows = foreach ($log in $logs) {
            # ErrorCode 0 = 成功。それ以外はコード付きで失敗表示。
            $resultLabel = '成功'
            if ($null -ne $log.Status -and $log.Status.ErrorCode -ne 0) {
                $resultLabel = ('失敗({0})' -f $log.Status.ErrorCode)
            }
            [PSCustomObject]@{
                '日時'     = $log.CreatedDateTime
                'ユーザー' = $log.UserPrincipalName
                'アプリ'   = $log.AppDisplayName
                '結果'     = $resultLabel
            }
        }

        New-ReportSection -Title $title -Columns @('日時', 'ユーザー', 'アプリ', '結果') -Rows $rows
    }
    catch {
        # サインインログはライセンス要件があるため、失敗時は案内を Note に残す
        New-ReportSection -Title $title -Columns @('日時', 'ユーザー', 'アプリ', '結果') `
            -Status ('取得不可(' + (Get-ShortErrorMessage $_) + ')') `
            -Note 'サインインログの取得には Entra ID P1 以上のライセンスが必要です。テナントに P1 が無い場合は取得できません。'
    }
}
#endregion 収集エンジン: 収集関数(本番: Microsoft Graph)

#region 収集エンジン: 収集関数(デモモード: サンプルデータ) ========================
# 本番関数と同じインターフェース(New-ReportSection が返す [PSCustomObject] の配列)で
# サンプルデータを返す関数群。出力側は本番/デモを区別する必要がなく、接続不要で
# 出力レイアウトを確認できる。データは架空のテナントで、実在の組織・個人とは無関係。

function Get-DemoOrganizationSection {
    [CmdletBinding()]
    param()
    $script:TenantDisplayName = 'Contoso Demo Corporation'

    $items = [ordered]@{
        'テナント表示名'   = 'Contoso Demo Corporation'
        'テナント ID'      = '11111111-2222-3333-4444-555555555555'
        '作成日時'         = (Get-Date).AddYears(-4).AddDays(-12)   # DateTime 型 → Format-CellValue が整形
        '国/地域コード'    = 'JP'
        'ディレクトリ同期' = $false                                  # Boolean 型 → 「いいえ」と表示される
    }
    $rows = foreach ($key in $items.Keys) {
        [PSCustomObject]@{ '項目' = $key; '値' = $items[$key] }
    }
    New-ReportSection -Title '1. 組織情報' -Columns @('項目', '値') -Rows $rows
}

function Get-DemoDomainSection {
    [CmdletBinding()]
    param()
    # ヒアストリング + ConvertFrom-Csv で表形式のサンプルデータをソース内に埋め込む
    # (閉じ側の '@ は必ず行頭に置く)
    $rows = @'
ドメイン名,既定,検証済み,認証タイプ
contoso-demo.co.jp,はい,はい,Managed
contosodemo.onmicrosoft.com,いいえ,はい,Managed
mail.contoso-demo.co.jp,いいえ,いいえ,Managed
'@ | ConvertFrom-Csv

    New-ReportSection -Title '2. ドメイン一覧' -Columns @('ドメイン名', '既定', '検証済み', '認証タイプ') -Rows $rows
}

function Get-DemoUserSection {
    [CmdletBinding()]
    param()
    $rows = @'
項目,件数
総ユーザー数,1284
有効ユーザー数,1201
無効ユーザー数,83
ゲストユーザー数,57
'@ | ConvertFrom-Csv

    New-ReportSection -Title '3. ユーザー概況' -Columns @('項目', '件数') -Rows $rows
}

function Get-DemoRecentUserSection {
    [CmdletBinding()]
    param()
    $rows = @(
        [PSCustomObject]@{ '表示名' = '架空 太郎';   'UPN' = 'taro.kaku@contoso-demo.co.jp';    '作成日時' = (Get-Date).AddDays(-2);  '種別' = 'Member' }
        [PSCustomObject]@{ '表示名' = '架空 花子';   'UPN' = 'hanako.kaku@contoso-demo.co.jp';  '作成日時' = (Get-Date).AddDays(-5);  '種別' = 'Member' }
        [PSCustomObject]@{ '表示名' = 'デモ 次郎';   'UPN' = 'jiro.demo@contoso-demo.co.jp';    '作成日時' = (Get-Date).AddDays(-9);  '種別' = 'Member' }
        [PSCustomObject]@{ '表示名' = '外部 三郎';   'UPN' = 'saburo_partner.example.com#EXT#@contosodemo.onmicrosoft.com'; '作成日時' = (Get-Date).AddDays(-14); '種別' = 'Guest' }
        [PSCustomObject]@{ '表示名' = 'サンプル 四子'; 'UPN' = 'shiko.sample@contoso-demo.co.jp'; '作成日時' = (Get-Date).AddDays(-21); '種別' = 'Member' }
    )
    New-ReportSection -Title '3-2. 直近作成ユーザー(上位 10 件)' -Level 2 -Columns @('表示名', 'UPN', '作成日時', '種別') -Rows $rows
}

function Get-DemoGroupSection {
    [CmdletBinding()]
    param()
    $rows = @'
項目,件数
総グループ数,312
セキュリティグループ数,240
Microsoft 365 グループ数,72
動的メンバーシップ数,18
'@ | ConvertFrom-Csv

    New-ReportSection -Title '4. グループ概況' -Columns @('項目', '件数') -Rows $rows
}

function Get-DemoLicenseSection {
    [CmdletBinding()]
    param()
    $raw = @'
SKU 名(部品番号),購入数,割当済み
ENTERPRISEPACK,1300,1252
EMSPREMIUM,1300,1198
Microsoft_365_Copilot,300,271
POWER_BI_PRO,150,120
FLOW_FREE,10000,86
'@ | ConvertFrom-Csv

    # CSV 由来の値はすべて文字列のため、[int] キャストで数値化してから残数を計算する
    $rows = $raw | Select-Object 'SKU 名(部品番号)',
        @{ n = '購入数';   e = { [int]$_.'購入数' } },
        @{ n = '割当済み'; e = { [int]$_.'割当済み' } },
        @{ n = '残数';     e = { [int]$_.'購入数' - [int]$_.'割当済み' } }

    New-ReportSection -Title '5. ライセンス状況' -Columns @('SKU 名(部品番号)', '購入数', '割当済み', '残数') -Rows $rows `
        -Note 'SKU 名は内部名です(例: ENTERPRISEPACK = Office 365 E3)。'
}

function Get-DemoDirectoryRoleSection {
    [CmdletBinding()]
    param()
    $rows = @'
ロール名,メンバー数,主なメンバー(最大5名)
グローバル管理者,3,管理 一郎、管理 二郎、緊急アクセス用アカウント
グローバル閲覧者,2,監査 太郎、閲覧 花子
ユーザー管理者,4,人事 五郎、人事 六子、情シス 七海、情シス 八雲
ヘルプデスク管理者,6,サポート 九助、サポート 十羽 ほか
セキュリティ閲覧者,2,監査 太郎、セキュリティ 参郎
'@ | ConvertFrom-Csv

    New-ReportSection -Title '6. ディレクトリロールと割当メンバー' -Columns @('ロール名', 'メンバー数', '主なメンバー(最大5名)') -Rows $rows `
        -Note 'Entra ID の仕様により、一度でも有効化(アクティブ化)されたロールのみが返ります。特権ロールの棚卸しに活用できます。'
}

function Get-DemoApplicationSection {
    [CmdletBinding()]
    param()
    $rows = @'
項目,件数
アプリ登録数(自組織),45
サービスプリンシパル数,183
'@ | ConvertFrom-Csv

    New-ReportSection -Title '7. アプリケーション/サービスプリンシパル概況' -Columns @('項目', '件数') -Rows $rows `
        -Note 'サービスプリンシパルには Microsoft 製・サードパーティ製アプリの実体も含まれるため、アプリ登録数より大幅に多いのが普通です。'
}

function Get-DemoRecentApplicationSection {
    [CmdletBinding()]
    param()
    $rows = @(
        [PSCustomObject]@{ '表示名' = '経費精算連携アプリ';       'アプリ ID' = 'aaaaaaaa-1111-2222-3333-bbbbbbbbbbbb'; '作成日時' = (Get-Date).AddDays(-3) }
        [PSCustomObject]@{ '表示名' = '勤怠データ取込バッチ';     'アプリ ID' = 'cccccccc-4444-5555-6666-dddddddddddd'; '作成日時' = (Get-Date).AddDays(-17) }
        [PSCustomObject]@{ '表示名' = '社内ポータル SSO';         'アプリ ID' = 'eeeeeeee-7777-8888-9999-ffffffffffff'; '作成日時' = (Get-Date).AddDays(-40) }
    )
    New-ReportSection -Title '7-2. 直近作成アプリケーション(上位 10 件)' -Level 2 -Columns @('表示名', 'アプリ ID', '作成日時') -Rows $rows
}

function Get-DemoDeviceSection {
    [CmdletBinding()]
    param()
    $rows = @'
OS,台数
Windows,871
iOS,62
Android,34
macOS,14
'@ | ConvertFrom-Csv

    New-ReportSection -Title '8. デバイス概況' -Columns @('OS', '台数') -Rows $rows `
        -Note ('登録デバイス総数: 981 台。OS 別内訳は取得上限 {0} 件の範囲での集計です。' -f $MaxItems)
}

function Get-DemoConditionalAccessSection {
    [CmdletBinding()]
    param()
    $rows = @(
        [PSCustomObject]@{ 'ポリシー名' = '全ユーザーに MFA を要求';       '状態' = '有効';         '作成日時' = (Get-Date).AddYears(-2) }
        [PSCustomObject]@{ 'ポリシー名' = 'レガシー認証のブロック';        '状態' = '有効';         '作成日時' = (Get-Date).AddYears(-2).AddDays(3) }
        [PSCustomObject]@{ 'ポリシー名' = '管理者ロールへの MFA 強化';     '状態' = '有効';         '作成日時' = (Get-Date).AddMonths(-10) }
        [PSCustomObject]@{ 'ポリシー名' = '国外からのアクセス制御(検証中)'; '状態' = 'レポート専用'; '作成日時' = (Get-Date).AddMonths(-2) }
        [PSCustomObject]@{ 'ポリシー名' = '旧デバイス制限(廃止予定)';      '状態' = '無効';         '作成日時' = (Get-Date).AddYears(-3) }
    )
    New-ReportSection -Title '9. 条件付きアクセスポリシー' -Columns @('ポリシー名', '状態', '作成日時') -Rows $rows `
        -Note '「レポート専用」は適用せずログのみ記録するモードです。'
}

function Get-DemoNamedLocationSection {
    [CmdletBinding()]
    param()
    $rows = @(
        [PSCustomObject]@{ '名前' = '本社ネットワーク';     '種類' = 'IP ロケーション';     '信頼済み' = $true }
        [PSCustomObject]@{ '名前' = 'データセンター回線';   '種類' = 'IP ロケーション';     '信頼済み' = $true }
        [PSCustomObject]@{ '名前' = '国内(日本)';           '種類' = '国/地域ロケーション'; '信頼済み' = $null }
    )
    New-ReportSection -Title '10. ネームドロケーション' -Columns @('名前', '種類', '信頼済み') -Rows $rows `
        -Note '信頼済みは IP ロケーションのみ持つ属性です(国/地域は「-」)。'
}

function Get-DemoSecurityDefaultsSection {
    [CmdletBinding()]
    param()
    $rows = @(
        [PSCustomObject]@{ '項目' = 'セキュリティの既定値(Security Defaults)'; '状態' = $false }
    )
    New-ReportSection -Title '11. セキュリティの既定値' -Columns @('項目', '状態') -Rows $rows `
        -Note '条件付きアクセスを利用しているテナントでは通常「いいえ(無効)」です(両者は併用不可)。'
}

function Get-DemoAuditLogSection {
    [CmdletBinding()]
    param()
    $rows = @(
        [PSCustomObject]@{ '日時' = (Get-Date).AddHours(-1);  'アクティビティ' = 'Update user';                '実行者' = 'jinji.goro@contoso-demo.co.jp';  '結果' = '成功' }
        [PSCustomObject]@{ '日時' = (Get-Date).AddHours(-3);  'アクティビティ' = 'Add member to group';        '実行者' = 'joshisu.nanami@contoso-demo.co.jp'; '結果' = '成功' }
        [PSCustomObject]@{ '日時' = (Get-Date).AddHours(-6);  'アクティビティ' = 'Reset user password';        '実行者' = 'support.kyusuke@contoso-demo.co.jp'; '結果' = '成功' }
        [PSCustomObject]@{ '日時' = (Get-Date).AddHours(-20); 'アクティビティ' = 'Add user';                   '実行者' = 'jinji.goro@contoso-demo.co.jp';  '結果' = '成功' }
        [PSCustomObject]@{ '日時' = (Get-Date).AddDays(-1).AddHours(-4); 'アクティビティ' = 'Update conditional access policy'; '実行者' = 'kanri.ichiro@contoso-demo.co.jp'; '結果' = '成功' }
        [PSCustomObject]@{ '日時' = (Get-Date).AddDays(-2);   'アクティビティ' = 'Delete group';               '実行者' = 'Directory Cleanup Job(アプリ)';   '結果' = '失敗' }
    )
    New-ReportSection -Title ('12. ディレクトリ監査ログ(直近 {0} 件)' -f $MaxItems) -Columns @('日時', 'アクティビティ', '実行者', '結果') -Rows $rows
}

function Get-DemoSignInLogSection {
    [CmdletBinding()]
    param()
    $rows = @(
        [PSCustomObject]@{ '日時' = (Get-Date).AddMinutes(-25); 'ユーザー' = 'taro.kaku@contoso-demo.co.jp';   'アプリ' = 'Microsoft Teams';        '結果' = '成功' }
        [PSCustomObject]@{ '日時' = (Get-Date).AddMinutes(-42); 'ユーザー' = 'hanako.kaku@contoso-demo.co.jp'; 'アプリ' = 'Office 365 Exchange Online'; '結果' = '成功' }
        [PSCustomObject]@{ '日時' = (Get-Date).AddHours(-2);    'ユーザー' = 'jiro.demo@contoso-demo.co.jp';   'アプリ' = 'Microsoft 365 Copilot';  '結果' = '成功' }
        [PSCustomObject]@{ '日時' = (Get-Date).AddHours(-3);    'ユーザー' = 'shiko.sample@contoso-demo.co.jp'; 'アプリ' = 'Azure Portal';          '結果' = '失敗(50126)' }
        [PSCustomObject]@{ '日時' = (Get-Date).AddHours(-5);    'ユーザー' = 'kanri.ichiro@contoso-demo.co.jp'; 'アプリ' = 'Microsoft Entra 管理センター'; '結果' = '成功' }
        [PSCustomObject]@{ '日時' = (Get-Date).AddHours(-8);    'ユーザー' = 'taro.kaku@contoso-demo.co.jp';   'アプリ' = 'SharePoint Online';      '結果' = '成功' }
    )
    New-ReportSection -Title ('13. サインインログ(直近 {0} 件)' -f $MaxItems) -Columns @('日時', 'ユーザー', 'アプリ', '結果') -Rows $rows `
        -Note '結果列の括弧内はエラーコードです(例: 50126 = ユーザー名またはパスワードが無効)。'
}
#endregion 収集エンジン: 収集関数(デモモード: サンプルデータ)

#region 収集エンジン: テキストレポート出力 ==========================================

function Export-TextReport {
    <#
    .SYNOPSIS
        全セクションを桁揃え済みテキストにまとめ、UTF-8(BOM付き)で保存する。
    .NOTES
        PS 5.1 の Out-File は既定が UTF-16、7 は BOM無しUTF-8 と既定が異なるため、
        UTF8Encoding($true) + [System.IO.File]::WriteAllLines で両バージョン共通の
        「BOM付きUTF-8」で保存する(5.1 には -Encoding utf8BOM の指定自体が存在しない)。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][object[]]$Sections,
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$TenantName,
        [Parameter(Mandatory = $true)][datetime]$GeneratedAt,
        [Parameter(Mandatory = $true)][string]$ModeLabel,
        [Parameter(Mandatory = $true)][int]$ItemLimit
    )

    $lines = New-Object 'System.Collections.Generic.List[string]'
    $wide   = '=' * 78
    $narrow = '-' * 78

    $header = @"
$wide
 Entra ID 情報収集レポート (Global Reader)
$narrow
 実行日時   : $($GeneratedAt.ToString('yyyy-MM-dd HH:mm:ss'))
 テナント   : $TenantName
 実行モード : $ModeLabel
 取得上限   : $ItemLimit 件 (一覧系セクション)
$wide
"@
    $lines.AddRange([string[]]($header -split "`r?`n"))

    foreach ($section in $Sections) {
        $lines.Add('')
        $lines.Add($narrow)
        $lines.Add(' ■ ' + $section.Title)
        $lines.Add($narrow)
        $lines.Add(' 状態: ' + $section.Status)
        if (-not [string]::IsNullOrEmpty($section.Note)) {
            $lines.Add(' 補足: ' + $section.Note)
        }
        $lines.Add('')
        $tableLines = ConvertTo-TextTableLines -Columns $section.Columns -Rows $section.Rows
        foreach ($tableLine in $tableLines) {
            $lines.Add(' ' + $tableLine)
        }
    }

    # 末尾サマリー
    $okCount = @($Sections | Where-Object { $_.Status -eq '取得成功' }).Count
    $ngCount = $Sections.Count - $okCount
    $lines.Add('')
    $lines.Add($wide)
    $lines.Add((' 収集結果: 成功 {0} セクション / 取得不可 {1} セクション' -f $okCount, $ngCount))
    $lines.Add($wide)

    # BOM付きUTF-8 で書き出す(UTF8Encoding の引数 $true が「BOMを付ける」の意味)
    $utf8WithBom = New-Object System.Text.UTF8Encoding($true)
    [System.IO.File]::WriteAllLines($Path, $lines, $utf8WithBom)

    Write-Verbose ('テキストレポートを書き出しました: {0} ({1} 行)' -f $Path, $lines.Count)
}
#endregion 収集エンジン: テキストレポート出力

#region 収集エンジン: Word レポート出力(COM) ======================================

function Set-WordStyle {
    <#
    .SYNOPSIS
        選択範囲に組み込みスタイルを適用する(言語非依存の数値指定)。
    .NOTES
        Styles.Item() に WdBuiltinStyle の数値(負の値)を渡すと、Word の表示言語に
        関係なく組み込みスタイルを取得できる(「見出し 1」「Heading 1」の名前差を回避)。
    #>
    [CmdletBinding()]
    param($Document, $Selection, [int]$StyleId)

    $Selection.Style = $Document.Styles.Item($StyleId)
}

function Export-WordReport {
    <#
    .SYNOPSIS
        全セクションを Word 文書(表紙+見出し+表)へ整形し .docx 保存する。
        Word 未インストール時は記録を残して $false を返す(テキストのみで完了)。
    .NOTES
        COM は .NET のガベージコレクションだけではプロセスが解放されないことがあるため、
        finally で Close → Quit → ReleaseComObject → GC まで必ず行い、WINWORD.EXE を残さない。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][object[]]$Sections,
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$TenantName,
        [Parameter(Mandatory = $true)][datetime]$GeneratedAt,
        [Parameter(Mandatory = $true)][string]$ModeLabel
    )

    $word = $null
    $doc  = $null
    $sel  = $null

    try {
        # Word 本体の起動を試みる。未インストールならここで例外 → 記録して中断。
        try {
            $word = New-Object -ComObject Word.Application
        }
        catch {
            Write-EngineLog 'Microsoft Word が見つからないため、Word レポートの作成をスキップします(テキストレポートのみ作成されます)'
            return $false
        }

        $word.Visible       = $false   # 画面に Word を表示しない(バックグラウンド生成)
        $word.DisplayAlerts = 0        # wdAlertsNone: 確認ダイアログで止まらないようにする

        $doc = $word.Documents.Add()
        $sel = $word.Selection

        # ---- 表紙 ----
        Set-WordStyle -Document $doc -Selection $sel -StyleId $script:WdStyleTitle
        $sel.TypeText('Entra ID 情報収集レポート')
        $sel.TypeParagraph()

        Set-WordStyle -Document $doc -Selection $sel -StyleId $script:WdStyleNormal
        $sel.TypeParagraph()
        $sel.TypeText(('実行日時: {0:yyyy-MM-dd HH:mm:ss}' -f $GeneratedAt)); $sel.TypeParagraph()
        $sel.TypeText(('テナント: {0}' -f $TenantName));                      $sel.TypeParagraph()
        $sel.TypeText(('実行モード: {0}' -f $ModeLabel));                     $sel.TypeParagraph()
        $sel.TypeText('対象ロール: グローバル閲覧者(Global Reader)相当の読み取り情報'); $sel.TypeParagraph()
        $sel.InsertBreak($script:WdPageBreak)   # 表紙の後で改ページ

        # ---- 各セクション ----
        foreach ($section in $Sections) {
            # サブセクション(3-2 等)は見出し 2、それ以外は見出し 1
            $styleId = $script:WdStyleHeading1
            if ($section.Level -eq 2) { $styleId = $script:WdStyleHeading2 }

            Set-WordStyle -Document $doc -Selection $sel -StyleId $styleId
            $sel.TypeText($section.Title)
            $sel.TypeParagraph()

            Set-WordStyle -Document $doc -Selection $sel -StyleId $script:WdStyleNormal
            $sel.TypeText(('状態: {0}' -f $section.Status))
            $sel.TypeParagraph()
            if (-not [string]::IsNullOrEmpty($section.Note)) {
                $sel.TypeText(('補足: {0}' -f $section.Note))
                $sel.TypeParagraph()
            }

            if ($section.Rows.Count -eq 0) {
                $sel.TypeText('(データなし)')
                $sel.TypeParagraph()
                continue
            }

            # COM の表操作は1セルずつで遅いため、Word 側は上位 N 行に制限する
            # (全量はテキストレポート側で確認する)
            $rowsForWord = @($section.Rows | Select-Object -First $script:WordTableMaxRows)
            if ($section.Rows.Count -gt $rowsForWord.Count) {
                $sel.TypeText(('※ 表は上位 {0} 行のみ掲載(全 {1} 行はテキストレポート参照)' -f $rowsForWord.Count, $section.Rows.Count))
                $sel.TypeParagraph()
            }

            $rowCount = $rowsForWord.Count + 1   # +1 はヘッダー行
            $colCount = $section.Columns.Count
            $table = $doc.Tables.Add($sel.Range, $rowCount, $colCount)
            $table.Borders.InsideLineStyle  = 1   # wdLineStyleSingle
            $table.Borders.OutsideLineStyle = 1
            $table.Range.Font.Size = 9

            # ヘッダー行(濃紺背景+白文字。Word の色は R+G*256+B*65536 の1数値)
            for ($c = 1; $c -le $colCount; $c++) {
                $cell = $table.Cell(1, $c)
                $cell.Range.Text = $section.Columns[$c - 1]
                $cell.Range.Font.Bold  = $true
                $cell.Range.Font.Color = $script:WdColorWhite
                $cell.Shading.BackgroundPatternColor = $script:WdColorHeader
            }

            # データ行(Cell の行番号は1始まり、ヘッダーの次=2行目から)
            for ($r = 0; $r -lt $rowsForWord.Count; $r++) {
                for ($c = 1; $c -le $colCount; $c++) {
                    $columnName = $section.Columns[$c - 1]
                    $table.Cell($r + 2, $c).Range.Text = Format-CellValue -Value $rowsForWord[$r].$columnName
                }
            }

            $null = $table.AutoFitBehavior(1)   # wdAutoFitContent: 内容に合わせて列幅調整

            # 表の中にカーソルが残るため、文書末尾へ移動してから次のセクションへ
            [void]$sel.EndKey($script:WdStory)
            $sel.TypeParagraph()
        }

        # SaveAs2 の第2引数はファイル形式。16 = wdFormatDocumentDefault(.docx)
        $doc.SaveAs2($Path, $script:WdFormatDocx)
        Write-Verbose ('Word レポートを書き出しました: {0}' -f $Path)
        return $true
    }
    catch {
        Write-EngineLog ('Word レポート作成中にエラーが発生しました: {0}' -f (Get-ShortErrorMessage $_))
        return $false
    }
    finally {
        # COM の後始末は finally で必ず実行する(途中で例外が起きても解放漏れを防ぐ)。
        # Close(0) の 0 は wdDoNotSaveChanges(保存済みのため変更破棄で閉じてよい)。
        if ($null -ne $sel) {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($sel)
            $sel = $null
        }
        if ($null -ne $doc) {
            try { $doc.Close(0) } catch { Write-Verbose '文書クローズ時の例外は無視します。' }
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc)
            $doc = $null
        }
        if ($null -ne $word) {
            try { $word.Quit() } catch { Write-Verbose 'Word 終了時の例外は無視します。' }
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
            $word = $null
        }
        # RCW(COMラッパー)の残骸を確実に回収して WINWORD.EXE を解放する
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        [GC]::Collect()
    }
}
#endregion 収集エンジン: Word レポート出力(COM)

#region 収集エンジン: 実行制御 ======================================================

function Invoke-EntraReportEngine {
    <#
    .SYNOPSIS
        Entra ID の13カテゴリを収集し、テキスト+Wordレポートを出力する。
    .OUTPUTS
        [bool] テキストレポートの作成まで完了した場合は $true(Word はスキップ可)。
    #>
    [CmdletBinding()]
    param(
        [string]$OutputFolder = '',
        [ValidateRange(1, 999)]
        [int]$MaxItems = 200,
        [switch]$DemoMode,
        [switch]$InstallModules
    )

    $script:GraphConnected    = $false
    $script:TenantDisplayName = '(不明)'

    try {
        Write-EngineLog 'Entra ID 情報収集を開始します'

        # ---- 出力先フォルダーの確定 ----
        if ([string]::IsNullOrWhiteSpace($OutputFolder)) {
            $OutputFolder = $script:ToolRoot
        }
        if (-not (Test-Path -LiteralPath $OutputFolder)) {
            $null = New-Item -ItemType Directory -Path $OutputFolder -Force
            Write-Verbose ('出力フォルダーを作成しました: {0}' -f $OutputFolder)
        }
        # .NET のファイルAPIと Word COM は PowerShell のカレントロケーションと独立に
        # 相対パスを解決するため、必ず絶対パスへ変換してから使う。
        $OutputFolder = (Resolve-Path -LiteralPath $OutputFolder).Path

        # ---- モード判定と準備 ----
        $modeLabel = 'デモモード(サンプルデータ)'
        if ($DemoMode) {
            Write-EngineLog 'デモモード: Microsoft Graph には接続せず、サンプルデータで実行します'
        }
        else {
            $modeLabel = '本番モード(Microsoft Graph 接続)'

            # ---- 必要モジュールの確認 ----
            Write-EngineLog '必要モジュールを確認しています...'
            $missing = @(Get-MissingModules -ModuleNames $script:RequiredModules)

            if ($missing.Count -gt 0) {
                if ($InstallModules) {
                    Install-RequiredModules -ModuleNames $missing
                }
                else {
                    Write-EngineLog ('必要なモジュールが {0} 個不足しています。次のコマンドで導入してから再実行してください:' -f $missing.Count)
                    foreach ($name in $missing) {
                        Write-EngineLog ('  Install-Module -Name {0} -Scope CurrentUser' -f $name)
                    }
                    Write-EngineLog 'または「不足モジュールを自動導入する」(-InstallModules)を指定して再実行してください'
                    Write-EngineLog '接続せずに動作を試す場合は「デモモード」(-DemoMode)を利用してください'
                    return $false
                }
            }

            # ---- Microsoft Graph へ接続 ----
            Connect-GraphService -Scopes $script:GraphScopes
        }

        # ---- 収集関数の一覧を組み立てる ----
        # スクリプトブロックをデータとして持ち、& 演算子で実行する(進捗表示と
        # 本番/デモの切り替えを1つのループへ集約する)。
        if ($DemoMode) {
            $collectors = @(
                @{ Name = '組織情報';                     Action = { Get-DemoOrganizationSection } }
                @{ Name = 'ドメイン一覧';                 Action = { Get-DemoDomainSection } }
                @{ Name = 'ユーザー概況';                 Action = { Get-DemoUserSection } }
                @{ Name = '直近作成ユーザー';             Action = { Get-DemoRecentUserSection } }
                @{ Name = 'グループ概況';                 Action = { Get-DemoGroupSection } }
                @{ Name = 'ライセンス状況';               Action = { Get-DemoLicenseSection } }
                @{ Name = 'ディレクトリロール';           Action = { Get-DemoDirectoryRoleSection } }
                @{ Name = 'アプリ/サービスプリンシパル';  Action = { Get-DemoApplicationSection } }
                @{ Name = '直近作成アプリ';               Action = { Get-DemoRecentApplicationSection } }
                @{ Name = 'デバイス概況';                 Action = { Get-DemoDeviceSection } }
                @{ Name = '条件付きアクセス';             Action = { Get-DemoConditionalAccessSection } }
                @{ Name = 'ネームドロケーション';         Action = { Get-DemoNamedLocationSection } }
                @{ Name = 'セキュリティの既定値';         Action = { Get-DemoSecurityDefaultsSection } }
                @{ Name = 'ディレクトリ監査ログ';         Action = { Get-DemoAuditLogSection } }
                @{ Name = 'サインインログ';               Action = { Get-DemoSignInLogSection } }
            )
        }
        else {
            $collectors = @(
                @{ Name = '組織情報';                     Action = { Get-OrganizationSection } }
                @{ Name = 'ドメイン一覧';                 Action = { Get-DomainSection } }
                @{ Name = 'ユーザー概況';                 Action = { Get-UserSection } }
                @{ Name = '直近作成ユーザー';             Action = { Get-RecentUserSection } }
                @{ Name = 'グループ概況';                 Action = { Get-GroupSection } }
                @{ Name = 'ライセンス状況';               Action = { Get-LicenseSection } }
                @{ Name = 'ディレクトリロール';           Action = { Get-DirectoryRoleSection } }
                @{ Name = 'アプリ/サービスプリンシパル';  Action = { Get-ApplicationSection } }
                @{ Name = '直近作成アプリ';               Action = { Get-RecentApplicationSection } }
                @{ Name = 'デバイス概況';                 Action = { Get-DeviceSection } }
                @{ Name = '条件付きアクセス';             Action = { Get-ConditionalAccessSection } }
                @{ Name = 'ネームドロケーション';         Action = { Get-NamedLocationSection } }
                @{ Name = 'セキュリティの既定値';         Action = { Get-SecurityDefaultsSection } }
                @{ Name = 'ディレクトリ監査ログ';         Action = { Get-AuditLogSection } }
                @{ Name = 'サインインログ';               Action = { Get-SignInLogSection } }
            )
        }

        # ---- 収集の実行 ----
        Write-EngineLog ('情報収集を開始します(全 {0} セクション)' -f $collectors.Count)

        $sections = @()
        $index = 0
        foreach ($collector in $collectors) {
            $index++
            Write-EngineLog ('[{0,2}/{1}] {2}' -f $index, $collectors.Count, $collector.Name)
            $sections += & $collector.Action
        }

        $okCount = @($sections | Where-Object { $_.Status -eq '取得成功' }).Count
        $ngCount = $sections.Count - $okCount
        Write-EngineLog ('収集完了: 成功 {0} / 取得不可 {1}' -f $okCount, $ngCount)

        # ---- レポート出力 ----
        $generatedAt = Get-Date
        $timestamp   = $generatedAt.ToString('yyyyMMdd_HHmmss')
        $txtPath  = Join-Path -Path $OutputFolder -ChildPath ('Entra情報レポート_{0}.txt' -f $timestamp)
        $docxPath = Join-Path -Path $OutputFolder -ChildPath ('Entra情報レポート_{0}.docx' -f $timestamp)

        Write-EngineLog 'テキストレポートを作成しています...'
        $exportParams = @{
            Sections    = $sections
            TenantName  = $script:TenantDisplayName
            GeneratedAt = $generatedAt
            ModeLabel   = $modeLabel
        }
        Export-TextReport @exportParams -Path $txtPath -ItemLimit $MaxItems
        Write-EngineLog ('作成: {0}' -f $txtPath)

        Write-EngineLog 'Word レポートを作成しています(Word 未導入の場合はスキップされます)...'
        $wordCreated = Export-WordReport @exportParams -Path $docxPath
        if ($wordCreated) {
            Write-EngineLog ('作成: {0}' -f $docxPath)
        }

        Write-EngineLog 'Entra ID 情報収集が完了しました'
        return $true
    }
    catch {
        Write-EngineLog ('エラー: 実行を継続できませんでした: {0}' -f (Get-ShortErrorMessage $_))
        return $false
    }
    finally {
        # 接続の後始末(途中でエラー終了しても接続を残さない)
        if ($script:GraphConnected) {
            try {
                $null = Disconnect-MgGraph
                Write-EngineLog 'Microsoft Graph から切断しました'
            }
            catch {
                Write-Verbose '切断時の例外は無視します。'
            }
        }
    }
}
#endregion 収集エンジン: 実行制御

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

    # 同時実行は1件のみのため、実行中は実行ボタンを無効化する
    $script:BtnRun.Enabled = -not $Running

    if ($Running) {
        $script:Pb.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
        $script:Pb.MarqueeAnimationSpeed = 30
    }
    else {
        $script:Pb.MarqueeAnimationSpeed = 0
        $script:Pb.Style = [System.Windows.Forms.ProgressBarStyle]::Blocks
        $script:Pb.Value = 0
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
            '出力先フォルダを指定してください。', 'Entra ID情報収集ツール',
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
            'Entra ID情報収集ツール',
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
        GUIスレッドで収集を実行するとウィンドウが応答なしになるため、自プロセスと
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
    Set-UiStatus '実行中(Entra ID情報収集)'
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
    $form.Text            = 'Entra ID情報収集ツール'
    $form.Size            = New-Object System.Drawing.Size(780, 570)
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
    $lblAppName.Text      = 'Entra ID情報収集ツール'
    $lblAppName.ForeColor = [System.Drawing.Color]::White
    $lblAppName.Font      = New-Object System.Drawing.Font('Yu Gothic UI', 13, [System.Drawing.FontStyle]::Bold)
    $lblAppName.AutoSize  = $true
    $lblAppName.Location  = New-Object System.Drawing.Point(16, 8)
    $headerPanel.Controls.Add($lblAppName)

    $lblAppDesc = New-Object System.Windows.Forms.Label
    $lblAppDesc.Text      = 'グローバル閲覧者(Global Reader)以上のロールで実行してください'
    $lblAppDesc.ForeColor = [System.Drawing.Color]::White
    $lblAppDesc.AutoSize  = $true
    $lblAppDesc.Location  = New-Object System.Drawing.Point(18, 36)
    $headerPanel.Controls.Add($lblAppDesc)

    # ---- ステータスバー ----
    $statusStrip = New-Object System.Windows.Forms.StatusStrip
    $script:StatusLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
    $script:StatusLabel.Text = '状態: 待機中'
    [void]$statusStrip.Items.Add($script:StatusLabel)

    # ---- 説明ラベル ----
    $lblInfo = New-Object System.Windows.Forms.Label
    $lblInfo.Text     = 'Microsoft Graph に接続し、組織情報・ユーザー・ライセンス・条件付きアクセスなど13カテゴリを収集して、テキストとWordのレポートを出力します。'
    $lblInfo.Location = New-Object System.Drawing.Point(12, 70)
    $lblInfo.Size     = New-Object System.Drawing.Size(740, 38)
    $lblInfo.BackColor = [System.Drawing.Color]::Transparent

    # ---- 設定グループ ----
    $grpSettings = New-Object System.Windows.Forms.GroupBox
    $grpSettings.Text     = '設定'
    $grpSettings.Location = New-Object System.Drawing.Point(12, 112)
    $grpSettings.Size     = New-Object System.Drawing.Size(740, 116)

    $lblMax = New-Object System.Windows.Forms.Label
    $lblMax.Text     = '取得上限(件):'
    $lblMax.AutoSize = $true
    $lblMax.Location = New-Object System.Drawing.Point(14, 28)
    $grpSettings.Controls.Add($lblMax)

    $script:NumMax = New-Object System.Windows.Forms.NumericUpDown
    $script:NumMax.Location = New-Object System.Drawing.Point(180, 24)
    $script:NumMax.Size     = New-Object System.Drawing.Size(72, 23)
    $script:NumMax.Minimum  = 1
    $script:NumMax.Maximum  = 999
    $script:NumMax.Value    = 200
    $grpSettings.Controls.Add($script:NumMax)

    $lblFolder = New-Object System.Windows.Forms.Label
    $lblFolder.Text     = '出力先フォルダ:'
    $lblFolder.AutoSize = $true
    $lblFolder.Location = New-Object System.Drawing.Point(14, 60)
    $grpSettings.Controls.Add($lblFolder)

    $script:TxtFolder = New-Object System.Windows.Forms.TextBox
    $script:TxtFolder.Location = New-Object System.Drawing.Point(180, 56)
    $script:TxtFolder.Size     = New-Object System.Drawing.Size(452, 23)
    $script:TxtFolder.Text     = $script:ToolRoot
    $grpSettings.Controls.Add($script:TxtFolder)

    $btnBrowse = New-Object System.Windows.Forms.Button
    $btnBrowse.Text     = '参照...'
    $btnBrowse.Location = New-Object System.Drawing.Point(640, 54)
    $btnBrowse.Size     = New-Object System.Drawing.Size(88, 26)
    $btnBrowse.Add_Click({ Select-OutputFolder -TargetTextBox $script:TxtFolder })
    $grpSettings.Controls.Add($btnBrowse)

    $script:ChkDemo = New-Object System.Windows.Forms.CheckBox
    $script:ChkDemo.Text     = 'デモモード(接続せずサンプルデータで出力)'
    $script:ChkDemo.AutoSize = $true
    $script:ChkDemo.Location = New-Object System.Drawing.Point(16, 86)
    $grpSettings.Controls.Add($script:ChkDemo)

    $script:ChkInstall = New-Object System.Windows.Forms.CheckBox
    $script:ChkInstall.Text     = '不足モジュールを自動導入する'
    $script:ChkInstall.AutoSize = $true
    $script:ChkInstall.Location = New-Object System.Drawing.Point(380, 86)
    $grpSettings.Controls.Add($script:ChkInstall)

    # ---- 実行ボタン・プログレスバー ----
    $script:BtnRun = New-Object System.Windows.Forms.Button
    $script:BtnRun.Text     = '収集を実行'
    $script:BtnRun.Location = New-Object System.Drawing.Point(12, 238)
    $script:BtnRun.Size     = New-Object System.Drawing.Size(140, 30)

    $script:Pb = New-Object System.Windows.Forms.ProgressBar
    $script:Pb.Location = New-Object System.Drawing.Point(160, 241)
    $script:Pb.Size     = New-Object System.Drawing.Size(592, 24)

    # ---- 進捗ログ ----
    $lblLog = New-Object System.Windows.Forms.Label
    $lblLog.Text     = '進捗ログ:'
    $lblLog.AutoSize = $true
    $lblLog.Location = New-Object System.Drawing.Point(12, 278)

    $script:TxtLog = New-Object System.Windows.Forms.TextBox
    $script:TxtLog.Location   = New-Object System.Drawing.Point(12, 298)
    $script:TxtLog.Size       = New-Object System.Drawing.Size(740, 158)
    $script:TxtLog.Multiline  = $true
    $script:TxtLog.ReadOnly   = $true
    $script:TxtLog.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
    $script:TxtLog.Font       = New-Object System.Drawing.Font('Consolas', 9)

    # ---- 完了後ボタン ----
    $script:BtnOpenFolder = New-Object System.Windows.Forms.Button
    $script:BtnOpenFolder.Text     = '出力フォルダを開く'
    $script:BtnOpenFolder.Location = New-Object System.Drawing.Point(12, 466)
    $script:BtnOpenFolder.Size     = New-Object System.Drawing.Size(150, 30)
    $script:BtnOpenFolder.Enabled  = $false

    $form.Controls.Add($lblInfo)
    $form.Controls.Add($grpSettings)
    $form.Controls.Add($script:BtnRun)
    $form.Controls.Add($script:Pb)
    $form.Controls.Add($lblLog)
    $form.Controls.Add($script:TxtLog)
    $form.Controls.Add($script:BtnOpenFolder)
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
                $script:BtnOpenFolder.Enabled = $true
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

        # 実接続時のみ、サインイン画面が開く旨を事前に案内する(デモモード時は不要)
        if (-not $script:ChkDemo.Checked) {
            [void][System.Windows.Forms.MessageBox]::Show(
                ('Microsoft Graph への接続を開始します。' + [Environment]::NewLine +
                 '初回はブラウザーにサインイン画面と、アクセス許可への同意画面が表示されます。' + [Environment]::NewLine +
                 'サインインを完了すると収集が始まります。'),
                'Entra ID情報収集ツール',
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information)
        }

        $script:EntraOutputFolder = $folder
        $script:BtnOpenFolder.Enabled = $false

        $logPath = Join-Path -Path $env:TEMP -ChildPath ('EntraReportTool_{0}.log' -f (Get-Date -Format 'yyyyMMddHHmmssfff'))
        $engineArgs = ('-RunEntraReport -OutputFolder "{0}" -MaxItems {1}' -f `
            (ConvertTo-SafeArgumentPath -Path $folder),
            [int]$script:NumMax.Value)
        if ($script:ChkDemo.Checked)    { $engineArgs = $engineArgs + ' -DemoMode' }
        if ($script:ChkInstall.Checked) { $engineArgs = $engineArgs + ' -InstallModules' }

        Start-EngineProcess -EngineArgs $engineArgs -LogPath $logPath
    })

    # ---- 完了後ボタン ----
    $script:BtnOpenFolder.Add_Click({
        if (-not [string]::IsNullOrEmpty($script:EntraOutputFolder) -and (Test-Path -LiteralPath $script:EntraOutputFolder)) {
            Start-Process -FilePath $script:EntraOutputFolder
        }
        else {
            [void][System.Windows.Forms.MessageBox]::Show(
                '出力フォルダが見つかりません。', 'Entra ID情報収集ツール',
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
                'Entra ID情報収集ツール',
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
$script:EngineProcess     = $null
$script:CurrentLogFile    = ''
$script:LogReadPosition   = 0
$script:EntraOutputFolder = ''

switch ($PSCmdlet.ParameterSetName) {
    'Engine' {
        # エンジンモード(GUIなし)。終了コードで成否を返す(GUI側が判定に使用)。
        $engineOk = Invoke-EntraReportEngine -OutputFolder $OutputFolder -MaxItems $MaxItems -DemoMode:$DemoMode -InstallModules:$InstallModules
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
