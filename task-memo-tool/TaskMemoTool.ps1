#Requires -Version 5.1

<#
.SYNOPSIS
    GUI画面でタスクメモを登録し、一覧CSV(UTF-8 BOM付き)を出力するツール。

.DESCRIPTION
    Windows Forms によるGUI画面でタスク(タスク名・開始/終了時刻・優先度・分類・メモ)を
    一覧に登録し、Excelでダブルクリックすればそのまま読めるタスクメモCSVを出力します。

    画面(表示・イベント)とロジック(検証・CSV生成)を分離した構成のため、
    -SelfTest スイッチによりGUIを表示せずにCSV出力経路の動作確認ができます。

.PARAMETER SelfTest
    動作確認用(GUIを表示せずサンプルデータでCSV出力経路を確認)。
    組み込みのサンプルタスク3件でCSVを生成し、BOM・行構造・内容の往復一致を検証します。
    出力ファイル名は sample-taskmemo.csv 固定です。

.PARAMETER OutputFolder
    CSVの出力先フォルダー。既定は本スクリプトの配置フォルダー。
    GUIモードでは保存ダイアログの初期フォルダーとして使用します。

.PARAMETER IncludeGaps
    タスクとタスクの間に空き時間がある場合、「(空き時間)」という行をCSVに挿入します。

.EXAMPLE
    .\TaskMemoTool.ps1

    GUIを表示してタスクメモを登録し、CSVを出力します(通常の使い方)。

.EXAMPLE
    .\TaskMemoTool.ps1 -SelfTest -Verbose

    GUIを表示せず、サンプルタスク3件で sample-taskmemo.csv を生成して検証結果を表示します。

.EXAMPLE
    .\TaskMemoTool.ps1 -IncludeGaps -OutputFolder 'C:\Work'

    空き時間の行つきで出力し、保存ダイアログの初期フォルダーを C:\Work にします。

.NOTES
    対応バージョン : Windows PowerShell 5.1 / PowerShell 7
    ファイル保存   : 本ファイルは UTF-8 (BOM付き) で保存すること
                     (BOM無しの場合、Windows PowerShell 5.1 が日本語文字列を
                      誤ったエンコーディングで解釈するため)
#>

[CmdletBinding()]
param(
    [switch]$SelfTest,

    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Container })]
    [string]$OutputFolder = $PSScriptRoot,

    [switch]$IncludeGaps
)

#region クラス定義 (TaskItem)

# タスク1件分のデータと、それに対する検証・計算を保持するクラス。
class TaskItem {
    [string]   $TaskName    # タスク名(必須)
    [datetime] $StartTime   # 開始時刻(当日の日付 + HH:mm)
    [datetime] $EndTime     # 終了時刻(当日の日付 + HH:mm)
    [string]   $Priority    # 優先度: 高/中/低
    [string]   $Category    # 分類: 会議/作業/資料作成/確認/その他 など
    [string]   $Memo        # メモ(自由記入)

    # 所要時間(分)を返す
    [int] GetDurationMinutes() {
        return [int](($this.EndTime - $this.StartTime).TotalMinutes)
    }

    # 入力検証。問題があればエラーメッセージの配列を返す(空配列=正常)。
    # GUI・SelfTest のどちらの経路からも同一の検証を通すため、クラス側に実装している。
    [string[]] Validate() {
        $result = @()
        if ([string]::IsNullOrWhiteSpace($this.TaskName)) {
            $result += 'タスク名を入力してください。'
        }
        if ($this.EndTime -le $this.StartTime) {
            $result += '終了時刻は開始時刻より後にしてください。'
        }
        return $result
    }

    # 別のタスクと時間帯が重複しているか(端がぴったり接している場合は重複とみなさない)
    [bool] OverlapsWith([TaskItem]$Other) {
        return (($this.StartTime -lt $Other.EndTime) -and ($Other.StartTime -lt $this.EndTime))
    }

    # メッセージ表示用の1行表現
    [string] ToString() {
        return ('{0:HH:mm}-{1:HH:mm} {2}' -f $this.StartTime, $this.EndTime, $this.TaskName)
    }
}

#endregion クラス定義 (TaskItem)

#region ロジック関数 (検証・CSV生成) ※GUIから独立

# ------------------------------------------------------------------
# 「HH:mm」形式の文字列を、当日の日付を持つ [datetime] に変換する
# ------------------------------------------------------------------
# 実行環境の地域設定に影響されないよう InvariantCulture で解析する。
function ConvertTo-TodayTime {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [ValidatePattern('^\d{2}:\d{2}$')]
        [string]$TimeText
    )
    return [datetime]::ParseExact($TimeText, 'HH:mm', [System.Globalization.CultureInfo]::InvariantCulture)
}

# ------------------------------------------------------------------
# 入力値から TaskItem オブジェクトを組み立てるファクトリ関数
# ------------------------------------------------------------------
function New-TaskItem {
    [CmdletBinding()]
    param(
        [AllowEmptyString()]
        [string]$TaskName = '',

        [Parameter(Mandatory = $true)]
        [ValidatePattern('^\d{2}:\d{2}$')]
        [string]$StartText,

        [Parameter(Mandatory = $true)]
        [ValidatePattern('^\d{2}:\d{2}$')]
        [string]$EndText,

        [string]$Priority = '中',
        [string]$Category = '',
        [string]$Memo = ''
    )

    # 優先度は 高/中/低 の3値に正規化する(想定外の値は「中」に寄せて警告のみ出す)
    $normalizedPriority = switch ($Priority) {
        '高' { '高'; break }
        '中' { '中'; break }
        '低' { '低'; break }
        default {
            Write-Warning ("優先度 '{0}' は想定外のため '中' として扱います。" -f $Priority)
            '中'
        }
    }

    # 分類が未入力なら「その他」に寄せる(空文字のままCSVに出さない)
    if ([string]::IsNullOrWhiteSpace($Category)) {
        $Category = 'その他'
    }

    $item = [TaskItem]::new()
    $item.TaskName  = $TaskName.Trim()
    $item.StartTime = ConvertTo-TodayTime -TimeText $StartText
    $item.EndTime   = ConvertTo-TodayTime -TimeText $EndText
    $item.Priority  = $normalizedPriority
    $item.Category  = $Category.Trim()
    $item.Memo      = $Memo
    return $item
}

# ------------------------------------------------------------------
# CSVの1フィールドを RFC 4180 準拠でエスケープする
# ------------------------------------------------------------------
# RFC 4180: 値にカンマ・ダブルクォート・改行を含む場合のみ全体を "..." で囲み、
# 値中のダブルクォートは "" と2つ重ねる。必要なフィールドだけを囲むため自作している
# (Export-Csv は全フィールドを無条件に "..." で囲む)。
function ConvertTo-CsvField {
    [CmdletBinding()]
    param(
        [string]$Value = ''   # 数値が渡されても [string] 型指定により文字列化される
    )
    if ($Value -match '[",\r\n]') {
        return '"' + ($Value -replace '"', '""') + '"'
    }
    return $Value
}

# ------------------------------------------------------------------
# フィールドの配列をエスケープ済みCSV1行(カンマ区切り文字列)にする
# ------------------------------------------------------------------
function ConvertTo-CsvLine {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object[]]$Fields
    )
    $escaped = foreach ($field in $Fields) {
        ConvertTo-CsvField -Value $field
    }
    return ($escaped -join ',')
}

# ------------------------------------------------------------------
# タスク一覧からタスクメモCSVの全行(文字列配列)を組み立てる
# ------------------------------------------------------------------
# 行の組み立てとファイル書き出しを分離してあり、本関数はファイルに書かずに内容だけを検証できる。
function New-TaskMemoCsvContent {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [TaskItem[]]$Tasks,

        [datetime]$Date = (Get-Date),

        [switch]$IncludeGaps,

        # この分数以上の空きだけを「(空き時間)」行として挿入するしきい値
        [ValidateRange(1, 1440)]
        [int]$MinimumGapMinutes = 1
    )

    # 曜日表示(ddd)が実行環境の言語設定で Sun / 日 と揺れないよう、ja-JP カルチャーを明示する
    $jaCulture = [System.Globalization.CultureInfo]::GetCultureInfo('ja-JP')

    $lines = New-Object System.Collections.Generic.List[string]

    # --- 1行目: タイトル行 / 2行目: 空行 / 3行目: ヘッダー行 ---
    $lines.Add((ConvertTo-CsvLine -Fields @('本日のタスクメモ', $Date.ToString('yyyy/MM/dd(ddd)', $jaCulture))))
    $lines.Add('')
    $lines.Add((ConvertTo-CsvLine -Fields @('No', '開始', '終了', '所要(分)', 'タスク名', '優先度', '分類', 'メモ')))

    # --- タスクを開始時刻順に並べ替えて明細行を作る ---
    $sorted = @($Tasks | Sort-Object -Property StartTime)

    $no = 0
    $prevEnd = $null          # 直前タスクの終了時刻(空き時間の計算に使う)
    $totalMinutes = 0

    foreach ($task in $sorted) {
        # -IncludeGaps 指定時: 直前タスクとの間に空きがあれば「(空き時間)」行を挿入
        if ($IncludeGaps -and ($null -ne $prevEnd) -and ($task.StartTime -gt $prevEnd)) {
            $gapMinutes = [int](($task.StartTime - $prevEnd).TotalMinutes)
            if ($gapMinutes -ge $MinimumGapMinutes) {
                $lines.Add((ConvertTo-CsvLine -Fields @(
                    '',
                    $prevEnd.ToString('HH:mm'),
                    $task.StartTime.ToString('HH:mm'),
                    $gapMinutes,
                    '(空き時間)',
                    '', '', ''
                )))
            }
        }

        $no++
        $duration = $task.GetDurationMinutes()
        $totalMinutes += $duration

        $lines.Add((ConvertTo-CsvLine -Fields @(
            $no,
            $task.StartTime.ToString('HH:mm'),
            $task.EndTime.ToString('HH:mm'),
            $duration,
            $task.TaskName,
            $task.Priority,
            $task.Category,
            $task.Memo
        )))

        # 直前終了時刻はより遅い方を採用する(時間帯が重複する登録があっても空き時間計算が破綻しないように)
        if (($null -eq $prevEnd) -or ($task.EndTime -gt $prevEnd)) {
            $prevEnd = $task.EndTime
        }
    }

    # --- 空行 + 集計行(ヘッダーと同じ8列構成: No列=「合計」/所要(分)列=合計分/タスク名列=件数) ---
    $lines.Add('')
    $lines.Add((ConvertTo-CsvLine -Fields @('合計', '', '', $totalMinutes, ('件数: {0}件' -f $no), '', '', '')))

    return $lines.ToArray()
}

# ------------------------------------------------------------------
# CSVの内容を BOM付きUTF-8 でファイルに書き出す
# ------------------------------------------------------------------
# ExcelはBOM(先頭3バイト EF BB BF)の無いUTF-8 CSVをダブルクリックで開くと
# シフトJISと誤認して日本語が文字化けする。Export-Csv は PS5.1(-Encoding UTF8 = BOM付き)と
# PS7(既定 = BOM無し)で挙動が異なるため、UTF8Encoding($true) + WriteAllLines() で
# バージョンに依存せず確実にBOM付きで出力する。
function Export-TaskMemoCsv {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [TaskItem[]]$Tasks,

        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$Path,

        [datetime]$Date = (Get-Date),

        [switch]$IncludeGaps
    )

    try {
        # .NET のファイルAPIは「プロセスのカレントディレクトリ」を基準にするため、
        # 相対パスは PowerShell の現在地(Get-Location)で絶対パスに解決しておく
        if (-not [System.IO.Path]::IsPathRooted($Path)) {
            $Path = Join-Path -Path (Get-Location).Path -ChildPath $Path
        }

        $lines = @(New-TaskMemoCsvContent -Tasks $Tasks -Date $Date -IncludeGaps:$IncludeGaps)

        # コンストラクタ引数 $true = BOMを付与する
        $utf8WithBom = New-Object System.Text.UTF8Encoding -ArgumentList $true
        [System.IO.File]::WriteAllLines($Path, [string[]]$lines, $utf8WithBom)

        Write-Verbose ('CSVを出力しました: {0} ({1}行)' -f $Path, $lines.Count)
    }
    catch {
        throw ('CSV出力に失敗しました: {0}' -f $_.Exception.Message)
    }
}

#endregion ロジック関数 (検証・CSV生成)

#region 動作確認 (SelfTest)

# ------------------------------------------------------------------
# 組み込みのサンプルタスク3件を生成する
# ------------------------------------------------------------------
# メモには CSVエスケープの動作確認用に「カンマ」と「ダブルクォート」を含めてある。
function New-SampleTaskList {
    [CmdletBinding()]
    param()

    $definitions = @(
        @{ TaskName = '朝会(チーム定例)';         StartText = '09:00'; EndText = '09:30'; Priority = '高'; Category = '会議';     Memo = '進捗と課題を共有する' },
        @{ TaskName = '操作手順書ドラフト作成';   StartText = '10:00'; EndText = '12:00'; Priority = '中'; Category = '資料作成'; Memo = '参照資料: 資料A,資料B' },
        @{ TaskName = '問い合わせ対応状況の確認'; StartText = '13:00'; EndText = '13:30'; Priority = '低'; Category = '確認';     Memo = 'ステータスを"完了"へ更新する' }
    )

    foreach ($def in $definitions) {
        New-TaskItem @def
    }
}

# ------------------------------------------------------------------
# SelfTest本体: GUIを表示せずCSV出力経路を実行し、結果を検証する
# ------------------------------------------------------------------
# 検証内容: CSV生成 → BOM確認 → 行構造確認 → 再読込による内容の往復一致確認
function Invoke-SelfTest {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputFolder,

        [switch]$IncludeGaps
    )

    $csvPath = Join-Path -Path $OutputFolder -ChildPath 'sample-taskmemo.csv'

    try {
        Write-Verbose 'SelfTest: サンプルタスク3件を生成します。'
        $tasks = @(New-SampleTaskList)

        $preview = $tasks |
            Select-Object -Property `
                @{ Name = '開始';     Expression = { $_.StartTime.ToString('HH:mm') } },
                @{ Name = '終了';     Expression = { $_.EndTime.ToString('HH:mm') } },
                @{ Name = '所要(分)'; Expression = { $_.GetDurationMinutes() } },
                TaskName, Priority, Category |
            Format-Table -AutoSize | Out-String
        Write-Verbose ('SelfTest: 出力対象タスク' + [Environment]::NewLine + $preview)

        $exportParams = @{
            Tasks       = $tasks
            Path        = $csvPath
            Date        = Get-Date
            IncludeGaps = $IncludeGaps.IsPresent
        }
        Export-TaskMemoCsv @exportParams

        # --- 検証1: BOM(先頭3バイトが EF BB BF か) ---
        $bytes = [System.IO.File]::ReadAllBytes($csvPath)
        $bomOk = ($bytes.Length -ge 3) -and ($bytes[0] -eq 0xEF) -and ($bytes[1] -eq 0xBB) -and ($bytes[2] -eq 0xBF)

        # --- 検証2: 行構造(タイトル+空行+ヘッダー+タスク3行+空行+集計 = 8行) ---
        $allLines = [System.IO.File]::ReadAllLines($csvPath, [System.Text.Encoding]::UTF8)
        $expectedCount = 3 + $tasks.Count + 2
        if ($IncludeGaps) {
            # 空き時間行が入る分、行数は8行以上になる
            $structureOk = ($allLines.Count -ge $expectedCount)
        }
        else {
            $structureOk = ($allLines.Count -eq $expectedCount)
        }
        $titleOk  = ($allLines[0] -like '本日のタスクメモ,*')
        $headerOk = ($allLines[2] -eq 'No,開始,終了,所要(分),タスク名,優先度,分類,メモ')

        # --- 検証3: データ部を ConvertFrom-Csv で再読込し、タスク名・メモが往復一致するか ---
        # 3行目(ヘッダー)から空行の手前までがデータ部
        $bodyLines = New-Object System.Collections.Generic.List[string]
        for ($i = 2; $i -lt $allLines.Count; $i++) {
            if ($allLines[$i] -eq '') { break }
            $bodyLines.Add($allLines[$i])
        }
        $dataRows = @($bodyLines | ConvertFrom-Csv | Where-Object { $_.'タスク名' -ne '(空き時間)' })

        $expectedNames = @($tasks | Sort-Object -Property StartTime | ForEach-Object { $_.TaskName })
        $actualNames   = @($dataRows | ForEach-Object { $_.'タスク名' })
        $nameOk = (($expectedNames -join '|') -eq ($actualNames -join '|'))

        # カンマ入りメモ(2件目)とダブルクォート入りメモ(3件目)の往復確認
        $memoOk = ($dataRows[1].'メモ' -eq $tasks[1].Memo) -and ($dataRows[2].'メモ' -eq $tasks[2].Memo)

        $allOk = ($bomOk -and $structureOk -and $titleOk -and $headerOk -and $nameOk -and $memoOk)

        $resultTable = [ordered]@{
            '出力ファイル'        = $csvPath
            'BOM (EF BB BF)'      = $bomOk
            '行構造 (全8行)'      = $structureOk
            'タイトル行'          = $titleOk
            'ヘッダー行'          = $headerOk
            'タスク名の往復一致'  = $nameOk
            'メモの往復一致'      = $memoOk
        }
        $resultObject = [PSCustomObject]$resultTable
        $resultObject | Format-List | Out-String | Write-Host

        $summary = @"
==================================================
 SelfTest 結果 : $(if ($allOk) { '成功' } else { '失敗' })
--------------------------------------------------
 出力ファイル : $csvPath
 総行数       : $($allLines.Count) 行
 タスク件数   : $($dataRows.Count) 件
==================================================
"@
        Write-Host $summary

        if (-not $allOk) {
            throw 'SelfTest の検証に失敗しました。上記の結果表を確認してください。'
        }
    }
    catch {
        Write-Error ('SelfTest 失敗: {0}' -f $_.Exception.Message)
        throw
    }
    finally {
        Write-Verbose 'SelfTest: 終了処理を通過しました。'
    }
}

#endregion 動作確認 (SelfTest)

#region GUI関数 (表示・イベント)

# ------------------------------------------------------------------
# ラベル生成ヘルパー: 同じ体裁のラベルをまとめて作る
# ------------------------------------------------------------------
function New-FormLabel {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Text,
        [Parameter(Mandatory = $true)][int]$X,
        [Parameter(Mandatory = $true)][int]$Y,
        [ValidateRange(10, 400)][int]$Width = 90
    )
    $label = New-Object System.Windows.Forms.Label
    $label.Text     = $Text
    $label.Location = New-Object System.Drawing.Point($X, $Y)
    $label.Size     = New-Object System.Drawing.Size($Width, 20)
    return $label
}

# ------------------------------------------------------------------
# 一覧(DataGridView)を $script:TaskList の内容で描き直す
# ------------------------------------------------------------------
# イベントハンドラから参照する共有状態(タスク一覧・GUI部品)は、実行タイミングが
# 登録時より後になるため、$script: スコープに置いて同一の実体を共有している。
function Update-TaskGrid {
    $script:Grid.Rows.Clear()
    foreach ($task in $script:TaskList) {
        # Rows.Add() は追加した行番号を返すため、[void] で戻り値を捨てて出力を汚さない
        [void]$script:Grid.Rows.Add(
            $task.StartTime.ToString('HH:mm'),
            $task.EndTime.ToString('HH:mm'),
            $task.GetDurationMinutes(),
            $task.TaskName,
            $task.Priority,
            $task.Category,
            $task.Memo
        )
    }
}

# ------------------------------------------------------------------
# ステータスバーに件数と合計所要時間を表示する
# ------------------------------------------------------------------
function Update-StatusBar {
    $count = $script:TaskList.Count
    $total = 0
    if ($count -gt 0) {
        $total = ($script:TaskList | ForEach-Object { $_.GetDurationMinutes() } | Measure-Object -Sum).Sum
    }
    $hours   = [math]::Floor($total / 60)
    $minutes = $total % 60
    $script:StatusLabel.Text = ('登録タスク: {0} 件    合計所要時間: {1} 分 ({2}時間{3}分)' -f $count, $total, $hours, $minutes)
}

# ------------------------------------------------------------------
# $script:TaskList を開始時刻順に並べ替える
# ------------------------------------------------------------------
function Sort-TaskListByStart {
    $sorted = @($script:TaskList | Sort-Object -Property StartTime)
    $script:TaskList.Clear()
    foreach ($task in $sorted) {
        $script:TaskList.Add($task)
    }
}

# ------------------------------------------------------------------
# GUI本体: フォームを組み立てて表示する(ShowDialog は本関数の最後のみ)
# ------------------------------------------------------------------
function Show-TaskMemoForm {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputFolder,

        [switch]$IncludeGaps
    )

    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    # EnableVisualStyles() はフォーム生成前に呼ぶこと(呼び出し順の制約)
    [System.Windows.Forms.Application]::EnableVisualStyles()

    # --- イベントハンドラと共有する状態(スクリプトスコープに置く) ---
    $script:TaskList        = New-Object System.Collections.Generic.List[object]
    $script:GuiOutputFolder = $OutputFolder
    $script:GuiIncludeGaps  = [bool]$IncludeGaps

    # 曜日表示(ddd)を実行環境の言語設定に依存させないため ja-JP を明示
    $jaCulture = [System.Globalization.CultureInfo]::GetCultureInfo('ja-JP')

    # --- フォーム本体 ---
    $script:Form = New-Object System.Windows.Forms.Form
    $script:Form.Text            = ('タスクメモ管理 — {0}' -f (Get-Date).ToString('yyyy/MM/dd(ddd)', $jaCulture))
    $script:Form.ClientSize      = New-Object System.Drawing.Size(760, 500)
    $script:Form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $script:Form.MaximizeBox     = $false
    $script:Form.StartPosition   = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $script:Form.Font            = New-Object System.Drawing.Font('Meiryo UI', 9)

    # --- ラベル群 ---
    $labelDefinitions = @(
        @{ Text = 'タスク名 (必須)'; X = 12;  Y = 16;  Width = 100 },
        @{ Text = '開始';            X = 12;  Y = 52;  Width = 40  },
        @{ Text = '終了';            X = 140; Y = 52;  Width = 40  },
        @{ Text = '優先度';          X = 270; Y = 52;  Width = 50  },
        @{ Text = '分類';            X = 398; Y = 52;  Width = 40  },
        @{ Text = 'メモ';            X = 12;  Y = 88;  Width = 50  }
    )
    foreach ($def in $labelDefinitions) {
        $script:Form.Controls.Add((New-FormLabel @def))
    }

    # --- タスク名入力 ---
    $script:TxtName = New-Object System.Windows.Forms.TextBox
    $script:TxtName.Location  = New-Object System.Drawing.Point(115, 12)
    $script:TxtName.Size      = New-Object System.Drawing.Size(470, 25)
    $script:TxtName.MaxLength = 100
    $script:Form.Controls.Add($script:TxtName)

    # --- 開始/終了時刻 ComboBox (00:00〜23:30 の30分刻み) ---
    $timeSlots = @(for ($m = 0; $m -lt 1440; $m += 30) {
        [datetime]::Today.AddMinutes($m).ToString('HH:mm')
    })

    # 既定値: 現在時刻を含む30分枠を開始、その1時間後を終了にする(23:30を超えないよう調整)
    $now = Get-Date
    $startIndex = [int][math]::Floor(($now.Hour * 60 + $now.Minute) / 30)
    if ($startIndex -gt 47) { $startIndex = 47 }
    $endIndex = $startIndex + 2
    if ($endIndex -gt 47) {
        $endIndex = 47
        if ($startIndex -ge $endIndex) { $startIndex = $endIndex - 1 }
    }

    $script:CmbStart = New-Object System.Windows.Forms.ComboBox
    $script:CmbStart.Location      = New-Object System.Drawing.Point(56, 48)
    $script:CmbStart.Size          = New-Object System.Drawing.Size(75, 25)
    $script:CmbStart.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList   # 一覧からの選択のみ
    $script:CmbStart.Items.AddRange([object[]]$timeSlots)
    $script:CmbStart.SelectedIndex = $startIndex
    $script:Form.Controls.Add($script:CmbStart)

    $script:CmbEnd = New-Object System.Windows.Forms.ComboBox
    $script:CmbEnd.Location      = New-Object System.Drawing.Point(183, 48)
    $script:CmbEnd.Size          = New-Object System.Drawing.Size(75, 25)
    $script:CmbEnd.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $script:CmbEnd.Items.AddRange([object[]]$timeSlots)
    $script:CmbEnd.SelectedIndex = $endIndex
    $script:Form.Controls.Add($script:CmbEnd)

    # --- 優先度 ComboBox (高/中/低・選択のみ) ---
    $script:CmbPriority = New-Object System.Windows.Forms.ComboBox
    $script:CmbPriority.Location      = New-Object System.Drawing.Point(324, 48)
    $script:CmbPriority.Size          = New-Object System.Drawing.Size(60, 25)
    $script:CmbPriority.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $script:CmbPriority.Items.AddRange(@('高', '中', '低'))
    $script:CmbPriority.SelectedIndex = 1    # 既定は「中」
    $script:Form.Controls.Add($script:CmbPriority)

    # --- 分類 ComboBox (編集可: 一覧に無い分類も直接入力できる) ---
    $script:CmbCategory = New-Object System.Windows.Forms.ComboBox
    $script:CmbCategory.Location = New-Object System.Drawing.Point(442, 48)
    $script:CmbCategory.Size     = New-Object System.Drawing.Size(143, 25)
    $script:CmbCategory.Items.AddRange(@('会議', '作業', '資料作成', '確認', 'その他'))
    $script:CmbCategory.Text     = '作業'
    $script:Form.Controls.Add($script:CmbCategory)

    # --- メモ入力 ---
    $script:TxtMemo = New-Object System.Windows.Forms.TextBox
    $script:TxtMemo.Location  = New-Object System.Drawing.Point(115, 84)
    $script:TxtMemo.Size      = New-Object System.Drawing.Size(470, 25)
    $script:TxtMemo.MaxLength = 200
    $script:Form.Controls.Add($script:TxtMemo)

    # --- [追加] ボタン ---
    $script:BtnAdd = New-Object System.Windows.Forms.Button
    $script:BtnAdd.Location = New-Object System.Drawing.Point(620, 40)
    $script:BtnAdd.Size     = New-Object System.Drawing.Size(125, 36)
    $script:BtnAdd.Text     = '追加(&A)'
    $script:Form.Controls.Add($script:BtnAdd)
    $script:Form.AcceptButton = $script:BtnAdd    # Enterキーでも追加できるようにする

    # --- 一覧 DataGridView ---
    $script:Grid = New-Object System.Windows.Forms.DataGridView
    $script:Grid.Location              = New-Object System.Drawing.Point(12, 124)
    $script:Grid.Size                  = New-Object System.Drawing.Size(736, 300)
    $script:Grid.ReadOnly              = $true
    $script:Grid.AllowUserToAddRows    = $false
    $script:Grid.AllowUserToDeleteRows = $false
    $script:Grid.AllowUserToResizeRows = $false
    $script:Grid.RowHeadersVisible     = $false
    $script:Grid.MultiSelect           = $false
    $script:Grid.SelectionMode         = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
    $script:Grid.AutoSizeColumnsMode   = [System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::Fill

    $columnDefinitions = @(
        @{ Header = '開始';     FillWeight = 9  },
        @{ Header = '終了';     FillWeight = 9  },
        @{ Header = '所要(分)'; FillWeight = 10 },
        @{ Header = 'タスク名'; FillWeight = 30 },
        @{ Header = '優先度';   FillWeight = 9  },
        @{ Header = '分類';     FillWeight = 12 },
        @{ Header = 'メモ';     FillWeight = 21 }
    )
    foreach ($def in $columnDefinitions) {
        $column = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
        $column.HeaderText = $def.Header
        $column.FillWeight = $def.FillWeight
        $column.SortMode   = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable   # 並びは常に開始時刻順に保つ
        [void]$script:Grid.Columns.Add($column)
    }
    $script:Form.Controls.Add($script:Grid)

    # --- 下段ボタン ---
    $script:BtnDelete = New-Object System.Windows.Forms.Button
    $script:BtnDelete.Location = New-Object System.Drawing.Point(12, 434)
    $script:BtnDelete.Size     = New-Object System.Drawing.Size(130, 32)
    $script:BtnDelete.Text     = '選択行を削除(&D)'
    $script:Form.Controls.Add($script:BtnDelete)

    $script:BtnClear = New-Object System.Windows.Forms.Button
    $script:BtnClear.Location = New-Object System.Drawing.Point(150, 434)
    $script:BtnClear.Size     = New-Object System.Drawing.Size(100, 32)
    $script:BtnClear.Text     = 'クリア(&C)'
    $script:Form.Controls.Add($script:BtnClear)

    $script:BtnExport = New-Object System.Windows.Forms.Button
    $script:BtnExport.Location = New-Object System.Drawing.Point(600, 434)
    $script:BtnExport.Size     = New-Object System.Drawing.Size(148, 32)
    $script:BtnExport.Text     = 'CSV出力(&S)'
    $script:BtnExport.Font     = New-Object System.Drawing.Font('Meiryo UI', 9, [System.Drawing.FontStyle]::Bold)
    $script:Form.Controls.Add($script:BtnExport)

    # --- ステータスバー(件数と合計所要時間を常時表示) ---
    $statusStrip = New-Object System.Windows.Forms.StatusStrip
    $script:StatusLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
    [void]$statusStrip.Items.Add($script:StatusLabel)
    $script:Form.Controls.Add($statusStrip)

    # ==================================================================
    # イベントハンドラの登録
    # ==================================================================

    # --- [追加] ボタン: 入力検証 → 重複確認 → 一覧へ追加 → 開始時刻順に再ソート ---
    $script:BtnAdd.Add_Click({
        # 1) 入力値から TaskItem を組み立てる(ロジック関数 New-TaskItem を再利用)
        $task = New-TaskItem `
            -TaskName  $script:TxtName.Text `
            -StartText ([string]$script:CmbStart.SelectedItem) `
            -EndText   ([string]$script:CmbEnd.SelectedItem) `
            -Priority  ([string]$script:CmbPriority.SelectedItem) `
            -Category  $script:CmbCategory.Text `
            -Memo      $script:TxtMemo.Text

        # 2) Validate() で検証(タスク名必須・終了>開始)
        $validationErrors = @($task.Validate())
        if ($validationErrors.Count -gt 0) {
            [void][System.Windows.Forms.MessageBox]::Show(
                $script:Form,
                ($validationErrors -join [Environment]::NewLine),
                '入力エラー',
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }

        # 3) 既存タスクとの時間帯重複を OverlapsWith() でチェックし、あれば確認ダイアログ
        $overlaps = @($script:TaskList | Where-Object { $_.OverlapsWith($task) })
        if ($overlaps.Count -gt 0) {
            $overlapText = ($overlaps | ForEach-Object { $_.ToString() }) -join [Environment]::NewLine
            $message = '次のタスクと時間帯が重複しています。' + [Environment]::NewLine + [Environment]::NewLine +
                       $overlapText + [Environment]::NewLine + [Environment]::NewLine +
                       'このまま追加しますか?'
            $answer = [System.Windows.Forms.MessageBox]::Show(
                $script:Form,
                $message,
                '時間帯の重複',
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Question)
            if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) {
                return
            }
        }

        # 4) 追加 → 開始時刻順に再ソート → 画面更新 → 入力欄を次の入力に備えてクリア
        $script:TaskList.Add($task)
        Sort-TaskListByStart
        Update-TaskGrid
        Update-StatusBar
        $script:TxtName.Clear()
        $script:TxtMemo.Clear()
        [void]$script:TxtName.Focus()
    })

    # --- [選択行を削除] ボタン ---
    # 一覧は常に $script:TaskList と同じ並び(開始時刻順)で描画しているため、
    # グリッドの行番号 = リストの添字 として RemoveAt で削除できる。
    $script:BtnDelete.Add_Click({
        if ($script:Grid.SelectedRows.Count -eq 0) {
            [void][System.Windows.Forms.MessageBox]::Show(
                $script:Form,
                '削除する行を選択してください。',
                '確認',
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information)
            return
        }
        $index = $script:Grid.SelectedRows[0].Index
        if (($index -ge 0) -and ($index -lt $script:TaskList.Count)) {
            $script:TaskList.RemoveAt($index)
            Update-TaskGrid
            Update-StatusBar
        }
    })

    # --- [クリア] ボタン: 全件削除(誤操作防止に Yes/No 確認) ---
    $script:BtnClear.Add_Click({
        if ($script:TaskList.Count -eq 0) { return }
        $answer = [System.Windows.Forms.MessageBox]::Show(
            $script:Form,
            ('登録済みの {0} 件をすべて削除します。よろしいですか?' -f $script:TaskList.Count),
            'クリアの確認',
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Question)
        if ($answer -eq [System.Windows.Forms.DialogResult]::Yes) {
            $script:TaskList.Clear()
            Update-TaskGrid
            Update-StatusBar
        }
    })

    # --- [CSV出力] ボタン: SaveFileDialog → CSV生成(ロジック関数を再利用) → 完了表示 ---
    $script:BtnExport.Add_Click({
        if ($script:TaskList.Count -eq 0) {
            [void][System.Windows.Forms.MessageBox]::Show(
                $script:Form,
                '出力するタスクがありません。先にタスクを追加してください。',
                '確認',
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }

        $dialog = New-Object System.Windows.Forms.SaveFileDialog
        $dialog.Title            = 'タスクメモCSVの保存先を選択'
        $dialog.Filter           = 'CSVファイル (*.csv)|*.csv|すべてのファイル (*.*)|*.*'
        $dialog.FileName         = ('タスクメモ_{0:yyyyMMdd}.csv' -f (Get-Date))
        $dialog.InitialDirectory = $script:GuiOutputFolder
        $dialog.OverwritePrompt  = $true

        if ($dialog.ShowDialog($script:Form) -eq [System.Windows.Forms.DialogResult]::OK) {
            try {
                # SelfTest と同じ Export-TaskMemoCsv を呼ぶ(GUIとロジックの分離)
                $exportParams = @{
                    Tasks       = [TaskItem[]]$script:TaskList.ToArray()
                    Path        = $dialog.FileName
                    Date        = Get-Date
                    IncludeGaps = $script:GuiIncludeGaps
                }
                Export-TaskMemoCsv @exportParams

                [void][System.Windows.Forms.MessageBox]::Show(
                    $script:Form,
                    ('CSVを出力しました。' + [Environment]::NewLine + [Environment]::NewLine + $dialog.FileName),
                    '完了',
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Information)
            }
            catch {
                [void][System.Windows.Forms.MessageBox]::Show(
                    $script:Form,
                    ('CSV出力に失敗しました。' + [Environment]::NewLine + $_.Exception.Message),
                    'エラー',
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Error)
            }
        }
        $dialog.Dispose()
    })

    # --- 初期表示 ---
    Update-StatusBar

    # ShowDialog() はモーダル表示のためフォームが閉じられるまでここで待機する。
    # SelfTest モードでは本関数を呼ばないため、GUIは一切表示されない。
    [void]$script:Form.ShowDialog()
    $script:Form.Dispose()
}

#endregion GUI関数 (表示・イベント)

#region メイン処理

# $PSScriptRoot はスクリプトファイルとして実行したときのみ値が入るため、
# コンソールへの貼り付け実行などで空になった場合は現在のフォルダーで代用する。
if ([string]::IsNullOrWhiteSpace($OutputFolder)) {
    $OutputFolder = (Get-Location).Path
    Write-Warning ('OutputFolder が特定できないため現在のフォルダーを使用します: {0}' -f $OutputFolder)
}

if ($SelfTest) {
    Write-Verbose 'SelfTest モードで実行します(GUIは表示しません)。'
    Invoke-SelfTest -OutputFolder $OutputFolder -IncludeGaps:$IncludeGaps
}
else {
    Show-TaskMemoForm -OutputFolder $OutputFolder -IncludeGaps:$IncludeGaps
}

#endregion メイン処理
