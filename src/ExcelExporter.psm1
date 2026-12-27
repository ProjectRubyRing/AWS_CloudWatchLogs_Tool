# Excel 資料の組み立て。シートごとの関数が、分析結果を表・グラフ・文章へ配置する。
# マスキングは必ず RowSource (Cell / Mask) を通し、どのシートにも伏せる前の値が残らないようにする。
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'ConfigManager.psm1')
Import-Module (Join-Path $PSScriptRoot 'AnalysisSession.psm1')
Import-Module (Join-Path $PSScriptRoot 'EvidenceManager.psm1')
Import-Module (Join-Path $PSScriptRoot 'Findings.psm1')
Import-Module (Join-Path $PSScriptRoot 'ExcelDesigner.psm1')

$script:LongSheet = '17_長文ログ'
$script:ChartSheetName = '90_グラフデータ'
$script:SheetNames = [ordered]@{
    cover = '00_表紙'; summary = '01_サマリー'; conditions = '02_分析条件'; matched = '03_検索結果'; all = '04_全ログ'; excluded = '05_除外ログ'; timeseries = '06_時系列分析'; levels = '07_ログレベル分析'
    errors = '08_エラー分析'; streams = '09_ストリーム分析'; tasks = '10_タスク分析'; performance = '11_性能分析'; correlation = '12_相関分析'; anomaly = '13_異常検知'; files = '14_ファイル情報'; issues = '15_解析エラー'; guide = '16_利用ガイド'
}
$script:SheetNotes = @{
    cover = '分析名称、対象ファイル、目次'; summary = '主要な指標、要点、グラフ'; conditions = '検索・除外・日時・集計の条件と件数の内訳'; matched = '条件に一致したログの一覧'; all = '読み込んだ有効なログの一覧'; excluded = '除外条件に該当したログと理由'
    timeseries = '時間帯別の件数とグラフ'; levels = 'ログレベル別の集計と判定根拠'; errors = 'エラー・例外の種類別ランキング、事象の検出'; streams = 'ログストリーム別の集計'; tasks = 'ECS タスク・コンテナ別の集計'
    performance = '処理時間、パーセンタイル、HTTP ステータス'; correlation = '識別子・時刻による関連ログ'; anomaly = '統計的な異常候補、期間・試験の比較'; files = '入力ファイルの情報とハッシュ値'; issues = '解析できなかったレコードと警告'; guide = '資料の見方と指標の定義'
}

function New-CwlMatrix {
    <# 行の一覧 (配列の List) を 2 次元配列に変換する。 #>
    param([Collections.IList]$Rows, [int]$Columns)
    $m = New-Object 'object[,]' $Rows.Count, $Columns
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        $r = $Rows[$i]
        # 配列の中で文字列を「+」で連結すると、「,」が優先されて要素数が変わる。列のずれを防ぐため検査する。
        if ($r.Count -ne $Columns) { throw "内部エラー: 表の列数が一致しません (期待 $Columns、実際 $($r.Count))。" }
        for ($c = 0; $c -lt $Columns; $c++) { $m[$i, $c] = $r[$c] }
    }
    return , $m
}

function New-CwlColumn { param([string]$Name, [string]$Kind = 'text') return @{ Name = $Name; Kind = $Kind } }

function Get-CwlSerial {
    <# UTC Ticks を表示タイムゾーンの Excel 日付値にする。値がなければ $null。 #>
    param($X, [long]$Ticks)
    if ($Ticks -eq [long]::MaxValue -or $Ticks -eq [long]::MinValue) { return $null }
    return $X.Clock.ToLocal($Ticks).ToOADate()
}

function Get-CwlSampleRefRaw {
    param($X, [int]$Seq)
    if ($Seq -lt 0) { return $null }
    $ix = $X.Load.Store.Index[$Seq]
    return "$($X.Load.Store.Files[$ix.FileId].Name) #$($ix.RecordNo)"
}

function Get-CwlSampleRef {
    param($X, [int]$Seq)
    $raw = Get-CwlSampleRefRaw $X $Seq
    if ($null -eq $raw) { return $null }
    return $X.Rows.Cell($raw)
}

function Add-CwlReportSheet {
    <#
      共通の題名を持つシートを作り、以後の部品で使う列数と合計幅を記録する。
      PrintColumns を指定すると、先頭からその列数だけを印刷範囲とし、残りは画面での確認・絞り込み用とする。
    #>
    param($X, [string]$Key, [string]$Title, [double[]]$Widths, [string]$Note = '', [string]$Name = '', [string]$Subtitle = '', [int]$PrintColumns = 0)
    if (-not $Name) { $Name = $script:SheetNames[$Key] }
    if (-not $Subtitle) { $Subtitle = $X.Period }
    if ($PrintColumns -le 0) { $PrintColumns = $Widths.Count }
    $X.Last = $PrintColumns + 1
    $X.Width = ($Widths[0..($PrintColumns - 1)] | Measure-Object -Sum).Sum
    return Add-CwlSheet $X.Ctx -Name $Name -Title $Title -Subtitle $Subtitle -Note $Note -Widths $Widths -TitleColumns $PrintColumns
}

function Add-CwlSheetSection { param($X, $Sheet, [int]$Row, [string]$Text, [string]$Note = '') return Add-CwlSection $X.Ctx $Sheet $Row $Text $X.Last $Note }

function Add-CwlSheetNotice { param($X, $Sheet, [int]$Row, [string]$Text) return Add-CwlNotice $X.Ctx $Sheet $Row $Text $X.Last $X.Width }

function Add-CwlSheetFacts { param($X, $Sheet, [int]$Row, [object[]]$Items, [double]$LabelWidth) return Add-CwlFacts $X.Ctx $Sheet $Row $Items $X.Last ($X.Width - $LabelWidth) }

function Add-CwlSheetTexts {
    <# 文章の一覧。マスキングを通してから書き込む。 #>
    param($X, $Sheet, [int]$Row, [AllowEmptyCollection()][string[]]$Texts, [string]$Empty = '該当なし', [switch]$Numbered)
    $list = @(foreach ($t in $Texts) { $X.Rows.Mask($t) })
    if ($list.Count -eq 0) { $list = @($Empty); $Numbered = $false }
    return Add-CwlParagraphs $X.Ctx $Sheet $Row $list $X.Last $X.Width -Numbered:$Numbered
}

function Add-CwlSheetTable {
    param($X, $Sheet, [int]$Row, [object[]]$Columns, $Rows, [int]$MaxLines = 1, [double[]]$WrapWidths = @(), [int]$HeaderLines = 1, [switch]$NoFilter, [switch]$Extend)
    # 「$a = if (...) { 配列 }」と書くと 2 次元配列が 1 次元に展開されて値がずれるため、必ず文として代入する。
    if ($Rows -is [Array]) { $data = $Rows } else { $data = New-CwlMatrix $Rows $Columns.Count }
    if ($data.Rank -ne 2 -or $data.GetLength(1) -ne $Columns.Count) { throw '内部エラー: 表のデータが 2 次元配列ではないか、列数が一致しません。' }
    return Add-CwlTable $X.Ctx $Sheet $Row 2 $Columns $data -MaxLines $MaxLines -WrapWidths $WrapWidths -HeaderLines $HeaderLines -NoFilter:$NoFilter -ExtendTo $(if ($Extend) { $X.Last } else { 0 })
}

function Complete-CwlReportSheet {
    param($X, $Sheet, [int]$LastRow, [int]$LastColumn = 0, [int]$FreezeRow = 3, [int]$FreezeColumn = 0, [int]$TitleFrom = 0, [int]$TitleTo = 0)
    if ($LastColumn -le 0) { $LastColumn = $X.Last }
    Complete-CwlSheet $X.Ctx $Sheet -FreezeRow $FreezeRow -FreezeColumn $FreezeColumn -LastRow $LastRow -LastColumn $LastColumn -TitleRowFrom $TitleFrom -TitleRowTo $TitleTo -PageBreaks
}

function Get-CwlColumnLeft { param($Sheet, [int]$Column) return [double]$Sheet.Columns.Item($Column).Left }
function Get-CwlRowTop { param($Sheet, [int]$Row) return [double]$Sheet.Rows.Item($Row).Top }

function Add-CwlChartBand {
    <# グラフを置く行をまとめて確保し、上端の位置と次の行番号を返す。表とグラフが重ならないようにする。 #>
    param($Sheet, [int]$Row, [double]$Height)
    $rows = [int][Math]::Ceiling(($Height + 10) / 15)
    [Cwl.ExcelCom]::Set($Sheet.Range("$($Row):$($Row + $rows - 1)"), 'RowHeight', [double]15)
    return [pscustomobject]@{ Top = (Get-CwlRowTop $Sheet $Row) + 4; Next = $Row + $rows + 1 }
}

# ======================================================================== 00 表紙

function Add-CwlCoverSheet {
    param($X)
    $c = $X.Ctx
    $X.Last = 6; $X.Width = 150
    $ws = Add-CwlSheet $c -Name $script:SheetNames.cover -Widths @(6, 44, 40, 14, 46) -NoHeader
    $s = $X.Session; $r = $s.Config.report
    if ($r.classification) { Set-CwlRange $ws 'F2' ('【' + $X.Rows.Mask([string]$r.classification) + '】') 'CoverMark' }
    Set-CwlHeights $ws 6 @(44, 20, 14)
    Set-CwlRange $ws 'B6' $X.Rows.Mask($X.Title) 'Cover'
    Set-CwlRange $ws 'B7' 'AWS CloudWatch Logs のログ分析資料' 'CoverSub'
    $edge = $ws.Range('B7:F7').Borders.Item(9); $edge.LineStyle = 1; $edge.Weight = 4; $edge.Color = $c.Color.title
    $items = New-Object 'System.Collections.Generic.List[object]'
    $items.Add(@('分析対象期間', $X.PeriodOnly)); $items.Add(@('分析実行日時', $s.StartedAt.ToString('yyyy/MM/dd HH:mm:ss (zzz)')))
    $items.Add(@('表示タイムゾーン', [Cwl.DisplayClock]::Label($s.DisplayZone)))
    $items.Add(@('入力ファイル', "$($s.Load.Store.Files.Count) 件 / 総ログ $(Format-CwlCount $s.Load.TotalRecords) 件"))
    if ($r.organization) { $items.Add(@('所属', $X.Rows.Mask([string]$r.organization))) }
    $items.Add(@('作成者', $(if ($r.author) { $X.Rows.Mask([string]$r.author) } else { '-' })))
    $items.Add(@('作成ツール', "$(Get-CwlToolName) $(Get-CwlVersion)"))
    if ($null -ne $X.Masker) { $items.Add(@('マスキング', '適用済み (完全な匿名化を保証するものではありません)')) }
    $n = $items.Count
    $lab = New-Object 'object[,]' $n, 1; $val = New-Object 'object[,]' $n, 1
    for ($i = 0; $i -lt $n; $i++) { $lab[$i, 0] = "'" + $items[$i][0]; $val[$i, 0] = "'" + $items[$i][1] }
    $end = 8 + $n
    Set-CwlRange $ws "B9:F$end" $null 'CoverLabel'
    Set-CwlRange $ws "B9:B$end" $lab
    Set-CwlRange $ws "D9:F$end" $null 'CoverFact'
    Set-CwlRange $ws "D9:D$end" $val
    [Cwl.ExcelCom]::Set($ws.Range("9:$end"), 'RowHeight', [double]19)
    $row = Add-CwlSheetSection $X $ws ($end + 2) '対象ファイル'
    $rows = New-Object 'System.Collections.Generic.List[object]'
    $no = 0
    foreach ($f in ($s.Load.Store.Files | Select-Object -First 100)) {
        $no++
        $p = if ($f.MinTicks -ne [long]::MaxValue) { $X.Clock.Format($f.MinTicks, 'yyyy/MM/dd HH:mm:ss') + ' ～ ' + $X.Clock.Format($f.MaxTicks, 'yyyy/MM/dd HH:mm:ss') } else { '-' }
        $rows.Add(@([double]$no, $X.Rows.Cell($f.Name), $(if ($f.FatalError) { $X.Rows.Cell('読み込み失敗: ' + $f.FatalError) } else { $X.Rows.Cell($f.Format.Summary) }), [double]$(if ($f.IsAggregated) { $f.ValidRecords } else { $f.TotalRecords }), $p))
    }
    $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn 'No.' 'int'), (New-CwlColumn 'ファイル名'), (New-CwlColumn '形式'), (New-CwlColumn '件数' 'int'), (New-CwlColumn 'ログの期間' 'center')) $rows -NoFilter
    $row = $t.Next
    if ($s.Load.Store.Files.Count -gt 100) { $row = (Add-CwlSheetTexts $X $ws ($row - 1) @("ほか $($s.Load.Store.Files.Count - 100) 件は「$($script:SheetNames.files)」に記載")) + 1 }
    $X.TocRow = $row
    return $ws
}

function Complete-CwlCoverSheet {
    <# 目次は全シートの作成後に書く。 #>
    param($X, $Sheet)
    $c = $X.Ctx
    $X.Last = 6; $X.Width = 150
    $first = Add-CwlSheetSection $X $Sheet $X.TocRow '目次'
    $n = $X.Toc.Count
    $notes = New-Object 'object[,]' $n, 1
    for ($i = 0; $i -lt $n; $i++) {
        $e = $X.Toc[$i]
        [void]$Sheet.Hyperlinks.Add($Sheet.Range((Get-CwlAddress ($first + $i) 3)), '', "'$($e.Name)'!A1", '', $e.Name)
        $notes[$i, 0] = "'" + $e.Note
    }
    $last = $first + $n - 1
    Set-CwlRange $Sheet (Get-CwlAddress $first 3 $last 3) $null 'Link'
    Set-CwlRange $Sheet (Get-CwlAddress $first 4 $last 4) $notes 'Muted'
    $row = $last + 1
    if ($X.Omitted.Count -gt 0) {
        $m = New-Object 'object[,]' $X.Omitted.Count, 2
        for ($i = 0; $i -lt $X.Omitted.Count; $i++) { $m[$i, 0] = "'" + $X.Omitted[$i].Name; $m[$i, 1] = "'出力なし: " + $X.Omitted[$i].Reason }
        Set-CwlRange $Sheet (Get-CwlAddress $row 3 ($row + $X.Omitted.Count - 1) 4) $m 'Muted'
        $row += $X.Omitted.Count
    }
    Complete-CwlSheet $c $Sheet -LastRow $row -LastColumn 6 -OnePage
}

# ======================================================================== 01 サマリー

function Add-CwlSummarySheet {
    param($X)
    $c = $X.Ctx; $a = $X.A; $f = $X.Filter; $s = $X.Session; $fd = $X.Findings
    $ws = Add-CwlReportSheet $X 'summary' 'サマリー' @(41, 41, 41, 41) $X.TargetNote
    $na = '算出不可'
    $named = @($a.Streams | Where-Object { $_.Name -ne '' }).Count
    $duration = if ($a.HasTime) { Format-CwlDuration (($a.RangeEnd - $a.RangeStart) / 1e7) } else { $na }
    $cards = @(
        @('総ログ件数', [double]$s.Load.TotalRecords, '#,##0', "有効 $(Format-CwlCount $s.Load.ValidRecords) / 解析不能 $(Format-CwlCount $s.Load.ErrorRecords)"),
        @('検索一致件数', [double]$f.Matched, '#,##0', $(if ($null -eq $f.Spec.Search) { '検索条件の指定なし (範囲内の全件)' } else { "日時範囲内の $(Format-CwlPercent $f.MatchRate)" })),
        @('表示対象件数', [double]$f.Displayed, '#,##0', '検索一致 − 除外'),
        @('除外件数', [double]$f.Excluded, '#,##0', "検索一致分のみ (除外条件への該当総数 $(Format-CwlCount $f.ExcludeHits) 件)"),
        @('ERROR 件数', [double]$a.Error, '#,##0', 'ERROR + CRITICAL + FATAL'),
        @('WARN 件数', [double]$a.Warn, '#,##0', 'WARN + WARNING'),
        @('エラー率', $(if ($null -ne $a.ErrorRate) { [double]$a.ErrorRate } else { $na }), '0.00%', "ERROR 系の件数 ÷ 集計対象 $(Format-CwlCount $a.Total) 件"),
        @('解析エラー件数', [double]$s.Load.ErrorRecords, '#,##0', "ほかに日時を解析できなかったログ $(Format-CwlCount $s.Load.TimestampFailures) 件"),
        @('対象ログストリーム数', $(if ($named) { [double]$named } else { $na }), '#,##0', $(if ($named) { '集計対象のログを持つストリーム' } else { '集計対象からストリームを識別できませんでした' })),
        @('対象 ECS タスク数', $(if ($a.Tasks.Count) { [double]$a.Tasks.Count } else { $na }), '#,##0', $(if ($a.Tasks.Count) { 'ストリーム名などから識別' } else { 'タスク ID を識別できませんでした' })),
        @('分析対象期間', $duration, '@', $(if ($a.HasTime) { $X.Clock.Format($a.RangeStart, 'MM/dd HH:mm:ss') + ' ～ ' + $X.Clock.Format($a.RangeEnd, 'MM/dd HH:mm:ss') } else { '日時を持つログがありません' })),
        @('エラーの種類', $(if ($a.Total) { [double]$a.ErrorKinds } else { $na }), '#,##0', "エラー・例外 $(Format-CwlCount $a.ErrorEvents) 件を分類")
    )
    $row = 5
    for ($i = 0; $i -lt $cards.Count; $i += 4) {
        $lab = New-Object 'object[,]' 1, 4; $val = New-Object 'object[,]' 1, 4; $note = New-Object 'object[,]' 1, 4
        for ($k = 0; $k -lt 4; $k++) { $card = $cards[$i + $k]; $lab[0, $k] = "'" + $card[0]; $val[0, $k] = if ($card[1] -is [string]) { "'" + $card[1] } else { $card[1] }; $note[0, $k] = "'" + $card[3] }
        Set-CwlRange $ws "B$($row):E$($row)" $lab 'KpiLabel'
        Set-CwlRange $ws "B$($row + 1):E$($row + 1)" $val 'KpiValue'
        Set-CwlRange $ws "B$($row + 2):E$($row + 2)" $note 'KpiNote'
        for ($k = 0; $k -lt 4; $k++) { if ($cards[$i + $k][2] -eq '0.00%') { Set-CwlRange $ws (Get-CwlAddress ($row + 1) (2 + $k)) $null 'KpiRate' } }
        Set-CwlHeights $ws $row @(17, 28, 16, 7)
        $row += 4
    }
    $row = Add-CwlSheetSection $X $ws $row '分析結果の概要'
    $row = (Add-CwlSheetTexts $X $ws $row $fd.Overview) + 1
    $row = Add-CwlSheetSection $X $ws $row '重要な観測事項'
    $row = (Add-CwlSheetTexts $X $ws $row $fd.Observations -Empty '特記すべき観測事項はありません。' -Numbered) + 1
    if ($null -ne $a.Series) {
        $row = Add-CwlSheetSection $X $ws $row 'ログ件数とエラーの推移'
        $band = Add-CwlChartBand $ws $row 185
        $left = Get-CwlColumnLeft $ws 2; $w = (Get-CwlColumnLeft $ws 4) - $left
        $src = Get-CwlSeriesSource $X
        [void](Add-CwlChart $c $ws $src -Title '時系列ログ件数' -Subtitle $X.ChartNote -Type column -Series @(@{ Column = 1; Style = 1 }) -Left $left -Top $band.Top -Width ($w - 5) -Height 185 -CategoryTitle '時刻' -ValueTitle '件数 (件)' -NoLegend)
        [void](Add-CwlChart $c $ws $src -Title 'ERROR 系件数の推移' -Subtitle $X.ChartNote -Type column -Series @(@{ Column = 3; Style = 0 }) -Left ($left + $w + 5) -Top $band.Top -Width ($w - 5) -Height 185 -CategoryTitle '時刻' -ValueTitle '件数 (件)' -NoLegend)
        $row = $band.Next
    }
    $row = Add-CwlSheetSection $X $ws $row '頻出エラー (上位 5 種類)'
    if ($a.Errors.Count -gt 0) {
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($e in ($a.Errors | Select-Object -First 5)) {
            $when = if ($e.First -ne [long]::MaxValue) { $X.Clock.Format($e.First, 'MM/dd HH:mm:ss') + ' ～ ' + $X.Clock.Format($e.Last, 'MM/dd HH:mm:ss') } else { '-' }
            $cls = if ($e.ExceptionClass) { $e.ExceptionClass + $(if ($e.DeepestCause) { "`nCaused by: " + $e.DeepestCause } else { '' }) } else { '(例外クラスなし)' }
            $rows.Add(@($X.Rows.CellExcerpt($e.FirstSeq, $e.Normalized, 150, $false, "$($e.Rank). ", $null), $X.Rows.Cell($cls), "$(Format-CwlCount $e.Count) 件 ($(Format-CwlPercent ($e.Count / $a.ErrorEvents)))", $when))
        }
        $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn '順位・メッセージ (正規化後)' 'wrap'), (New-CwlColumn '例外クラス / 最も下層の Caused by' 'wrap'), (New-CwlColumn '件数 (構成比)' 'center'), (New-CwlColumn '発生期間' 'center')) $rows -MaxLines 5 -WrapWidths @(39, 39) -NoFilter
        $row = $t.Next
    }
    else { $row = Add-CwlSheetNotice $X $ws $row 'エラー・例外に分類されるログはありません。' }
    $row = Add-CwlSheetSection $X $ws $row '異常候補 (主なもの)' '設定した条件や統計に基づく候補です。障害の有無は関連ログと照らし合わせて判断してください。'
    $top = @($a.Anomalies | Sort-Object -Property @{ Expression = { Get-CwlAnomalyRank $_ } }, @{ Expression = 'Value'; Descending = $true } | Select-Object -First 6)
    if ($top.Count -gt 0) {
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($an in $top) {
            $u = if ($an.Unit -eq '%') { '%' } else { " $($an.Unit)" }
            $rows.Add(@("$($an.Kind): $($an.Metric)", ($X.Clock.Format($an.From, 'MM/dd HH:mm:ss') + ' ～ ' + $X.Clock.Format($an.To, 'MM/dd HH:mm:ss')), "$(Format-CwlNumber $an.Value '#,##0.##')$u$(if ($null -ne $an.Limit) { " (基準 $(Format-CwlNumber $an.Limit '#,##0.##')$u)" })", $X.Rows.Cell("$($an.Method)。$($an.Note)")))
        }
        $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn '種類'), (New-CwlColumn '期間' 'center'), (New-CwlColumn '値と基準' 'center'), (New-CwlColumn '判定方法と補足' 'wrap')) $rows -MaxLines 5 -WrapWidths @(, 39) -NoFilter
        $row = $t.Next
    }
    else { $row = Add-CwlSheetNotice $X $ws $row '条件に該当する異常候補はありません。判定できなかった項目は「13_異常検知」に記載しています。' }
    $row = Add-CwlSheetSection $X $ws $row '次に確認すること'
    $row = (Add-CwlSheetTexts $X $ws $row $fd.FollowUps) + 1
    $row = Add-CwlSheetSection $X $ws $row '分析上の制約'
    $row = Add-CwlSheetTexts $X $ws $row $fd.Limits
    Complete-CwlReportSheet $X $ws ($row - 1)
    return $ws
}

function Get-CwlAnomalyRank {
    <# サマリーに載せる順序。利用者が設定した閾値、集中、ERROR 系の急増の順に優先する。 #>
    param($Item)
    if ($Item.Kind -eq '閾値超過') { return 0 }
    if ($Item.Kind -eq '集中') { return 1 }
    if ($Item.Kind -ne '急増') { return 5 }
    if ($Item.Metric -eq 'ERROR 系件数') { return 2 }
    if ($Item.Metric -eq 'エラー率') { return 3 }
    return 4
}

function Get-CwlSeriesSource {
    <# 時系列グラフの元データ。複数のシートで共用する。 #>
    param($X)
    if ($null -eq $X.SeriesSource) {
        $s = $X.A.ChartSeries
        $fmt = [Cwl.AnalysisTables]::LabelFormat($X.A.RangeEnd - $X.A.RangeStart, $s.IntervalTicks)
        $X.SeriesSource = Add-CwlChartData $X.Ctx "時系列 ($($s.IntervalLabel)ごと)" @('時刻', 'ログ件数', '検索一致', 'ERROR', 'WARN', 'その他') ([Cwl.AnalysisTables]::SeriesChart($s, $X.Clock, $fmt))
    }
    return $X.SeriesSource
}

# ======================================================================== 02 分析条件

function Add-CwlConditionSheet {
    param($X)
    $c = $X.Ctx; $s = $X.Session; $f = $X.Filter; $cfg = $s.Config; $a = $X.A
    $ws = Add-CwlReportSheet $X 'conditions' '分析条件' @(34, 46, 18, 18, 18, 40) '同じ入力ファイル・同じツールのバージョン・同じ条件であれば、実行日時などを除き同じ結果になります。'
    $cond = Get-CwlConditionText $s
    $row = Add-CwlSheetSection $X $ws 5 '実行情報'
    $row = (Add-CwlSheetFacts $X $ws $row @(
            @('ツール', "$(Get-CwlToolName) $(Get-CwlVersion)"), @('分析実行日時', $s.StartedAt.ToString('yyyy/MM/dd HH:mm:ss (zzz)')),
            @('処理時間', "読み込み $(Format-CwlNumber $s.LoadSeconds '0.00') 秒 / 検索・除外 $(Format-CwlNumber $s.FilterSeconds '0.00') 秒 / 分析 $(Format-CwlNumber $s.AnalyzeSeconds '0.00') 秒"),
            @('実行環境', "Windows PowerShell $($PSVersionTable.PSVersion) / Excel $($c.App.Version) (ビルド $($c.App.Build))"), @('出力ファイル', $X.Rows.Mask($X.FileName))) 34) + 1
    $row = Add-CwlSheetSection $X $ws $row '日時の条件'
    $zoneText = [Cwl.DisplayClock]::Label($s.InputZone) + $(if ($s.InputZoneAssumed) { ' (既定値)' } else { ' (共通設定)' })
    $zoneText += '。タイムゾーンの記載がない日時に適用します。ファイル別の指定がある場合はそちらを優先します。'
    $row = (Add-CwlSheetFacts $X $ws $row @(@('日時範囲', $cond.TimeRange), @('時刻の範囲', $cond.TimeOfDay), @('日時を解析できないログ', $cond.Unknown), @('入力タイムゾーン', $zoneText), @('表示タイムゾーン', [Cwl.DisplayClock]::Label($s.DisplayZone))) 34) + 1
    $row = Add-CwlSheetSection $X $ws $row '検索条件' '条件ごとの件数は、日時範囲内の全レコードに対するものです。1 件のログが複数の条件に一致した場合は、それぞれの条件に数えます。'
    $row = (Add-CwlSheetFacts $X $ws $row @(, @('条件式', $cond.Search)) 34) + 1
    if ($f.Terms.Count -gt 0) {
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($t in $f.Terms) { $rows.Add(@($(if ($t.Term.Field -eq '*') { '全列' } else { $X.Rows.Cell($t.Term.Field) }), $X.Rows.CellOf($t.Term.Field, $t.Term.Value), [Cwl.SearchTerm]::ModeLabel($t.Term.Mode), [double]$t.Records, [double]$t.Occurrences, "$(if ($t.Term.CaseSensitive) { '大文字・小文字を区別する' } else { '大文字・小文字を区別しない' })$(if ($t.Timeouts) { "。制限時間超過 $($t.Timeouts) 件" })")) }
        $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn '対象列'), (New-CwlColumn '検索文字列・正規表現' 'wrap'), (New-CwlColumn '一致方法' 'center'), (New-CwlColumn '一致レコード数' 'int'), (New-CwlColumn '出現回数' 'int'), (New-CwlColumn '備考')) $rows -NoFilter -MaxLines 3 -WrapWidths @(, 44)
        $row = $t.Next
    }
    $state = if (-not $f.Spec.ExcludesEnabled) { '除外条件は一時的に無効にされています。' } else { '複数の規則に該当したログは、先頭の規則を理由として 1 回だけ除外します。' }
    $row = Add-CwlSheetSection $X $ws $row '除外条件' $state
    if ($f.Spec.Excludes.Count -gt 0) {
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($e in $f.Spec.Excludes) {
            $st = $null; foreach ($q in $f.Rules) { if ([object]::ReferenceEquals($q.Rule, $e)) { $st = $q } }
            $rows.Add(@($(if ($e.Name) { $X.Rows.Cell($e.Name) } else { '-' }), $X.Rows.Cell($e.Describe($X.Masker)), $(if ($null -eq $st) { '無効' } else { '有効' }), $(if ($st) { [double]$st.Hits } else { $null }), $(if ($st) { [double]$st.Applied } else { $null }), $(if ($st -and $st.Hits -eq 0) { '該当するログなし' } else { $null })))
        }
        $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn '名称'), (New-CwlColumn '条件' 'wrap'), (New-CwlColumn '状態' 'center'), (New-CwlColumn '該当件数' 'int'), (New-CwlColumn '除外した件数' 'int'), (New-CwlColumn '備考')) $rows -NoFilter -MaxLines 3 -WrapWidths @(, 44)
        $row = $t.Next
    }
    else { $row = Add-CwlSheetNotice $X $ws $row '除外条件の指定はありません。' }

    $row = Add-CwlSheetSection $X $ws $row '件数の内訳' '適用順序: 重複の除外 → 日時範囲 → 検索 → 除外。末尾の検算は数式で計算しています。'
    $top = $row
    $lines = @(
        @('総レコード数', [double]$s.Load.TotalRecords, '有効 + 解析不能'), @('　解析不能', [double]$s.Load.ErrorRecords, 'CSV として解釈できない、または列数が一致しないもの'), @('　有効レコード', [double]$f.Valid, '以下の 6 区分のいずれか 1 つに必ず分類'),
        @('　　重複として除外', [double]$f.Duplicate, (Get-CwlDedupLabel $cfg.dedup)), @('　　日時範囲外', [double]$f.OutOfRange, '日時・時刻の条件に合わないもの'), @('　　日時不明のため対象外', [double]$f.NoTimestamp, '日時条件を指定した場合のみ'), @('　　検索不一致', [double]$f.Unmatched, '検索条件に一致しないもの'),
        @('　　除外', [double]$f.Excluded, '検索に一致し、除外条件に該当したもの'), @('　　最終表示 (表示対象)', [double]$f.Displayed, '検索一致 − 除外'),
        @('検索一致件数', [double]$f.Matched, '除外 + 最終表示'), @('検索一致率', $(if ($null -ne $f.MatchRate) { [double]$f.MatchRate } else { $null }), "検索一致件数 ÷ 日時範囲内 $(Format-CwlCount $f.InRange) 件"), @('集計対象件数', [double]$a.Total, $X.TargetLabel),
        @('検算: 総数 = 解析不能 + 有効', $null, ''), @('検算: 有効 = 6 区分の合計', $null, ''), @('検算: 検索一致 = 除外 + 最終表示', $null, '')
    )
    $m = New-Object 'object[,]' $lines.Count, 3
    for ($i = 0; $i -lt $lines.Count; $i++) { $m[$i, 0] = "'" + $lines[$i][0]; $m[$i, 1] = $lines[$i][1]; $m[$i, 2] = if ($lines[$i][2]) { "'  " + $lines[$i][2] } else { $null } }
    $end = $top + $lines.Count - 1
    Set-CwlRange $ws "B$($top):B$end" $null 'Label'
    Set-CwlRange $ws "C$($top):C$end" $null 'FactNumber'
    Set-CwlRange $ws "D$($top):G$end" $null 'FactMuted'
    Set-CwlRange $ws "B$($top):D$end" $m
    Set-CwlRange $ws "C$($top + 10)" $null 'FactPercent'
    Set-CwlRange $ws "C$($top + 12):C$end" $null 'Check'
    [Cwl.ExcelCom]::Set($ws.Range("C$($top + 12)"), 'Formula', "=IF(C$top=C$($top+1)+C$($top+2),""一致"",""不一致"")")
    [Cwl.ExcelCom]::Set($ws.Range("C$($top + 13)"), 'Formula', "=IF(C$($top+2)=SUM(C$($top+3):C$($top+8)),""一致"",""不一致"")")
    [Cwl.ExcelCom]::Set($ws.Range("C$($top + 14)"), 'Formula', "=IF(C$($top+9)=C$($top+7)+C$($top+8),""一致"",""不一致"")")
    [Cwl.ExcelCom]::Set($ws.Range("$($top):$end"), 'RowHeight', [double]$c.Design.row.body)
    $row = Add-CwlSheetSection $X $ws ($end + 2) '集計の条件'
    $o = $a.Options
    $interval = if ($null -eq $a.Series) { '時系列の集計なし' } else { $a.Series.IntervalLabel + $(if ($a.Series.Coarsened) { ' (指定の間隔では区間数が多すぎるため変更)' } elseif ($a.Series.AutoInterval) { ' (期間の長さから自動で決定)' } else { ' (利用者が指定)' }) }
    $pct = if ($o.Percentile -eq [Cwl.PercentileMethod]::Inclusive) { '線形補間 (Excel の PERCENTILE.INC と同じ)。全測定値から計算し、近似は使用しない' } else { '最近順位法 (実在する測定値を返す)。全測定値から計算し、近似は使用しない' }
    $row = Add-CwlSheetFacts $X $ws $row @(
        @('集計対象', $X.TargetLabel), @('集計間隔', $interval), @('パーセンタイル', $pct), @('標準偏差', '標本標準偏差 (n − 1 で割る。Excel の STDEV.S と同じ)'),
        @('重複の扱い', "$(Get-CwlDedupLabel $cfg.dedup)。候補: ID 一致 $(Format-CwlCount $s.Load.DuplicateById) 件、別ファイルと内容一致 $(Format-CwlCount $s.Load.DuplicateAcrossFiles) 件、同一ファイル内の繰り返し $(Format-CwlCount $s.Load.RepeatInFile) 件"),
        @('測定値の閾値 (指標ごとの単位)', $X.Rows.Mask((Get-CwlThresholdText $s))), @('途絶候補の閾値', "$(Format-CwlNumber $a.GapThresholdSeconds '#,##0.#') 秒"),
        @('マスキング', $(if ($null -ne $X.Masker) { '適用: ' + (($X.Masker.Rules | ForEach-Object { $_.Name }) -join '、') } else { '適用なし' }))) 34
    Complete-CwlReportSheet $X $ws ($row - 1)
    return $ws
}

# ======================================================================== 03 / 04 / 05 ログ一覧

function Get-CwlLogColumns {
    <# 一覧に出力する列。前半 (Print=$true) を印刷範囲とし、残りは画面での絞り込みに使う。 #>
    param($X, [string]$Key)
    $list = New-Object 'System.Collections.Generic.List[object]'
    $add = { param($id, $name, $kind, $width, $print) $list.Add([pscustomobject]@{ Id = $id; Name = $name; Kind = $kind; Width = $width; Print = $print }) }
    & $add 'no' 'No.' 'id' 8 $true
    & $add 'time' '日時' 'date' 23 $true
    & $add 'level' 'レベル' 'center' 10 $true
    if ($Key -eq 'all') { & $add 'state' '区分' 'center' 11 $true }
    if ($Key -eq 'excluded') { & $add 'reason' '除外理由' 'text' 34 $true }
    & $add 'message' 'メッセージ' 'wrap' $(if ($Key -eq 'excluded') { 84 } else { 100 }) $true
    $hasStream = @($X.Load.Store.Sources | Where-Object { $_.Stream }).Count -gt 0
    # 印刷では右端の文字が隠れるため、実際に出力する最も長い値に合わせて幅を決める。
    $fit = { param([string[]]$Values, [double]$Min, [double]$Max) [double]$n = 0; foreach ($v in $Values) { $n = [Math]::Max($n, [Cwl.CellText]::DisplayWidth($v)) }; [Math]::Max($Min, [Math]::Min($Max, [Math]::Ceiling($n * 1.05 + 3))) }
    if ($hasStream) { & $add 'stream' 'ログストリーム' 'text' (& $fit @($X.Load.Store.Sources | ForEach-Object { $_.Stream }) 20 60) $true }
    & $add 'file' '元ファイル' 'text' (& $fit @($X.Load.Store.Files | ForEach-Object { $_.Name }) 16 40) $true
    & $add 'record' '元レコード番号' 'id' 10 $true
    & $add 'line' '元の行番号' 'id' 10 $false
    & $add 'timeText' '日時 (原文)' 'text' 26 $false
    if (@($X.Load.Store.Sources | Where-Object { $_.Group }).Count) { & $add 'group' 'ロググループ' 'text' 32 $false }
    if (@($X.Load.Store.Sources | Where-Object { $_.Container }).Count) { & $add 'container' 'コンテナ' 'text' 14 $false }
    if (@($X.Load.Store.Sources | Where-Object { $_.Task }).Count) { & $add 'task' 'タスク ID' 'text' 36 $false }
    if ($X.Load.Store.Threads.Count -gt 1) { & $add 'thread' 'スレッド' 'text' 20 $false }
    for ($i = 0; $i -lt $X.Load.Store.Rules.IdRules.Count; $i++) {
        $rule = $X.Load.Store.Rules.IdRules[$i]
        if (@($X.A.Ids | Where-Object { $_.Id -eq $rule.Id }).Count) { & $add "id:$i" $rule.Name 'text' 28 $false }
    }
    if ($X.A.HttpRecords -gt 0) { & $add 'status' 'HTTP' 'id' 7 $false }
    if (@($X.Load.Store.Files | Where-Object { $_.ColEventId -ge 0 }).Count) { & $add 'event' 'イベント ID' 'text' 30 $false }
    if (@($X.Load.Store.Files | Where-Object { $_.ColIngestion -ge 0 }).Count) { & $add 'ingestion' 'ログ取り込み時刻 (原文)' 'text' 24 $false }
    if ($X.Load.DuplicateById + $X.Load.DuplicateAcrossFiles + $X.Load.RepeatInFile -gt 0) { & $add 'dup' '重複候補' 'center' 22 $false }
    # 役割のない列 (独自のフィールド) も落とさずに出力する。
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $extra = 0
    foreach ($f in $X.Load.Store.Files) {
        if ($f.IsAggregated) { continue }
        foreach ($cl in $f.Format.Columns) {
            if ($cl.Role -ne '' -or -not $seen.Add($cl.Name)) { continue }
            if ($extra -ge 40) { $X.Notices.Add("独自の列が多いため、一覧には先頭の 40 列だけを出力しました。"); break }
            & $add "col:$($cl.Name)" $cl.Name 'text' 18 $false
            $extra++
        }
    }
    foreach ($e in @($X.Session.Config.excel.extraColumns)) { if ($e -and $seen.Add([string]$e)) { & $add "col:$e" ([string]$e) 'text' 18 $false } }
    return , $list.ToArray()
}

function Add-CwlLogSheets {
    <# ログ一覧を、1 シートの上限行数ごとに分けて出力する。From / Count は全体の中での範囲。 #>
    param($X, [string]$Key, [string]$Title, [int[]]$Seqs, [int]$From, [int]$Count, [string]$Note, [int]$PartOffset = 0)
    $c = $X.Ctx; $cfg = $X.Session.Config.excel
    $cols = Get-CwlLogColumns $X $Key
    $ids = [string[]]@($cols | ForEach-Object { $_.Id })
    $printLast = 1 + @($cols | Where-Object { $_.Print }).Count
    $messageAt = [Array]::IndexOf($ids, 'message')
    $per = [int]$cfg.maxRowsPerSheet
    $done = 0; $part = $PartOffset
    $names = New-Object 'System.Collections.Generic.List[string]'
    do {
        $take = [Math]::Min($per, $Count - $done)
        $part++
        $name = $script:SheetNames[$Key]; if ($part -gt 1) { $name += "_$part" }
        $range = if ($Seqs.Length -gt $take) { "全 $(Format-CwlCount $Seqs.Length) 件のうち $(Format-CwlCount ($From + $done + 1)) ～ $(Format-CwlCount ($From + $done + $take)) 件目。" } else { "全 $(Format-CwlCount $Seqs.Length) 件。" }
        $ws = Add-CwlReportSheet $X $Key $Title @($cols | ForEach-Object { [double]$_.Width }) ($range + $Note) $name -PrintColumns ($printLast - 1)
        $names.Add($name)
        $offset = $From + $done
        $fit = $take -le [int]$c.Design.row.detailLimit
        $provider = { param($at, $n) , $X.Rows.Rows($Seqs, $offset + $at, $n, $ids, $offset + $at + 1) }.GetNewClosure()
        $t = Add-CwlTable $c $ws 5 2 @($cols | ForEach-Object { @{ Name = $X.Rows.Mask($_.Name); Kind = $_.Kind } }) -RowProvider $provider -RowCount $take -Progress $X.Session.Progress -MaxLines $(if ($fit) { [int]$c.Design.row.maxLines } else { 1 }) -WrapWidths @(, [double]($cols[$messageAt].Width - 2))
        Complete-CwlReportSheet $X $ws $t.LastRow -FreezeRow 5 -FreezeColumn 4 -TitleFrom 1 -TitleTo 5
        $done += $take
    } while ($done -lt $Count)
    return , $names.ToArray()
}

function Add-CwlLogCategory {
    <# 一覧 1 種類分。1 ブックの上限を超える分は続きのブック、または CSV に出力する。 #>
    param($X, [string]$Key, [string]$Title, [int[]]$Seqs, [string]$Note)
    $cfg = $X.Session.Config.excel
    $limit = [int]$cfg.maxRowsPerWorkbook
    $take = [Math]::Min($limit, $Seqs.Length)
    if ($Seqs.Length -gt $limit) {
        if ($cfg.overflow -eq 'csv') { $Note += "1 冊の上限を超えるため、全件を CSV に出力しています。"; $X.CsvQueue.Add(@{ Key = $Key; Seqs = $Seqs }) }
        else { $Note += "続きは別ファイル (名前の末尾が _続き02 以降) に出力しています。"; $X.Continue.Add(@{ Key = $Key; Title = $Title; Seqs = $Seqs; From = $limit; Note = '' }) }
        $X.Notices.Add("「$Title」は $(Format-CwlCount $Seqs.Length) 件あり、1 冊の上限 ($(Format-CwlCount $limit) 件) を超えるため、$(if ($cfg.overflow -eq 'csv') { '全件を CSV に' } else { '続きを別のブックに' })分けて出力しました。")
    }
    $names = Add-CwlLogSheets $X $Key $Title $Seqs 0 $take $Note
    foreach ($n in $names) { Add-CwlToc $X $n $script:SheetNotes[$Key] }
    return $names[0]
}

# ======================================================================== 06 時系列

function Add-CwlSeriesSheet {
    param($X)
    $c = $X.Ctx; $a = $X.A; $s = $a.Series
    $w = @(24, 24, 10, 10, 10, 10, 10) + @(8, 9, 8, 9, 8, 8, 8, 8, 8, 10) + @(20)
    $ws = Add-CwlReportSheet $X 'timeseries' '時系列分析' $w $X.TargetNote
    $last = $X.Last
    if ($null -eq $s) { [void](Add-CwlSheetNotice $X $ws 5 '算出不可: 日時を持つログがないため、時系列の集計はできません。'); Complete-CwlReportSheet $X $ws 6; return $ws }
    $row = Add-CwlSheetSection $X $ws 5 '要点'
    $peak = $s.Peak; $pe = $s.PeakError
    $span = { param($b) if ($null -eq $b) { '該当なし' } else { $X.Clock.Format($b.Start, 'yyyy/MM/dd HH:mm:ss') + ' ～ ' + $X.Clock.Format($b.End, 'yyyy/MM/dd HH:mm:ss') } }
    $items = @(
        @('集計間隔', "$($s.IntervalLabel)$(if ($s.AutoInterval) { ' (自動)' })、$(Format-CwlCount $s.Buckets.Count) 区間"), @('最もログが多い時間帯', "$(& $span $peak)$(if ($peak) { " / $(Format-CwlCount $peak.Total) 件" })"), @('ERROR 系が最も多い時間帯', "$(& $span $pe)$(if ($pe) { " / $(Format-CwlCount $pe.Error) 件" })"),
        @('1 区間あたりの平均件数', "$(Format-CwlNumber $s.MeanPerBucket) 件"), @('ログのない区間', "$(Format-CwlCount $s.EmptyBuckets) 区間 (停止や障害とは限りません)"),
        @('最初 / 最後の ERROR 系', $(if ($a.Error -and $a.FirstError -ne [long]::MaxValue) { $X.Clock.Format($a.FirstError) + ' / ' + $X.Clock.Format($a.LastError) } else { '該当なし' })),
        @('ログの間隔', $(if ($null -ne $a.IntervalMedianSeconds) { "中央値 $(Format-CwlNumber $a.IntervalMedianSeconds '#,##0.000') 秒 / P95 $(Format-CwlNumber $a.IntervalP95Seconds '#,##0.000') 秒 / 最大 $(Format-CwlNumber $a.IntervalMaxSeconds '#,##0.0') 秒" } else { '算出不可' }))
    )
    if ($null -ne $a.Ingestion) {
        $d = $a.Ingestion.All
        $items += , @('ログ取り込み遅延', "平均 $(Format-CwlNumber $d.Mean '#,##0') ミリ秒 / 中央値 $(Format-CwlNumber $d.Median '#,##0') / P95 $(Format-CwlNumber $d.P95 '#,##0') / 最大 $(Format-CwlNumber $d.Max '#,##0') ミリ秒 ($(Format-CwlCount $d.Count) 件)")
    }
    $row = (Add-CwlSheetFacts $X $ws $row $items 24) + 1
    $src = Get-CwlSeriesSource $X
    $left = Get-CwlColumnLeft $ws 2; $total = (Get-CwlColumnLeft $ws ($last + 1)) - $left
    $band = Add-CwlChartBand $ws $row 235
    $h = ($total - 10) / 2
    $searched = $null -ne $X.Filter.Spec.Search
    $series1 = @(@{ Column = 1; Style = 2 }); if ($searched) { $series1 += @{ Column = 2; Style = 0; Type = 'line' } }
    [void](Add-CwlChart $c $ws $src -Title $(if ($searched) { '時系列ログ件数と検索一致件数' } else { '時系列ログ件数' }) -Subtitle $X.ChartNote -Type column -Series $series1 -Left $left -Top $band.Top -Width $h -Height 235 -CategoryTitle '時刻' -ValueTitle '件数 (件)' -NoLegend:(-not $searched))
    [void](Add-CwlChart $c $ws $src -Title 'ERROR・WARN 件数の推移' -Subtitle $X.ChartNote -Type column -Series @(@{ Column = 3; Style = 0 }, @{ Column = 4; Style = 1; Type = 'line' }) -Left ($left + $h + 10) -Top $band.Top -Width $h -Height 235 -CategoryTitle '時刻' -ValueTitle '件数 (件)')
    $band = Add-CwlChartBand $ws $band.Next 215
    [void](Add-CwlChart $c $ws $src -Title 'ログレベル別の推移' -Subtitle $X.ChartNote -Type stacked -Series @(@{ Column = 3; Style = 0 }, @{ Column = 4; Style = 1 }, @{ Column = 5; Style = 4 }) -Left $left -Top $band.Top -Width $total -Height 215 -CategoryTitle '時刻' -ValueTitle '件数 (件)' -MaxTicks 24)
    $row = Add-CwlSheetSection $X $ws $band.Next '時間帯別の件数' '各区間は開始時刻を含み、終了時刻を含みません。日時不明のログは集計から除いています。「検索一致」は、集計対象のうち検索条件に一致した件数です。'
    $cols = @((New-CwlColumn '区間の開始' 'datesec'), (New-CwlColumn '区間の終了' 'datesec'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '検索一致' 'int'), (New-CwlColumn 'ERROR 系' 'int'), (New-CwlColumn 'WARN 系' 'int'), (New-CwlColumn 'エラー率' 'pct'))
    foreach ($i in 9..0) { $cols += New-CwlColumn ([Cwl.Levels]::Name($i)) 'int' }
    $cols += New-CwlColumn '備考'
    $t = Add-CwlTable $c $ws $row 2 $cols ([Cwl.AnalysisTables]::Series($s, $X.Clock)) -Progress $X.Session.Progress
    Complete-CwlReportSheet $X $ws $t.LastRow -TitleFrom $row -TitleTo $row
    return $ws
}

# ======================================================================== 07 ログレベル

function Add-CwlLevelSheet {
    param($X)
    $c = $X.Ctx; $a = $X.A; $store = $X.Load.Store
    $ws = Add-CwlReportSheet $X 'levels' 'ログレベル分析' @(36, 12, 12, 12, 25, 25, 16) $X.TargetNote
    $last = $X.Last
    $row = Add-CwlSheetSection $X $ws 5 'ログレベル別の件数'
    $rows = New-Object 'System.Collections.Generic.List[object]'; $chart = New-Object 'System.Collections.Generic.List[object]'
    foreach ($i in 9..0) {
        $n = $a.LevelCounts[$i]
        $rows.Add(@([Cwl.Levels]::Name($i), [double]$n, $(if ($a.Total) { [double]($n / $a.Total) } else { $null }), [double]$a.LevelMatched[$i], (Get-CwlSerial $X $a.LevelFirst[$i]), (Get-CwlSerial $X $a.LevelLast[$i]), $(if ($i -ge 7) { 'ERROR 系' } elseif ($i -in 5, 6) { 'WARN 系' } elseif ($i -eq 0) { '判定不可' } else { '' })))
        if ($n -gt 0) { $chart.Add(@([Cwl.Levels]::Name($i), [double]$n)) }
    }
    $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn 'ログレベル'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '構成比' 'pct'), (New-CwlColumn '検索一致' 'int'), (New-CwlColumn '最初の時刻' 'date'), (New-CwlColumn '最後の時刻' 'date'), (New-CwlColumn '集計上の分類' 'center')) (New-CwlMatrix $rows 7)
    $row = $t.Next
    if ($chart.Count -gt 0) {
        $src = Add-CwlChartData $c 'ログレベル別件数' @('レベル', '件数') (New-CwlMatrix $chart 2)
        $height = [Math]::Max([int]150, 70 + 24 * $chart.Count)
        $band = Add-CwlChartBand $ws $row $height
        $left = Get-CwlColumnLeft $ws 2
        [void](Add-CwlChart $c $ws $src -Title 'ログレベル別の件数' -Subtitle $X.PeriodOnly -Type bar -Series @(@{ Column = 1; Style = 0 }) -Left $left -Top $band.Top -Width ((Get-CwlColumnLeft $ws ($last + 1)) - $left) -Height $height -CategoryTitle 'レベル' -ValueTitle '件数 (件)' -DataLabels -NoLegend)
        $row = $band.Next
    }
    $row = Add-CwlSheetSection $X $ws $row 'ログレベルの判定根拠' 'メッセージ中に「ERROR」という語があるだけでは ERROR と判定しません。列・JSON・既知のログ書式・利用者定義の規則から判定し、判定できないものは UNKNOWN とします。'
    $conf = [Cwl.LevelDetector]::BasisConfidence($store.Rules)
    $rows = New-Object 'System.Collections.Generic.List[object]'
    for ($i = 0; $i -lt $a.BasisCounts.Length; $i++) { if ($a.BasisCounts[$i] -gt 0) { $rows.Add(@($store.LevelBasis[$i], [double]$a.BasisCounts[$i], [double]($a.BasisCounts[$i] / $a.Total), $conf[$i])) } }
    if ($rows.Count) { $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn '判定根拠'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '構成比' 'pct'), (New-CwlColumn '確からしさ' 'center')) (New-CwlMatrix $rows 4) -NoFilter; $row = $t.Next }
    else { $row = Add-CwlSheetNotice $X $ws $row '集計対象のログがありません。' }
    Complete-CwlReportSheet $X $ws ($row - 2)
    return $ws
}

# ======================================================================== 08 エラー

function Add-CwlErrorSheet {
    param($X)
    $c = $X.Ctx; $a = $X.A
    $w = @(6, 62, 46, 12, 10, 10, 9, 9, 10, 23, 23, 13, 11, 11, 30, 90)
    $ws = Add-CwlReportSheet $X 'errors' 'エラー分析' $w '対象: ERROR 系のログ、スタックトレースを持つログ、例外クラス名を含む WARN・レベル不明のログ。出現回数の多さは原因を示すものではありません。' -PrintColumns 11
    if ($a.ErrorEvents -eq 0) { $row = Add-CwlSheetNotice $X $ws 5 '対象範囲に、エラー・例外に分類されるログはありません。' }
    else {
        $chart = New-Object 'System.Collections.Generic.List[object]'
        foreach ($e in ($a.Errors | Select-Object -First 10)) {
            $name = if ($e.ExceptionClass) { [Cwl.StackTrace]::ShortName($e.ExceptionClass) + $(if ($e.DeepestCause -and $e.DeepestCause -ne $e.ExceptionClass) { ' ← ' + [Cwl.StackTrace]::ShortName($e.DeepestCause) } else { '' }) } else { $X.Rows.MaskExcerpt($e.FirstSeq, $e.Normalized) }
            $label = [Cwl.Text]::Ellipsis([Cwl.CellText]::Normalize($name).Replace("`n", ' '), 44)
            $chart.Add(@("'$($e.Rank). $label", [double]$e.Count))
        }
        $src = Add-CwlChartData $c '頻出エラー' @('エラー', '件数') (New-CwlMatrix $chart 2)
        $height = 75 + 21 * $chart.Count
        $band = Add-CwlChartBand $ws 5 $height
        [void](Add-CwlChart $c $ws $src -Title '頻出エラーランキング (上位 10 種類)' -Subtitle $X.PeriodOnly -Type bar -Series @(@{ Column = 1; Style = 0 }) -Left (Get-CwlColumnLeft $ws 2) -Top $band.Top -Width 760 -Height $height -CategoryTitle '順位・種類' -ValueTitle '件数 (件)' -DataLabels -NoLegend)
        $note = "$(Format-CwlCount $a.ErrorKinds) 種類、$(Format-CwlCount $a.ErrorEvents) 件。ID や時間などの可変部分を置き換えて同じ種類とみなします。平均・最小間隔は同じ種類の発生時刻の差、最大連続回数は同一ストリーム内で同じ種類が連続発生した回数です。"
        if ($a.OtherErrorEvents -gt 0) { $note += "上位 $($a.Errors.Count) 種類以外の $(Format-CwlCount $a.OtherErrorEvents) 件は掲載していません (設定 analysis.topErrors で変更可能)。" }
        $row = Add-CwlSheetSection $X $ws $band.Next 'エラー・例外の種類別ランキング' $note
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($e in $a.Errors) {
            $cls = if ($e.ExceptionClass) { "$($e.ExceptionClass)$(if ($e.DeepestCause) { "`nCaused by: $($e.DeepestCause)" })" } else { '' }
            $rawSuffix = if ($e.SplitTraces -gt 0) { $conf = if ($X.A.SplitConfidence.ContainsKey($e.FirstSeq)) { $X.A.SplitConfidence[$e.FirstSeq] } else { '-' }; "`n［複数レコードに分かれたスタックトレースを関連付け: $(Format-CwlCount $e.SplitTraces) 件、最初の例の確度 $conf］" } else { $null }
            $rows.Add(@([double]$e.Rank, $X.Rows.CellExcerpt($e.FirstSeq, $e.Normalized), $X.Rows.Cell($cls), $X.Rows.Cell($e.Code), $e.LevelLabel, [double]$e.Count, [double]($e.Count / $a.ErrorEvents), [double]$e.Matched, [double]$e.Sources.Count, (Get-CwlSerial $X $e.First), (Get-CwlSerial $X $e.Last), $(if ($null -ne $e.MeanIntervalSeconds) { [double]$e.MeanIntervalSeconds } else { $null }), [double]$e.MaxRun, $(if ($e.MinInterval -ne [long]::MaxValue) { [double]($e.MinInterval / 1e7) } else { $null }), (Get-CwlSampleRef $X $e.FirstSeq), $X.Rows.CellExcerpt($e.FirstSeq, $e.Representative, 0, $false, $null, $rawSuffix)))
        }
        $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn '順位' 'int'), (New-CwlColumn 'メッセージ (正規化後)' 'wrap'), (New-CwlColumn '例外クラス / 最も下層の Caused by' 'wrap'), (New-CwlColumn 'コード' 'center'), (New-CwlColumn 'レベル' 'center'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '構成比' 'pct'), (New-CwlColumn '検索一致' 'int'), (New-CwlColumn 'ストリーム数' 'int'), (New-CwlColumn '最初の発生' 'date'), (New-CwlColumn '最後の発生' 'date'), (New-CwlColumn '平均間隔 (秒)' 'num1'), (New-CwlColumn '最大連続回数' 'int'), (New-CwlColumn '最小間隔 (秒)' 'num1'), (New-CwlColumn '最初の例 (ファイル #レコード)'), (New-CwlColumn '原文の例')) $rows -MaxLines 6 -WrapWidths @(60, 44) -HeaderLines 2
        $row = $t.Next
    }
    $row = Add-CwlSheetSection $X $ws $row '例外クラス別の件数' '1 件のログに複数の例外クラスが含まれる場合、それぞれに数えます。「最も下層」は Caused by の連鎖の末端で、根本原因とは限りません。「言及のみ」はスタックトレースを伴わない INFO などのログです。'
    if ($a.Exceptions.Count) {
        $rows = New-Object 'System.Collections.Generic.List[object]'; $n = 0
        foreach ($e in $a.Exceptions) { $n++; $rows.Add(@([double]$n, $X.Rows.Cell($e.ClassName), $X.Rows.CellExcerpt($e.SampleSeq, $e.SampleMessage), [double]$e.Deepest, [double]$e.Head, [double]$e.Records, [double]($e.Records / [Math]::Max([long]1, $a.Total)), [double]$e.CausedBy, [double]$e.Sources.Count, (Get-CwlSerial $X $e.First), (Get-CwlSerial $X $e.Last), [double]$e.Suppressed, [double]$e.Mention, (Get-CwlSampleRef $X $e.SampleSeq))) }
        $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn 'No.' 'int'), (New-CwlColumn '例外クラス'), (New-CwlColumn '例外メッセージの例' 'wrap'), (New-CwlColumn '最も下層' 'int'), (New-CwlColumn '先頭の例外' 'int'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '全体比' 'pct'), (New-CwlColumn 'Caused by' 'int'), (New-CwlColumn 'ストリーム数' 'int'), (New-CwlColumn '最初の発生' 'date'), (New-CwlColumn '最後の発生' 'date'), (New-CwlColumn 'Suppressed' 'int'), (New-CwlColumn '言及のみ' 'int'), (New-CwlColumn '例 (ファイル #レコード)')) $rows -MaxLines 3 -WrapWidths @(, 44) -HeaderLines 2
        $row = $t.Next
    }
    else { $row = Add-CwlSheetNotice $X $ws $row '例外クラス名を含むログはありません。' }
    $row = Add-CwlSheetSection $X $ws $row '事象の検出 (分析プリセット)' 'あらかじめ定義したキーワードや正規表現に一致したログを数えたものです。文字列の出現だけでは原因を確定できません。config/analysis-presets.json で追加・変更できます。'
    if ($a.Presets.Count) {
        $rows = New-Object 'System.Collections.Generic.List[object]'; $n = 0
        foreach ($p in ($a.Presets | Sort-Object -Property @{ Expression = { if ($_.Rule.Kind -eq 'error') { 0 } else { 1 } } }, @{ Expression = 'Count'; Descending = $true })) {
            $n++; $kind = switch ($p.Rule.Kind) { 'error' { '要確認' } 'start' { '起動' } 'stop' { '停止' } default { '参考' } }
            $rows.Add(@([double]$n, $X.Rows.Cell("$($p.Rule.Name)`n$($p.Rule.Note)"), $X.Rows.Cell("$($p.Rule.Category)`n例: $(Get-CwlSampleRefRaw $X $p.SampleSeq)"), $kind, [double]$p.ErrorLevel, [double]$p.Count, [double]($p.Count / [Math]::Max([long]1, $a.Total)), [double]$p.Matched, [double]$p.Sources.Count, (Get-CwlSerial $X $p.First), (Get-CwlSerial $X $p.Last)))
        }
        $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn 'No.' 'int'), (New-CwlColumn '事象と確認の観点' 'wrap'), (New-CwlColumn '分類・例 (ファイル #レコード)' 'wrap'), (New-CwlColumn '性質' 'center'), (New-CwlColumn 'ERROR 系' 'int'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '全体比' 'pct'), (New-CwlColumn '検索一致' 'int'), (New-CwlColumn 'ストリーム数' 'int'), (New-CwlColumn '最初の発生' 'date'), (New-CwlColumn '最後の発生' 'date')) $rows -MaxLines 6 -WrapWidths @(60, 44) -HeaderLines 2
        $row = $t.Next
    }
    else { $row = Add-CwlSheetNotice $X $ws $row 'プリセットに該当するログはありません。' }
    Complete-CwlReportSheet $X $ws ($row - 2)
    return $ws
}

# ======================================================================== 09 / 10 ストリーム・タスク

function Get-CwlEntityChartHeight {
    <# 棒の数に応じたグラフの高さ。題名・軸・凡例の分を確保し、棒が少なくてもつぶれないようにする。 #>
    param([int]$Bars, [string]$Mode)
    $n = [Math]::Min([int]15, $Bars)
    if ($Mode -eq 'error') { return [Math]::Max([int]150, 88 + 20 * $n) }
    return [Math]::Max([int]185, 112 + 20 * $n)
}

function Add-CwlEntityChart {
    param($X, $Sheet, [double]$Top, [object[]]$Items, [string]$Title, [string]$Mode, [double]$Left, [double]$Width, [string]$Category)
    $list = @($Items | Select-Object -First 15)
    if ($list.Count -eq 0) { return }
    $data = New-Object 'System.Collections.Generic.List[object]'
    foreach ($e in $list) {
        $n = if ($e.Name) { $e.Name } else { '(情報なし)' }
        if ($n.Length -gt 40) { $n = $n.Substring(0, 16) + '…' + $n.Substring($n.Length - 22) }
        if ($Mode -eq 'error') { $data.Add(@($X.Rows.Cell($n), [double]$e.Error)) } else { $data.Add(@($X.Rows.Cell($n), [double]$e.Error, [double]$e.Warn, [double]($e.Total - $e.Error - $e.Warn))) }
    }
    $height = Get-CwlEntityChartHeight $list.Count $Mode
    if ($Mode -eq 'error') {
        $src = Add-CwlChartData $X.Ctx $Title @($Category, 'ERROR 件数') (New-CwlMatrix $data 2)
        [void](Add-CwlChart $X.Ctx $Sheet $src -Title $Title -Subtitle $X.PeriodOnly -Type bar -Series @(@{ Column = 1; Style = 0 }) -Left $Left -Top $Top -Width $Width -Height $height -CategoryTitle $Category -ValueTitle '件数 (件)' -DataLabels -NoLegend)
    }
    else {
        $src = Add-CwlChartData $X.Ctx $Title @($Category, 'ERROR 系', 'WARN 系', 'その他') (New-CwlMatrix $data 4)
        [void](Add-CwlChart $X.Ctx $Sheet $src -Title $Title -Subtitle $X.PeriodOnly -Type stackedbar -Series @(@{ Column = 1; Style = 0 }, @{ Column = 2; Style = 1 }, @{ Column = 3; Style = 4 }) -Left $Left -Top $Top -Width $Width -Height $height -CategoryTitle $Category -ValueTitle '件数 (件)')
    }
}

function Get-CwlEntityRow {
    param($X, $E, [int]$No, [string]$Kind)
    $name = if ($E.Name) { $X.Rows.Cell($E.Name) } else { '(ストリーム情報なし)' }
    $second = switch ($Kind) { 'container' { $E.Role } default { $E.Container } }
    $extra = if ($Kind -eq 'stream') { $E.Group } else { "$($E.Streams) 本$(if ($E.Starts) { "、起動 $($E.Starts)" })$(if ($E.Stops) { "、停止 $($E.Stops)" })" }
    return @([double]$No, $name, $X.Rows.Cell($second), [double]$E.Total, [double]$E.LogShare, [double]$E.Matched, [double]$E.Error, [double]$E.Warn, $(if ($null -ne $E.ErrorRate) { [double]$E.ErrorRate } else { $null }), $(if ($null -ne $E.ErrorShare) { [double]$E.ErrorShare } else { $null }), $(if ($null -ne $E.Bias) { [double]$E.Bias } else { $null }), (Get-CwlSerial $X $E.First), (Get-CwlSerial $X $E.Last), $(if ($E.MaxGapTicks -gt 0) { [double]($E.MaxGapTicks / 1e7) } else { $null }), $X.Rows.Cell($extra))
}

$script:EntityColumns = @((New-CwlColumn '件数' 'int'), (New-CwlColumn '構成比' 'pct'), (New-CwlColumn '検索一致' 'int'), (New-CwlColumn 'ERROR 系' 'int'), (New-CwlColumn 'WARN 系' 'int'), (New-CwlColumn 'エラー率' 'pct'), (New-CwlColumn 'ERROR 構成比' 'pct'), (New-CwlColumn '偏り倍率' 'num'), (New-CwlColumn '最初のログ' 'date'), (New-CwlColumn '最後のログ' 'date'), (New-CwlColumn '最大間隔 (秒)' 'num1'))

function Add-CwlStreamSheet {
    param($X)
    $c = $X.Ctx; $a = $X.A
    $w = @(6, 56, 14, 10, 10, 10, 10, 10, 10, 11, 10, 23, 23, 12, 36)
    $ws = Add-CwlReportSheet $X 'streams' 'ログストリーム分析' $w "$($X.TargetNote) 偏り倍率 = ERROR 構成比 ÷ ログ件数の構成比 (1 を超えるほど、ログ量の割にエラーが多い)。" -PrintColumns 13
    if (@($a.Streams | Where-Object { $_.Name }).Count -eq 0) { [void](Add-CwlSheetNotice $X $ws 5 '算出不可: CSV にログストリームの列がないため、ストリーム別の集計はできません。Logs Insights では「fields @timestamp, @message, @logStream, @log」のように列を指定して出力してください。'); Complete-CwlReportSheet $X $ws 6; return $ws }
    $byCount = @($a.Streams | Sort-Object -Property @{ Expression = 'Total'; Descending = $true }, Name)
    $band = Add-CwlChartBand $ws 5 (Get-CwlEntityChartHeight $byCount.Count 'stacked')
    Add-CwlEntityChart $X $ws $band.Top $byCount "ログストリーム別の件数$(if ($byCount.Count -gt 15) { ' (上位 15 本)' })" 'stacked' (Get-CwlColumnLeft $ws 2) 860 'ログストリーム'
    $row = Add-CwlSheetSection $X $ws $band.Next 'ログストリーム別の集計' 'ERROR 系の多い順。最大間隔は、同じストリームの中でログが途切れた最長の時間です。'
    $rows = New-Object 'System.Collections.Generic.List[object]'; $i = 0
    foreach ($e in $a.Streams) { $i++; $rows.Add((Get-CwlEntityRow $X $e $i 'stream')) }
    $cols = @((New-CwlColumn 'No.' 'int'), (New-CwlColumn 'ログストリーム'), (New-CwlColumn 'コンテナ')) + $script:EntityColumns + @(, (New-CwlColumn 'ロググループ'))
    $t = Add-CwlTable $c $ws $row 2 $cols (New-CwlMatrix $rows 15) -HeaderLines 2
    Complete-CwlReportSheet $X $ws $t.LastRow -TitleFrom $row -TitleTo $row
    return $ws
}

function Add-CwlTaskSheet {
    param($X)
    $c = $X.Ctx; $a = $X.A
    $w = @(6, 46, 30, 10, 10, 10, 10, 10, 10, 11, 10, 23, 23, 12, 26)
    $ws = Add-CwlReportSheet $X 'tasks' 'ECS タスク・コンテナ分析' $w "$($X.TargetNote) タスク ID はログストリーム名の書式などから識別しています。タスクの状態 (起動・停止・ヘルスチェックの結果) はログだけでは判定できません。" -PrintColumns 13
    if ($a.Tasks.Count -eq 0 -and $a.Containers.Count -eq 0) { [void](Add-CwlSheetNotice $X $ws 5 '算出不可: タスク ID・コンテナ名を識別できるログストリーム名または列がありません (ECS の awslogs ドライバーでは「プレフィックス/コンテナ名/タスクID」の形になります)。'); Complete-CwlReportSheet $X $ws 6; return $ws }
    $byErr = @($a.Tasks | Where-Object { $_.Error -gt 0 }); $byCon = @($a.Containers | Sort-Object -Property @{ Expression = 'Total'; Descending = $true }, Name)
    $h = [Math]::Max((Get-CwlEntityChartHeight $byErr.Count 'error'), (Get-CwlEntityChartHeight $byCon.Count 'stacked'))
    $band = Add-CwlChartBand $ws 5 $h
    $left = Get-CwlColumnLeft $ws 2
    if ($byErr.Count) { Add-CwlEntityChart $X $ws $band.Top $byErr 'ECS タスク別の ERROR 件数' 'error' $left 560 'タスク ID' }
    if ($byCon.Count) { Add-CwlEntityChart $X $ws $band.Top $byCon 'コンテナ別のログ件数' 'stacked' $(if ($byErr.Count) { $left + 575 } else { $left }) 560 'コンテナ' }
    $row = $band.Next
    if ($a.Tasks.Count) {
        $row = Add-CwlSheetSection $X $ws $row 'ECS タスク別の集計' 'ERROR 系の多い順。起動・停止はログの文言から数えた参考値です。'
        $rows = New-Object 'System.Collections.Generic.List[object]'; $i = 0
        foreach ($e in $a.Tasks) { $i++; $rows.Add((Get-CwlEntityRow $X $e $i 'task')) }
        $t = Add-CwlTable $c $ws $row 2 (@((New-CwlColumn 'No.' 'int'), (New-CwlColumn 'タスク ID'), (New-CwlColumn 'コンテナ')) + $script:EntityColumns + @(, (New-CwlColumn 'ストリーム・起動停止'))) (New-CwlMatrix $rows 15) -HeaderLines 2
        $row = $t.Next
    }
    if ($a.Containers.Count) {
        $row = Add-CwlSheetSection $X $ws $row 'コンテナ別の集計'
        $rows = New-Object 'System.Collections.Generic.List[object]'; $i = 0
        foreach ($e in $a.Containers) { $i++; $rows.Add((Get-CwlEntityRow $X $e $i 'container')) }
        $t = Add-CwlTable $c $ws $row 2 (@((New-CwlColumn 'No.' 'int'), (New-CwlColumn 'コンテナ名'), (New-CwlColumn '役割 (名前からの推定)')) + $script:EntityColumns + @(, (New-CwlColumn 'ストリーム・起動停止'))) (New-CwlMatrix $rows 15) -HeaderLines 2
        $row = $t.Next
    }
    Complete-CwlReportSheet $X $ws ($row - 2)
    return $ws
}

# ======================================================================== 11 性能

function Add-CwlPerformanceSheet {
    param($X)
    $c = $X.Ctx; $a = $X.A
    $w = @(34, 16, 8, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11)
    $ws = Add-CwlReportSheet $X 'performance' '性能分析' $w "$($X.TargetNote) ログ件数はリクエスト件数や TPS ではありません。"
    $last = $X.Last
    $row = Add-CwlSheetSection $X $ws 5 '測定値の統計' '時間はミリ秒に換算しています。「閾値超過」は設定した閾値より大きい測定値の件数です (閾値ちょうどは含みません)。標準偏差は測定値が 2 件以上ある場合に算出します。'
    if ($a.Metrics.Count -eq 0) {
        $why = if ($X.Load.HasAggregates) { '算出不可: 個々の測定値が含まれていません。集計済み CSV の値から P95 や P99 を正確に求めることはできません (CSV 内の値は集計結果のシートに記載)。' } else { '算出不可: 処理時間などの測定値がログから見つかりませんでした。列名や書式が独自の場合は、列マッピングで分析対象の数値列を指定してください。' }
        $row = Add-CwlSheetNotice $X $ws $row $why
    }
    else {
        $rows = New-Object 'System.Collections.Generic.List[object]'
        $v = { param($number) if ($null -eq $number) { $null } else { [double]$number } }
        foreach ($m in $a.Metrics) { $d = $m.All; $rows.Add(@($X.Rows.Cell($m.Rule.Name), $m.Rule.Category, $m.Rule.Unit, [double]$d.Count, (& $v $d.Min), (& $v $d.Mean), (& $v $d.Median), (& $v $d.P90), (& $v $d.P95), (& $v $d.P99), (& $v $d.Max), (& $v $d.StdDev), $(if ($d.Threshold -gt 0) { [double]$d.Threshold } else { $null }), $(if ($d.Threshold -gt 0) { [double]$d.OverThreshold } else { $null }), (& $v $d.OverRate), [double]$m.UnitAssumed)) }
        $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn '指標'), (New-CwlColumn '分類'), (New-CwlColumn '単位' 'center'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '最小' 'num1'), (New-CwlColumn '平均' 'num1'), (New-CwlColumn '中央値' 'num1'), (New-CwlColumn 'P90' 'num1'), (New-CwlColumn 'P95' 'num1'), (New-CwlColumn 'P99' 'num1'), (New-CwlColumn '最大' 'num1'), (New-CwlColumn '標準偏差' 'num1'), (New-CwlColumn '閾値' 'num1'), (New-CwlColumn '閾値超過' 'int'), (New-CwlColumn '超過率' 'pct'), (New-CwlColumn '単位を仮定' 'int')) (New-CwlMatrix $rows 16)
        $row = $t.Next
        $main = $X.Findings.MainMetric; if ($null -eq $main) { $main = $a.Metrics[0] }
        $left = Get-CwlColumnLeft $ws 2; $total = (Get-CwlColumnLeft $ws ($last + 1)) - $left; $half = ($total - 10) / 2
        $unit = $main.Rule.Unit; $mname = $X.Rows.Mask($main.Rule.Name)
        if ($null -ne $a.Series -and $main.Buckets.Count -gt 0) {
            $band = Add-CwlChartBand $ws $row 230
            $merged = $false
            $fmt = [Cwl.AnalysisTables]::LabelFormat($a.RangeEnd - $a.RangeStart, $a.Series.IntervalTicks)
            $data = [Cwl.AnalysisTables]::MetricChart($main, $X.Clock, $fmt, 200, [ref]$merged)
            $src = Add-CwlChartData $c "$($mname)の推移" @('時刻', '平均', 'P95', '最大') $data
            $sub = "$($X.PeriodOnly) / $($a.Series.IntervalLabel)ごと" + $(if ($merged) { ' (表示のため区間を結合。P95 は結合した区間の最大)' } else { '' })
            [void](Add-CwlChart $c $ws $src -Title "$($mname)の推移" -Subtitle $sub -Type line -Series @(@{ Column = 1; Style = 0 }, @{ Column = 2; Style = 1 }, @{ Column = 3; Style = 2 }) -Left $left -Top $band.Top -Width $total -Height 230 -CategoryTitle '時刻' -ValueTitle "時間 ($unit)" -MaxTicks 20)
            $row = $band.Next
        }
        $band = Add-CwlChartBand $ws $row 235
        $timed = @($a.Metrics | Where-Object { $_.Rule.IsTime -and $_.Rule.Id -ne 'timeoutElapsed' } | Select-Object -First 5)
        if ($timed.Count) {
            $pd = New-Object 'object[,]' 5, ($timed.Count + 1)
            $labels = @('中央値', 'P90', 'P95', 'P99', '最大'); $heads = @('指標') + @($timed | ForEach-Object { $X.Rows.Mask($_.Rule.Name) })
            for ($i = 0; $i -lt 5; $i++) { $pd[$i, 0] = $labels[$i]; for ($k = 0; $k -lt $timed.Count; $k++) { $d = $timed[$k].All; $pd[$i, ($k + 1)] = [double]@($d.Median, $d.P90, $d.P95, $d.P99, $d.Max)[$i] } }
            $src = Add-CwlChartData $c 'パーセンタイル比較' $heads $pd
            $ser = @(); for ($k = 0; $k -lt $timed.Count; $k++) { $ser += @{ Column = $k + 1; Style = $k } }
            [void](Add-CwlChart $c $ws $src -Title 'パーセンタイルの比較' -Subtitle $X.PeriodOnly -Type column -Series $ser -Left $left -Top $band.Top -Width $half -Height 235 -CategoryTitle '統計値' -ValueTitle '時間 (ms)')
        }
        $hd = New-Object 'System.Collections.Generic.List[object]'
        foreach ($b in $main.Histogram) { $hd.Add(@("'$($b.Label)", [double]$b.Count)) }
        $src = Add-CwlChartData $c "$($mname)の分布" @("区間 ($unit)", '件数') (New-CwlMatrix $hd 2)
        [void](Add-CwlChart $c $ws $src -Title "$($mname)の分布" -Subtitle "$($X.PeriodOnly) / $(Format-CwlCount $main.All.Count) 件" -Type column -Series @(@{ Column = 1; Style = 0 }) -Left $(if ($timed.Count) { $left + $half + 10 } else { $left }) -Top $band.Top -Width $half -Height 235 -CategoryTitle "区間 ($unit、下限以上・上限未満)" -ValueTitle '件数 (件)' -DataLabels -NoLegend -MaxTicks 30)
        $row = $band.Next

        if ($main.Slowest.Count) {
            $row = Add-CwlSheetSection $X $ws $row "$($mname)が大きいログ (上位 $($main.Slowest.Count) 件)"
            $rows = New-Object 'System.Collections.Generic.List[object]'; $i = 0
            foreach ($p in $main.Slowest) { $i++; $r = $X.Rows.Record($p.Key); $rows.Add(@((Get-CwlSampleRef $X $p.Key), $X.Rows.Cell($r.Source.Container), [double]$i, [double]$p.Value, $X.Rows.CellExcerpt($p.Key, $r.Message, 400, $true))) }
            # メッセージは右側の空いた列にはみ出して表示する (結合はしない)。
            $extend = $true
            $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn '元の位置 (ファイル #レコード)'), (New-CwlColumn 'コンテナ'), (New-CwlColumn '順位' 'int'), (New-CwlColumn "値 ($unit)" 'num1'), (New-CwlColumn 'メッセージ')) $rows -NoFilter -Extend:$extend
            $row = $t.Next
        }
        if ($main.Buckets.Count -gt 0) {
            $limit = 2000
            $row = Add-CwlSheetSection $X $ws $row "時間帯別の$mname" $(if ($main.Buckets.Count -gt $limit) { "先頭の $limit 区間を掲載 (全 $(Format-CwlCount $main.Buckets.Count) 区間)" } else { '測定値のない区間は省いています。' })
            $all = [Cwl.AnalysisTables]::MetricBuckets($main, $X.Clock, $null)
            $n = [Math]::Min($limit, $all.GetLength(0)); $m = New-Object 'object[,]' $n, 6
            for ($i = 0; $i -lt $n; $i++) { $m[$i, 0] = $all[$i, 0]; $m[$i, 1] = $all[$i, 1]; $m[$i, 2] = $unit; $m[$i, 3] = $all[$i, 2]; $m[$i, 4] = $all[$i, 3]; $m[$i, 5] = $all[$i, 4] }
            $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn '区間の開始' 'datesec'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '単位' 'center'), (New-CwlColumn '平均' 'num1'), (New-CwlColumn 'P95' 'num1'), (New-CwlColumn '最大' 'num1')) $m
            $row = $t.Next
        }
    }
    $row = Add-CwlSheetSection $X $ws $row 'HTTP ステータス' 'ログに記録されたステータスを数えたものです。同じリクエストがフロントとバックの両方に記録される場合は重複します。'
    if ($a.HttpRecords -gt 0) {
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($k in $a.HttpStatus.Keys) { $rows.Add(@("HTTP $k", $(if ($k -ge 500) { 'サーバーエラー' } elseif ($k -ge 400) { 'クライアントエラー' } elseif ($k -ge 300) { 'リダイレクト' } elseif ($k -ge 200) { '成功' } else { '情報' }), "$([Math]::Floor($k / 100))xx", [double]$a.HttpStatus[$k], [double]($a.HttpStatus[$k] / $a.HttpRecords))) }
        $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn 'ステータス'), (New-CwlColumn '分類'), (New-CwlColumn '区分' 'center'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '構成比' 'pct')) $rows -NoFilter
        $row = $t.Next
    }
    else { $row = Add-CwlSheetNotice $X $ws $row '算出不可: HTTP ステータスを持つログがありません。' }
    $row = Add-CwlSheetSection $X $ws $row 'リクエスト件数'
    $rid = @($a.Ids | Where-Object { $_.Id -eq 'requestId' })
    $items = @(
        @('アクセスログ形式のレコード', $(if ($a.AccessLogRecords) { "$(Format-CwlCount $a.AccessLogRecords) 件 (メソッド・パス・ステータス、またはステータスの列を持つもの)" } else { '算出不可 (該当するログがありません)' })),
        @('重複を除いた Request ID', $(if ($rid.Count) { "$(Format-CwlCount $rid[0].Distinct) 種類 (Request ID を持つログ $(Format-CwlCount $rid[0].Records) 件)" } else { '算出不可 (Request ID を持つログがありません)' })), @('TPS', '算出不可 (ログの件数はリクエスト件数と一致するとは限らないため)'))
    $row = Add-CwlSheetFacts $X $ws $row $items 34
    if ($a.GcRecords -gt 0) {
        $row = Add-CwlSheetSection $X $ws ($row + 1) 'GC ログの基本分析' 'ヒープ使用量の増加だけではメモリリークと判断できません。'
        $gp = @($a.Metrics | Where-Object { $_.Rule.Id -eq 'gcPause' })[0]; $gh = @($a.Metrics | Where-Object { $_.Rule.Id -eq 'gcHeapAfter' }); $fg = @($a.Presets | Where-Object { $_.Rule.Id -eq 'fullGc' })
        $sum = [double]$gp.All.Mean * $gp.All.Count
        $items = @(@('GC による停止', "$(Format-CwlCount $gp.All.Count) 回、合計 $(Format-CwlNumber ($sum / 1000) '#,##0.00') 秒、最大 $(Format-CwlNumber $gp.All.Max '#,##0.0') ms"), @('Full GC に関するログ', $(if ($fg.Count) { "$(Format-CwlCount $fg[0].Count) 件" } else { '0 件' })))
        if ($gh.Count) { $items += , @('GC 後のヒープ使用量', "最小 $(Format-CwlNumber $gh[0].All.Min '#,##0') MB / 最大 $(Format-CwlNumber $gh[0].All.Max '#,##0') MB。前半の平均 $(if ($null -ne $gh[0].FirstHalf.Mean) { Format-CwlNumber $gh[0].FirstHalf.Mean '#,##0' } else { '-' }) MB、後半の平均 $(if ($null -ne $gh[0].SecondHalf.Mean) { Format-CwlNumber $gh[0].SecondHalf.Mean '#,##0' } else { '-' }) MB") }
        $row = Add-CwlSheetFacts $X $ws $row $items 34
    }
    Complete-CwlReportSheet $X $ws ($row - 1)
    return $ws
}

# ======================================================================== 12 相関

function Add-CwlCorrelationSheet {
    param($X)
    $c = $X.Ctx; $a = $X.A
    $w = @(7, 14, 38, 11, 23, 10, 78, 20, 10, 42)
    $ws = Add-CwlReportSheet $X 'correlation' '相関分析' $w '同じ識別子を持つログ、または時刻の近いログを並べたものです。因果関係を示すものではありません。検索条件に関係なく、日時範囲内のログ (除外分を除く) から探しています。' -PrintColumns 9
    $row = Add-CwlSheetSection $X $ws 5 '識別子の記録状況'
    if ($a.Ids.Count) {
        $rows = New-Object 'System.Collections.Generic.List[object]'; $i = 0
        foreach ($d in $a.Ids) { $i++; $rows.Add(@([double]$i, $d.Name, [double]$d.Distinct, [double]$d.Records)) }
        $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn 'No.' 'int'), (New-CwlColumn '識別子'), (New-CwlColumn '重複を除いた種類数' 'int'), (New-CwlColumn 'レコード数' 'int')) (New-CwlMatrix $rows 4) -NoFilter
        $row = $t.Next
    }
    else { $row = Add-CwlSheetNotice $X $ws $row 'Request ID・Trace ID などの識別子を持つログが見つかりませんでした。' }
    $row = Add-CwlSheetSection $X $ws $row '関連付けの起点' '利用者が指定した識別子と、ERROR 系のログが持つ識別子 (エラー件数の多い順) です。'
    $found = @($a.Correlations)
    if ($found.Count) {
        $rows = New-Object 'System.Collections.Generic.List[object]'; $i = 0
        foreach ($g in $found) {
            $i++
            $note = if ($g.Total -eq 0) { '該当するログなし' } elseif ($g.Truncated) { "先頭の $($g.Seqs.Count) 件を下の一覧に掲載" } else { '' }
            $rows.Add(@([double]$i, $(if ($g.IdName) { $g.IdName } else { '-' }), $X.Rows.CellOf($g.IdType, $g.Value), [double]$g.Total, (Get-CwlSerial $X $g.First), [double]$g.Errors, "$($g.Origin)。ログストリーム $($g.Sources.Count) 本$(if ($null -ne $g.SpanSeconds) { "、最初から最後まで $(Format-CwlDuration $g.SpanSeconds)" })$(if ($note) { "。$note" })"))
        }
        $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn '組' 'int'), (New-CwlColumn '識別子'), (New-CwlColumn '値'), (New-CwlColumn '関連ログ' 'int'), (New-CwlColumn '最初の時刻' 'date'), (New-CwlColumn 'ERROR' 'int'), (New-CwlColumn '概要')) (New-CwlMatrix $rows 7) -NoFilter
        $row = $t.Next
        if (@($found | Where-Object { $_.Seqs.Count }).Count) {
            $row = Add-CwlSheetSection $X $ws $row '関連ログ (時刻順)' '「組」で絞り込むと、1 つの処理の流れを確認できます。'
            $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn '組' 'int'), (New-CwlColumn '識別子'), (New-CwlColumn '値'), (New-CwlColumn '経過 (ms)' 'int'), (New-CwlColumn '日時' 'date'), (New-CwlColumn 'レベル' 'center'), (New-CwlColumn 'メッセージ' 'wrap'), (New-CwlColumn '元ファイル'), (New-CwlColumn '元レコード番号' 'id'), (New-CwlColumn 'ログストリーム')) ([Cwl.AnalysisTables]::CorrelationRows($a, $X.Rows, $X.Clock)) -MaxLines 5 -WrapWidths @(, 76) -HeaderLines 2
            $row = $t.Next
        }
    }
    else { $row = Add-CwlSheetNotice $X $ws $row '起点となる識別子がありません (ERROR 系のログがないか、ERROR 系のログに識別子が含まれていません)。' }
    foreach ($fc in $a.Focuses) {
        $row = Add-CwlSheetSection $X $ws $row "基準時刻 $($X.Clock.Format($fc.Center)) の前後 $(Format-CwlDuration $fc.WindowSeconds)のログ" "$(Format-CwlCount $fc.Total) 件$(if ($fc.Total -gt $fc.Seqs.Count) { " (先頭の $($fc.Seqs.Count) 件を掲載)" })。時刻が近いことだけを条件に抽出しており、関連があるとは限りません。"
        if ($fc.Seqs.Count -eq 0) { $row = Add-CwlSheetNotice $X $ws $row '該当するログはありません。'; continue }
        $raw = $X.Rows.Rows($fc.Seqs, 0, $fc.Seqs.Count, [string[]]@('no', 'container', 'task', 'no', 'time', 'level', 'message', 'file', 'record', 'stream'), 1)
        for ($i = 0; $i -lt $fc.Seqs.Count; $i++) { $raw[$i, 3] = [double](($X.Load.Store.Index[$fc.Seqs[$i]].UtcTicks - $fc.Center) / 10000) }
        $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn 'No.' 'int'), (New-CwlColumn 'コンテナ'), (New-CwlColumn 'タスク ID'), (New-CwlColumn '基準との差 (ms)' 'int'), (New-CwlColumn '日時' 'date'), (New-CwlColumn 'レベル' 'center'), (New-CwlColumn 'メッセージ' 'wrap'), (New-CwlColumn '元ファイル'), (New-CwlColumn '元レコード番号' 'id'), (New-CwlColumn 'ログストリーム')) $raw -MaxLines 5 -WrapWidths @(, 76) -HeaderLines 2
        $row = $t.Next
    }
    Complete-CwlReportSheet $X $ws ($row - 2)
    return $ws
}

# ======================================================================== 13 異常検知

function Get-CwlPeriodNote {
    <# 期間や試験の比較表に載せる補足 (エラー率と主な性能指標)。 #>
    param($X, $ErrorRate, $Distribution)
    $t = "エラー率 $(Format-CwlPercent $ErrorRate)"
    if ($null -ne $Distribution -and $Distribution.Count) {
        $d = $Distribution
        $t += "、$($X.Rows.Mask($X.Findings.MainMetric.Rule.Name)) 平均 $(Format-CwlNumber $d.Mean) / 中央値 $(Format-CwlNumber $d.Median) / P95 $(Format-CwlNumber $d.P95) / P99 $(Format-CwlNumber $d.P99) / 最大 $(Format-CwlNumber $d.Max) ms ($(Format-CwlCount $d.Count) 件)"
    }
    return $t
}

function Add-CwlAnomalySheet {
    param($X)
    $c = $X.Ctx; $a = $X.A
    $w = @(24, 24, 23, 23, 13, 13, 13, 8, 74)
    $ws = Add-CwlReportSheet $X 'anomaly' '異常検知・傾向分析' $w '統計的な条件で抽出した候補です。障害や原因の確定ではありません。'
    $row = Add-CwlSheetSection $X $ws 5 '異常候補' '連続する区間は 1 つの期間にまとめ、値は最大の区間のものを示します。'
    if ($a.Anomalies.Count) {
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($an in $a.Anomalies) { $rows.Add(@("$($an.Kind): $($an.Metric)", $an.Method, (Get-CwlSerial $X $an.From), (Get-CwlSerial $X $an.To), [double]$an.Value, $(if ($null -ne $an.Baseline) { [double]$an.Baseline } else { $null }), $(if ($null -ne $an.Limit) { [double]$an.Limit } else { $null }), $an.Unit, $X.Rows.Cell($(if ($an.Subject) { "$($an.Subject): " } else { '' }) + $an.Note))) }
        $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn '種類'), (New-CwlColumn '判定方法'), (New-CwlColumn '開始' 'datesec'), (New-CwlColumn '終了' 'datesec'), (New-CwlColumn '値' 'num3'), (New-CwlColumn '通常の値' 'num3'), (New-CwlColumn '基準値' 'num3'), (New-CwlColumn '単位' 'center'), (New-CwlColumn '補足' 'wrap')) (New-CwlMatrix $rows 9) -MaxLines 3 -WrapWidths @(, 72)
        $row = $t.Next
    }
    else { $row = Add-CwlSheetNotice $X $ws $row '条件に該当する異常候補はありません。' }
    $row = Add-CwlSheetSection $X $ws $row '判定方法と実施状況' '標本数やばらつきが不足している場合は判定せず、その理由を示します。'
    $rows = New-Object 'System.Collections.Generic.List[object]'
    foreach ($m in $a.AnomalyMethods) { $rows.Add(@($m.Metric, $m.Method, $m.Status, [double]$m.Candidates, $(if ($m.Samples) { [double]$m.Samples } else { $null }), $(if ($null -ne $m.Baseline) { [double]$m.Baseline } else { $null }), $(if ($null -ne $m.Limit) { [double]$m.Limit } else { $null }), $m.Unit, $X.Rows.Cell($m.Detail))) }
    $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn '対象'), (New-CwlColumn '判定方法'), (New-CwlColumn '実施状況' 'center'), (New-CwlColumn '候補の期間数' 'int'), (New-CwlColumn '標本数' 'int'), (New-CwlColumn '通常の値' 'num3'), (New-CwlColumn '基準値' 'num3'), (New-CwlColumn '単位' 'center'), (New-CwlColumn '条件・理由' 'wrap')) $rows -NoFilter -MaxLines 2 -WrapWidths @(, 72)
    $row = $t.Next
    if ($null -ne $a.FirstHalf -and $a.RangeStart -lt $a.RangeEnd) {
        $row = Add-CwlSheetSection $X $ws $row '期間の前半と後半の比較' '分析対象期間を時間で 2 等分しました。中間時刻のログは後半に含め、日時不明のログは比較から除きます。'
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($h in $a.FirstHalf, $a.SecondHalf) { $rows.Add(@($h.Name, "$(Format-CwlCount $h.Total) 件", (Get-CwlSerial $X $h.From), (Get-CwlSerial $X $h.To), [double]$h.Error, [double]$h.Warn, $(if ($null -ne $h.PerMinute) { [double]$h.PerMinute } else { $null }), '件/分', (Get-CwlPeriodNote $X $h.ErrorRate $(if ($null -eq $X.Findings.MainMetric) { $null } elseif ($h.Name -eq '前半') { $X.Findings.MainMetric.FirstHalf } else { $X.Findings.MainMetric.SecondHalf })))) }
        $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn '期間'), (New-CwlColumn '件数'), (New-CwlColumn '開始' 'datesec'), (New-CwlColumn '終了' 'datesec'), (New-CwlColumn 'ERROR 系' 'int'), (New-CwlColumn 'WARN 系' 'int'), (New-CwlColumn '1 分あたり' 'num1'), (New-CwlColumn '単位' 'center'), (New-CwlColumn '補足' 'wrap')) (New-CwlMatrix $rows 9) -NoFilter -MaxLines 3 -WrapWidths @(, 72)
        $row = $t.Next
    }
    $row = Add-CwlSheetSection $X $ws $row 'ファイル・試験の比較' '試験ラベル (指定がなければファイル名) ごとに比較したものです。期間や負荷条件が異なる場合、件数の差をそのまま性能差とみなすことはできません。'
    if ($a.Labels.Count -ge 2) {
        $main = $X.Findings.MainMetric
        $rows = New-Object 'System.Collections.Generic.List[object]'; $cd = New-Object 'System.Collections.Generic.List[object]'
        foreach ($l in $a.Labels) {
            $d = $null; if ($null -ne $main -and $main.ByLabel.ContainsKey($l.Name)) { $d = $main.ByLabel[$l.Name] }
            $rows.Add(@($X.Rows.Cell($l.Name), "$(Format-CwlCount $l.Total) 件 ($($l.Files) ファイル)", (Get-CwlSerial $X $l.From), (Get-CwlSerial $X $l.To), [double]$l.Error, [double]$l.Warn, $(if ($null -ne $l.PerMinute) { [double]$l.PerMinute } else { $null }), '件/分', (Get-CwlPeriodNote $X $l.ErrorRate $d)))
            if ($cd.Count -lt 12) { $name = $X.Rows.Cell([Cwl.Text]::Ellipsis($l.Name, 24)); if ($null -ne $d -and $d.Count) { $cd.Add(@($name, [double]$d.Mean, [double]$d.P95, [double]$d.P99, [double]($l.Error))) } else { $cd.Add(@($name, $null, $null, $null, [double]$l.Error)) } }
        }
        $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn '試験ラベル'), (New-CwlColumn '件数'), (New-CwlColumn '開始' 'datesec'), (New-CwlColumn '終了' 'datesec'), (New-CwlColumn 'ERROR 系' 'int'), (New-CwlColumn 'WARN 系' 'int'), (New-CwlColumn '1 分あたり' 'num1'), (New-CwlColumn '単位' 'center'), (New-CwlColumn '補足' 'wrap')) (New-CwlMatrix $rows 9) -MaxLines 3 -WrapWidths @(, 72)
        $row = $t.Next
        $src = Add-CwlChartData $c 'ファイル・試験の比較' @('試験ラベル', '平均', 'P95', 'P99', 'ERROR 件数') (New-CwlMatrix $cd 5)
        $band = Add-CwlChartBand $ws $row 230
        $left = Get-CwlColumnLeft $ws 2
        if ($null -ne $main) { [void](Add-CwlChart $c $ws $src -Title "試験結果の比較: $($X.Rows.Mask($main.Rule.Name))" -Subtitle $X.PeriodOnly -Type column -Series @(@{ Column = 1; Style = 0 }, @{ Column = 2; Style = 1 }, @{ Column = 3; Style = 2 }) -Left $left -Top $band.Top -Width 560 -Height 230 -CategoryTitle '試験ラベル' -ValueTitle '時間 (ms)' -DataLabels) }
        [void](Add-CwlChart $c $ws $src -Title '試験結果の比較: ERROR 件数' -Subtitle $X.PeriodOnly -Type column -Series @(@{ Column = 4; Style = 3 }) -Left $(if ($null -ne $main) { $left + 575 } else { $left }) -Top $band.Top -Width 440 -Height 230 -CategoryTitle '試験ラベル' -ValueTitle '件数 (件)' -DataLabels -NoLegend)
        $row = $band.Next + 1
    }
    else { $row = Add-CwlSheetNotice $X $ws $row '比較対象が 1 つのため、ファイル・試験間の比較はありません。複数のファイルを読み込むか、試験ラベルを指定すると比較できます。' }
    Complete-CwlReportSheet $X $ws ($row - 2)
    return $ws
}

# ======================================================================== 14 / 15 / 16 ファイル・解析エラー・ガイド

function Add-CwlFileSheet {
    param($X)
    $c = $X.Ctx; $files = $X.Load.Store.Files
    $w = @(6, 34, 18, 15, 22, 40, 24, 30, 11, 11, 11, 11, 11)
    $ws = Add-CwlReportSheet $X 'files' '入力ファイル情報' $w 'SHA-256 は分析対象の原本を識別するための値です。ハッシュ値だけで証跡の真正性や改ざんの有無が保証されるものではありません。' -PrintColumns 11
    $row = Add-CwlSheetSection $X $ws 5 'ファイルの識別情報と件数' '総数 = 有効 + 解析不能。集計結果の CSV は、行数をログ件数に含めていません。'
    $rows = New-Object 'System.Collections.Generic.List[object]'
    foreach ($f in $files) {
        $p = $f.Probe
        $rows.Add(@([double]($f.Id + 1), $X.Rows.Cell($f.Name), $X.Rows.Cell($f.Label), $(if ($p) { [double]$p.Size } else { $null }), $(if ($p) { $p.LastWriteUtc.ToLocalTime().ToOADate() } else { $null }), $(if ($p) { $p.Sha256 } else { '-' }), $(if ($p) { $p.EncodingLabel } else { '-' }), $(if ($f.FatalError) { $X.Rows.Cell('読み込み失敗: ' + $f.FatalError) } else { $X.Rows.Cell($f.Format.Summary) }), [double]$f.TotalRecords, [double]$f.ValidRecords, [double]$f.ErrorRecords, [double]$f.ErrorLevelRecords, [double]$f.WarnLevelRecords))
    }
    $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn 'No.' 'int'), (New-CwlColumn 'ファイル名'), (New-CwlColumn '試験ラベル'), (New-CwlColumn 'サイズ (バイト)' 'int'), (New-CwlColumn '更新日時 (実行環境の時刻)' 'datesec'), (New-CwlColumn 'SHA-256' 'wrap'), (New-CwlColumn '文字コード'), (New-CwlColumn 'CSV 形式の判定' 'wrap'), (New-CwlColumn '総レコード' 'int'), (New-CwlColumn '有効' 'int'), (New-CwlColumn '解析不能' 'int'), (New-CwlColumn 'ERROR 系' 'int'), (New-CwlColumn 'WARN 系' 'int')) (New-CwlMatrix $rows 13) -HeaderLines 2 -MaxLines 3 -WrapWidths @(38, 28)
    $row = Add-CwlSheetSection $X $ws $t.Next '読み込みの詳細'
    $rows = New-Object 'System.Collections.Generic.List[object]'
    foreach ($f in $files) {
        if ($null -eq $f.Probe) { continue }
        $map = @($f.Format.Columns | Where-Object { $_.Role } | ForEach-Object { "$($_.Name) → $($_.Role)" }) -join ' / '
        $tz = @(); if ($f.TimestampWithZone) { $tz += "指定あり $(Format-CwlCount $f.TimestampWithZone)" }; if ($f.TimestampWithoutZone) { $tz += "指定なし $(Format-CwlCount $f.TimestampWithoutZone) ($([Cwl.DisplayClock]::Label($f.Spec.InputTimeZone))$(if ($f.Spec.InputTimeZoneAssumed) { ' と仮定' }))" }; if ($f.TimestampEpoch) { $tz += "Epoch $(Format-CwlCount $f.TimestampEpoch)" }; if ($f.TimestampFailures) { $tz += "解析失敗 $(Format-CwlCount $f.TimestampFailures)" }
        $rows.Add(@([double]($f.Id + 1), $X.Rows.Cell($f.Name), "$($f.Format.DelimiterLabel)区切り`n$(if ($f.Format.HasHeader) { 'ヘッダーあり' } else { 'ヘッダーなし' })", $f.Probe.NewlineLabel, $f.OrderLabel, $X.Rows.Cell("列の割り当て$(if ($f.MappingOverridden) { ' (利用者が変更)' }): $map`n判定の根拠: $($f.Format.Reasons -join '。')`n文字コードの根拠: $($f.Probe.EncodingBasis) (確度 $($f.Probe.EncodingConfidence))"), ($tz -join "`n"), $X.Rows.Cell("$(if ($f.MinTicks -ne [long]::MaxValue) { $X.Clock.Format($f.MinTicks) + "`n～ " + $X.Clock.Format($f.MaxTicks) } else { '-' })"), [double]$f.PhysicalLines, [double]$f.BlankLines, [double]$f.MultiLineRecords, [double]$f.JsonRecords, [Math]::Round($f.LoadSeconds, 2)))
    }
    if ($rows.Count) { $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn 'No.' 'int'), (New-CwlColumn 'ファイル名'), (New-CwlColumn '区切り・ヘッダー' 'wrap'), (New-CwlColumn '改行コード' 'wrap'), (New-CwlColumn '並び順' 'center'), (New-CwlColumn '列の割り当てと判定の根拠' 'wrap'), (New-CwlColumn '日時の種類 (件)' 'wrap'), (New-CwlColumn 'ログの期間' 'wrap'), (New-CwlColumn '物理行数' 'int'), (New-CwlColumn '空行' 'int'), (New-CwlColumn '複数行ログ' 'int'), (New-CwlColumn 'JSON' 'int'), (New-CwlColumn '読込 (秒)' 'num')) (New-CwlMatrix $rows 13) -MaxLines 14 -WrapWidths @(16, 13, 38, 22, 28) -HeaderLines 2 -NoFilter; $row = $t.Next }
    Complete-CwlReportSheet $X $ws ($row - 2)
    return $ws
}

function Add-CwlIssueSheet {
    param($X)
    $c = $X.Ctx; $store = $X.Load.Store
    $w = @(7, 11, 26, 11, 10, 10, 20, 50, 64)
    $ws = Add-CwlReportSheet $X 'issues' '解析エラー・警告' $w '「解析不能」は分析対象に含まれていません。「警告」は分析対象に含まれています。原文と位置を確認し、必要に応じて元のファイルを修正してください。'
    $row = Add-CwlSheetSection $X $ws 5 '注意事項'
    $row = (Add-CwlSheetTexts $X $ws $row @(Get-CwlSessionWarnings $X.Session) -Empty '注意事項はありません。') + 1
    $total = $store.Issues.Count
    $limit = [Math]::Min($total, 100000)
    $note = "解析不能 $(Format-CwlCount $X.Load.ErrorRecords) 件、警告 $(Format-CwlCount ($total - $X.Load.ErrorRecords + $store.SuppressedWarnings)) 件。"
    if ($store.SuppressedWarnings -gt 0) { $note += "警告は先頭の $(Format-CwlCount ($total - $X.Load.ErrorRecords)) 件だけを掲載しています。" }
    if ($total -gt $limit) { $note += "一覧は先頭の $(Format-CwlCount $limit) 件です。" }
    $row = Add-CwlSheetSection $X $ws $row 'レコードごとの一覧' $note
    if ($total -gt 0) {
        # 解析不能を先に並べる。
        $sorted = New-Object 'System.Collections.Generic.List[Cwl.ParseIssue]'
        foreach ($i in $store.Issues) { if ($i.IsError) { $sorted.Add($i) } }; foreach ($i in $store.Issues) { if (-not $i.IsError) { $sorted.Add($i) } }
        $provider = { param($at, $n) , $X.Rows.Issues($sorted, $at, $n, $at + 1) }.GetNewClosure()
        $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn 'No.' 'id'), (New-CwlColumn '区分' 'center'), (New-CwlColumn 'ファイル名'), (New-CwlColumn 'レコード番号' 'id'), (New-CwlColumn '開始行' 'id'), (New-CwlColumn '終了行' 'id'), (New-CwlColumn '種類'), (New-CwlColumn '理由' 'wrap'), (New-CwlColumn '原文 (警告では該当の値)' 'wrap')) -RowProvider $provider -RowCount $limit -MaxLines 4 -WrapWidths @(48, 62) -FixedRows:($limit -gt 5000)
        Complete-CwlReportSheet $X $ws $t.LastRow
    }
    else { $row = Add-CwlSheetNotice $X $ws $row '解析できなかったレコードと、日時などの警告はありません。'; Complete-CwlReportSheet $X $ws ($row - 2) }
    return $ws
}

function Add-CwlGuideSheet {
    param($X)
    $ws = Add-CwlReportSheet $X 'guide' '利用ガイド' @(34, 130) '資料の見方と、指標の定義です。'
    $row = Add-CwlSheetSection $X $ws 5 '資料の見方'
    $row = Add-CwlSheetFacts $X $ws $row @(
        @('読む順番', '「01_サマリー」で全体を把握し、気になる時間帯・エラー・タスクを「06」「08」「10」で確認します。個々のログは「03」「04」で、元ファイル名と元レコード番号から原本をたどれます。'),
        @('絞り込み', '各表の見出しにあるボタンで絞り込みと並べ替えができます。グラフは「90_グラフデータ」(非表示のシート) を参照しているため、表を絞り込んでも変わりません。'),
        @('ログ一覧の列', '画面では右側にスレッド名・Request ID などの列が続きます。印刷範囲は主要な列だけに設定しています。')) 34
    $row++
    $row = Add-CwlSheetSection $X $ws $row '件数と指標の定義'
    $row = Add-CwlSheetFacts $X $ws $row @(
        @('検索一致件数', '日時範囲内のログのうち、検索条件に一致したレコード数。1 件のログに検索文字列が何回現れても 1 件と数えます。出現回数は「02_分析条件」に別の値として記載しています。'),
        @('除外件数', '検索に一致したログのうち、除外条件に該当して表示対象から外した件数。元のログは削除されず、「05_除外ログ」で確認できます。'),
        @('表示対象件数', '検索一致件数 − 除外件数'),
        @('集計対象', $X.TargetLabel),
        @('ERROR 系 / WARN 系', 'ERROR 系 = ERROR・CRITICAL・FATAL。WARN 系 = WARN・WARNING。レベルを判定できないログは UNKNOWN とし、どちらにも含めません。'),
        @('エラー率', 'ERROR 系の件数 ÷ 集計対象の件数。ログの件数に対する割合であり、リクエストの失敗率ではありません。'),
        @('偏り倍率', 'ERROR 系の構成比 ÷ ログ件数の構成比。1 を超えるほど、ログ量の割にエラーが多いことを示します。'),
        @('パーセンタイル', $(if ($X.A.Options.Percentile -eq [Cwl.PercentileMethod]::Inclusive) { '測定値を小さい順に並べ、順位 p × (n − 1) の位置を線形補間で求めた値です (Excel の PERCENTILE.INC と同じ)。' } else { '測定値を小さい順に並べ、ceil(p × n) 番目の値です (最近順位法)。' })),
        @('標準偏差', '標本標準偏差 (n − 1 で割る)。2 件未満の場合は算出できません。'),
        @('最も下層の Caused by', 'スタックトレースの Caused by の連鎖で最後に現れた例外。原因調査の手掛かりになりますが、根本原因とは限りません。'),
        @('異常候補', '統計的な条件に該当した時間帯や偏り。障害を意味するものではなく、確認の優先順位を付けるための情報です。'),
        @('途絶候補', 'ログが一定時間観測されなかった期間。収集対象の範囲、出力頻度、転送遅延の影響も考えられます。')) 34
    $row++
    $row = Add-CwlSheetSection $X $ws $row '表示のための加工'
    $row = Add-CwlSheetFacts $X $ws $row @(
        @('数式の無効化', '「=」「+」「-」「@」「''」で始まるログや識別子は、数式として実行されないよう文字列として書き込んでいます。表示される内容は原文と同じです。'),
        @('改行・タブ・制御文字', '改行は LF に統一し、タブは空白 4 文字、その他の制御文字は対応する記号 (ESC は ␛ など) で表しています。'),
        @('長いログ', "1 セルに収まらないログは途中までを表示し、全文を「$($script:LongSheet)」に分割して掲載しています。"),
        @('数値の識別子', 'Request ID・Trace ID・Event ID などは、桁落ちや先頭のゼロの欠落を防ぐため文字列として保持しています。'),
        @('原本', '入力した CSV ファイルは変更していません。原本は「14_ファイル情報」の SHA-256 で識別できます。')) 34
    $row++
    $row = Add-CwlSheetSection $X $ws $row '注意事項'
    $row = Add-CwlSheetFacts $X $ws $row @(
        @('原因の特定について', '本資料はログの集計結果です。同じ時刻に発生したこと、同じ識別子を持つこと、特定の文字列を含むことは、因果関係を示しません。メトリクス・構成情報・変更履歴と合わせて判断してください。'),
        @('ログで確認できないこと', 'ECS タスクの状態、ALB ターゲットの状態、フェイルオーバーの有無などは、それぞれのサービスのイベントやメトリクスで確認してください。')) 34
    Complete-CwlReportSheet $X $ws ($row - 1)
    return $ws
}

function Add-CwlLongTextSheet {
    param($X)
    $c = $X.Ctx
    $ws = Add-CwlReportSheet $X '' '長文ログ' @(7, 8, 8, 14, 30, 13, 16, 12, 130) '1 セルに収まらないログの全文です。同じ No. の「分割」を順につなげると全文になります。元のファイルは変更していません。' $script:LongSheet
    $rows = New-Object 'System.Collections.Generic.List[object]'
    foreach ($t in $X.Rows.LongTexts.ToArray()) { foreach ($p in $X.Rows.LongTextParts($t)) { $rows.Add(@($p[0], $p[1], $p[2], $t.Origin, $X.Rows.Cell($t.FileName), [double]$t.RecordNo, $X.Rows.Cell($t.Column), [double]$t.Chars, $p[3])) } }
    $t = Add-CwlTable $c $ws 5 2 @((New-CwlColumn 'No.' 'int'), (New-CwlColumn '分割' 'int'), (New-CwlColumn '分割数' 'int'), (New-CwlColumn '出所' 'center'), (New-CwlColumn 'ファイル名'), (New-CwlColumn 'レコード番号' 'id'), (New-CwlColumn '列'), (New-CwlColumn '全体の文字数' 'int'), (New-CwlColumn '内容' 'wrap')) (New-CwlMatrix $rows 9) -ChunkSize 20 -RowHeight 80
    Complete-CwlReportSheet $X $ws $t.LastRow -FreezeRow 5 -TitleFrom 1 -TitleTo 5
    Add-CwlToc $X $script:LongSheet '1 セルに収まらないログの全文'
}

function Add-CwlAggregateSheets {
    param($X)
    $c = $X.Ctx; $no = 0
    $files = @($X.Load.Store.Files | Where-Object { $_.IsAggregated -and $null -ne $_.Aggregate })
    foreach ($f in ($files | Select-Object -First 20)) {
        $no++
        $ag = $f.Aggregate; $n = $ag.Columns.Length; $shown = [Math]::Min($n, 40)
        $name = '18_集計結果_{0}' -f $no
        $w = @(26, 18, 18, 18, 18, 18, 62) + @(for ($i = 7; $i -lt $shown; $i++) { 18 })   # 7 列目は「補足」の文章が入る
        $ws = Add-CwlReportSheet $X '' "集計結果 CSV: $($X.Rows.Mask($f.Name))" $w '1 行は集計済みの 1 区間であり、ログ 1 件ではありません。元の測定値がないため、全体の平均やパーセンタイルは算出しません。' $name -Subtitle "CSV の内容 ($(Format-CwlCount $ag.Rows.Count) 行)"
        $row = Add-CwlSheetSection $X $ws 5 '列の意味と、全体の値' '件数の合計や最大値など、区間別の値から正しく求められる指標だけを再集計しています。'
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($s in $ag.Summary) { $rows.Add(@($X.Rows.Cell($s.Name), $s.KindLabel, $(if ($null -ne $s.Total) { [double]$s.Total } else { $null }), $s.TotalLabel, $(if ($null -ne $s.Min) { [double]$s.Min } else { $null }), $(if ($null -ne $s.Max) { [double]$s.Max } else { $null }), $s.Note)) }
        if ($rows.Count) { $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn '列名'), (New-CwlColumn '意味'), (New-CwlColumn '全体の値' 'num3'), (New-CwlColumn '全体の値の種類' 'center'), (New-CwlColumn '区間の最小' 'num3'), (New-CwlColumn '区間の最大' 'num3'), (New-CwlColumn '補足')) (New-CwlMatrix $rows 7) -NoFilter; $row = $t.Next }
        else { $row = Add-CwlSheetNotice $X $ws $row '数値の列がありません。' }
        $num = @($ag.Summary | Where-Object { $_.Numeric -gt 0 } | Select-Object -First 4)
        $idx = @()
        if ($ag.TimeColumn -ge 0 -and $num.Count) { $idx = $ag.TimeOrder() }
        if ($idx.Length -ge 2) {
            $step = [Math]::Max([int]1, [int][Math]::Ceiling($idx.Count / 300))
            $min = $ag.Ticks[$idx[0]]; $max = $ag.Ticks[$idx[$idx.Count - 1]]
            $fmt = [Cwl.AnalysisTables]::LabelFormat($max - $min, [Math]::Max([long]1, $ag.BinTicks))
            $take = @(for ($i = 0; $i -lt $idx.Count; $i += $step) { $idx[$i] })
            $d = New-Object 'object[,]' $take.Count, ($num.Count + 1)
            for ($i = 0; $i -lt $take.Count; $i++) { $d[$i, 0] = $X.Clock.Format($ag.Ticks[$take[$i]], $fmt); for ($k = 0; $k -lt $num.Count; $k++) { $v = 0.0; if ([Cwl.AggregateTable]::TryNumber($ag.Rows[$take[$i]][$num[$k].Column], [ref]$v)) { $d[$i, ($k + 1)] = $v } } }
            $src = Add-CwlChartData $c "集計結果 $no" (@('時刻') + @($num | ForEach-Object { $X.Rows.Mask($_.Name) })) $d
            $band = Add-CwlChartBand $ws $row 220
            $ser = @(); for ($k = 0; $k -lt $num.Count; $k++) { $ser += @{ Column = $k + 1; Style = $k } }
            [void](Add-CwlChart $c $ws $src -Title '集計値の推移 (CSV の値をそのまま表示)' -Subtitle ($X.Clock.Format($min, 'yyyy/MM/dd HH:mm:ss') + ' ～ ' + $X.Clock.Format($max, 'yyyy/MM/dd HH:mm:ss') + $(if ($step -gt 1) { " / $step 行ごとに間引いて表示" } else { '' })) -Type line -Series $ser -Left (Get-CwlColumnLeft $ws 2) -Top $band.Top -Width ([Math]::Min([double]980, (Get-CwlColumnLeft $ws ($X.Last + 1)) - (Get-CwlColumnLeft $ws 2))) -Height 220 -CategoryTitle '時刻' -ValueTitle '値' -ValueFormat $(if (@($num | Where-Object { $_.Max -ge 10 }).Count) { '#,##0' } else { '0.0##' }))
            $row = $band.Next
        }
        elseif ($ag.TimeColumn -ge 0 -and $num.Count) {
            $row = Add-CwlSheetNotice $X $ws $row '日時を読み取れた行が 2 行未満のため、推移グラフを作成できません。各行の値は下表で確認できます。'
        }
        $row = Add-CwlSheetSection $X $ws $row 'CSV の内容' $(if ($n -gt $shown) { "列が多いため、先頭の $shown 列を掲載しています (全 $n 列)。" } else { '' })
        $cols = @(); for ($i = 0; $i -lt $shown; $i++) { $cols += New-CwlColumn $X.Rows.Mask($ag.Columns[$i].Name) $(if ($i -eq $ag.TimeColumn) { 'datesec' } elseif ($ag.Columns[$i].AggKind -eq 'key') { 'text' } else { 'num3' }) }
        $provider = { param($at, $cnt)
            $m = New-Object 'object[,]' $cnt, $shown
            for ($i = 0; $i -lt $cnt; $i++) { $r = $ag.Rows[$at + $i]; for ($k = 0; $k -lt $shown; $k++) { $v = 0.0; if ($k -eq $ag.TimeColumn -and $ag.Ticks[$at + $i] -ne [long]::MinValue) { $m[$i, $k] = $X.Clock.ToLocal($ag.Ticks[$at + $i]).ToOADate() } elseif ($cols[$k].Kind -eq 'num3' -and [Cwl.AggregateTable]::TryNumber($r[$k], [ref]$v)) { $m[$i, $k] = $v } else { $m[$i, $k] = $X.Rows.CellOf($ag.Columns[$k].Name, $r[$k]) } } }
            , $m }.GetNewClosure()
        $rowsOut = [Math]::Min($ag.Rows.Count, 200000)
        $t = Add-CwlTable $c $ws $row 2 $cols -RowProvider $provider -RowCount $rowsOut -ChunkSize 2000
        if ($ag.Rows.Count -gt $rowsOut) { $X.Notices.Add("$($X.Rows.Mask($f.Name)): 集計結果の行数が多いため、先頭の $(Format-CwlCount $rowsOut) 行だけを掲載しました。") }
        Complete-CwlReportSheet $X $ws $t.LastRow -TitleFrom $row -TitleTo $row
        Add-CwlToc $X $name "集計済み CSV の内容 ($($X.Rows.Mask($f.Name)))"
    }
    if ($files.Count -gt 20) { $X.Notices.Add("集計結果の CSV が多いため、先頭の 20 ファイルだけをシートに掲載しました (全 $($files.Count) ファイル)。") }
}

# ======================================================================== 全体

function Add-CwlToc { param($X, [string]$Name, [string]$Note) $X.Toc.Add([pscustomobject]@{ Name = $Name; Note = $Note }) }

function Get-CwlOutputPath {
    <# 出力ファイルのパスを決める。上書きが許可されていなければ、既存ファイルと重ならない名前にする。 #>
    param([Parameter(Mandatory)]$Session, [Parameter(Mandatory)][string]$Directory)
    $name = [string]$Session.Config.excel.fileName
    if ([string]::IsNullOrWhiteSpace($name)) { $name = 'CloudWatchLogs分析_{0}.xlsx' -f $Session.StartedAt.ToString('yyyyMMdd_HHmmss') }
    if (-not $name.EndsWith('.xlsx', [StringComparison]::OrdinalIgnoreCase)) { $name += '.xlsx' }
    foreach ($ch in [IO.Path]::GetInvalidFileNameChars()) { $name = $name.Replace([string]$ch, '_') }
    [void](New-Item -ItemType Directory -Path $Directory -Force -ErrorAction Stop)
    $dir = (Resolve-Path -LiteralPath $Directory).ProviderPath
    $path = Join-Path $dir $name
    if ((Test-Path -LiteralPath $path) -and -not $Session.Config.excel.overwrite) {
        $base = [IO.Path]::GetFileNameWithoutExtension($name)
        for ($i = 2; $i -lt 10000; $i++) { $path = Join-Path $dir ('{0} ({1}).xlsx' -f $base, $i); if (-not (Test-Path -LiteralPath $path)) { break } }
        if (Test-Path -LiteralPath $path) { throw (New-Object Cwl.CwlException 'EXCEL_PATH', "出力先に同名のファイルが多すぎるため、新しいファイル名を決められません: $dir") }
    }
    if ($path.Length -gt 200 -or $dir.Length -gt 190) { throw (New-Object Cwl.CwlException 'EXCEL_PATH', "出力先のパスが長すぎます ($($path.Length) 文字)。Excel で保存できる長さを超えるため、短いフォルダーを指定してください。") }
    return $path
}

function Edit-CwlPackagePart {
    <# XLSX (ZIP) の中の 1 つの部品を、文字列として書き換える。 #>
    param([IO.Compression.ZipArchive]$Archive, [string]$Name, [scriptblock]$Edit)
    $entry = $Archive.GetEntry($Name)
    if ($null -eq $entry) { return }
    $utf8 = New-Object Text.UTF8Encoding $false
    $reader = New-Object IO.StreamReader ($entry.Open()), $utf8
    try { $old = $reader.ReadToEnd() } finally { $reader.Dispose() }
    $new = & $Edit $old
    if ($new -ceq $old) { return }
    $entry.Delete()
    $writer = New-Object IO.StreamWriter ($Archive.CreateEntry($Name).Open()), $utf8
    try { $writer.Write($new) } finally { $writer.Dispose() }
}

function Clear-CwlPackageMetadata {
    <#
      Excel が保存時に自動で書き込む、保存先のフォルダー (Windows の利用者名を含むことが多い) と、Office の利用者名を取り除く。
      Excel の機能では消せない情報があるため、保存したファイルを直接編集する。
    #>
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Author)
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::Open($Path, 'Update')
    try {
        Edit-CwlPackagePart $zip 'xl/workbook.xml' { param($t) [regex]::Replace($t, '<mc:AlternateContent\b(?:(?!</mc:AlternateContent>).)*?absPath(?:(?!</mc:AlternateContent>).)*</mc:AlternateContent>', '', 'Singleline') }
        $name = [Security.SecurityElement]::Escape($Author)
        Edit-CwlPackagePart $zip 'docProps/core.xml' { param($t) [regex]::Replace($t, '(<cp:lastModifiedBy>)[^<]*(</cp:lastModifiedBy>)', { param($m) $m.Groups[1].Value + $name + $m.Groups[2].Value }) }.GetNewClosure()
    }
    finally { $zip.Dispose() }
}

function Save-CwlWorkbook {
    <# 一時的な名前で保存してから正式な名前に変更する。途中で失敗しても、不完全なファイルが正式な名前で残らない。 #>
    param($X, [string]$Path)
    $c = $X.Ctx
    $wb = $c.Workbook
    Remove-CwlTemplate $c
    $c.App.Calculation = -4105
    $wb.Title = $X.Rows.Mask($X.Title)
    $wb.Subject = 'CloudWatch Logs 分析資料'
    $author = [string]$X.Session.Config.report.author
    $author = if ($author) { $X.Rows.Mask($author) } else { Get-CwlToolName }
    $wb.Author = $author
    # 提出用の資料に、Excel の利用者名などの個人情報を残さない。
    if ($null -ne $X.Masker) { $wb.RemovePersonalInformation = $true }
    $tmp = Join-Path (Split-Path -Parent $Path) ('~cwl_{0}.xlsx' -f [Guid]::NewGuid().ToString('N').Substring(0, 12))
    try {
        $wb.SaveAs($tmp, 51)
        $wb.Close($false)
        $c.Workbook = $null
    }
    catch {
        if (Test-Path -LiteralPath $tmp) { try { [IO.File]::Delete($tmp) } catch { Write-Verbose $_.Exception.Message } }
        throw (New-Object Cwl.CwlException 'EXCEL_SAVE', "Excel ファイルを保存できませんでした。出力先への書き込み権限と空き容量を確認してください: $Path / 詳細: $($_.Exception.Message)")
    }
    try { Clear-CwlPackageMetadata $tmp $author }
    catch {
        # 提出用の資料では、利用者名などが残ったまま出力しない。
        if ($null -ne $X.Masker) { [IO.File]::Delete($tmp); throw (New-Object Cwl.CwlException 'EXCEL_SAVE', "資料から利用者名と保存先の情報を取り除けなかったため、出力を中止しました: $($_.Exception.Message)") }
        $X.Notices.Add("資料に含まれる Office の利用者名と保存先のフォルダーを取り除けませんでした: $($_.Exception.Message)")
    }
    return Move-CwlWorkbookFile $X $tmp $Path
}

function Move-CwlWorkbookFile {
    <# 保存中に同名ファイルが作られた場合と、続きのブックにも上書き設定を適用する。 #>
    param($X, [string]$Temporary, [string]$Path)
    try {
        if ($X.Session.Config.excel.overwrite -and [IO.File]::Exists($Path)) {
            # 先に削除すると、移動に失敗したときに旧版まで失われる。
            [IO.File]::Replace($Temporary, $Path, [System.Management.Automation.Language.NullString]::Value)
        }
        else { [IO.File]::Move($Temporary, $Path) }
        return $Path
    }
    catch [IO.IOException], [UnauthorizedAccessException] {
        if (-not [IO.File]::Exists($Path)) { throw }
        $alt = Join-Path (Split-Path -Parent $Path) ('{0}_{1}.xlsx' -f [IO.Path]::GetFileNameWithoutExtension($Path), (Get-Date -Format 'HHmmssfff'))
        [IO.File]::Move($Temporary, $alt)
        $reason = if ($X.Session.Config.excel.overwrite) { '使用中または権限不足のため上書きできません' } else { 'すでに存在します' }
        $X.Notices.Add("「$(Split-Path -Leaf $Path)」は$reason。「$(Split-Path -Leaf $alt)」という名前で保存しました。")
        return $alt
    }
    finally {
        if ([IO.File]::Exists($Temporary)) { [IO.File]::Delete($Temporary) }
    }
}

function Export-CwlExcel {
    <#
      分析結果を Excel に出力し、作成したファイルの一覧と注意事項を返す。STA スレッドで呼び出すこと。
    #>
    param([Parameter(Mandatory)]$Session, [Parameter(Mandatory)][string]$OutputDirectory)
    $started = [Diagnostics.Stopwatch]::StartNew()
    $a = $Session.Analysis; $cfg = $Session.Config
    $path = Get-CwlOutputPath $Session $OutputDirectory
    $clock = New-Object Cwl.DisplayClock $Session.DisplayZone
    $masker = Get-CwlSessionMasker $Session
    $zone = [Cwl.DisplayClock]::Label($Session.DisplayZone)
    $periodOnly = if ($a.HasTime) { "$($clock.Format($a.RangeStart, 'yyyy/MM/dd HH:mm:ss')) ～ $($clock.Format($a.RangeEnd, 'yyyy/MM/dd HH:mm:ss')) $zone" } else { '日時を持つログなし' }
    $x = [pscustomobject]@{
        Session = $Session; Load = $Session.Load; Filter = $Session.Filter; A = $a; Clock = $clock; Masker = $masker; Ctx = $null
        Rows = (New-Object Cwl.RowSource $Session.Load, $Session.Filter, $clock, $masker, ([int]$cfg.excel.cellLimit), $script:LongSheet)
        Title = [string]$cfg.report.title; PeriodOnly = $periodOnly; Period = "分析対象期間: $periodOnly"; ChartNote = ''; TargetNote = ''; TargetLabel = ''; FileName = (Split-Path -Leaf $path); HeaderText = ''; FooterText = "$(Get-CwlToolName) $(Get-CwlVersion)"
        Findings = (Get-CwlFindings $Session -Masker $masker); SeriesSource = $null; TocRow = 0; Last = 0; Width = 0.0; Timings = ([ordered]@{})
        Toc = (New-Object 'System.Collections.Generic.List[object]'); Omitted = (New-Object 'System.Collections.Generic.List[object]'); Notices = (New-Object 'System.Collections.Generic.List[string]')
        Continue = (New-Object 'System.Collections.Generic.List[object]'); CsvQueue = (New-Object 'System.Collections.Generic.List[object]')
    }
    $x.HeaderText = $x.Rows.Mask($x.Title)
    if ($null -ne $a.ChartSeries) { $x.ChartNote = "$periodOnly / $($a.ChartSeries.IntervalLabel)ごと" }
    $x.TargetLabel = if ($a.Options.Target -eq 'displayed') { "検索・除外の条件を適用した後の表示対象 ($(Format-CwlCount $a.Total) 件)" } else { "重複・日時・除外の条件を適用した母集団 ($(Format-CwlCount $a.Total) 件。検索に一致しないログも含む)" }
    $x.TargetNote = "集計対象: $($x.TargetLabel)。"
    $outputs = New-Object 'System.Collections.Generic.List[string]'; $excelPid = 0
    $progress = $Session.Progress
    $progress.Begin('Excel の起動', 0)
    try {
        $x.Ctx = Start-CwlExcel (Get-CwlExcelDesign) -HeaderText $x.HeaderText -FooterText $x.FooterText
        $c = $x.Ctx; $excelPid = $c.ProcessId; $x.Timings['起動'] = [Math]::Round($started.Elapsed.TotalSeconds, 2)
        $sheets = $cfg.excel.sheets
        $hidden = New-Object 'System.Collections.Generic.List[string]'
        $all = $Session.Load.Order
        $sameAsAll = $Session.Filter.Displayed -eq $all.Length
        $displayed = $all
        if (-not $sameAsAll -and $sheets['matched'] -ne 'omit') { $displayed = [Cwl.FilterEngine]::View($Session.Load, 'displayed') }
        $excluded = @()
        if ($Session.Filter.Excluded -gt 0 -and $sheets['excluded'] -ne 'omit') { $excluded = [Cwl.FilterEngine]::View($Session.Load, 'excluded') }
        $lim = [int]$cfg.excel.maxRowsPerWorkbook
        $rowsTotal = [Math]::Min($excluded.Length, $lim) + $(if ($sheets['matched'] -ne 'omit' -and -not ($sameAsAll -and $sheets['all'] -ne 'omit')) { [Math]::Min($displayed.Length, $lim) } else { 0 }) + $(if ($sheets['all'] -ne 'omit') { [Math]::Min($all.Length, $lim) } else { 0 })
        $progress.Begin('Excel 資料の作成', [Math]::Max([int]1, $rowsTotal))

        # グラフの元データのシートを先に作り、最後に末尾へ移動して非表示にする。
        $chartWs = Add-CwlSheet $c -Name $script:ChartSheetName -Title 'グラフデータ' -Subtitle 'グラフが参照している値です。本文の表を並べ替えてもグラフが変わらないよう、分けて保存しています。' -Widths @(24, 12, 12, 12, 12, 12)
        $c.ChartSheet = $chartWs
        $cover = $null
        foreach ($key in $script:SheetNames.Keys) {
            $progress.ThrowIfCancelled()
            $progress.Detail = $script:SheetNames[$key]
            $mode = [string]$sheets[$key]
            $name = $script:SheetNames[$key]
            if ($mode -eq 'omit') { $x.Omitted.Add([pscustomobject]@{ Name = $name; Reason = '設定により出力対象外' }); continue }
            $listed = $false
            $clockSheet = [Diagnostics.Stopwatch]::StartNew()
            switch ($key) {
                'cover' { $cover = Add-CwlCoverSheet $x; $listed = $true }
                'summary' { [void](Add-CwlSummarySheet $x) }
                'conditions' { [void](Add-CwlConditionSheet $x) }
                'matched' {
                    if ($all.Length -eq 0) { $x.Omitted.Add([pscustomobject]@{ Name = $name; Reason = '対象のログレコードがありません' }); $listed = $true }
                    elseif ($sameAsAll -and $sheets['all'] -ne 'omit') { $x.Omitted.Add([pscustomobject]@{ Name = $name; Reason = "検索・除外・日時の条件で絞り込まれていないため「$($script:SheetNames.all)」と同一内容" }); $listed = $true }
                    elseif ($displayed.Length -eq 0) { $ws = Add-CwlReportSheet $x 'matched' '検索結果' @(40, 40, 40); [void](Add-CwlSheetNotice $x $ws 5 '条件に一致するログはありません。'); Complete-CwlReportSheet $x $ws 6 }
                    else { [void](Add-CwlLogCategory $x 'matched' '検索結果' $displayed '時刻順。検索に一致し、除外されなかったログです。'); $listed = $true }
                }
                'all' {
                    if ($all.Length -eq 0) { $x.Omitted.Add([pscustomobject]@{ Name = $name; Reason = '対象のログレコードがありません' }) }
                    else { [void](Add-CwlLogCategory $x 'all' '全ログ' $all '時刻順。「区分」は検索・除外・日時の条件を適用した結果です。') }
                    $listed = $true
                }
                'excluded' {
                    if ($excluded.Length -eq 0) { $x.Omitted.Add([pscustomobject]@{ Name = $name; Reason = '除外されたログがありません' }) }
                    else { [void](Add-CwlLogCategory $x 'excluded' '除外ログ' $excluded '時刻順。検索に一致したログのうち、除外条件に該当したものです。') }
                    $listed = $true
                }
                'timeseries' { [void](Add-CwlSeriesSheet $x) }
                'levels' { [void](Add-CwlLevelSheet $x) }
                'errors' { [void](Add-CwlErrorSheet $x) }
                'streams' { [void](Add-CwlStreamSheet $x) }
                'tasks' { [void](Add-CwlTaskSheet $x) }
                'performance' { [void](Add-CwlPerformanceSheet $x) }
                'correlation' { [void](Add-CwlCorrelationSheet $x) }
                'anomaly' { [void](Add-CwlAnomalySheet $x) }
                'files' { [void](Add-CwlFileSheet $x) }
                'issues' { [void](Add-CwlIssueSheet $x) }
                'guide' { [void](Add-CwlGuideSheet $x) }
            }
            $x.Timings[$name] = [Math]::Round($clockSheet.Elapsed.TotalSeconds, 2)
            if (-not $listed) { Add-CwlToc $x $name $script:SheetNotes[$key] }
            if ($mode -eq 'hide') { foreach ($n in $c.Sheets) { if ($n -eq $name -or $n -like "$($name)_*") { $hidden.Add($n) } } }
        }
        if ($x.Rows.LongTexts.Count -gt 0) { $progress.Detail = $script:LongSheet; Add-CwlLongTextSheet $x }
        if ($Session.Load.HasAggregates) { $progress.Detail = '集計結果 CSV'; Add-CwlAggregateSheets $x }

        $progress.Detail = '仕上げと保存'; $clockSheet = [Diagnostics.Stopwatch]::StartNew()
        if ($null -ne $cover) { Complete-CwlCoverSheet $x $cover }
        Complete-CwlSheet $c $chartWs -FreezeRow 6 -LastRow 8 -LastColumn 7
        [void]$chartWs.Move([Type]::Missing, $c.Workbook.Worksheets.Item($c.Workbook.Worksheets.Count))
        $visible = @($c.Sheets | Where-Object { $_ -ne $script:ChartSheetName -and $hidden -notcontains $_ })
        if ($visible.Count -eq 0) { $x.Notices.Add('すべてのシートを非表示にすることはできないため、非表示の設定を適用しませんでした。') } else { foreach ($n in $hidden) { $c.Workbook.Worksheets.Item($n).Visible = 0 } }
        if ($c.Sheets.Count -gt 1) { $c.Workbook.Worksheets.Item($script:ChartSheetName).Visible = 0 }
        if ($visible.Count) { $c.Workbook.Worksheets.Item($visible[0]).Activate() }
        $x.Timings['仕上げ'] = [Math]::Round($clockSheet.Elapsed.TotalSeconds, 2); $clockSheet.Restart()
        $outputs.Add((Save-CwlWorkbook $x $path))
        $x.Timings['保存'] = [Math]::Round($clockSheet.Elapsed.TotalSeconds, 2)

        # 1 冊に収まらない一覧は、続きのブックへ出力する。
        $part = 1
        $longCount = $x.Rows.LongTexts.Count
        foreach ($q in $x.Continue) {
            $at = [int]$q.From
            while ($at -lt $q.Seqs.Length) {
                $progress.ThrowIfCancelled()
                $part++
                $n = [Math]::Min($lim, $q.Seqs.Length - $at)
                $progress.Begin("続きのファイルを作成 ($part)", $n)
                $c.Workbook = $c.App.Workbooks.Add(-4167); $c.App.Calculation = -4135; $c.Sheets.Clear(); $c.TableNo = 0
                Initialize-CwlWorkbook $c
                $x.Rows.BeginWorkbook()
                [void](Add-CwlLogSheets $x $q.Key $q.Title $q.Seqs $at $n '続きのファイルです。')
                if ($x.Rows.LongTexts.Count) { Add-CwlLongTextSheet $x; $longCount += $x.Rows.LongTexts.Count }
                if ($c.Sheets.Count -gt 0) { $c.Workbook.Worksheets.Item($c.Sheets[0]).Activate() }
                $p2 = Join-Path (Split-Path -Parent $path) ('{0}_続き{1:00}_{2}.xlsx' -f [IO.Path]::GetFileNameWithoutExtension($path), $part, $script:SheetNames[$q.Key])
                $outputs.Add((Save-CwlWorkbook $x $p2))
                $at += $n
            }
        }
        foreach ($q in $x.CsvQueue) { $outputs.Add((Export-CwlCsv $Session $x.Rows $q.Key $q.Seqs $path)) }
        foreach ($w in $c.Warnings) { $x.Notices.Add($w) }
    }
    finally {
        $x.Rows.Dispose()
        $ctx = $x.Ctx
        $x.Ctx = $null
        # COM オブジェクトを参照する変数が残っていると Excel が終了しないため、すべて手放してから終了する。
        if ($null -ne $ctx) { $chartWs = $null; $cover = $null; $ws = $null; $c = $null; Stop-CwlExcel $ctx; foreach ($w in $ctx.Warnings) { if (-not $x.Notices.Contains($w)) { $x.Notices.Add($w) } } }
    }
    return [pscustomobject]@{ Files = $outputs.ToArray(); Notices = $x.Notices.ToArray(); Seconds = $started.Elapsed.TotalSeconds; MaskRules = $(if ($null -ne $masker) { @($masker.Rules | ForEach-Object { "$($_.Name): $($_.Hits) 箇所" }) } else { @() }); ExcelProcessId = $excelPid; GuardedCells = $x.Rows.GuardedCells; LongTexts = $longCount; Timings = $x.Timings }
}

function Export-CwlCsv {
    <# ログ一覧を CSV に出力する。GUI / CLI からも単独で呼び出せる。 #>
    param([Parameter(Mandatory)]$Session, $Rows, [Parameter(Mandatory)][string]$Key, [Parameter(Mandatory)][AllowEmptyCollection()][int[]]$Seqs, [Parameter(Mandatory)][string]$BasePath)
    $own = $null
    if ($null -eq $Rows) {
        $clock = New-Object Cwl.DisplayClock $Session.DisplayZone
        $own = New-Object Cwl.RowSource $Session.Load, $Session.Filter, $clock, (Get-CwlSessionMasker $Session), 32000, $script:LongSheet
        $Rows = $own
    }
    try {
        $x = [pscustomobject]@{ Load = $Session.Load; A = $Session.Analysis; Session = $Session; Notices = (New-Object 'System.Collections.Generic.List[string]') }
        $cols = Get-CwlLogColumns $x $Key
        $dir = Split-Path -Parent $BasePath; $base = [IO.Path]::GetFileNameWithoutExtension($BasePath)
        $out = Join-Path $dir "$($base)_$($script:SheetNames[$Key]).csv"
        for ($i = 2; (Test-Path -LiteralPath $out) -and $i -lt 10000; $i++) { $out = Join-Path $dir "$($base)_$($script:SheetNames[$Key]) ($i).csv" }
        $Session.Progress.Begin('CSV の出力', $Seqs.Length)
        [void]$Rows.WriteCsv($out, $Seqs, [string[]]@($cols | ForEach-Object { $_.Id }), [string[]]@($cols | ForEach-Object { $_.Name }), $Session.Progress)
        return $out
    }
    finally { if ($null -ne $own) { $own.Dispose() } }
}

Export-ModuleMember -Function Export-CwlExcel, Export-CwlCsv, Get-CwlOutputPath
