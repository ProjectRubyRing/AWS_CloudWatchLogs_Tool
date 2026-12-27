# 分析結果の要点を文章にする。
# 必ず算出済みの数値だけから文を作り、値がない項目は書かない。原因の推定や断定は行わない。
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'AnalysisSession.psm1')

function Format-CwlCount { param($Value) return ([long]$Value).ToString('#,##0', [Globalization.CultureInfo]::InvariantCulture) }
function Format-CwlNumber { param($Value, [string]$Format = '#,##0.0') return ([double]$Value).ToString($Format, [Globalization.CultureInfo]::InvariantCulture) }
function Format-CwlPercent {
    param($Ratio)
    if ($null -eq $Ratio) { return '算出不可' }
    $percent = [double]$Ratio * 100
    if ($percent -gt 0 -and $percent -lt 0.05) { return '0.1% 未満' }
    if ($percent -ge 99.95 -and $percent -lt 100) { return '99.9% 超' }
    return (Format-CwlNumber $percent '0.0') + '%'
}

function Format-CwlDuration {
    param([Parameter(Mandatory)][double]$Seconds)
    if ($Seconds -lt 1) { return (Format-CwlNumber ($Seconds * 1000) '0') + ' ミリ秒' }
    if ($Seconds -lt 60) { return (Format-CwlNumber $Seconds '0.#') + ' 秒' }
    $t = [TimeSpan]::FromSeconds([Math]::Round($Seconds))
    $parts = @()
    if ($t.Days) { $parts += "$($t.Days) 日" }
    if ($t.Hours) { $parts += "$($t.Hours) 時間" }
    if ($t.Minutes) { $parts += "$($t.Minutes) 分" }
    if ($t.Seconds -and -not $t.Days) { $parts += "$($t.Seconds) 秒" }
    return ($parts -join ' ')
}

function Get-CwlFindings {
    <# Overview=概要 / Observations=観測事項 / FollowUps=追加調査が必要な事項 / Limits=分析上の制約 #>
    param([Parameter(Mandatory)]$Session, [Cwl.Masker]$Masker)
    $a = $Session.Analysis; $f = $Session.Filter; $load = $Session.Load
    $clock = New-Object Cwl.DisplayClock $Session.DisplayZone
    $short = { param([long]$t) $clock.Format($t, 'yyyy/MM/dd HH:mm:ss') }
    $time = { param([long]$t) $clock.Format($t, 'HH:mm:ss') }
    $sameDay = $a.HasTime -and $clock.Format($a.RangeStart, 'yyyyMMdd') -eq $clock.Format($a.RangeEnd, 'yyyyMMdd')
    $span = {
        param([long]$x, [long]$y)
        if ($sameDay -and $clock.Format($x, 'yyyyMMdd') -eq $clock.Format($y, 'yyyyMMdd')) { (& $time $x) + ' ～ ' + (& $time $y) }
        else { (& $short $x) + ' ～ ' + (& $short $y) }
    }
    $overview = New-Object 'System.Collections.Generic.List[string]'
    $obs = New-Object 'System.Collections.Generic.List[string]'
    $follow = New-Object 'System.Collections.Generic.List[string]'
    $limits = New-Object 'System.Collections.Generic.List[string]'
    $namedStreams = @($a.Streams | Where-Object { $_.Name -ne '' }).Count

    # ---- 概要
    if ($a.Total -eq 0) {
        if ($load.HasAggregates -and $load.ValidRecords -eq 0) { $overview.Add("集計済みの CSV を $(Format-CwlCount $load.AggregateRows) 行読み込みました。各行の値は集計結果シートで確認できます。個々のログがないため、ログ単位のエラー率や処理時間の P95 は算出できません。") }
        else { $overview.Add('集計対象のログがありません。検索・日時・除外の条件と、入力ファイルの内容を確認してください。') }
    }
    else {
        $where = "入力 $(Format-CwlCount $load.Store.Files.Count) ファイル"
        if ($namedStreams -gt 0) { $where += "、ログストリーム $(Format-CwlCount $namedStreams) 本" }
        $overview.Add("ログ $(Format-CwlCount $a.Total) 件を集計しました ($where)。")
        if ($a.HasTime -and $a.MinTicks -eq $a.MaxTicks) {
            $overview.Add("ログの記録時刻は $(& $short $a.MinTicks) です。")
        }
        elseif ($a.HasTime) {
            $overview.Add("ログの記録期間は $(& $short $a.MinTicks) ～ $(& $short $a.MaxTicks) ($(Format-CwlDuration (($a.MaxTicks - $a.MinTicks) / 1e7))) です。")
        }
        if ($a.NoTime) { $overview.Add("日時不明の $(Format-CwlCount $a.NoTime) 件は全体の件数に含め、時系列の集計からは除きました。") }
        $overview.Add("ERROR 系 (ERROR / CRITICAL / FATAL) は $(Format-CwlCount $a.Error) 件 (集計対象の $(Format-CwlPercent $a.ErrorRate))、WARN 系 (WARN / WARNING) は $(Format-CwlCount $a.Warn) 件です。")
        if ($null -ne $f.Spec.Search) {
            $overview.Add("検索条件に一致した $(Format-CwlCount $f.Matched) 件のうち、$(Format-CwlCount $f.Excluded) 件を除外し、$(Format-CwlCount $f.Displayed) 件を表示対象としました。")
        }
        elseif ($f.ExcludeHits -gt 0) { $overview.Add("除外条件に該当した $(Format-CwlCount $f.ExcludeHits) 件は集計に含めていません。") }
        if ($a.ErrorEvents -gt 0) {
            $kindText = if ($a.UnclassifiedErrors -gt 0) { "$(Format-CwlCount $a.ErrorKinds) 種類超" } else { "$(Format-CwlCount $a.ErrorKinds) 種類" }
            $overview.Add("エラー・例外の分類対象は $(Format-CwlCount $a.ErrorEvents) 件 ($kindText) です。ERROR 系に加え、スタックトレースがあるログや、例外クラス名を含む WARN 系・レベル不明のログも対象に含めています。")
        }
        else { $overview.Add('エラー・例外に該当するログはありませんでした。') }
    }

    # ---- 観測事項
    if ($a.Errors.Count -gt 0 -and $a.UnclassifiedErrors -eq 0) {
        $e = $a.Errors[0]
        $example = if ($null -ne $Masker) { $Masker.MaskExcerpt($load, $e.FirstSeq, $e.Normalized) } else { $e.Normalized }
        $s = "最も多いエラー・例外は「$([Cwl.Text]::Ellipsis($example, 140))」で、$(Format-CwlCount $e.Count) 件 (分類対象の $(Format-CwlPercent ($e.Count / $a.ErrorEvents))) です。"
        if ($e.First -ne [long]::MaxValue) {
            if ($e.First -eq $e.Last) { $s += "記録時刻は $(& $short $e.First) です。" }
            else { $s += "発生期間は $(& $span $e.First $e.Last) です。" }
        }
        if ($e.DeepestCause) { $s += "スタックトレースの最も下層にある Caused by は $($e.DeepestCause) です。" }
        $obs.Add($s)
    }
    if ($null -ne $a.Series -and $null -ne $a.Series.PeakError -and $a.Series.TotalErrors -gt 1) {
        $p = $a.Series.PeakError
        $avg = $a.Series.TotalErrors / [Math]::Max([int]1, $a.Series.Buckets.Count)
        $average = if ($avg -lt 0.05) { '0.1 件未満' } else { "$(Format-CwlNumber $avg '0.0') 件" }
        $obs.Add("ERROR 系が最も多い時間帯は $(& $span $p.Start $p.End) で、$(Format-CwlCount $p.Error) 件を記録しました。1 区間 ($($a.Series.IntervalLabel)) あたりの平均は ${average}です。")
    }
    $biased = @($a.Tasks | Where-Object { $a.Tasks.Count -ge 2 -and $_.Error -ge 10 -and $null -ne $_.Bias -and $_.Bias -ge 1.5 })
    foreach ($t in ($biased | Select-Object -First 2)) { $obs.Add("タスク $($t.Name) に ERROR 系の $(Format-CwlPercent $t.ErrorShare) が集中しています (ログ件数の構成比は $(Format-CwlPercent $t.LogShare)、偏り倍率 $(Format-CwlNumber $t.Bias '0.0') 倍)。") }
    if ($a.HttpRecords -gt 0) {
        [long]$n5 = 0; foreach ($k in $a.HttpStatus.Keys) { if ($k -ge 500) { $n5 += $a.HttpStatus[$k] } }
        if ($n5 -gt 0) { $obs.Add("HTTP ステータス 5xx は $(Format-CwlCount $n5) 件で、ステータスを持つログ $(Format-CwlCount $a.HttpRecords) 件の $(Format-CwlPercent ($n5 / $a.HttpRecords)) です。") }
    }
    $main = @($a.Metrics | Where-Object { $_.Rule.IsTime -and $_.Rule.Id -in 'responseTime', 'duration' } | Select-Object -First 1)
    if ($main.Count -eq 0) { $main = @($a.Metrics | Where-Object { $_.Rule.IsTime -and $_.Rule.Id -ne 'timeoutElapsed' } | Select-Object -First 1) }
    foreach ($m in $main) {
        $u = $m.Rule.Unit
        $s = "$($m.Rule.Name)の測定値は $(Format-CwlCount $m.All.Count) 件で、平均 $(Format-CwlNumber $m.All.Mean) $u、中央値 $(Format-CwlNumber $m.All.Median) $u、P95 $(Format-CwlNumber $m.All.P95) $u、最大 $(Format-CwlNumber $m.All.Max) $u です。"
        if ($m.All.Threshold -gt 0) { $s += "閾値 ($(Format-CwlNumber $m.All.Threshold '#,##0.##') $u) を超えた測定値は $(Format-CwlCount $m.All.OverThreshold) 件 ($(Format-CwlPercent $m.All.OverRate)) です。" }
        $obs.Add($s)
    }
    $burst = @($a.Anomalies | Where-Object { $_.Kind -eq '急増' -and $_.Metric -eq 'ERROR 系件数' } | Sort-Object -Property @{ Expression = 'Value'; Descending = $true }, From)
    if ($burst.Count -gt 0) { $obs.Add("ERROR 系の急増候補が見つかりました。該当期間 $(& $span $burst[0].From $burst[0].To) では、1 区間あたり最大 $(Format-CwlNumber $burst[0].Value '#,##0') 件です。") }
    if ($a.GapCount -gt 0) {
        $g = @($a.Gaps | Sort-Object -Property @{ Expression = 'Seconds'; Descending = $true } | Select-Object -First 1)[0]
        $obs.Add("ログの記録が $(Format-CwlDuration $a.GapThresholdSeconds)以上途切れた箇所は $(Format-CwlCount $a.GapCount) か所です。最も長い途絶は $(& $span $g.From $g.To) の $(Format-CwlDuration $g.Seconds)です。")
    }
    if ($a.MaxErrorRun -ge 5) { $obs.Add("同一ストリーム内で ERROR 系が最大 $(Format-CwlCount $a.MaxErrorRun) 件連続しました ($(& $span $a.MaxErrorRunFrom $a.MaxErrorRunTo))。") }
    if ($null -ne $a.FirstHalf -and $a.Series.TotalErrors -ge 10 -and $a.RangeStart -lt $a.RangeEnd) {
        $h1 = $a.FirstHalf; $h2 = $a.SecondHalf
        $obs.Add("期間を前半と後半に分けると、ERROR 系は前半 $(Format-CwlCount $h1.Error) 件 (エラー率 $(Format-CwlPercent $h1.ErrorRate))、後半 $(Format-CwlCount $h2.Error) 件 (エラー率 $(Format-CwlPercent $h2.ErrorRate)) です。")
    }

    # ---- 追加調査
    foreach ($p in ($a.Presets | Where-Object { $_.Rule.Kind -eq 'error' } | Sort-Object -Property @{ Expression = 'Count'; Descending = $true } | Select-Object -First 5)) { $follow.Add("$($p.Rule.Name) ($(Format-CwlCount $p.Count) 件): $($p.Rule.Note)") }
    if ($biased.Count -gt 0) { $follow.Add('エラーが集中しているタスクについて、配置先・起動時刻・停止理由を ECS のイベントで確認してください。ログだけではタスクの状態を判定できません。') }
    if ($a.GapCount -gt 0) { $follow.Add('ログが途切れた時間帯については、収集対象の範囲、出力頻度、転送遅延の有無を確認してください。必ずしも停止や障害とは限りません。') }
    if ($a.OrphanContinuations -gt 0) { $follow.Add("先頭のレコードを特定できないスタックトレースの行が $(Format-CwlCount $a.OrphanContinuations) 件あります。検索・日時の条件で先頭行が対象外になっていないか確認してください。") }
    if ($a.Error -gt 0 -and $a.Correlations.Count -eq 0 -and $a.Ids.Count -eq 0) { $follow.Add('関連付けに使える Request ID や Trace ID などを検出できませんでした。時刻やログストリーム、スレッド名も手掛かりにしてください。') }

    # ---- 制約
    $limits.Add('本資料は、入力された CSV の範囲でログを集計したものです。根本原因を確定するものではありません。')
    if ($a.Total -gt 0) {
        $u = $a.LevelCounts[0]
        if ($u -gt 0) { $limits.Add("ログレベルを判定できなかったログが $(Format-CwlCount $u) 件 ($(Format-CwlPercent ($u / $a.Total))) あります。ERROR 系の件数には含まれません。") }
        $limits.Add('1 回のリクエストで複数のログが出る場合があります。リクエスト数や毎秒の処理件数 (TPS) はログ件数だけでは判断できません。')
        if ($a.SplitMedium + $a.SplitLow -gt 0) { $limits.Add("複数のレコードに分かれたスタックトレースの関連付けのうち、$(Format-CwlCount ($a.SplitMedium + $a.SplitLow)) 件は確度が高くありません (別スレッドのログの割り込み、またはストリーム情報の不足)。") }
    }
    foreach ($file in $load.Store.Files) {
        if (-not $file.IsAggregated -and $file.TotalRecords -in 1000, 10000, 100000) { $limits.Add("$($file.Name) のレコード数がちょうど $(Format-CwlCount $file.TotalRecords) 件です。取得時の件数上限で打ち切られている可能性があります。") }
    }
    foreach ($w in (Get-CwlSessionWarnings $Session)) { $limits.Add($w) }
    if ($Session.Config.masking.enabled) { $limits.Add('マスキングを適用しています。設定した規則に一致した箇所だけを伏せており、完全な匿名化を保証するものではありません。') }
    return [pscustomobject]@{ Overview = $overview.ToArray(); Observations = $obs.ToArray(); FollowUps = $follow.ToArray(); Limits = $limits.ToArray(); MainMetric = $(if ($main.Count) { $main[0] } else { $null }) }
}

Export-ModuleMember -Function Get-CwlFindings, Format-CwlCount, Format-CwlNumber, Format-CwlPercent, Format-CwlDuration
