# 分析結果の要点を文章にする。
# 必ず算出済みの数値だけから文を作り、値がない項目は書かない。原因の推定や断定は行わない。
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'AnalysisSession.psm1')

function Format-CwlCount { param($Value) return ([long]$Value).ToString('#,##0', [Globalization.CultureInfo]::InvariantCulture) }
function Format-CwlNumber { param($Value, [string]$Format = '#,##0.0') return ([double]$Value).ToString($Format, [Globalization.CultureInfo]::InvariantCulture) }
function Format-CwlPercent { param($Ratio) if ($null -eq $Ratio) { return '算出不可' } return (([double]$Ratio) * 100).ToString('0.0', [Globalization.CultureInfo]::InvariantCulture) + '%' }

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
    param([Parameter(Mandatory)]$Session)
    $a = $Session.Analysis; $f = $Session.Filter; $load = $Session.Load
    $clock = New-Object Cwl.DisplayClock $Session.DisplayZone
    $short = { param([long]$t) $clock.Format($t, 'yyyy/MM/dd HH:mm:ss') }
    $time = { param([long]$t) $clock.Format($t, 'HH:mm:ss') }
    $sameDay = $a.HasTime -and $clock.Format($a.MinTicks, 'yyyyMMdd') -eq $clock.Format($a.MaxTicks, 'yyyyMMdd')
    $span = { param([long]$x, [long]$y) if ($sameDay) { (& $time $x) + ' ～ ' + (& $time $y) } else { (& $short $x) + ' ～ ' + (& $short $y) } }
    $overview = New-Object 'System.Collections.Generic.List[string]'
    $obs = New-Object 'System.Collections.Generic.List[string]'
    $follow = New-Object 'System.Collections.Generic.List[string]'
    $limits = New-Object 'System.Collections.Generic.List[string]'
    $namedStreams = @($a.Streams | Where-Object { $_.Name -ne '' }).Count

    # ---- 概要
    if ($a.Total -eq 0) {
        if ($load.HasAggregates -and $load.ValidRecords -eq 0) { $overview.Add("入力は集計済みの CSV ($(Format-CwlCount $load.AggregateRows) 行) です。個々のログが含まれないため、件数・エラー・パーセンタイルなどの分析は算出できません。") }
        else { $overview.Add('集計対象のログがありません。検索・日時・除外の条件と、入力ファイルの内容を確認してください。') }
    }
    else {
        $where = "入力ファイル $(Format-CwlCount $load.Store.Files.Count) 件"
        if ($namedStreams -gt 0) { $where += "、ログストリーム $(Format-CwlCount $namedStreams) 本" }
        $period = if ($a.HasTime) { "$(& $short $a.MinTicks) から $(& $short $a.MaxTicks) まで ($(Format-CwlDuration (($a.MaxTicks - $a.MinTicks) / 1e7))) に記録された" } else { '' }
        $overview.Add("$period" + "ログ $(Format-CwlCount $a.Total) 件を集計しました ($where)。")
        $overview.Add("ERROR 系 (ERROR / CRITICAL / FATAL) は $(Format-CwlCount $a.Error) 件で集計対象の $(Format-CwlPercent $a.ErrorRate)、WARN 系は $(Format-CwlCount $a.Warn) 件です。")
        if ($null -ne $f.Spec.Search) { $overview.Add("検索条件に一致したログは $(Format-CwlCount $f.Matched) 件 (日時範囲内の $(Format-CwlPercent $f.MatchRate)) で、除外条件を適用した後の表示対象は $(Format-CwlCount $f.Displayed) 件です。") }
        elseif ($f.ExcludeHits -gt 0) { $overview.Add("除外条件に該当した $(Format-CwlCount $f.ExcludeHits) 件は集計に含めていません。") }
        if ($a.ErrorEvents -gt 0) {
            $top = $a.Errors[0]
            $overview.Add("エラー・例外は $(Format-CwlCount $a.ErrorKinds) 種類に分類され、最も多い種類が $(Format-CwlCount $top.Count) 件 ($(Format-CwlPercent ($top.Count / $a.ErrorEvents))) を占めます。")
        }
        else { $overview.Add('集計対象の範囲では、エラー・例外に分類されるログは見つかりませんでした。') }
    }

    # ---- 観測事項
    if ($a.Errors.Count -gt 0) {
        $e = $a.Errors[0]
        $s = "最も多いエラーは「$([Cwl.Text]::Ellipsis($e.Normalized, 140))」で $(Format-CwlCount $e.Count) 件です。"
        if ($e.First -ne [long]::MaxValue) { $s += "$(& $span $e.First $e.Last) に発生しました。" }
        if ($e.DeepestCause) { $s += "スタックトレースの最も下層にある Caused by は $($e.DeepestCause) です。" }
        $obs.Add($s)
    }
    if ($null -ne $a.Series -and $null -ne $a.Series.PeakError -and $a.Error -gt 1) {
        $p = $a.Series.PeakError
        $avg = $a.Error / [Math]::Max([int]1, $a.Series.Buckets.Count)
        $obs.Add("ERROR 系が最も多い時間帯は $(& $span $p.Start $p.End) の $(Format-CwlCount $p.Error) 件です (1 区間 $($a.Series.IntervalLabel)あたりの平均は $(Format-CwlNumber $avg '0.0') 件)。")
    }
    $biased = @($a.Tasks | Where-Object { $a.Tasks.Count -ge 2 -and $_.Error -ge 10 -and $null -ne $_.Bias -and $_.Bias -ge 1.5 })
    foreach ($t in ($biased | Select-Object -First 2)) { $obs.Add("タスク $($t.Name) に ERROR 系の $(Format-CwlPercent $t.ErrorShare) が集中しています (ログ件数の構成比は $(Format-CwlPercent $t.LogShare))。") }
    if ($a.HttpRecords -gt 0) {
        [long]$n5 = 0; foreach ($k in $a.HttpStatus.Keys) { if ($k -ge 500) { $n5 += $a.HttpStatus[$k] } }
        if ($n5 -gt 0) { $obs.Add("HTTP ステータス 5xx は $(Format-CwlCount $n5) 件で、ステータスを持つログ $(Format-CwlCount $a.HttpRecords) 件の $(Format-CwlPercent ($n5 / $a.HttpRecords)) です。") }
    }
    $main = @($a.Metrics | Where-Object { $_.Rule.IsTime -and $_.Rule.Id -in 'responseTime', 'duration' } | Select-Object -First 1)
    if ($main.Count -eq 0) { $main = @($a.Metrics | Where-Object { $_.Rule.IsTime -and $_.Rule.Id -ne 'timeoutElapsed' } | Select-Object -First 1) }
    foreach ($m in $main) { $obs.Add("$($m.Rule.Name)の測定値は $(Format-CwlCount $m.All.Count) 件で、平均 $(Format-CwlNumber $m.All.Mean) ms、P95 $(Format-CwlNumber $m.All.P95) ms、最大 $(Format-CwlNumber $m.All.Max) ms です。") }
    $burst = @($a.Anomalies | Where-Object { $_.Kind -eq '急増' -and $_.Metric -eq 'ERROR 系件数' } | Sort-Object -Property @{ Expression = 'Value'; Descending = $true }, From)
    if ($burst.Count -gt 0) { $obs.Add("ERROR 系の急増候補が見つかりました。最大の区間を含む期間は $(& $span $burst[0].From $burst[0].To) で、1 区間の最大は $(Format-CwlNumber $burst[0].Value '#,##0') 件です。") }
    if ($a.GapCount -gt 0) {
        $g = @($a.Gaps | Sort-Object -Property @{ Expression = 'Seconds'; Descending = $true } | Select-Object -First 1)[0]
        $obs.Add("ログが $(Format-CwlDuration $a.GapThresholdSeconds)以上観測されなかった時間帯が $(Format-CwlCount $a.GapCount) か所あります。最長は $(& $span $g.From $g.To) の $(Format-CwlDuration $g.Seconds)です。")
    }
    if ($a.MaxErrorRun -ge 5) { $obs.Add("同一ストリーム内で ERROR 系が最大 $(Format-CwlCount $a.MaxErrorRun) 件連続しました ($(& $span $a.MaxErrorRunFrom $a.MaxErrorRunTo))。") }
    if ($null -ne $a.FirstHalf -and $a.Error -ge 10) {
        $h1 = $a.FirstHalf; $h2 = $a.SecondHalf
        $obs.Add("期間を前半と後半に分けると、ERROR 系は前半 $(Format-CwlCount $h1.Error) 件 (エラー率 $(Format-CwlPercent $h1.ErrorRate))、後半 $(Format-CwlCount $h2.Error) 件 (エラー率 $(Format-CwlPercent $h2.ErrorRate)) です。")
    }

    # ---- 追加調査
    foreach ($p in ($a.Presets | Where-Object { $_.Rule.Kind -eq 'error' } | Sort-Object -Property @{ Expression = 'Count'; Descending = $true } | Select-Object -First 5)) { $follow.Add("$($p.Rule.Name) ($(Format-CwlCount $p.Count) 件): $($p.Rule.Note)") }
    if ($biased.Count -gt 0) { $follow.Add('エラーが集中しているタスクについて、配置先・起動時刻・停止理由を ECS のイベントで確認してください。ログだけではタスクの状態を判定できません。') }
    if ($a.GapCount -gt 0) { $follow.Add('ログが観測されなかった時間帯について、収集対象の範囲、出力頻度、転送遅延を確認してください。停止や障害とは限りません。') }
    if ($a.OrphanContinuations -gt 0) { $follow.Add("先頭のレコードを特定できないスタックトレースの行が $(Format-CwlCount $a.OrphanContinuations) 件あります。検索・日時の条件で先頭行が対象外になっていないか確認してください。") }
    if ($a.Error -gt 0 -and $a.Correlations.Count -eq 0 -and $a.Ids.Count -eq 0) { $follow.Add('ログに Request ID や Trace ID が見つからないため、エラーに至る処理の流れは時刻の近さでしか追跡できません。') }

    # ---- 制約
    $limits.Add('本資料は、入力された CSV の範囲でログを集計したものです。根本原因を確定するものではありません。')
    if ($a.Total -gt 0) {
        $u = $a.LevelCounts[0]
        if ($u -gt 0) { $limits.Add("ログレベルを判定できなかったログが $(Format-CwlCount $u) 件 ($(Format-CwlPercent ($u / $a.Total))) あります。ERROR 系の件数には含まれません。") }
        $limits.Add('ログ件数はリクエスト件数や TPS を示すものではありません。急増・途絶・集中は統計的に抽出した候補です。')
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
