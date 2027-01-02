Set-StrictMode -Version 2.0
Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestHelpers.psm1'); Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestFramework.psm1')
$dir = New-TestDirectory; $n = "`n"; $script:no = 0
function New-LogCsv {
    <# @{ t; m; s } の一覧から CSV を作る。t は 2026-12-26T01:00:00Z からの秒数。 #>
    param([object[]]$Rows, [string]$Header = '@timestamp,@message,@logStream')
    $script:no++
    $t0 = New-Object DateTime 2026, 12, 26, 1, 0, 0
    $lines = $Rows | ForEach-Object { '{0},"{1}",{2}' -f $t0.AddSeconds($_.t).ToString('yyyy-MM-dd HH:mm:ss.fff'), $_.m.Replace('"', '""'), $(if ($_.ContainsKey('s')) { $_.s } else { 'ecs/app/0123456789abcdef0123456789abcdef' }) }
    return Write-TestFile (Join-Path $dir "log$($script:no).csv") ($Header + $n + ($lines -join $n))
}

Describe 'ログレベルの判定' {
    $cases = @(
        @('2026-12-26 10:00:00,123 ERROR [io.undertow] (default task-1) x', 'ERROR'), @('INFO: No ERROR found', 'INFO'), @('INFO retry succeeded after error', 'INFO'), @('[WARN] disk', 'WARN'), @('{"level":"error","message":"x"}', 'ERROR'), @('{"severity":"WARNING","msg":"x"}', 'WARNING'),
        @('The word ERROR appears in the middle of text', 'UNKNOWN'), @('plain text', 'UNKNOWN'), @('192.0.2.1 - - [26/Dec/2026:10:00:00 +0900] "GET / HTTP/1.1" 500 12 "-" "curl"', 'UNKNOWN'), @('FATAL: out of memory', 'FATAL'), @('2026-12-26T01:00:00Z E! [outputs] failed', 'ERROR'), @("Dec 26, 2026 10:00:00 AM org.apache.X y${n}SEVERE: z", 'ERROR'), @("12月 26, 2026 10:00:00 午前 org.apache.X y${n}警告: z", 'WARNING'), @('重大: 起動に失敗しました', 'ERROR'), @('詳細: 設定を確認してください', 'UNKNOWN'), @('26-Dec-2026 10:00:00.123 WARNING [main] org.apache.catalina.core.StandardService.initInternal x', 'WARNING')
    )
    $s = Invoke-TestAnalysis (New-LogCsv @($cases | ForEach-Object { @{ t = 0; m = $_[0] } }))
    try { $rec = Get-TestRecords $s } finally { Close-CwlSession $s }
    for ($i = 0; $i -lt $cases.Count; $i++) { $want = $cases[$i][1]; $got = $rec[$i]; It "$($cases[$i][0].Substring(0, [Math]::Min(48, $cases[$i][0].Length)).Replace($n, ' ')) → $want" { Assert-Equal $want "$($got.Level)" }.GetNewClosure() }
    It '利用者定義の規則では (?<level>...) のキャプチャを固定レベルより優先する' {
        $rules = New-Object Cwl.RuleSet
        $lr = New-Object Cwl.LevelRule; $lr.Id = 'custom'; $lr.Name = 'Custom'; $lr.Pattern = '^MYLOG\s+(?<level>WARN|ERROR)\b'; $lr.FixedLevel = 'INFO'
        $rules.LevelRules.Add($lr)
        $det = New-Object Cwl.LevelDetector $rules
        Assert-Equal 'WARN' "$($det.Detect('MYLOG WARN test').Level)"
        Assert-Equal 'ERROR' "$($det.Detect('MYLOG ERROR test').Level)"
    }
}

Describe '統計' {
    $v = [double[]](15, 20, 35, 40, 50)
    It '平均・中央値・標準偏差 (標本)' { $x = [Cwl.Distribution]::From([double[]](2, 4, 4, 4, 5, 5, 7, 9), 'Inclusive', 0); Assert-Close 5 $x.Mean; Assert-Close 4.5 $x.Median; Assert-Close 2.13808993529939 $x.StdDev 1e-9; Assert-Equal 8 $x.Count; Assert-Close 2 $x.Min; Assert-Close 9 $x.Max }
    It 'パーセンタイル: Excel の PERCENTILE.INC と同じ補間' { $x = [Cwl.Distribution]::From($v, 'Inclusive', 0); Assert-Close 46 $x.P90; Assert-Close 48 $x.P95; Assert-Close 49.6 $x.P99 }
    It 'パーセンタイル: 最近順位法' { $x = [Cwl.Distribution]::From($v, 'NearestRank', 0); Assert-Close 50 $x.P90; Assert-Close 50 $x.P95; Assert-Close 35 $x.Median }
    It '0 件・1 件で例外や誤った値を出さない' { $x = [Cwl.Distribution]::From([double[]]@(), 'Inclusive', 0); Assert-Equal 0 $x.Count; Assert-Equal $null $x.Mean; Assert-Equal $null $x.P95; $y = [Cwl.Distribution]::From([double[]]@(7), 'Inclusive', 0); Assert-Close 7 $y.P99; Assert-Equal $null $y.StdDev '1 件では標準偏差を算出不可とする' }
}

Describe '件数の集計' {
    $rows = @(0..599 | ForEach-Object { @{ t = $_; m = $(if ($_ % 10 -eq 0) { 'ERROR failed' } elseif ($_ % 10 -eq 1) { 'WARN slow' } else { "INFO ok duration=$($_)ms" }); s = "ecs/app/$('{0:x32}' -f ($_ % 3))" } })
    $s = Invoke-TestAnalysis (New-LogCsv $rows) @{ analysis = @{ intervalSeconds = 60 } }; $a = $s.Analysis
    It 'レベル別の件数・エラー率・WARN 率' { Assert-Equal @(600, 60, 60) @($a.Total, $a.Error, $a.Warn); Assert-Close 0.1 $a.ErrorRate; Assert-Equal 480 $a.LevelCounts[[int][Cwl.LogLevel]::INFO]; Assert-Equal 600 ($a.LevelCounts | Measure-Object -Sum).Sum }
    It '時系列: 区間ごとの件数の合計が全体と一致する' { Assert-Equal 10 $a.Series.Buckets.Count; Assert-Equal 600 ($a.Series.Buckets | Measure-Object Total -Sum).Sum; Assert-Equal 6 $a.Series.Buckets[0].Error; Assert-Equal 60 $a.Series.Buckets[9].Total }
    It 'ストリーム・タスク別' { Assert-Equal 3 $a.Streams.Count; Assert-Equal 600 ($a.Streams | Measure-Object Total -Sum).Sum; Assert-Equal 3 $a.Tasks.Count; Assert-Equal 60 ($a.Tasks | Measure-Object Error -Sum).Sum }
    It '処理時間の統計が、独立に計算した値と一致する' {
        $want = @(0..599 | Where-Object { $_ % 10 -gt 1 } | ForEach-Object { [double]$_ }); $m = @($a.Metrics | Where-Object { $_.All.Count -eq 480 })[0]
        Assert-Close (($want | Measure-Object -Average).Average) $m.All.Mean 1e-6; $sorted = $want | Sort-Object; $p = 0.95 * 479; $k = [Math]::Floor($p); Assert-Close ($sorted[$k] + ($p - $k) * ($sorted[$k + 1] - $sorted[$k])) $m.All.P95 1e-6
    }
    It '検索条件は母集団に影響せず、設定で変更できる' {
        $q = @{ search = @{ pattern = 'ERROR' }; analysis = @{ intervalSeconds = 60 } }; $x = New-CwlSession (Get-CwlConfig -Override $q); $x.Rules = $s.Rules; $x.Load = $s.Load; Invoke-CwlFilter $x; Invoke-CwlAnalyze $x; Assert-Equal 600 $x.Analysis.Total
        $q.analysis.target = 'displayed'; $x = New-CwlSession (Get-CwlConfig -Override $q); $x.Rules = $s.Rules; $x.Load = $s.Load; Invoke-CwlFilter $x; Invoke-CwlAnalyze $x; Assert-Equal 60 $x.Analysis.Total; Assert-Close 1 $x.Analysis.ErrorRate
        Assert-Equal $x.Analysis.Target $x.Analysis.ErrorRows()
        $q.search.pattern = 'WARN'
        $x = New-CwlSession (Get-CwlConfig -Override $q); $x.Rules = $s.Rules; $x.Load = $s.Load
        Invoke-CwlFilter $x; Invoke-CwlAnalyze $x
        Assert-Equal 60 $x.Analysis.Total
        Assert-Equal 0 $x.Analysis.ErrorRows().Length
    }
    It '閾値を超えた件数と割合を算出し、読み込み直さずに変更できる' {
        $f = { param($t) $x = New-CwlSession (Get-CwlConfig -Override @{ metricThresholds = $t }); $x.Rules = $s.Rules; $x.Load = $s.Load; Invoke-CwlFilter $x; Invoke-CwlAnalyze $x; @($x.Analysis.Metrics | Where-Object { $_.All.Count -eq 480 })[0] }
        $m = & $f @{ '*' = 499.5 }; Assert-Equal 80 $m.All.OverThreshold; Assert-Close (80 / 480) $m.All.OverRate; $m = & $f @{ duration = 599 }; Assert-Equal 0 $m.All.OverThreshold '閾値と同じ値は超過に数えない'; $m = & $f @{}; Assert-Equal $null $m.All.OverRate; Assert-Throws { & $f @{ duration = 'abc' } } 'metricThresholds'
    }
    It '対象が 0 件でも処理できる' { $x = New-CwlSession (Get-CwlConfig -Override @{ time = @{ start = '2030-01-01' } }); $x.Rules = $s.Rules; $x.Load = $s.Load; Invoke-CwlFilter $x; Invoke-CwlAnalyze $x; Assert-Equal 0 $x.Analysis.Total; Assert-Equal $null $x.Analysis.ErrorRate; Assert-Equal 0 $x.Analysis.Errors.Count }
    It '並列度を変えても結果が同じ' {
        $sig = { param($d) $x = New-CwlSession (Get-CwlConfig -Override @{ performance = @{ degreeOfParallelism = $d }; analysis = @{ intervalSeconds = 60 } }); $x.Rules = $s.Rules; try { Invoke-CwlLoad $x $s.Load.Store.Files[0].Path; Invoke-CwlFilter $x; Invoke-CwlAnalyze $x; ($x.Analysis.Errors | ForEach-Object { "$($_.Count)|$($_.Normalized)|$($_.FirstSeq)" }) -join ';'; ($x.Analysis.Metrics | ForEach-Object { "$($_.All.P95)" }) -join ';'; ($x.Load.Order -join ',').GetHashCode() } finally { Close-CwlSession $x } }
        Assert-Equal @(& $sig 1) @(& $sig 8)
    }
    Close-CwlSession $s
}

Describe '例外とスタックトレース' {
    $trace = "ERROR [x] (task-1) failed${n}org.hibernate.JDBCException: could not extract${n}`tat a.b.C.d(C.java:10)${n}`tat a.b.C.e(C.java:20)${n}Caused by: com.mysql.CommunicationsException: link failure${n}`tat m.n.O.p(O.java:1)${n}`t... 2 more${n}Caused by: java.net.SocketTimeoutException: Read timed out${n}`tat java.net.X.y(X.java:3)${n}`tSuppressed: java.io.IOException: close failed${n}`t`tat z.Z.z(Z.java:9)"
    It '例外クラス・メッセージ・Caused by の連鎖・Suppressed を取り出す' {
        $s = Invoke-TestAnalysis (New-LogCsv @(@{ t = 0; m = $trace }))
        try { $e = $s.Analysis.Errors[0]; Assert-Equal 'org.hibernate.JDBCException' $e.ExceptionClass; Assert-Equal 'java.net.SocketTimeoutException' $e.DeepestCause; Assert-Match 'java\.net\.SocketTimeoutException:1/0' (($s.Analysis.Exceptions | ForEach-Object { "$($_.ClassName):$($_.CausedBy)/$($_.Suppressed)" }) -join ' '); Assert-Equal 1 $s.Load.ValidRecords } finally { Close-CwlSession $s }
    }
    It 'ID や数値だけが異なるメッセージを同じ種類にまとめ、原文も保持する' {
        $s = Invoke-TestAnalysis (New-LogCsv @(1..20 | ForEach-Object { @{ t = $_; m = "ERROR Request ID: REQ-$($_ * 7919) failed after $(10000 + $_)ms from 192.0.2.$_" } }))
        try { Assert-Equal 1 $s.Analysis.Errors.Count; $e = $s.Analysis.Errors[0]; Assert-Equal 20 $e.Count; Assert-Match '<REQUEST_ID>.*<DURATION>.*<IP>' $e.Normalized; Assert-Match 'REQ-7919' (Get-TestRecords $s)[$e.FirstSeq].Message } finally { Close-CwlSession $s }
    }
    It '数字を含まない X-Ray の Trace ID も同じ種類にまとめる' {
        $s = Invoke-TestAnalysis (New-LogCsv @(@{ t = 0; m = 'ERROR trace 1-aaaaaaaa-bbbbbbbbbbbbbbbbbbbbbbbb' }, @{ t = 1; m = 'ERROR trace 1-bbbbbbbb-cccccccccccccccccccccccc' }))
        try { Assert-Equal 1 $s.Analysis.Errors.Count; Assert-Equal 2 $s.Analysis.Errors[0].Count; Assert-Match '<TRACE_ID>' $s.Analysis.Errors[0].Normalized } finally { Close-CwlSession $s }
    }
    It '短縮表記の IPv6 アドレスも正規化して同じ種類のエラーにまとめる' {
        $s = Invoke-TestAnalysis (New-LogCsv @(@{ t = 0; m = 'ERROR connect failed from 2001:db8::1' }, @{ t = 1; m = 'ERROR connect failed from 2001:db8:85a3::8a2e:370:7334' }))
        try { Assert-Equal 1 $s.Analysis.Errors.Count; Assert-Equal 2 $s.Analysis.Errors[0].Count; Assert-Match '<IP>' $s.Analysis.Errors[0].Normalized } finally { Close-CwlSession $s }
    }
    It 'HTTP ステータス・SQLState・JBoss コードは正規化で失わない' {
        $s = Invoke-TestAnalysis (New-LogCsv @(@{ t = 0; m = 'ERROR WFLYCTL0013: Operation failed' }, @{ t = 1; m = 'ERROR WFLYSRV0026: started with errors' }, @{ t = 2; m = 'ERROR SQLState: 08S01 lost' }, @{ t = 3; m = 'ERROR SQLState: 40001 deadlock' }, @{ t = 4; m = 'ERROR HTTP status 503 returned' }, @{ t = 5; m = 'ERROR HTTP status 500 returned' }))
        try { Assert-Equal 6 $s.Analysis.Errors.Count } finally { Close-CwlSession $s }
    }
    It '分割されたスタックトレースは、連続する可能性として扱い自動では結合しない' {
        $s = Invoke-TestAnalysis (New-LogCsv @(@{ t = 0; m = 'ERROR failed' }, @{ t = 0.001; m = 'java.lang.IllegalStateException: x' }, @{ t = 0.002; m = "`tat a.B.c(B.java:1)" }, @{ t = 0.003; m = "`tat a.B.d(B.java:2)" }))
        try { Assert-Equal 4 $s.Load.ValidRecords; Assert-Equal 4 $s.Analysis.Total } finally { Close-CwlSession $s }
    }
}

Describe '事象の検出 (プリセット)' {
    $s = Invoke-TestAnalysis (New-LogCsv @(@{ t = 0; m = '10:00:00,000 INFO  [com.arjuna.ats.jbossatx] (x) ARJUNA012170: TransactionStatusManager started on port 4713' }, @{ t = 1; m = '10:00:01,000 WARN  [com.arjuna.ats.arjuna] (x) ARJUNA012117: TransactionReaper::check timeout for TX 0:ffff in state RUN' },
            @{ t = 2; m = 'ERROR java.net.SocketTimeoutException: Read timed out' }, @{ t = 3; m = 'WARN IJ000655: No managed connections available within configured blocking timeout' }, @{ t = 4; m = '192.0.2.1 - - [26/Dec/2026:10:00:00 +0900] "GET /health HTTP/1.1" 200 2 "-" "ELB-HealthChecker/2.0"' }))
    $hit = @{}; foreach ($p in $s.Analysis.Presets) { $hit[$p.Rule.Name] = [int]$p.Count }
    It 'タイムアウト・接続プールの枯渇・トランザクションの時間切れ・ヘルスチェックを検出する' { foreach ($k in 'SocketTimeoutException', '接続プールの枯渇', 'トランザクションタイムアウト', 'ヘルスチェック') { Assert-Equal 1 $hit[$k] $k } }
    It '起動時の正常なメッセージ (ARJUNA012170) を、トランザクションの異常とみなさない' { Assert-Equal 2 $hit['ARJUNA 系メッセージ']; foreach ($k in $hit.Keys) { if ($k -match 'トランザクション') { Assert-True ($hit[$k] -le 1) $k } }; Assert-Equal 0 @($s.Analysis.Presets | Where-Object { $_.Rule.Kind -eq 'error' -and $_.SampleSeq -eq 0 }).Count }
    Close-CwlSession $s
}

Describe 'HTTP ステータス' {
    It 'アクセスログ・本文・JSON から取り出し、終了コードと取り違えない' {
        $c = @(@('192.0.2.1 - - [26/Dec/2026:10:00:00 +0900] "GET /a HTTP/1.1" 502 12 "-" "curl"', 502), @('INFO status=404 path=/x', 404), @('{"httpStatus":503}', 503), @('Container exited with status 137', 0), @('process exit status 255', 0), @('terminated with status 137', 0), @('process status 137', 0), @('INFO 200 records updated', 0))
        $s = Invoke-TestAnalysis (New-LogCsv @($c | ForEach-Object { @{ t = 0; m = $_[0] } })); try { $r = Get-TestRecords $s } finally { Close-CwlSession $s }; for ($i = 0; $i -lt $c.Count; $i++) { Assert-Equal $c[$i][1] ([int]$r[$i].Index.HttpStatus) $c[$i][0] }
    }
}

Describe '重複' {
    It '同じファイルでイベント ID の有無が混在しても別ファイルとの重複にしない' {
        $p = Write-TestFile (Join-Path $dir 'mixed-id.csv') "timestamp,message,eventId${n}1798246800000,same,${n}1798246800000,same,E1${n}1798246800000,same,E2"
        $s = Invoke-TestAnalysis $p @{ dedup = 'acrossFiles' }
        try {
            Assert-Equal 3 $s.Filter.Displayed
            Assert-Equal 0 $s.Load.DuplicateAcrossFiles
            Assert-Equal 1 $s.Load.RepeatInFile
            $s.Config.dedup = 'all'; Invoke-CwlFilter $s
            Assert-Equal @(1, 2) ([Cwl.FilterEngine]::View($s.Load, 'displayed'))
        } finally { Close-CwlSession $s }
    }
    It '複数ファイルで ID の有無が混在したら異なる ID と最多件数の両方を保つ' {
        $p = Write-TestFile (Join-Path $dir 'ids-a.csv') "timestamp,message,eventId${n}1798246800000,same,E1${n}1798246800000,same,${n}1798246800000,same,"
        $q = Write-TestFile (Join-Path $dir 'ids-b.csv') "timestamp,message,eventId${n}1798246800000,same,E2${n}1798246800000,same,"
        $s = Invoke-TestAnalysis @($p, $q) @{ dedup = 'acrossFiles' }
        try {
            Assert-Equal @(0, 1, 3) ([Cwl.FilterEngine]::View($s.Load, 'displayed'))
            Assert-Equal 2 $s.Load.DuplicateAcrossFiles
            $s.Config.dedup = 'all'; Invoke-CwlFilter $s
            Assert-Equal @(0, 3) ([Cwl.FilterEngine]::View($s.Load, 'displayed'))
        } finally { Close-CwlSession $s }
    }
    It '同じ文字列でも eventId と @ptr を同じ種類の識別子として扱わない' {
        $p = Write-TestFile (Join-Path $dir 'id-type.csv') "timestamp,message,eventId,@ptr${n}1798246800000,first,abc,${n}1798246800001,second,,abc${n}1798246800001,second,,abc"
        $s = Invoke-TestAnalysis $p @{ dedup = 'byId' }
        try { Assert-Equal 1 $s.Load.DuplicateById; Assert-Equal @(0, 1) ([Cwl.FilterEngine]::View($s.Load, 'displayed')) } finally { Close-CwlSession $s }
    }
    $row = '2026-12-26 01:00:00.000,"INFO a",s1'
    It '既定では検出だけを行い、除外しない' { $a = Write-TestFile (Join-Path $dir 'd1.csv') "@timestamp,@message,@logStream${n}$row${n}$row"; $s = Invoke-TestAnalysis $a; try { Assert-Equal 2 $s.Filter.Displayed; Assert-Equal 1 @([Cwl.FilterEngine]::View($s.Load, 'dupcandidate')).Count } finally { Close-CwlSession $s } }
    It '別ファイル間の一致と、同一ファイル内の繰り返しを区別して除外できる' {
        $a = Join-Path $dir 'd1.csv'; $b = Write-TestFile (Join-Path $dir 'd2.csv') "@timestamp,@message,@logStream${n}$row${n}2026-12-26 01:00:01.000,""INFO b"",s1"
        foreach ($c in @('none', 4), @('byId', 4), @('acrossFiles', 3), @('all', 2)) { $s = Invoke-TestAnalysis @($a, $b) @{ dedup = $c[0] }; try { Assert-Equal $c[1] $s.Filter.Displayed "dedup=$($c[0])"; Assert-True $s.Filter.IsConsistent } finally { Close-CwlSession $s } }
    }
    It 'イベント ID が同じものだけを除外する' { $a = Write-TestFile (Join-Path $dir 'd3.csv') "timestamp,message,eventId${n}1798246800000,same,E1${n}1798246800000,same,E2${n}1798246800000,same,E1"; $s = Invoke-TestAnalysis $a @{ dedup = 'byId' }; try { Assert-Equal 2 $s.Filter.Displayed; Assert-Equal 1 $s.Filter.Duplicate } finally { Close-CwlSession $s } }
    It '@ptr が異なるレコードは、内容が同じでも別ファイル間の重複にしない' {
        $a = Write-TestFile (Join-Path $dir 'p1.csv') "@timestamp,@message,@ptr${n}2026-12-26 01:00:00.000,INFO same,ptr-1"
        $b = Write-TestFile (Join-Path $dir 'p2.csv') "@timestamp,@message,@ptr${n}2026-12-26 01:00:00.000,INFO same,ptr-2"
        $s = Invoke-TestAnalysis @($a, $b) @{ dedup = 'acrossFiles' }
        try { Assert-Equal 2 $s.Filter.Displayed; Assert-Equal 0 $s.Load.DuplicateAcrossFiles } finally { Close-CwlSession $s }
    }
}

Describe '相関と異常の候補' {
    It '同じ ID を重ねて指定しても同一レコードを二重計上せず、別の ID の関連付けも保つ' {
        $p = Write-TestFile (Join-Path $dir 'focus.csv') "@timestamp,@message,requestId,correlationId${n}2026-12-26 01:00:00,ERROR one,req-1000,req-1000${n}2026-12-26 01:00:01,INFO two,req-1000,${n}2026-12-26 01:00:02,ERROR three,req-2000,"
        $s = Invoke-TestAnalysis $p @{ correlation = @{ ids = @(' req-1000 ', 'req-1000') } }
        try {
            $groups = $s.Analysis.Correlations
            Assert-Equal 2 $groups.Count
            Assert-Equal 'req-1000' $groups[0].Value
            Assert-Equal 2 $groups[0].Total
            Assert-Equal 1 $groups[0].Errors
            Assert-Equal 'req-2000' $groups[1].Value
            Assert-Equal 1 $groups[1].Total
        } finally { Close-CwlSession $s }
    }
    It '途絶候補の総数を保ち、長さが同じときは先に発生した区間を優先して時刻順に掲載する' {
        $p = New-LogCsv @(0, 1, 6, 8, 13, 22, 24 | ForEach-Object { @{ t = $_; m = 'INFO ok' } })
        $s = Invoke-TestAnalysis $p @{ anomaly = @{ gapFactor = 0; gapMinSeconds = 1; maxGaps = 2 } }
        try {
            Assert-Equal 6 $s.Analysis.GapCount
            Assert-Equal 2 $s.Analysis.Gaps.Count
            Assert-Equal (Get-Ticks '2026-12-26T01:00:01Z') $s.Analysis.Gaps[0].From
            Assert-Close 5 $s.Analysis.Gaps[0].Seconds
            Assert-Close 9 $s.Analysis.Gaps[1].Seconds
        } finally { Close-CwlSession $s }
    }
    It 'Trace ID で複数ファイルのログを関連付ける' {
        $t = '1-5759e988-bd862e3fe1be46a994272793'; $a = New-LogCsv @(@{ t = 0; m = "INFO start traceId=$t" }, @{ t = 1; m = 'INFO other traceId=1-5759e988-000000000000000000000000' }); $b = New-LogCsv @(@{ t = 2; m = "ERROR end traceId=$t"; s = 'ecs/back/ffffffffffffffffffffffffffffffff' })
        $s = Invoke-TestAnalysis @($a, $b); try { $i = 0; while ($s.Rules.IdRules[$i].Id -ne 'traceId') { $i++ }; Assert-Equal 2 @([Cwl.CorrelationAnalyzer]::Related($s.Load, $i, $t, $null)).Count } finally { Close-CwlSession $s }
    }
    It '指定時刻の前後のログを抽出する (両端を含む)' { $s = Invoke-TestAnalysis (New-LogCsv @(0..100 | ForEach-Object { @{ t = $_; m = 'INFO x' } })); try { Assert-Equal 21 @([Cwl.CorrelationAnalyzer]::Around($s.Load.Store, [Cwl.FilterEngine]::View($s.Load, 'all'), (Get-Ticks '2026-12-26T01:00:50Z'), 10)).Count } finally { Close-CwlSession $s } }
    It '急増とログの空白を候補として検出する' {
        $rows = @(0..3599 | Where-Object { $_ % 10 -eq 0 -and -not ($_ -ge 2400 -and $_ -lt 3000) } | ForEach-Object { @{ t = $_; m = 'INFO x' } }) + @(1200..1259 | ForEach-Object { @{ t = $_; m = 'ERROR spike' } })
        $s = Invoke-TestAnalysis (New-LogCsv $rows) @{ analysis = @{ intervalSeconds = 60 } }
        try { $k = ($s.Analysis.Anomalies | ForEach-Object { "$($_.Kind) $($_.Metric)" }) -join ' / '; Assert-Match '急増 .*ERROR' $k; Assert-True ($s.Analysis.Gaps.Count -ge 1) 'ログのない期間を検出すること'; Assert-Equal 610 ([int]$s.Analysis.Gaps[0].Seconds) } finally { Close-CwlSession $s }
    }
    It '件数の少ない区間の 1 件のエラーを、エラー率の急増とみなさない。連続する区間は 1 つの候補にまとめる' {
        $rows = @(0..3599 | Where-Object { $_ % 5 -eq 0 } | ForEach-Object { @{ t = $_; m = $(if ($_ -eq 300) { 'ERROR single' } else { 'INFO x' }) } }); $s = Invoke-TestAnalysis (New-LogCsv $rows) @{ analysis = @{ intervalSeconds = 60 } }; try { Assert-Equal 0 @($s.Analysis.Anomalies | Where-Object { $_.Metric -match 'ERROR|エラー率' }).Count } finally { Close-CwlSession $s }
        $rows += @(600..719 | ForEach-Object { @{ t = $_; m = 'ERROR burst' } }); $s = Invoke-TestAnalysis (New-LogCsv $rows) @{ analysis = @{ intervalSeconds = 60 } }; try { $a = @($s.Analysis.Anomalies | Where-Object { $_.Metric -eq 'ERROR 系件数' -and $_.Method -like '標準偏差*' }); Assert-Equal 1 $a.Count; Assert-Equal 120 ([int](($a[0].To - $a[0].From) / 1e7)); Assert-Match '連続 2 区間' $a[0].Note } finally { Close-CwlSession $s }
    }
    It '指定した期間の開始・終了とログの間が空いている場合も、途絶の候補として示す' {
        $s = Invoke-TestAnalysis (New-LogCsv @(0..60 | ForEach-Object { @{ t = 1200 + $_; m = 'INFO x' } })) @{ time = @{ start = '2026-12-26T01:00:00Z'; end = '2026-12-26T02:00:00Z' } }
        try { Assert-Equal @('期間の開始から最初のログまで', '最後のログから期間の終了まで') @($s.Analysis.Gaps | ForEach-Object { $_.Edge }); Assert-Equal @(1200, 2340) @($s.Analysis.Gaps | ForEach-Object { [int]$_.Seconds }) } finally { Close-CwlSession $s }
    }
    It 'エラーの種類が上限を超えた場合は、超過分をまとめて件数を保つ' {
        $s = New-CwlSession (Get-CwlConfig); $s.Rules = Get-TestRules; $k = @('alpha', 'bravo', 'charlie', 'delta', 'echo')
        try { Invoke-CwlLoad $s (New-LogCsv @(0..19 | ForEach-Object { @{ t = $_; m = "ERROR $($k[$_ % 5]) broken" } })); Invoke-CwlFilter $s; $o = New-CwlAnalysisOptions $s; $o.MaxErrorKinds = 3; $s.Analysis = [Cwl.AnalysisEngine]::Run($s.Load, $s.Filter, $o, $null); Assert-Equal 3 $s.Analysis.ErrorKinds; Assert-Equal 8 $s.Analysis.UnclassifiedErrors; Assert-Equal 20 ($s.Analysis.Errors | Measure-Object Count -Sum).Sum; Assert-Match '個別に分類していません' ((Get-CwlSessionWarnings $s) -join ' ') } finally { Close-CwlSession $s }
    }
    It 'データが少ない場合は、異常と判定せず不足を示す' { $s = Invoke-TestAnalysis (New-LogCsv @(0..4 | ForEach-Object { @{ t = $_; m = 'ERROR x' } })); try { Assert-Equal 0 $s.Analysis.Anomalies.Count; Assert-Match '不足' (($s.Analysis.AnomalyMethods | ForEach-Object { "$($_.Status) $($_.Detail)" }) -join ' ') } finally { Close-CwlSession $s } }
    It '移動平均との比: 誤差が 0 に戻った後に浮動小数点誤差で偽の急増を出さない' {
        # 区間 0..2 で割り切れないエラー率 (1/30=3.333...%, 1/70 など) を出し、区間 3..8 を 0%、区間 9 で 3/30=10% にする。
        # 直前 5 区間 (4..8) の平均は厳密に 0 であり、移動平均との比の急増候補は 0 件でなければならない。
        $rows = New-Object 'System.Collections.Generic.List[object]'
        for ($b = 0; $b -lt 12; $b++) {
            $err = if ($b -eq 0) { 1 } elseif ($b -eq 1) { 2 } elseif ($b -eq 2) { 1 } elseif ($b -eq 9) { 3 } else { 0 }
            $tot = if ($b -eq 1) { 30 } else { 35 }
            for ($k = 0; $k -lt $tot; $k++) { $rows.Add(@{ t = $b * 60 + $k; m = $(if ($k -lt $err) { 'ERROR fail' } else { 'INFO ok' }) }) }
        }
        $s = Invoke-TestAnalysis (New-LogCsv $rows.ToArray()) @{ analysis = @{ intervalSeconds = 60 } }
        try {
            $rateSpike = @($s.Analysis.Anomalies | Where-Object { $_.Metric -eq 'エラー率' -and $_.Method -eq '移動平均との比' })
            Assert-Equal 0 $rateSpike.Count
        } finally { Close-CwlSession $s }
    }
    It 'JSON の明示的な単位は仮定とせず、埋め込み JSON でも本文の性能値を抽出する' {
        $p = New-LogCsv @(@{ t = 0; m = '{"duration":"2s","msg":"ok"}' }, @{ t = 1; m = 'INFO {"k":"v"} duration=150ms' })
        $s = Invoke-TestAnalysis $p
        try {
            $m = @($s.Analysis.Metrics | Where-Object { $_.Rule.Id -eq 'duration' })[0]
            Assert-Equal 2 $m.All.Count
            Assert-Equal 0 $m.UnitAssumed
            Assert-Close 2000 $m.All.Max
            Assert-Close 150 $m.All.Min
        } finally { Close-CwlSession $s }
    }
    if ($PSVersionTable.PSEdition -ne 'Core') {
        It 'LogGridView.SortView: 日時不明を昇順の末尾に置き、索引列をディスク読込なしで並べ替える' {
            $p = Write-TestFile (Join-Path $dir 'sortview.csv') "@timestamp,@message,@logStream${n}invalid,no time,s-b${n}2026-12-26 01:00:02,second,s-a${n}2026-12-26 01:00:01,first,s-c"
            $s = Invoke-TestAnalysis $p
            try {
                $v = [Cwl.FilterEngine]::View($s.Load, 'all')
                $byTime = [Cwl.LogGridView]::SortView($s.Load, $v, 'time', $false, $s.DisplayZone, $null)
                $rd = $s.Load.Store.OpenReader()
                try { Assert-Equal @('first', 'second', 'no time') @($byTime | ForEach-Object { $rd.Read($_).Message }) } finally { $rd.Dispose() }
                $byStream = [Cwl.LogGridView]::SortView($s.Load, $v, 'stream', $false, $s.DisplayZone, $null)
                Assert-Equal @('s-a', 's-b', 's-c') @($byStream | ForEach-Object { $s.Load.Store.Sources[$s.Load.Store.Index[$_].SourceId].Stream })
            } finally { Close-CwlSession $s }
        }
    }
}
Describe '分析結果の説明と時間帯別の集計' {
    It 'ごく小さい割合をゼロや全件と区別する' {
        Assert-Equal '0.0%' (Format-CwlPercent 0)
        Assert-Equal '0.1% 未満' (Format-CwlPercent 0.00001)
        Assert-Equal '99.9% 超' (Format-CwlPercent 0.99999)
        Assert-Equal '100.0%' (Format-CwlPercent 1)
        Assert-Equal '算出不可' (Format-CwlPercent $null)
    }
    It '低速ログの掲載を 0 件にしても統計と試験ラベル別の集計は維持する' {
        $s = Invoke-TestAnalysis (New-LogCsv @(@{ t = 0; m = 'INFO duration=12ms' }, @{ t = 1; m = 'INFO duration=30ms' })) @{ analysis = @{ slowRecords = 0 } }
        try {
            $metric = $s.Analysis.Metrics[0]
            Assert-Equal 0 $metric.Slowest.Count
            Assert-Equal 21 $metric.All.Mean
            Assert-Equal 21 $metric.ByLabel[$s.Analysis.Labels[0].Name].Mean
        } finally { Close-CwlSession $s }
    }
    It '日時不明の ERROR は全体に含め、区間平均には含めない' {
        $p = Write-TestFile (Join-Path $dir 'mixed.csv') "@timestamp,@message${n}2026-12-26 01:00:00,ERROR x${n}2026-12-26 01:01:00,ERROR x${n}invalid,ERROR x"
        $s = Invoke-TestAnalysis $p @{ analysis = @{ intervalSeconds = 60 } }
        try {
            $f = Get-CwlFindings $s
            Assert-Equal 3 $s.Analysis.Error
            Assert-Match '日時不明.*1 件' ($f.Overview -join ' ')
            Assert-Match '平均.*1\.0 件' ($f.Observations -join ' ')
            Assert-Match '終了時刻を含まない' ($f.Observations -join ' ')
        } finally { Close-CwlSession $s }
    }
    It '指定期間が日をまたぐ場合は、ログが 1 日に集中していても日付を表示する' {
        $p = New-LogCsv @(@{ t = 0; m = 'ERROR x' }, @{ t = 1; m = 'ERROR x' })
        $s = Invoke-TestAnalysis $p @{ time = @{ start = '2026-12-25'; end = '2026-12-27' }; analysis = @{ intervalSeconds = 60 } }
        try {
            $text = (Get-CwlFindings $s).Observations -join ' '
            Assert-Match '最も多い時間帯.*2026/12/26' $text
            Assert-Match '平均は 0\.1 件未満' $text
        } finally { Close-CwlSession $s }
    }
    It '集計対象の大文字・小文字を区別せず、表示対象に絞り込む' {
        $p = New-LogCsv @(@{ t = 0; m = 'ERROR failed' }, @{ t = 1; m = 'INFO done' })
        $s = Invoke-TestAnalysis $p @{ search = @{ pattern = 'done' }; analysis = @{ target = 'Displayed' } }
        try { Assert-Equal 1 $s.Analysis.Total; Assert-Equal 0 $s.Analysis.Error } finally { Close-CwlSession $s }
    }
    It 'ファイル別の入力タイムゾーンを記録し、UTC を仮定した件数を区別する' {
        $p = New-LogCsv @(@{ t = 0; m = 'INFO local' })
        $q = New-LogCsv @(@{ t = 1; m = 'INFO utc' })
        $s = Invoke-TestAnalysis @($p, $q) @{ input = @{ files = @(@{ path = $p; timeZone = 'JST' }) } }
        try {
            $m = New-CwlManifest $s
            Assert-Match '1 件.*UTC と仮定' ($m.warnings -join ' ')
            Assert-Equal 'Tokyo Standard Time' $m.inputs[0].inputTimeZone
            Assert-Equal $false $m.inputs[0].inputTimeZoneAssumed
            Assert-Equal $true $m.inputs[1].inputTimeZoneAssumed
        } finally { Close-CwlSession $s }
    }
    It '1 件だけでも指定期間の両端とログの間隔を判定し、掲載件数を制限する' {
        $s = Invoke-TestAnalysis (New-LogCsv @( @{ t = 0; m = 'INFO x' } )) @{ time = @{ start = '2026-12-26 09:57'; end = '2026-12-26 10:02' }; anomaly = @{ maxGaps = 1 } }
        try {
            Assert-Equal 2 $s.Analysis.GapCount
            Assert-Equal 1 $s.Analysis.Gaps.Count
            Assert-Equal 180 $s.Analysis.Gaps[0].Seconds
            Assert-Equal $null $s.Analysis.IntervalP95Seconds
        } finally { Close-CwlSession $s }
    }
}
Describe '検索範囲とレポートの整合性' {
    It '検索一致後の除外と全体の除外を分けて示し、実際の集計対象をエラー率の分母とする' {
        $p = New-LogCsv @(@{ t = 0; m = 'ERROR hit' }, @{ t = 1; m = 'INFO other' }, @{ t = 2; m = 'WARN hit' }, @{ t = 3; m = 'WARN other' })
        foreach ($target in 'population', 'displayed') {
            $s = Invoke-TestAnalysis $p @{ search = @{ pattern = 'hit' }; exclude = @{ levels = @('WARN') }; analysis = @{ target = $target } }
            try {
                $summary = (Get-CwlFindings $s).Overview -join ' '
                Assert-Match '一致した 2 件のうち、1 件を除外' $summary
                Assert-Match '合計 2 件.*一致しなかった 1 件.*検索不一致' $summary
                if ($target -eq 'population') { Assert-Match '集計対象 2 件のうち.*エラー率 50' $summary }
                else { Assert-Match '集計対象 1 件のうち.*エラー率 100' $summary }
            } finally { Close-CwlSession $s }
        }
    }
    It '検索一致がなく全件が除外条件にも該当した場合は両方の理由を示す' {
        $s = Invoke-TestAnalysis (New-LogCsv @(@{ t = 0; m = 'INFO other' })) @{ search = @{ pattern = 'hit' }; exclude = @{ levels = @('INFO') } }
        try { Assert-Match '一致するログはありません.*すべて除外条件' ((Get-CwlFindings $s).Overview -join ' ') }
        finally { Close-CwlSession $s }
    }
    It '集計対象から外れたレコードにだけある識別子と HTTP ステータスも一覧に残す' {
        $p = Write-TestFile (Join-Path $dir 'fields.csv') "@timestamp,@message,requestId,httpStatus${n}2026-12-26T01:00:00Z,INFO ok,,${n}2026-12-26T01:00:01Z,ERROR failed,req-1234,503"
        $s = Invoke-TestAnalysis $p @{ exclude = @{ levels = @('ERROR') } }
        try {
            Assert-Equal 0 $s.Analysis.Ids.Count
            Assert-Equal 0 $s.Analysis.HttpRecords
            foreach ($key in 'excluded', 'all') {
                $seqs = [Cwl.FilterEngine]::View($s.Load, $key)
                $csv = Export-CwlCsv $s $null $key $seqs (Join-Path $dir 'out.xlsx')
                $last = @(Import-Csv -LiteralPath $csv -Encoding UTF8)[-1]
                Assert-Equal 'req-1234' $last.'Request ID'
                Assert-Equal '503' $last.HTTP
            }
        } finally { Close-CwlSession $s }
    }
    It '検索に一致した全件を除外した場合は、一致なしと区別して説明する' {
        $p = New-LogCsv @(@{ t = 0; m = 'ERROR failed' }, @{ t = 1; m = 'INFO done' })
        $s = Invoke-TestAnalysis $p @{ search = @{ pattern = 'failed' }; exclude = @{ levels = @('ERROR') }; analysis = @{ target = 'displayed' } }
        try {
            Assert-Equal 1 $s.Filter.Matched
            Assert-Equal 0 $s.Analysis.Total
            Assert-Match '一致.*1 件.*すべて.*除外' ((Get-CwlFindings $s).Overview -join ' ')
        } finally { Close-CwlSession $s }
    }
    It 'エラー件数が閾値ちょうどでも該当し、説明にも等号を含める' {
        $s = Invoke-TestAnalysis (New-LogCsv @(@{ t = 0; m = 'ERROR failed' })) @{ anomaly = @{ errorCountThreshold = 1; errorRateThreshold = 100; minCount = 1 } }
        try {
            $hits = @($s.Analysis.Anomalies | Where-Object { $_.Method -eq '閾値' })
            Assert-Equal 2 $hits.Count
            foreach ($hit in $hits) { Assert-Equal $hit.Limit $hit.Value; Assert-Equal '閾値以上' $hit.Kind }
        } finally { Close-CwlSession $s }
    }
    It '実行記録の警告は 0 件なら空配列、複数あれば 1 件ずつ格納する' {
        $s = Invoke-TestAnalysis (New-LogCsv @(@{ t = 0; m = 'INFO ok' })) @{ input = @{ timeZone = 'UTC' }; masking = @{ enabled = $true } }
        try {
            Assert-Equal 0 (Get-CwlSessionWarnings $s).Length
            Assert-Equal 0 (New-CwlManifest $s).warnings.Count
            $s.Warnings.Add('連絡先 example@example.org')
            $s.Warnings.Add('次の警告')
            $json = Write-CwlManifest $s @() (Join-Path $dir 'warnings')
            Assert-Equal @('連絡先 [MASKED:EMAIL]', '次の警告') (Read-CwlJson $json).warnings
        } finally { Close-CwlSession $s }
    }
}
Describe '降順のファイルと同時刻のイベント' {
    It '同時刻の並びは読み込み順を守り、先頭の日時不明は末尾に置く' {
        $p = Write-TestFile (Join-Path $dir 'reverse.csv') "@timestamp,@message${n}invalid,u${n}invalid,v${n}2026-12-26T00:00:02Z,a${n}2026-12-26T00:00:02Z,b${n}2026-12-26T00:00:01Z,c${n}2026-12-26T00:00:00Z,d${n}2026-12-26T00:00:00Z,e"
        $s = Invoke-TestAnalysis $p
        try { Assert-Equal @(5, 6, 4, 2, 3, 0, 1) $s.Load.Order } finally { Close-CwlSession $s }
    }
}
Describe '異常候補がない場合のレポート' {
    It 'エラー率の閾値を指定しても必要件数を満たす区間がなければ判定済みにしない' {
        $s = Invoke-TestAnalysis (New-LogCsv @(@{ t = 0; m = 'ERROR single' })) @{ anomaly = @{ errorRateThreshold = 20 } }
        try {
            $method = @($s.Analysis.AnomalyMethods | Where-Object { $_.Method -eq '閾値' -and $_.Metric -eq 'エラー率' })[0]
            Assert-Equal '標本不足' $method.Status
            Assert-Equal 0 $method.Samples
            Assert-Match '不足.*判定できません' (Get-CwlFindings $s).AnomalyNote
        } finally { Close-CwlSession $s }
    }
    It '日時のないログを異常なしと扱わない' {
        $s = Invoke-TestAnalysis (Write-TestFile (Join-Path $dir 'no-dates.csv') "@message${n}INFO ok${n}WARN retry")
        try { Assert-Match '日時.*判定できません' (Get-CwlFindings $s).AnomalyNote } finally { Close-CwlSession $s }
    }
    It '1 件で判定できない場合と、2 件の間隔を判定できた場合を区別する' {
        $p = New-LogCsv @(@{ t = 0; m = 'INFO a' })
        $s = Invoke-TestAnalysis $p
        try { Assert-Match '不足.*判定できません' (Get-CwlFindings $s).AnomalyNote } finally { Close-CwlSession $s }
        $s = Invoke-TestAnalysis @($p, (New-LogCsv @(@{ t = 1; m = 'INFO b' })))
        try { Assert-Match '候補は見つかりません' (Get-CwlFindings $s).AnomalyNote } finally { Close-CwlSession $s }
    }
}
Describe 'サマリーの記録期間' {
    It '小数秒のある記録時刻をそのまま示し、経過時間が概算であることを明記する' {
        # AddSeconds の丸めは .NET の版で異なるため、ミリ秒を含む元の文字列を指定する。
        $p = Write-TestFile (Join-Path $dir 'precision.csv') "@timestamp,@message${n}2026-12-26T01:00:00Z,INFO start${n}2026-12-26T01:01:01.900Z,INFO end"
        $s = Invoke-TestAnalysis $p
        try { Assert-Match '記録期間.*01:01\.9 .*約 1 分 2 秒' ((Get-CwlFindings $s).Overview -join ' ') } finally { Close-CwlSession $s }
    }
}
Complete-Tests
