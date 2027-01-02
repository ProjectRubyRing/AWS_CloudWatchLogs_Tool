Set-StrictMode -Version 2.0
Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestHelpers.psm1'); Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestFramework.psm1')
$dir = New-TestDirectory; $n = "`n"; $script:no = 0
function Get-Format { param([string]$Text, [string]$Delimiter, [string]$HasHeader) $script:no++; $p = Write-TestFile (Join-Path $dir "f$($script:no).csv") $Text; return [Cwl.CsvFormatDetector]::Detect($p, (New-Object Text.UTF8Encoding $false), $Delimiter, $HasHeader, $null, 200) }
function Get-FormatAs { <# 日時の書式と Epoch の単位を渡して判定する。 #> param([string]$Text, [string]$Format, [string]$Unit = 'Auto') $script:no++; $p = Write-TestFile (Join-Path $dir "f$($script:no).csv") $Text; return [Cwl.CsvFormatDetector]::Detect($p, (New-Object Text.UTF8Encoding $false), '', '', $null, 200, [Cwl.EpochUnit]$Unit, $Format) }
$us = 'MM/dd/yyyy HH:mm:ss'; $noHeader = "12/26/2026 01:00:00,hello there from the service${n}12/26/2026 01:00:01,second line from the service"

Describe 'CSV 形式の自動判定' {
    It 'A: Logs Insights の基本形' { $f = Get-Format "@timestamp,@message${n}2026-12-26 01:00:00.123,""INFO Application started""${n}2026-12-26 01:00:01.456,""ERROR Connection failed"""; Assert-Equal 'A' $f.Pattern; Assert-Equal '高' $f.Confidence }
    It 'B: ログストリームを含む形式' { $f = Get-Format "@timestamp,@message,@logStream,@log${n}2026-12-26 01:00:00.123,""INFO x"",""ecs/front/task001"",""123456789012:/ecs/intra-api"""; Assert-Equal 'B' $f.Pattern; Assert-Equal 2 $f.RoleIndex('logStream'); Assert-Equal 3 $f.RoleIndex('logGroup') }
    It 'C: ログイベント情報を含む形式' { $f = Get-Format "timestamp,message,logStreamName,ingestionTime,eventId${n}1798246800123,""ERROR Connection failed"",""ecs/front/task001"",1798246801123,""event001"""; Assert-Equal 'C' $f.Pattern; Assert-Equal 3 $f.RoleIndex('ingestionTime'); Assert-Equal 4 $f.RoleIndex('eventId'); Assert-Match 'Epoch' $f.TimestampKind }
    It 'C: コンソールのログイベント画面 (timestamp,message)' { Assert-Equal 'C' (Get-Format "timestamp,message${n}1703491714308,""a, b""${n}1703491714309,c").Pattern }
    It 'D: JSON 構造化ログ' { $f = Get-Format "@timestamp,@message${n}2026-12-26 01:00:00.123,""{""""level"""":""""ERROR"""",""""message"""":""""x"""",""""duration"""":10047}"""; Assert-Equal 'D' $f.Pattern; Assert-Equal 'A' $f.BasePattern; Assert-True $f.IsJson }
    It 'JSON の後ろに通常の文章が続く行は全体 JSON と誤認しない' { $f = Get-Format "@timestamp,@message${n}2026-12-26 01:00:00.123,""{""""a"""":1} trailing text"""; Assert-True (-not $f.IsJson) }
    It 'p2026 のような列名をパーセンタイル列と誤認しない' { $f = Get-Format "bin(5m),p2026,p95_ms${n}2026-12-26 01:00:00,10,90"; Assert-Equal @('timebin', 'unknown', 'pct') @($f.Columns | ForEach-Object { $_.AggKind }) }
    It 'E: カスタムクエリ結果 (任意の列名)' { $f = Get-Format "@timestamp,level,requestId,traceId,duration,errorMessage${n}2026-12-26 01:00:00.123,ERROR,REQ001,TRACE001,10047,""Read timed out"""; Assert-Equal 'E' $f.Pattern; Assert-Equal 5 $f.RoleIndex('message'); Assert-Equal 1 $f.RoleIndex('level'); Assert-Equal 2 $f.RoleIndex('requestId') }
    It 'E: @maxMemoryUsed などの生成フィールドを集計結果と誤認しない' { $f = Get-Format "@timestamp,@message,@logStream,@log,@maxMemoryUsed,@duration${n}2026-12-26 01:00:00.123,m,s,1:/g,100,20"; Assert-Equal 'E' $f.Pattern; Assert-True (-not $f.IsAggregated) }
    It '@LOG もロググループとして扱う' { $f = Get-Format "@timestamp,@LOG,@message${n}2026-12-26 01:00:00.123,123456789012:/ecs/api,INFO started"; Assert-Equal 1 $f.RoleIndex('logGroup'); Assert-True (-not $f.IsAggregated) }
    It 'F: bin() を含む集計結果' { $f = Get-Format "bin(5m),errorCount,avgDuration,maxDuration${n}2026-12-26 01:00:00,15,150.5,10047${n}2026-12-26 01:05:00,21,210.8,12000"; Assert-Equal 'F' $f.Pattern; Assert-Equal @('timebin', 'count', 'avg', 'max') @($f.Columns | ForEach-Object { $_.AggKind }) }
    It 'F: 関数名のままの列 (pct の引数にカンマを含む)' { $f = Get-Format "bin(1m),avg(@duration),max(@duration),min(@duration),""pct(@duration, 99)"",count(@duration)${n}2026-12-26 01:00:00.000,1,2,3,4,5"; Assert-Equal @('timebin', 'avg', 'max', 'min', 'pct', 'count') @($f.Columns | ForEach-Object { $_.AggKind }) }
    It 'F: 時刻の列がない別名だけの集計結果 (要確認)' { $f = Get-Format "invocations,total_ms,p50_ms,p95_ms${n}100,5000,40,90"; Assert-Equal 'F' $f.Pattern; Assert-True $f.NeedsReview }
    It 'G: 複数行ログ' { $f = Get-Format "@timestamp,@message${n}2026-12-26 01:00:00.123,""ERROR x${n}java.net.SocketTimeoutException: Read timed out${n}    at a.b.C.d(C.java:1)"""; Assert-True $f.IsMultiLine; Assert-Match 'G: 複数行' $f.Summary }
    It 'H: 未知の形式は確認を求め、内容から列を推定する' { $f = Get-Format "col1,col2,col3${n}7,2026/12/26 10:00:00,これは十分に長いメッセージの例です。接続に失敗しました${n}8,2026/12/26 10:00:01,これは十分に長いメッセージの例です。再試行しました"; Assert-Equal 'H' $f.Pattern; Assert-True $f.NeedsReview; Assert-Equal 1 $f.RoleIndex('timestamp'); Assert-Equal 2 $f.RoleIndex('message') }
    It 'ヘッダーがない CSV を検出する' { $f = Get-Format "1703491714308,first message text here${n}1703491714309,second message text here"; Assert-True (-not $f.HasHeader); Assert-Equal '列1' $f.Columns[0].Name; Assert-Equal 0 $f.RoleIndex('timestamp') }
    It '組み込みの解析で読めない日時は、書式を渡したときだけヘッダーなしの根拠にする' {
        $f = Get-Format $noHeader; Assert-True $f.HasHeader; Assert-Equal '12/26/2026 01:00:00' $f.Columns[0].Name
        $f = Get-FormatAs $noHeader $us; Assert-True (-not $f.HasHeader); Assert-Equal '列1' $f.Columns[0].Name; Assert-Equal 0 $f.RoleIndex('timestamp'); Assert-Equal 1 $f.RoleIndex('message')
    }
    It '書式を渡しても、1 行目が見出しならヘッダーありとし、読める日時列を警告しない' {
        $t = "timestamp,message${n}12/26/2026 01:00:00,hello"; $f = Get-FormatAs $t $us; Assert-True $f.HasHeader; Assert-Equal 'C' $f.Pattern; Assert-True (-not $f.NeedsReview); Assert-Equal '' ($f.Warnings -join ' '); Assert-Equal 'タイムゾーン情報なし' $f.TimestampKind
        $f = Get-Format $t; Assert-True $f.HasHeader; Assert-True $f.NeedsReview
    }
    It '1 行目が指定した書式の日時でなければ見出しとし、日時と読める値があることを知らせる' {
        $t = "2026-12-26 01:00:00,hello there from the service${n}2026-12-26 01:00:01,second line from the service"; Assert-True (-not (Get-Format $t).HasHeader)
        $f = Get-FormatAs $t $us; Assert-True $f.HasHeader; Assert-Match '1 行目に日時と読める値' ($f.Warnings -join ' ')
    }
    It 'Epoch の単位の指定をヘッダーの判定に使う' {
        $t = "1798246800123,first message text here"; foreach ($unit in 'Auto', 'Milliseconds') { Assert-True (-not (Get-FormatAs $t '' $unit).HasHeader) $unit }; Assert-True (Get-FormatAs $t '' 'Seconds').HasHeader
        # 単位を指定した場合、yyyyMMdd の形の列名は日付ではなく Epoch の値として扱う。
        $t = "20261226,20261227${n}10,20"; Assert-True (-not (Get-Format $t).HasHeader); Assert-True (Get-FormatAs $t '' 'Milliseconds').HasHeader
    }
    It '書式を指定しても、ほかの書式の日時の列を日時列や本文と取り違えない' {
        $f = Get-FormatAs "received,occurred,note${n}2026-12-26 01:00:00.123,26.12.2026 01:00:00,disk usage warning now${n}2026-12-26 01:00:01.123,26.12.2026 01:00:01,disk usage warning now" 'dd.MM.yyyy HH:mm:ss'
        Assert-Equal 1 $f.RoleIndex('timestamp'); Assert-Equal 2 $f.RoleIndex('message')
    }
    It 'タブ・セミコロン・パイプ区切りを推定する' { foreach ($d in "`t", ';', '|') { $f = Get-Format "timestamp${d}message${n}1703491714308${d}a, b, c${n}1703491714309${d}d, e, f"; Assert-Equal ([string][char]$d) ([string]$f.Delimiter); Assert-Equal 2 $f.Columns.Length } }
    It '日本語の列名を認識する' { $f = Get-Format "日時,レベル,メッセージ${n}2026/12/26 10:00:00,ERROR,失敗"; Assert-Equal 0 $f.RoleIndex('timestamp'); Assert-Equal 1 $f.RoleIndex('level'); Assert-Equal 2 $f.RoleIndex('message') }
}

Describe '列の割り当ての変更' {
    $p = Write-TestFile (Join-Path $dir 'custom.csv') "when,sev,what,took_ms,extra${n}2026-12-26 10:00:00,ERROR,something failed,120,x1${n}2026-12-26 10:00:01,INFO,done,80,x2"
    It '利用者の指定で日時・レベル・メッセージ・分析対象列を割り当てられる' {
        $s = Invoke-TestAnalysis $p @{ input = @{ timeZone = 'JST'; mapping = @{ timestamp = 'when'; level = 'sev'; message = 'what' }; metricColumns = @{ took_ms = 'ms' } } }
        try { $r = (Get-TestRecords $s)[0]; Assert-Equal 'something failed' $r.Message; Assert-Equal 'ERROR' "$($r.Level)"; Assert-Equal (Get-Ticks '2026-12-26T10:00:00+09:00') $r.Index.UtcTicks; $m = @($s.Analysis.Metrics | Where-Object { $_.Rule.Name -eq 'took_ms' }); Assert-Equal 1 $m.Count; Assert-Close 100 $m[0].All.Mean } finally { Close-CwlSession $s }
    }
    It '存在しない列名・項目名はエラーにする' { Assert-Throws { Invoke-TestAnalysis $p @{ input = @{ mapping = @{ timestamp = 'nothing' } } } } '見つかりません'; Assert-Throws { Invoke-TestAnalysis $p @{ input = @{ mapping = @{ tstamp = 'when' } } } } '使用できません' }
    It '列名の別名を設定で追加できる' { $s = Invoke-TestAnalysis $p @{ input = @{ columnAliases = @{ timestamp = @('when'); message = @('what') } } }; try { Assert-Equal 'done' (Get-TestRecords $s)[1].Message } finally { Close-CwlSession $s } }
    It 'メッセージ列がない場合は「列名=値」を連結する' { $q = Write-TestFile (Join-Path $dir 'nomsg.csv') "@timestamp,requestId,status${n}2026-12-26 10:00:00.000,R1,200"; $s = Invoke-TestAnalysis $q; try { Assert-Equal 'requestId=R1 status=200' (Get-TestRecords $s)[0].Message } finally { Close-CwlSession $s } }
    $q = Write-TestFile (Join-Path $dir 'nohead.csv') $noHeader
    It '共通の書式とファイルごとの書式のどちらでも、ヘッダーのない CSV の 1 行目を失わない' {
        foreach ($o in @{ timestampFormat = $us }, @{ files = @(@{ path = $q; timestampFormat = $us }) }) {
            $s = Invoke-TestAnalysis $q @{ input = $o }
            try { Assert-Equal 2 $s.Load.ValidRecords; Assert-Equal 0 $s.Load.TimestampFailures; $r = (Get-TestRecords $s)[0]; Assert-Equal 'hello there from the service' $r.Message; Assert-Equal (Get-Ticks '2026-12-26T01:00:00Z') $r.Index.UtcTicks } finally { Close-CwlSession $s }
        }
    }
    It 'ヘッダーなしに変わっても、1 行目を見出しとみなしていたときの列名で割り当てられる' {
        $s = Invoke-TestAnalysis $q @{ input = @{ timestampFormat = $us; mapping = @{ timestamp = '12/26/2026 01:00:00'; message = 'hello there from the service' } } }
        try { Assert-Equal 2 $s.Load.ValidRecords; $r = (Get-TestRecords $s)[0]; Assert-Equal 'hello there from the service' $r.Message; Assert-True $r.HasTime } finally { Close-CwlSession $s }
        Assert-Throws { Invoke-TestAnalysis $q @{ input = @{ timestampFormat = $us; mapping = @{ timestamp = 'nothing' } } } } '見つかりません'
    }
}

Describe '集計結果の再集計の制限' {
    It 'accountId や discount を件数列と取り違えて個々のログを集計対象から外さない' {
        $f = Get-Format "timestamp,accountId,discount${n}2026-12-26 01:00:00,123456789012,5"
        Assert-True (-not $f.IsAggregated)
        $f = Get-Format "bin(5m),accountId,errorCount${n}2026-12-26 01:00:00,123456789012,5"
        Assert-Equal @('timebin', 'key', 'count') @($f.Columns | ForEach-Object { $_.AggKind })
        Assert-Equal 'count' ([Cwl.CsvFormatDetector]::ClassifyAggregate('accountCount'))
        Assert-Equal '' ([Cwl.CsvFormatDetector]::ClassifyAggregate('countryCode'))
        Assert-Equal 'count' ([Cwl.CsvFormatDetector]::ClassifyAggregate('countRequests'))
    }
    It '数値の欠けた集計列では一部の値を全体の合計や最大値として報告しない' {
        $p = Write-TestFile (Join-Path $dir 'missing.csv') "bin(5m),errorCount,maxDuration,minDuration,sum(bytes)${n}2026-12-26 01:00:00,15,200,4,30${n}2026-12-26 01:05:00,,x,,20"
        $s = Invoke-TestAnalysis $p
        try {
            $c = $s.Load.Store.Files[0].Aggregate.Summary
            foreach ($i in 0..2) {
                Assert-Equal $null $c[$i].Total
                Assert-Equal '算出不可' $c[$i].TotalLabel
                Assert-Match '1 行' $c[$i].Note
            }
            Assert-Equal 200 $c[1].Max
            Assert-Equal 50 $c[3].Total
        } finally { Close-CwlSession $s }
    }
    It 'グラフは日時不明の行を除外し、同時刻の値は入力順を保つ' {
        $ag = New-Object Cwl.AggregateTable
        $ag.Ticks.Add([long]::MinValue); $ag.Ticks.Add([long]::MinValue)
        Assert-Equal 0 $ag.TimeOrder().Length
        foreach ($t in 20, 10, 10) { $ag.Ticks.Add($t) }
        Assert-Equal @(3, 4, 2) $ag.TimeOrder()
    }
    It '合計できる値だけを合計し、平均・パーセンタイルは算出不可とする' {
        $p = Write-TestFile (Join-Path $dir 'agg.csv') "bin(5m),errorCount,avgDuration,maxDuration,p95${n}2026-12-26 01:00:00,15,150.5,10047,900${n}2026-12-26 01:05:00,21,210.8,12000,950"
        $s = Invoke-TestAnalysis $p
        try {
            Assert-Equal 0 $s.Load.ValidRecords 'ログ件数に数えないこと'; Assert-Equal 2 $s.Load.AggregateRows; Assert-Equal 0 $s.Analysis.Total; $c = $s.Load.Store.Files[0].Aggregate.Summary
            Assert-Close 36 $c[0].Total; Assert-Equal $null $c[1].Total; Assert-Close 12000 $c[2].Total; Assert-Equal $null $c[3].Total; Assert-Equal '算出不可' $c[1].TotalLabel; Assert-Equal ([TimeSpan]::FromMinutes(5).Ticks) $s.Load.Store.Files[0].Aggregate.BinTicks; Assert-Equal 0 $s.Analysis.Metrics.Count
        } finally { Close-CwlSession $s }
    }
}
Describe '数値列の割り当てと入力ファイルの記録' {
    It '列名の大文字・小文字が設定と異なっても各ファイルの単位で換算して集計する' {
        $p = Write-TestFile (Join-Path $dir 'first.csv') "@timestamp,@message,ElapsedCustom${n}2026-12-26T00:00:00Z,INFO a,0.25"
        $q = Write-TestFile (Join-Path $dir 'second.csv') "@timestamp,@message,ELAPSEDCUSTOM${n}2026-12-26T00:01:00Z,INFO b,150"
        $s = Invoke-TestAnalysis @($p, $q) @{ input = @{ metricColumns = @{ elapsedCustom = 's' }; files = @(@{ path = $q; metricColumns = @{ ELAPSEDCUSTOM = 'ms' } }) } }
        try {
            Assert-Equal 1 $s.Analysis.Metrics.Count
            $m = $s.Analysis.Metrics[0]
            Assert-Equal 2 $m.All.Count
            Assert-Equal 'ms' $m.Rule.Unit
            Assert-Equal 200 $m.All.Mean
        } finally { Close-CwlSession $s }
    }
    It '日時を比較できないファイルを「同一時刻のみ」と表示しない' {
        $p = Write-TestFile (Join-Path $dir 'no-time.csv') "message,code${n}INFO alpha,A1${n}INFO beta,B2"
        $s = Invoke-TestAnalysis $p
        try { Assert-Equal '-' $s.Load.Store.Files[0].OrderLabel } finally { Close-CwlSession $s }
    }
    It '集計結果の日時も実際の並び順で記録し、過大な区間指定は行間隔から推定する' {
        $p = Write-TestFile (Join-Path $dir 'bins.csv') "bin(999999999999999999999999m),errorCount${n}2026-12-26 01:05:00,4${n}2026-12-26 01:00:00,2"
        $s = Invoke-TestAnalysis $p @{ input = @{ kind = 'aggregate' } }
        try {
            $file = $s.Load.Store.Files[0]
            Assert-Equal '降順' $file.OrderLabel
            Assert-Equal ([TimeSpan]::FromMinutes(5).Ticks) $file.Aggregate.BinTicks
            Assert-Equal '行間隔からの推定' $file.Aggregate.BinBasis
        } finally { Close-CwlSession $s }
    }
}
Complete-Tests
