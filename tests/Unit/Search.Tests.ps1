Set-StrictMode -Version 2.0
Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestHelpers.psm1'); Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestFramework.psm1')
$dir = New-TestDirectory; $n = "`n"
$logs = @(
    'ERROR Connection failed: SocketTimeoutException', 'INFO request completed', 'error lower case timeout', "ERROR multi${n}java.net.SocketTimeoutException: Read timed out${n}    at a.B.c(B.java:1)",
    'WARN Timeout Timeout Timeout', 'INFO ELB-HealthChecker/2.0 GET /health', 'ERROR HealthCheck failed', 'FATAL Exception in thread', 'INFO path=/var/log/app a/b', 'DEBUG duration=1500 done')
$i = 0
$csv = "@timestamp,@message,duration,code${n}" + (($logs | ForEach-Object { '2026-12-26 01:00:{0:00}.000,"{1}",{2},{3}' -f $i, $_.Replace('"', '""'), ($i * 100), $(if ($i % 2) { '' } else { "C$i" }); $i++ }) -join $n)
$file = Write-TestFile (Join-Path $dir 'search.csv') $csv

# 読み込みは 1 回だけ行い、条件を変えて繰り返し検索する (画面で条件を変更したときと同じ流れ)。
$base = New-CwlSession (Get-CwlConfig); $base.Rules = Get-TestRules; Invoke-CwlLoad $base $file
$state = @{ Filter = $null; Text = '' }

function Find-Logs {
    <# 条件に一致したレコードの番号 (0 始まり) を返す。 #>
    param([hashtable]$Search = @{}, [hashtable]$Extra = @{})
    $o = @{ search = $Search }; foreach ($k in $Extra.Keys) { $o[$k] = $Extra[$k] }
    $s = New-CwlSession (Get-CwlConfig -Override $o); $s.Rules = $base.Rules; $s.Load = $base.Load
    Invoke-CwlFilter $s
    $state.Filter = $s.Filter; $state.Text = if ($s.Filter.Spec.Search) { $s.Filter.Spec.Search.Describe() } else { '' }
    return [Cwl.FilterEngine]::View($s.Load, 'displayed')
}

Describe '検索条件' {
    It '条件がなければ全件' { Assert-Equal 10 @(Find-Logs).Count }
    It '部分一致 (既定では大文字・小文字を区別しない)' { Assert-Equal @(0, 2, 3, 6) (Find-Logs @{ pattern = 'error' }); Assert-Equal @(2) (Find-Logs @{ pattern = 'error'; caseSensitive = $true }) }
    It '完全一致・前方一致・後方一致' {
        $c = { param($m, $v) @{ conditions = @(@{ field = 'message'; mode = $m; value = $v }) } }
        Assert-Equal @(1) (Find-Logs (& $c 'equals' 'INFO request completed')); Assert-Equal @(1, 5, 8) (Find-Logs (& $c 'startsWith' 'INFO')); Assert-Equal @(1) (Find-Logs (& $c 'endsWith' 'completed'))
    }
    It '指定した列だけを検索し、存在しない列はエラーにする' { Assert-Equal @(0) (Find-Logs @{ pattern = 'C0'; field = 'code' }); Assert-Equal 0 @(Find-Logs @{ pattern = 'ERROR'; field = 'code' }).Count; Assert-Throws { Find-Logs @{ conditions = @(@{ field = 'nothing'; value = 'x' }) } } '見つかりません' }
    It 'AND / OR / NOT と括弧、省略した AND' {
        Assert-Equal @(0, 3) (Find-Logs @{ expression = 'ERROR AND SocketTimeoutException' }); Assert-Equal @(0, 2, 3, 4) (Find-Logs @{ expression = '(ERROR OR WARN OR FATAL) AND (Timeout OR SocketTimeoutException) NOT HealthCheck' })
        Assert-Equal @(6) (Find-Logs @{ expression = 'ERROR HealthCheck' }); Assert-Equal @(0, 1, 2, 3, 5, 6, 8) (Find-Logs @{ expression = 'NOT (Timeout AND WARN) AND (ERROR OR INFO)' })
    }
    It '優先順位は NOT > AND > OR' { Assert-Equal @(0, 1, 2, 3, 5, 8) (Find-Logs @{ expression = 'INFO OR ERROR AND NOT HealthCheck' }) }
    It '引用符で囲んだ語は演算子として扱わない' { Assert-Equal 0 @(Find-Logs @{ expression = '"ERROR AND"' }).Count; Assert-Equal @(1) (Find-Logs @{ expression = '"request completed"' }) }
    It '列を指定した比較 (= : ^= $= ~ > <=)' {
        Assert-Equal @(8, 9) (Find-Logs @{ expression = 'duration>700' }); Assert-Equal @(0, 1, 2) (Find-Logs @{ expression = 'duration<=200' }); Assert-Equal @(4) (Find-Logs @{ expression = 'code=C4' }); Assert-Equal @(0, 2, 4, 6, 8) (Find-Logs @{ expression = 'code^=C' })
        Assert-Equal @(0, 2) (Find-Logs @{ expression = 'code~/^C[02]$/' }); Assert-Equal @(0, 1, 2, 3, 4, 5, 6, 7, 9) (Find-Logs @{ expression = 'code!=C8' })
    }
    It '演算子の前後に空白を入れても同じ意味になる' {
        Assert-Equal @(8, 9) @(Find-Logs @{ expression = 'duration > 700' }); Assert-Equal @(0, 3, 4, 6, 7) @(Find-Logs @{ expression = 'level >= WARN' }); Assert-Equal @(4) @(Find-Logs @{ expression = '[code] = C4' }); Assert-Equal @(9) @(Find-Logs @{ expression = 'duration >700 AND NOT (code = C8)' })
        Assert-Throws { Find-Logs @{ expression = 'nothing >= 5' } } '列名または項目名がありません'; Assert-Throws { Find-Logs @{ expression = 'duration > AND x' } } '値がありません'; Assert-Equal 0 @(Find-Logs @{ expression = '">="' }).Count
    }
    It '読み込み前にも演算子の前後に空白を入れた CSV 列の検索・除外条件を受け付ける' {
        $x = New-CwlSession (Get-CwlConfig -Override @{ search = @{ expression = 'duration > 700' }; exclude = @{ rules = @(@{ type = 'expression'; value = 'code = C8' }) } })
        $x.Rules = $base.Rules
        Test-CwlConditions $x
        $x.Load = $base.Load
        Invoke-CwlFilter $x
        Assert-Equal 2 $x.Filter.Matched
        Assert-Equal 1 $x.Filter.Excluded
        Assert-Equal @(9) ([Cwl.FilterEngine]::View($x.Load, 'displayed'))
    }
    It '一時的に無効にした除外条件は読み込み前の正規表現の検査でも無視する' {
        $x = New-CwlSession (Get-CwlConfig -Override @{ exclude = @{ enabled = $false; rules = @(@{ type = 'regex'; value = '(' }) } })
        $x.Rules = $base.Rules
        Test-CwlConditions $x
        $x.Config.exclude.enabled = $true
        Assert-Throws { Test-CwlConditions $x } '正規表現'
    }
    It '単純検索でも指定した列が存在しなければエラーにする' {
        Assert-Throws { Find-Logs @{ pattern = 'ERROR'; field = 'nothing' } } 'nothing.*見つかりません'
    }
    It '索引で判定できる検索と除外を組み合わせても、出現回数と除外理由を保持する' {
        $ex = @{ rules = @(@{ type = 'expression'; value = 'level=WARN OR record=7' }, @{ field = 'file'; type = 'endsWith'; value = 'other.csv' }) }
        Assert-Equal @(0, 3, 7) (Find-Logs @{ expression = 'level>=WARN AND file~"search" AND NOT record>9' } @{ exclude = $ex })
        Assert-Equal 5 $state.Filter.Terms[0].Occurrences
        Assert-Equal 2 $state.Filter.Rules[0].Applied
        Assert-Equal @(3, 6) (Find-Logs @{ expression = 'level=ERROR AND message:multi OR line=10' })
    }
    It 'ログレベルの大小比較' { Assert-Equal @(0, 3, 4, 6, 7) (Find-Logs @{ expression = 'level>=WARN' }) }
    It '列名でない「a=b」やパスは文字列として検索する' { Assert-Equal @(8) (Find-Logs @{ expression = 'path=/var/log/app' }); Assert-Equal @(8) (Find-Logs @{ expression = '/var/log' }) }
    It 'json.キー で入れ子 JSON や前置テキスト付き JSON を検索できる' {
        $m1 = '{"log":"{\"code\":\"E500\",\"nested\":{\"k\":\"v1\"}}"}'
        $m2 = 'INFO [ctx={bad}] payload={"code":"E503"}'
        $jp = Write-TestFile (Join-Path $dir 'json-search.csv') ("@timestamp,@message${n}2026-12-26 01:00:00,""{0}""${n}2026-12-26 01:00:01,""{1}""" -f $m1.Replace('"', '""'), $m2.Replace('"', '""'))
        $js = Invoke-TestAnalysis $jp @{ search = @{ expression = 'json.code=E500 OR json.code=E503' } }
        try {
            Assert-Equal @(0, 1) @([Cwl.FilterEngine]::View($js.Load, 'displayed'))
            $js2 = New-CwlSession (Get-CwlConfig -Override @{ search = @{ expression = 'json.nested.k=v1' } })
            $js2.Rules = $js.Rules; $js2.Load = $js.Load; Invoke-CwlFilter $js2
            Assert-Equal @(0) @([Cwl.FilterEngine]::View($js2.Load, 'displayed'))
        } finally { Close-CwlSession $js }
    }
    It '条件一覧: 組の中は OR、組の間は AND、NOT と一時無効' {
        $c = @(@{ group = 1; value = 'ERROR' }, @{ group = 1; value = 'WARN' }, @{ group = 2; value = 'Timeout' }, @{ group = 3; value = 'java'; not = $true }, @{ group = 4; value = 'zzz'; enabled = $false })
        Assert-Equal @(0, 2, 4) (Find-Logs @{ conditions = $c }); Assert-Equal @(0, 2, 3, 4) (Find-Logs @{ conditions = $c[0..2] })
        Assert-Equal @(0, 2, 3, 4, 6) (Find-Logs @{ conditions = $c[0..2]; betweenGroups = 'or' }); Assert-Equal @(0) (Find-Logs @{ conditions = @(@{ value = 'ERROR' }, @{ value = 'Connection' }); withinGroup = 'and' })
    }
    It '条件式と条件一覧の併用は AND とし、語ごとの大文字・小文字の設定を保つ' {
        Assert-Equal @(0, 3) (Find-Logs @{ expression = 'ERROR'; caseSensitive = $true; conditions = @(@{ value = 'sockettimeoutexception'; caseSensitive = $false }) })
        Assert-Equal @(2) (Find-Logs @{ expression = 'error'; conditions = @(@{ value = 'error'; caseSensitive = $true }) })
    }
    It 'データをコマンドとして評価しない' { Assert-Equal 0 @(Find-Logs @{ expression = '"$(throw)" OR "`$env:PATH"' }).Count; Assert-Equal 0 @(Find-Logs @{ pattern = '$(Get-Process)' }).Count }
    foreach ($c in @('(ERROR', '閉じられていません'), @('ERROR)', '「\(」がない'), @('AND ERROR', '演算子の前に条件'), @('ERROR AND', '途中で終わって'), @('"abc', '引用符'), @('[none]=1', '見つかりません'), @('duration>abc', '数値')) { It "条件式の誤り「$($c[0])」を位置とともに示す" { Assert-Throws { Find-Logs @{ expression = $c[0] } } $c[1] }.GetNewClosure() }
}

Describe '正規表現' {
    It '基本・大文字小文字・名前付きグループ' { Assert-Equal @(0, 3, 6) (Find-Logs @{ pattern = '^ERROR'; regex = $true; caseSensitive = $true }); Assert-Equal @(9) (Find-Logs @{ pattern = 'duration=(?<ms>\d{4})'; regex = $true }) }
    It '複数行モードと単一行モード' {
        Assert-Equal 0 @(Find-Logs @{ pattern = '^java\.net'; regex = $true }).Count; Assert-Equal @(3) (Find-Logs @{ pattern = '^java\.net'; regex = $true; multiline = $true })
        Assert-Equal 0 @(Find-Logs @{ pattern = 'multi.*Read'; regex = $true }).Count; Assert-Equal @(3) (Find-Logs @{ pattern = 'multi.*Read'; regex = $true; singleline = $true })
    }
    It '誤った正規表現は、日本語の説明付きのエラーにする' { foreach ($r in '(abc', 'abc)', '[a', '*a', 'a**', 'a\', '(?<n', '\1') { Assert-Throws { Find-Logs @{ pattern = $r; regex = $true } } '正しくありません' } }
    It '閉じられていない「/…」は文字列として検索し、その旨を知らせる' { $e = [Cwl.SearchExpression]::Parse('/[a/ x', $false, $null, $null); Assert-Equal 'Contains' "$($e.Terms[0].Mode)"; Assert-Match '正規表現' ($e.Notes -join ' ') }
    It '照合が終わらない正規表現を制限時間で打ち切る' {
        $p = Write-TestFile (Join-Path $dir 'slow.csv') ("t,m${n}" + ((1..60 | ForEach-Object { "2026-12-26 01:00:00,$('a' * 40)!" }) -join $n)); $sw = [Diagnostics.Stopwatch]::StartNew()
        $s = New-CwlSession (Get-CwlConfig -Override @{ search = @{ pattern = '^(a+)+$'; regex = $true; regexTimeoutMs = 50; maxRegexTimeouts = 3 } }); $s.Rules = $base.Rules
        try { Invoke-CwlLoad $s $p; Assert-Throws { Invoke-CwlFilter $s } '制限時間' } finally { Close-CwlSession $s }
        Assert-True ($sw.Elapsed.TotalSeconds -lt 10) "打ち切りに $($sw.Elapsed.TotalSeconds) 秒かかりました"
    }
    It '上限回数に達しない場合は、該当レコードを記録して続行する' {
        $p = Write-TestFile (Join-Path $dir 'slow1.csv') "t,m${n}2026-12-26 01:00:00,$('a' * 40)!${n}2026-12-26 01:00:01,aaa"
        $s = New-CwlSession (Get-CwlConfig -Override @{ search = @{ pattern = '^(a+)+$'; regex = $true; regexTimeoutMs = 50; maxRegexTimeouts = 5 } })
        try { Invoke-CwlLoad $s $p; Invoke-CwlFilter $s; Assert-Equal 1 $s.Filter.RegexTimeouts; Assert-Equal 1 $s.Filter.Displayed; Assert-Match '制限時間を超えた' ((Get-CwlSessionWarnings $s) -join ' ') } finally { Close-CwlSession $s }
    }
}

Describe '条件の表記 (証跡から同じ検索を再現できること)' {
    $cases = @(@{ expression = '(ERROR OR WARN) AND NOT "Health Check"' }, @{ expression = '/a\/b/' }, @{ pattern = 'a\/b'; regex = $true }, @{ pattern = '[/]var'; regex = $true }, @{ pattern = 'a"b\c'; regex = $false }, @{ conditions = @(@{ mode = 'equals'; value = 'INFO request completed' }) },
        @{ conditions = @(@{ field = 'code'; mode = 'endsWith'; value = '4' }, @{ field = 'duration'; mode = 'lessOrEqual'; value = '300'; group = 2; not = $true }) }, @{ pattern = '^java'; regex = $true; multiline = $true; caseSensitive = $true }, @{ expression = 'level>=ERROR duration<700' })
    foreach ($c in $cases) {
        It "$(ConvertTo-Json $c -Compress -Depth 4)" {
            $a = @(Find-Logs $c); $t1 = $state.Text; $b = @(Find-Logs @{ expression = $t1 }); $t2 = $state.Text
            Assert-Equal $t1 $t2 '表記が安定していること'; Assert-Equal $a $b "表記: $t1"
        }.GetNewClosure()
    }
}

Describe '除外条件と件数' {
    It '文字列・正規表現・レベル・複数の規則' {
        $r = Find-Logs @{} @{ exclude = @{ rules = @('HealthChecker', @{ type = 'regex'; value = 'path=\S+'; name = 'パス' }); levels = @('DEBUG') } }
        Assert-Equal @(0, 1, 2, 3, 4, 6, 7) $r; Assert-Equal 3 $state.Filter.Excluded; Assert-Equal @(1, 1, 1) @($state.Filter.Rules | ForEach-Object { $_.Applied })
    }
    It '条件式による除外・一時的な無効化' { $x = @{ rules = @(@{ type = 'expression'; value = 'ERROR AND HealthCheck' }) }; Assert-Equal 9 @(Find-Logs @{} @{ exclude = $x }).Count; $x.enabled = $false; Assert-Equal 10 @(Find-Logs @{} @{ exclude = $x }).Count }
    It '除外は検索一致の中から数え、内訳の合計が有効件数に一致する' {
        [void](Find-Logs @{ expression = 'ERROR OR INFO' } @{ exclude = @{ rules = @('HealthCheck') }; time = @{ start = '2026-12-26T01:00:01Z'; end = '2026-12-26T01:00:07Z' } }); $f = $state.Filter
        Assert-True $f.IsConsistent; Assert-Equal @(10, 3, 5, 2, 2, 3) @($f.Valid, $f.OutOfRange, $f.Matched, $f.Unmatched, $f.Excluded, $f.Displayed); Assert-Close (5 / 7) $f.MatchRate
    }
    It '出現回数と一致レコード数を区別する' { [void](Find-Logs @{ pattern = 'Timeout' }); $t = $state.Filter.Terms[0]; Assert-Equal 4 $t.Records; Assert-Equal 6 $t.Occurrences }
    It '読み込んだファイルにない列を指定した除外条件は警告する' { $s = Invoke-TestAnalysis $file @{ exclude = @{ rules = @(@{ field = 'nothing'; value = 'x' }) } }; try { Assert-Match '読み込んだファイルにありません' ($s.Warnings -join ' ') } finally { Close-CwlSession $s } }
    It '読み込みの前に条件の誤りを検出する' { foreach ($o in @{ search = @{ pattern = '('; regex = $true } }, @{ search = @{ expression = '(a' } }, @{ exclude = @{ rules = @(@{ type = 'regex'; value = '[' }) } }, @{ time = @{ start = 'abc' } }, @{ time = @{ start = '2026-12-27'; end = '2026-12-26' } }) { $x = New-CwlSession (Get-CwlConfig -Override $o); $x.Rules = $base.Rules; Assert-Throws { Test-CwlConditions $x } } }
}

Describe '日時範囲の境界' {
    $t = { param($a, $b, $x = @{}) $h = @{ start = $a; end = $b }; foreach ($k in $x.Keys) { $h[$k] = $x[$k] }; , @(Find-Logs @{} @{ time = $h }) }
    It '開始と終了の時刻ちょうどを含む (CloudWatch の API と同じ)' { Assert-Equal @(2, 3, 4) (& $t '2026-12-26T01:00:02Z' '2026-12-26T01:00:04Z') }
    It '終了の時刻を含めない設定' { Assert-Equal @(2, 3) (& $t '2026-12-26T01:00:02Z' '2026-12-26T01:00:04Z' @{ endInclusive = $false }) }
    It 'ミリ秒単位で比較する' { Assert-Equal @(3) (& $t '2026-12-26T01:00:02.001Z' '2026-12-26T01:00:03.999Z') }
    It 'オフセットのない指定は JST とみなす' { Assert-Equal @(0, 1) (& $t '2026-12-26 10:00:00' '2026-12-26 10:00:01') }
    It '表示を UTC に切り替えると、指定も UTC とみなす' { Assert-Equal @(0, 1) @(Find-Logs @{} @{ display = @{ timeZone = 'UTC' }; time = @{ start = '2026-12-26 01:00:00'; end = '2026-12-26 01:00:01' } }) }
    It '日付だけの指定は終日' { Assert-Equal 10 (& $t '2026-12-26' '2026-12-26').Count; Assert-Equal 0 (& $t '2026-12-25' '2026-12-25').Count }
    It '日付だけの終了指定と毎日の終了時刻の境界を区別する' {
        Assert-Equal @(0, 1) @(Find-Logs @{} @{ time = @{ end = '2026-12-26'; timeOfDayEnd = '10:00:02'; endInclusive = $false } })
    }
    It '時刻だけの条件・日をまたぐ時間帯' { Assert-Equal @(0, 1, 2) @(Find-Logs @{} @{ time = @{ timeOfDayStart = '10:00'; timeOfDayEnd = '10:00:02' } }); Assert-Equal 10 @(Find-Logs @{} @{ time = @{ timeOfDayStart = '22:00'; timeOfDayEnd = '10:30' } }).Count; Assert-Equal 0 @(Find-Logs @{} @{ time = @{ timeOfDayStart = '22:00'; timeOfDayEnd = '09:59' } }).Count }
}
Close-CwlSession $base
Describe '検索と除外で参照する列の組み合わせ' {
    It '列の順番が違うファイルをまたいで、本文・JSON・任意の列・識別子・行番号を同時に使える' {
        $p = Write-TestFile (Join-Path $dir 'ab.csv') "@timestamp,@message,requestId,code${n}2026-12-26T00:00:00Z,`"{`"`"action`"`":`"`"saved`"`"}`",req-A,200"
        $q = Write-TestFile (Join-Path $dir 'ba.csv') "code,requestId,@message,@timestamp${n}500,req-B,`"{`"`"action`"`":`"`"saved`"`"}`",2026-12-26T00:00:01Z"
        $s = Invoke-TestAnalysis @($p, $q) @{ performance = @{ degreeOfParallelism = 1 }; search = @{ expression = 'json.action=saved AND requestId:req AND line=2' }; exclude = @{ rules = @(@{ type = 'expression'; value = 'code>=500 AND message:saved' }) } }
        try {
            Assert-Equal 2 $s.Filter.Matched
            Assert-Equal @(0) ([Cwl.FilterEngine]::View($s.Load, 'displayed'))
            Assert-Equal @(1) ([Cwl.FilterEngine]::View($s.Load, 'excluded'))
            $s.Config.search.expression = 'code:00'
            $s.Config.exclude.rules = @(@{ value = 'req-A' })
            Invoke-CwlFilter $s
            Assert-Equal @(1) ([Cwl.FilterEngine]::View($s.Load, 'displayed'))
        } finally { Close-CwlSession $s }
    }
    It 'メッセージ列がないファイルでは複数の列から組み立てた本文を検索する' {
        $p = Write-TestFile (Join-Path $dir 'no-message.csv') "@timestamp,code,duration${n}2026-12-26T00:00:00Z,A1,25"
        $s = Invoke-TestAnalysis $p @{ input = @{ mapping = @{ message = '' } }; search = @{ field = 'message'; pattern = 'code=A1 duration=25' } }
        try { Assert-Equal 1 $s.Filter.Displayed } finally { Close-CwlSession $s }
    }
    It '実行記録でミリ秒未満の境界と 24 時を切り捨てない' {
        $s = Invoke-TestAnalysis (Write-TestFile (Join-Path $dir 'time.csv') "@timestamp,@message${n}2026-12-26T01:00:00Z,INFO ok") @{ time = @{ start = '2026-12-26 10:00:00.1234567'; end = '2026-12-26'; timeOfDayStart = '10:00:00.0000001'; timeOfDayEnd = '24:00' } }
        try {
            $text = Get-CwlConditionText $s
            Assert-Match '10:00:00\.1234567.*23:59:59\.9999999' $text.TimeRange
            Assert-Match '10:00:00\.0000001.*24:00:00\.000' $text.TimeOfDay
        } finally { Close-CwlSession $s }
    }
}
Describe '全列の復元と一致数' {
    It '連続する同じ列値、途中だけ違う値、同じバイト長のマルチバイト文字を区別する' {
        $p = Write-TestFile (Join-Path $dir 'repeat.csv') "@timestamp,@message,code${n}1,INFO,ABC${n}2,INFO,ABC${n}3,INFO,ABD${n}4,INFO,あ${n}5,INFO,ABC"
        $s = Invoke-TestAnalysis $p @{ input = @{ kind = 'log' }; search = @{ pattern = 'ABC' }; performance = @{ degreeOfParallelism = 1 } }
        try {
            Assert-Equal 3 $s.Filter.Terms[0].Occurrences
            $s.Config.search.pattern = 'あ'
            Invoke-CwlFilter $s
            Assert-Equal @(3) ([Cwl.FilterEngine]::View($s.Load, 'displayed'))
        } finally { Close-CwlSession $s }
    }
}
Complete-Tests
