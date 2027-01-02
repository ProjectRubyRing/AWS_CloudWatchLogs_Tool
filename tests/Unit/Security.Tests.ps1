Set-StrictMode -Version 2.0
Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestHelpers.psm1'); Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestFramework.psm1')
$dir = New-TestDirectory; $n = "`n"
$root = Get-RepoRoot

Describe 'マスキング' {
    $m = New-CwlMasker (Get-CwlConfig -Override @{ masking = @{ enabled = $true; customPatterns = @('社員番号\s*(?<v>\d+)', 'ABC-\d{4}') } })
    # 値はすべて文書用に予約された範囲、または AWS の文書にある例。
    $cases = @(@('from 192.0.2.10 to 198.51.100.7:8080', '192.0.2.10', '198.51.100.7'), @('client 2001:db8:85a3::8a2e:370:7334 ok', '2001:db8'), @('prefix 2001:db8:: end', '2001:db8'), @('host ip-10-0-1-25.ap-northeast-1.compute.internal', '10-0-1-25'), @('mail user.name+tag@example.co.jp sent', 'user.name'),
        @('Authorization: Basic dXNlcjpwYXNz', 'dXNlcjpwYXNz'), @('{"authorization":"Bearer abc.def-123"}', 'abc.def-123'), @('Bearer eyJhbGciOi.eyJzdWIi.abc', 'eyJhbGciOi'), @('Cookie: JSESSIONID=ABCDEF012345; theme=x', 'ABCDEF012345'), @('sessionId=0a1b2c3d4e5f', '0a1b2c3d4e5f'), @('password=P@ss w0rd', 'P@ss'), @('{"password":"se cret"}', 'se cret'), @('パスワード: himitsu123', 'himitsu123'),
        @('key AKIAIOSFODNN7EXAMPLE used', 'AKIAIOSFODNN7EXAMPLE'), @('aws_secret_access_key=wJalrXUtnFEMI/K7MDENG/bPxRfiCYEXAMPLEKEY', 'wJalrXUtnFEMI'), @('jdbc:mysql://app:hunter2@db.example.com/x', 'hunter2'), @('社員番号 12345 と ABC-9876', '12345', 'ABC-9876'),
        @('{"authorization":["Basic dXNlcjpwYXNz"]}', 'dXNlcjpwYXNz'), @('headers={cookie=[SID=abc123xyz], host=[x]}', 'abc123xyz'), @('<ns:Password type="text">hunter2</ns:Password>', 'hunter2'), @('GET /cb?token=abcdef123&x=1', 'abcdef123'), @('[Session ID]="0a1b2c3d4e5f"', '0a1b2c3d4e5f'), @('X-Amz-Signature=0123456789abcdef', '0123456789abcdef'))
    foreach ($c in $cases) { It "「$($c[0])」の機密部分を伏せる" { $r = $m.Mask($c[0]); foreach ($x in $c[1..9]) { if ($x) { Assert-True (-not $r.Contains($x)) "「$x」が残っています: $r" } } }.GetNewClosure() }
    It '通常のログを伏せすぎない' { foreach ($t in '2026-12-26 10:00:00.123 INFO version 1.2.3 build 10.0.26100', 'duration=10047ms status=500 task=12', 'java.lang.IllegalStateException: UT005023', 'at io.undertow.Undertow$1.run(Undertow.java:123)', 'Password reset completed', '12:34:56 add::name', '4.8.1.0.2') { Assert-Equal $t $m.Mask($t) } }
    It '番号付きの置き換えでは、同じ値に同じ番号を付ける' { $x = New-CwlMasker (Get-CwlConfig -Override @{ masking = @{ enabled = $true; numbered = $true } }); Assert-Equal '[IP-1] [IP-2] [IP-1]' $x.Mask('192.0.2.1 192.0.2.2 192.0.2.1'); Assert-Equal '[IP-2]' $x.Mask('192.0.2.2') }
    It '番号付きの置き換えで既発行トークンが後続の規則に二重置換されず、Learn で番号が飛ばない' {
        $x = New-CwlMasker (Get-CwlConfig -Override @{ masking = @{ enabled = $true; numbered = $true } })
        $r = $x.Mask('aws_session_token=wJalrXUtnFEMI/K7MDENG/bPxRfiCYEXAMPLEKEY')
        Assert-Equal 'aws_session_token=[AWS-SECRET-1]' $r
        $p = Write-TestFile (Join-Path $dir 'learn-num.csv') "@timestamp,@message${n}2026-12-26 01:00:00,ERROR JSESSIONID=SESS12345678 from 192.0.2.10"
        $s = Invoke-TestAnalysis $p @{ masking = @{ enabled = $true; numbered = $true }; search = @{ expression = 'SESS12345678' } }
        try {
            $mk = Get-CwlSessionMasker $s
            Assert-Equal '[IP-1]' $mk.Mask('192.0.2.99')
        } finally { Close-CwlSession $s }
    }
    It '照合が終わらない規則では、原文を出さずに全体を伏せる' { $x = New-CwlMasker (Get-CwlConfig -Override @{ masking = @{ enabled = $true; customPatterns = @('^(a+)+$') } }); $r = $x.Mask(('a' * 60) + '!'); Assert-Match '^\[MASKED' $r; Assert-Equal 1 $x.Timeouts }
    It '誤った規則は、出力を始める前にエラーにする' { Assert-Throws { New-CwlMasker (Get-CwlConfig -Override @{ masking = @{ enabled = $true; customPatterns = @('(') } }) } '正規表現が不正' }
    It '項目名と値が別のセルに分かれていても、項目名から機密と判断して値の全体を伏せる' {
        foreach ($k in 'sessionId', 'Session ID', 'JSESSIONID', 'password', 'userPassword', 'Authorization', 'Cookie', 'apiKey', 'access_token') { Assert-Match '^\[MASKED:[A-Z]+\]$' $m.MaskField($k, 'ab cd, "ef" 12') }
        foreach ($k in 'message', 'traceId', 'requestId', 'duration', 'level', 'status', '') { Assert-Equal 'plain value 12' $m.MaskField($k, 'plain value 12') }
        $x = New-CwlMasker (Get-CwlConfig -Override @{ masking = @{ enabled = $true; numbered = $true } }); Assert-Equal 'JSESSIONID=[SESSION-1]' $x.Mask('JSESSIONID=ABCDEF012345'); Assert-Equal '[SESSION-1]' $x.MaskField('sessionId', 'ABCDEF012345') '本文と列で同じ番号になること'
    }
    It '検索条件に機密情報そのものを指定しても、条件の表記・識別子の列・独自の列・解析エラーに残さない' {
        $sid = 'A1B2C3D4E5F6G7H8'; $p = Write-TestFile (Join-Path $dir 'sid.csv') "@timestamp,@message,password,note${n}2026-12-26 01:00:00.000,ERROR JSESSIONID=$sid timeout,p@ss word 1,ERROR memo${n}2026-12-26 01:00:01.000,ERROR other,p@ss word 1,x${n}broken,$sid,p@ss word 1,x,y"
        $s = Invoke-TestAnalysis $p @{ masking = @{ enabled = $true }; search = @{ expression = "$sid OR ERROR" }; correlation = @{ ids = @($sid) }; exclude = @{ rules = @(@{ field = 'password'; value = 'zzz' }) } }
        try {
            $cond = Get-CwlConditionText $s; Assert-Match '\[MASKED:SECRET\]' $cond.Search; Assert-Match 'ERROR' $cond.Search
            $rows = New-Object Cwl.RowSource $s.Load, $s.Filter, (New-Object Cwl.DisplayClock $s.DisplayZone), (Get-CwlSessionMasker $s), 32000, 'x'
            try { $idx = 0; while ($s.Rules.IdRules[$idx].Id -ne 'sessionId') { $idx++ }; $t = @($rows.Rows([int[]](0, 1), 0, 2, [string[]]('message', "id:$idx", 'col:password', 'col:note'), 1)) + @($rows.Issues($s.Load.Store.Issues, 0, 1, 1)) } finally { $rows.Dispose() }
            $all = ($t -join '|') + $cond.Search + [Cwl.JsonTree]::Write((New-CwlManifest $s)); Assert-True (-not $all.Contains($sid)) $all; Assert-True (-not $all.Contains('p@ss')) $all; Assert-Match 'memo' $all
        } finally { Close-CwlSession $s }
    }
    It '集計結果の機密値を数値変換前に伏せ、明細・再集計・グラフのいずれにも残さない' {
        $p = Write-TestFile (Join-Path $dir 'aggregate.csv') "bin(5m),count(*),password,accountId,note${n}2026-12-26 01:00:00,2,73925861,00074,=1+1${n}2026-12-26 01:05:00,98765,82409153,00075,ok"
        $s = Invoke-TestAnalysis $p @{ masking = @{ enabled = $true; customPatterns = @('^98765$') } }
        try {
            $m = Get-CwlSessionMasker $s
            $ag = $s.Load.Store.Files[0].Aggregate
            $safe = $ag.ForOutput($m, $s.Progress)
            Assert-Equal 2 $safe.TimeOrder().Length
            Assert-Equal $null $safe.Summary[0].Total
            Assert-Close 2 $safe.Summary[0].Max
            Assert-Equal 0 $safe.Summary[1].Numeric
            Assert-Equal $null $safe.Summary[1].Min
            Assert-Equal '73925861' $ag.Rows[0][2]
            Assert-Close 98767 $ag.Summary[0].Total
            $rows = New-Object Cwl.RowSource $s.Load, $s.Filter, (New-Object Cwl.DisplayClock $s.DisplayZone), $m, 32000, 'x'
            try {
                $a = $rows.AggregateRows($safe, 0, 2, 5)
                Assert-True ($a[0, 0] -is [double])
                Assert-Close 2 $a[0, 1]
                Assert-Equal '00074' $a[0, 3]
                Assert-Equal "'=1+1" $a[0, 4]
                Assert-True ((@($a) -join '|') -notmatch '73925861|82409153|98765')
                Assert-Equal 'ok' ($rows.AggregateRows($safe, 1, 1, 5))[0, 4]
            } finally { $rows.Dispose() }
            $s.Progress.Cancel()
            Assert-Throws { $ag.ForOutput($m, $s.Progress) }
        } finally { Close-CwlSession $s }
    }
    It '機密列の値に空白があっても、合成した本文やエラーの抜粋に一部を残さない' {
        $p = Write-TestFile (Join-Path $dir 'composite.csv') "@timestamp,level,password,note${n}2026-12-26 12:00:00,ERROR,alpha beta gamma,public"
        $s = Invoke-TestAnalysis $p @{ masking = @{ enabled = $true } }
        try {
            $masker = Get-CwlSessionMasker $s
            $rows = New-Object Cwl.RowSource $s.Load, $s.Filter, (New-Object Cwl.DisplayClock $s.DisplayZone), $masker, 32000, 'x'
            try {
                $seqs = [int[]]@(0); $cols = [string[]]@('message', 'col:password')
                $csv = Join-Path $dir 'composite-out.csv'
                [void]$rows.WriteCsv($csv, $seqs, $cols, $cols, $null)
                $excel = $rows.Rows($seqs, 0, 1, $cols, 1)
                $summary = (Get-CwlFindings $s -Masker $masker).Observations -join ' '
                $text = Get-Content -LiteralPath $csv -Encoding UTF8 -Raw
                Assert-Match 'note=public' $text
                Assert-Match 'note=public' $excel[0, 0]
                Assert-Match 'MASKED' $excel[0, 1]
                Assert-True (("$text $($excel[0, 0]) $summary") -notmatch 'alpha|beta|gamma')
                Assert-Match 'alpha beta gamma' $rows.Record(0).Message
            } finally { $rows.Dispose() }
        } finally { Close-CwlSession $s }
    }
    It '連番の付いた同名の機密列は、合成した本文・追加列・検索条件のすべてで伏せる' {
        $p = Write-TestFile (Join-Path $dir 'duplicate-column.csv') "@timestamp,level,sessionId,sessionId,note${n}2026-12-26 12:00:00,ERROR,first-example,second-example,public"
        $s = Invoke-TestAnalysis $p @{ masking = @{ enabled = $true }; search = @{ field = 'sessionId (2)'; pattern = 'no-match-example' } }
        try {
            $masker = Get-CwlSessionMasker $s
            $rows = New-Object Cwl.RowSource $s.Load, $s.Filter, (New-Object Cwl.DisplayClock $s.DisplayZone), $masker, 32000, 'x'
            try {
                $excel = $rows.Rows([int[]]@(0), 0, 1, [string[]]@('message', 'col:sessionId (2)'), 1)
                Assert-Match 'note=public' $excel[0, 0]
                Assert-True ($excel[0, 0] -notmatch 'second-example')
                Assert-Match 'MASKED:SESSION' $excel[0, 1]
                Assert-Match 'MASKED:SESSION' (Get-CwlConditionText $s).Search
            } finally { $rows.Dispose() }
        } finally { Close-CwlSession $s }
    }
    It '独自のマスキング規則を 1～2 文字の値にも適用する' {
        $x = New-CwlMasker (Get-CwlConfig -Override @{ masking = @{ enabled = $true; customPatterns = @('^X{1,2}$') } })
        Assert-Match 'MASKED' $x.Mask('X')
        Assert-Match 'MASKED' $x.Mask('XX')
        Assert-Equal 'XY' $x.Mask('XY')
    }
    It '既定では無効' { Assert-Equal $null (New-CwlMasker (Get-CwlConfig)) }
}

Describe '数式・制御文字への対策' {
    foreach ($t in '=1+1', '+1', '-1', '@SUM(A1)', "'x", "=cmd|' /C calc'!A0") { It "「$t」を文字列として扱う" { Assert-Equal "'$t" ([Cwl.CellText]::Guard($t)) }.GetNewClosure() }
    It 'CSV の見出しにも数式対策とマスキングを適用する' {
        $p = Write-TestFile (Join-Path $dir 'header.csv') "@timestamp,@message,=1+2,192.0.2.2${n}2026-12-26 01:00:00,INFO ok,a,b"
        $s = Invoke-TestAnalysis $p @{ masking = @{ enabled = $true } }
        try {
            $f = Export-CwlCsv -Session $s -Rows $null -Key 'matched' -Seqs @(0) -BasePath (Join-Path $dir 'headers.xlsx')
            $header = Get-Content -LiteralPath $f -Encoding UTF8 -TotalCount 1
            Assert-Match "'=1\+2" $header
            Assert-True (-not $header.Contains('192.0.2.2'))
        } finally { Close-CwlSession $s }
    }
    It '独自列が 40 列を超えても CSV に全列を残し、ファイルごとの列順とマスキングを守る' {
        $keys = (1..41 | ForEach-Object { "field$_" }) -join ','
        $values = (1..41) -join ','
        $p = Write-TestFile (Join-Path $dir 'wide1.csv') "@timestamp,@message,password,$keys${n}2026-12-26 01:00:00,INFO a,810123,$values"
        $q = Write-TestFile (Join-Path $dir 'wide2.csv') "@timestamp,@message,field41,password${n}2026-12-26 01:00:01,INFO b,last,910123"
        $s = Invoke-TestAnalysis @($p, $q) @{ masking = @{ enabled = $true } }
        try {
            $f = Export-CwlCsv -Session $s -Rows $null -Key 'matched' -Seqs @(0, 1) -BasePath (Join-Path $dir 'wide.xlsx')
            $data = @(Import-Csv -LiteralPath $f -Encoding UTF8)
            Assert-Equal '41' $data[0].field41
            Assert-Equal '' $data[1].field1
            Assert-Equal 'last' $data[1].field41
            Assert-True ([IO.File]::ReadAllText($f) -notmatch '810123|910123')
        } finally { Close-CwlSession $s }
    }
    It 'CSV の出力をキャンセルしても不完全なファイルを残さない' {
        $p = Write-TestFile (Join-Path $dir 'input.csv') "@timestamp,@message${n}2026-12-26 01:00:00,INFO ok"
        $s = Invoke-TestAnalysis $p
        try {
            $s.Progress.Cancel()
            Assert-Throws { Export-CwlCsv -Session $s -Rows $null -Key 'matched' -Seqs @(0) -BasePath (Join-Path $dir 'cancel.xlsx') }
            Assert-Equal 0 @(Get-ChildItem -LiteralPath $dir -Filter 'cancel*').Count
        } finally { Close-CwlSession $s }
    }
    It '通常の文字列は変更しない' { Assert-Equal 'a=b' ([Cwl.CellText]::Guard('a=b')); Assert-Equal '' ([Cwl.CellText]::Guard('')); Assert-Equal "`tplain" ([Cwl.CellText]::Guard("`tplain")) }
    It '先頭の空白やタブ、改行の後ろにある数式も文字列として扱う' {
        foreach ($t in "`t=1+1", "`r=HYPERLINK(A1)", "  -1+2", "`n@SUM(A1)") { Assert-Equal "'$t" ([Cwl.CellText]::Guard($t)) $t }
    }
    It '制御文字を見える記号に置き換え、壊れた文字を補う' { Assert-Equal "a`nb`nc    d$([char]0x241B)[0m$([char]0x2400)" ([Cwl.CellText]::Normalize("a`r`nb`rc`td$([char]27)[0m$([char]0)")); Assert-Equal "$([char]0xFFFD)x" ([Cwl.CellText]::Normalize("$([char]0xD800)x")); Assert-Equal '😀' ([Cwl.CellText]::Normalize('😀')) }
    It 'CSV 出力でも、数式として解釈される値を保護し、元に戻せる' {
        $p = Write-TestFile (Join-Path $dir 'inj.csv') "@timestamp,@message${n}2026-12-26 01:00:00.000,""=HYPERLINK(""""http://example.com"""",""""x"""")""${n}2026-12-26 01:00:01.000,""a""""b,c${n}d"""
        $s = Invoke-TestAnalysis $p; try { $f = Export-CwlCsv -Session $s -Rows $null -Key 'matched' -Seqs ([Cwl.FilterEngine]::View($s.Load, 'displayed')) -BasePath (Join-Path $dir 'out.xlsx') } finally { Close-CwlSession $s }
        $rows = @(Import-Csv -LiteralPath $f -Encoding UTF8); Assert-Equal 2 $rows.Count; Assert-Equal "'=HYPERLINK(""http://example.com"",""x"")" $rows[0].'メッセージ'; Assert-Equal "a""b,c${n}d" $rows[1].'メッセージ'.Replace("`r`n", "`n")
    }
}

Describe '危険な処理を含まないこと (ソースの検査)' {
    $src = @(Get-ChildItem -LiteralPath (Join-Path $root 'src') -Recurse -File | Where-Object { $_.Extension -in '.ps1', '.psm1', '.cs' }) + @(Get-Item -LiteralPath (Join-Path $root 'Main.ps1'))
    $text = @{}; foreach ($f in $src) { $text[$f.Name] = [IO.File]::ReadAllText($f.FullName) }
    It 'Invoke-Expression・動的なスクリプト生成を使わない' { foreach ($k in $text.Keys) { Assert-True ($text[$k] -notmatch '(?im)^[^#\r\n]*\b(Invoke-Expression|iex|\[scriptblock\]::Create|NewScriptBlock|InvokeScript)\b') "$k" } }
    It '通信を行う機能を使わない' { foreach ($k in $text.Keys) { Assert-True ($text[$k] -notmatch '(?i)Invoke-WebRequest|Invoke-RestMethod|Net\.WebClient|HttpClient|HttpWebRequest|TcpClient|Start-BitsTransfer|Net\.Sockets') "$k" } }
    It '実行ポリシーの恒久的な変更・管理者権限の要求をしない' { $all = ($text.Values -join "`n") + ([IO.File]::ReadAllText((Join-Path $root 'Start.bat'))) + ([IO.File]::ReadAllText((Join-Path $root 'Start-CLI.bat'))); Assert-True ($all -notmatch '(?i)Set-ExecutionPolicy|-Verb\s+RunAs|ExecutionPolicy\s+(Bypass|Unrestricted)') }
    It '[Math]::Max / Min の最初の引数に、型のない整数を書かない (PowerShell 5.1 は小数を丸め、長整数で桁あふれを起こす)' { foreach ($k in $text.Keys) { if ($k -notlike '*.cs') { Assert-True ($text[$k] -notmatch '\[Math\]::(Max|Min)\(\d') $k } }; Assert-Close 8.43 ([Math]::Min([double]250, [double]8.43)) }
    It 'PowerShell のソースは BOM 付き UTF-8 (日本語の文字化け防止)、BAT は ASCII と CRLF' {
        foreach ($f in @(Get-ChildItem -LiteralPath $root -Recurse -File | Where-Object { $_.Extension -in '.ps1', '.psm1' })) { $b = [IO.File]::ReadAllBytes($f.FullName); Assert-True ($b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF) $f.Name }
        foreach ($f in @(Get-ChildItem -LiteralPath $root -Filter '*.bat' -File)) { $t = [IO.File]::ReadAllBytes($f.FullName); Assert-Equal 0 @($t | Where-Object { $_ -gt 127 }).Count $f.Name; Assert-True (-not [regex]::IsMatch([Text.Encoding]::ASCII.GetString($t), '(?<!\r)\n')) "$($f.Name) に LF だけの行があります" }
    }
}

Describe '設定' {
    It 'すべての設定ファイルを JSON として読める' { foreach ($f in Get-ChildItem -LiteralPath (Join-Path $root 'config') -Filter '*.json') { [void](Read-CwlJson $f.FullName) } }
    It '設定ファイル → 引数の順に上書きし、未知の項目を警告する' {
        $p = Write-TestFile (Join-Path $dir 'c.json') '{ "search": { "pattern": "x" }, "tpyo": 1, "excel": { "sheets": { "cover": "omit" } } }'; $w = New-Object 'System.Collections.Generic.List[string]'
        $c = Get-CwlConfig -Path $p -Override @{ search = @{ pattern = 'y' } } -Warnings $w; Assert-Equal 'y' $c.search.pattern; Assert-Equal 'omit' $c.excel.sheets.cover; Assert-Equal 'show' $c.excel.sheets.summary; Assert-Match 'tpyo' ($w -join ' ')
    }
    It '型や値の誤りを項目名とともに示す' { foreach ($o in @(@{ dedup = 'x' }, 'dedup'), @(@{ search = @{ regexTimeoutMs = 'a' } }, 'regexTimeoutMs'), @(@{ search = @{ regex = 'yes' } }, 'search.regex'), @(@{ excel = @{ cellLimit = 99999 } }, 'cellLimit'), @(@{ input = 1 }, 'input'), @(@{ analysis = @{ intervalSeconds = 0.5 } }, '1 秒単位')) { Assert-Throws { Get-CwlConfig -Override $o[0] } $o[1] } }
    It '集計件数の設定は小数や負数、処理不能なゼロを受け付けない' {
        foreach ($item in @(@{ analysis = @{ slowRecords = -1 } }, 'slowRecords'), @(@{ analysis = @{ topErrors = 0 } }, 'topErrors'), @(@{ anomaly = @{ maxGaps = 0 } }, 'maxGaps'), @(@{ anomaly = @{ minCount = 0 } }, 'minCount'), @(@{ analysis = @{ maxBuckets = 10.5 } }, 'maxBuckets'), @(@{ logging = @{ keepDays = -1 } }, 'keepDays'), @(@{ anomaly = @{ zScore = [double]::NaN } }, 'zScore')) {
            Assert-Throws { Get-CwlConfig -Override $item[0] } $item[1]
        }
    }
    It '壊れた JSON は位置を示すエラーにする' { $p = Write-TestFile (Join-Path $dir 'bad.json') "{ ""a"": 1,`n ""b"": }"; Assert-Throws { Read-CwlJson $p } 'bad\.json.*(行|2)' }
    It '書き出した設定を読み込むと同じ内容になる' { $c = Get-CwlConfig -Override @{ search = @{ conditions = @(@{ value = "a""\`n日本語"; group = 2 }) } }; $p = Join-Path $dir 'r.json'; Write-CwlJson $p $c; $d = Get-CwlConfig -Path $p; Assert-Equal "a""\`n日本語" $d.search.conditions[0].value; Assert-Equal ([Cwl.JsonTree]::Write($c)) ([Cwl.JsonTree]::Write($d)) }
    It 'すべてのプリセット・レベル・正規化の規則をコンパイルできる' { $r = Get-TestRules; Assert-Equal @((Read-CwlJson (Join-Path $root 'config\analysis-presets.json')).presets).Count $r.Presets.Count; Assert-Equal @((Read-CwlJson (Join-Path $root 'config\log-level-rules.json')).rules | Where-Object { $_.enabled }).Count $r.LevelRules.Count; Assert-True ($null -ne (New-CwlNormalizationRules)) }
}

Describe 'Excel の起動診断' {
    $designer = Get-Module CwlAnalysis
    It '制限付きの実行環境で COM 起動が失敗したら、通常のデスクトップでの診断を案内する' {
        $cause = [Runtime.InteropServices.COMException]::new('Server execution failed', 0x80080005)
        $wrapper = [InvalidOperationException]::new('wrapper', $cause)
        $failure = & $designer { param($ex) New-CwlExcelStartException $ex $true } $wrapper
        Assert-Equal 'EXCEL_START' $failure.Code
        Assert-True ([object]::ReferenceEquals($wrapper, $failure.InnerException))
        Assert-Match '通常のデスクトップ.*-CheckExcel.*0x80080005' $failure.Message
    }
    It 'クラス未登録とアクセス拒否を区別し、不明なエラーでは元のメッセージを残す' {
        foreach ($case in @(@(0x80040154, '登録されていません'), @(0x80070005, '拒否'), @(0x80004005, 'unknown failure'))) {
            $cause = [Runtime.InteropServices.COMException]::new('unknown failure', $case[0])
            $failure = & $designer { param($ex) New-CwlExcelStartException $ex $false } $cause
            Assert-Match $case[1] $failure.Message
            Assert-Match $case[0].ToString('X8') $failure.Message
        }
    }
    It '起動時の注意事項は許容し、確認後にブックを閉じる。終了に失敗した場合は成功扱いしない' {
        $state = @{ Stopped = 0; Fail = $false }
        & $designer {
            param($state)
            function Start-CwlExcel {
                $w = New-Object 'System.Collections.Generic.List[string]'
                $w.Add('プリンター未設定')
                return @{ App = @{ Version = '16.0' }; Warnings = $w }
            }
            function Stop-CwlExcel($ctx) {
                $state.Stopped++
                if ($state.Fail) { $ctx.Warnings.Add('終了失敗') }
            }
            Test-CwlExcelStartup -Quiet
            $state.Fail = $true
            try { Test-CwlExcelStartup -Quiet }
            catch [Cwl.CwlException] { $state.Code = $_.Exception.Code; $state.Message = $_.Exception.Message }
        } $state
        Assert-Equal 2 $state.Stopped
        Assert-Equal 'EXCEL_STOP' $state.Code
        Assert-Equal '終了失敗' $state.Message
    }
}

Describe '出力の確定と実行記録' {
    It '続きのブックも上書き指定がない限り既存ファイルを保護する' {
        $dest = Write-TestFile (Join-Path $dir '続き.xlsx') 'original'
        $x = @{ Session = @{ Config = Get-CwlConfig }; Notices = (New-Object 'System.Collections.Generic.List[string]') }
        $tmp = Write-TestFile (Join-Path $dir 'tmp.xlsx') 'new'
        $module = Get-Module CwlAnalysis
        $other = & $module { param($x, $tmp, $dest) Move-CwlWorkbookFile $x $tmp $dest } $x $tmp $dest
        Assert-Equal 'original' ([IO.File]::ReadAllText($dest))
        Assert-Equal 'new' ([IO.File]::ReadAllText($other))
        $x.Session.Config.excel.overwrite = $true
        $tmp = Write-TestFile (Join-Path $dir 'tmp.xlsx') 'updated'
        # 書き込み可能でも、ファイルの置換に必要な権限がない環境がある。
        $a = Write-TestFile (Join-Path $dir 'probe-a') 'new'
        $b = Write-TestFile (Join-Path $dir 'probe-b') 'old'
        $canReplace = $true
        try { [IO.File]::Replace($a, $b, [System.Management.Automation.Language.NullString]::Value) }
        catch [UnauthorizedAccessException] { $canReplace = $false }
        $saved = & $module { param($x, $tmp, $dest) Move-CwlWorkbookFile $x $tmp $dest } $x $tmp $dest
        Assert-Equal 'updated' ([IO.File]::ReadAllText($saved))
        if ($canReplace) { Assert-Equal $dest $saved }
        else {
            Assert-Equal 'original' ([IO.File]::ReadAllText($dest))
            Assert-True ($dest -ne $saved)
            Assert-Equal 2 $x.Notices.Count
        }
    }
    It '部分成功を記録し、同名の実行記録を残し、出力ファイルのハッシュを照合できる' {
        $p = Write-TestFile (Join-Path $dir 'manifest.csv') "@timestamp,@message${n}2026-12-26 01:00:00,INFO ok"
        $s = Invoke-TestAnalysis $p
        try {
            $base = Join-Path $dir '同一名'
            $first = Write-CwlManifest $s @($p) $base
            $s.Analysis.RegexTimeouts = 1
            $second = Write-CwlManifest $s @($p) $base
            Assert-Equal 'Success' (Read-CwlJson $first).run.status
            $m = Read-CwlJson $second
            Assert-Equal 'Partial' $m.run.status
            Assert-Match '正規表現' ($m.warnings -join ' ')
            Assert-Equal $s.Load.Store.Files[0].Probe.Sha256 $m.outputs[0].sha256
            $s.Analysis.RegexTimeouts = 0; $s.Load.RegexTimeouts = 1
            Assert-True (Test-CwlPartial $s)
        } finally { Close-CwlSession $s }
    }
    It '長文の参照番号はブックごとに振り直し、同じブックでは重複させない' {
        $long = 'あ' * 500
        $p = Write-TestFile (Join-Path $dir 'long.csv') "@timestamp,@message${n}2026-12-26 01:00:00,INFO $long"
        $s = Invoke-TestAnalysis $p
        try {
            $rows = New-Object Cwl.RowSource $s.Load, $s.Filter, (New-Object Cwl.DisplayClock $s.DisplayZone), $null, 200, '長文'
            try {
                foreach ($book in 1, 2) {
                    $rows.BeginWorkbook()
                    Assert-Equal 0 $rows.LongTexts.Count
                    [void]$rows.Rows([int[]]@(0, 0), 0, 2, [string[]]@('message'), 1)
                    Assert-Equal 1 $rows.LongTexts.Count
                    Assert-Equal "INFO $long" (-join @($rows.LongTextParts($rows.LongTexts[0]) | ForEach-Object { $_[3] }))
                }
            } finally { $rows.Dispose() }
        } finally { Close-CwlSession $s }
    }
}

Describe '入力パスの扱い' {
    It '日本語・空白・角括弧を含むパスを文字どおりに扱う' { $d = Join-Path $dir 'フォルダー [1] (a)'; [void][IO.Directory]::CreateDirectory($d); $p = Write-TestFile (Join-Path $d 'ログ [x].csv') "@timestamp,@message${n}2026-12-26 01:00:00.000,m"; $s = Invoke-TestAnalysis (Resolve-CwlInputFiles -Path $p); try { Assert-Equal 1 $s.Load.ValidRecords } finally { Close-CwlSession $s }; Assert-Equal 1 (Resolve-CwlInputFiles -Path $d).Count }
    It 'フォルダーの再帰は指定した場合だけ行い、同じファイルを二重に読まない' { $d = Join-Path $dir 'rec'; [void][IO.Directory]::CreateDirectory("$d\sub"); [void](Write-TestFile "$d\a.csv" 'x'); [void](Write-TestFile "$d\sub\b.csv" 'x'); Assert-Equal 1 (Resolve-CwlInputFiles -Path $d).Count; Assert-Equal 2 (Resolve-CwlInputFiles -Path $d, "$d\a.csv" -Recurse).Count }
    It '存在しないパスは、その場所を示すエラーにする' { Assert-Throws { Resolve-CwlInputFiles -Path (Join-Path $dir 'なし.csv') } 'なし\.csv' }
}
Describe 'マスキング規則の切り替え' {
    It '利用者が指定した出力ファイル名にもマスキングを適用し、同名のファイルを上書きしない' {
        $s = New-CwlSession (Get-CwlConfig -Override @{ excel = @{ fileName = 'report-EMP-578965.xlsx' }; masking = @{ enabled = $true; customPatterns = @('EMP-\d+') } })
        try {
            $first = Get-CwlOutputPath $s $dir
            Assert-True ($first -notmatch 'EMP-578965')
            Assert-Match 'report-.*\.xlsx$' $first
            [void](Write-TestFile $first 'test')
            Assert-Match ' \(2\)\.xlsx$' (Get-CwlOutputPath $s $dir)
            $s.Config.masking.enabled = $false
            Assert-Equal 'report-EMP-578965.xlsx' ([IO.Path]::GetFileName((Get-CwlOutputPath $s $dir)))
        } finally { Close-CwlSession $s }
    }
    It '利用者が大文字・小文字だけを変更した正規表現も再設定する' {
        $p = Write-TestFile (Join-Path $dir 'masked.csv') "@timestamp,@message${n}2026-12-26T00:00:00Z,INFO abc"
        $s = Invoke-TestAnalysis $p @{ masking = @{ enabled = $true; customPatterns = @('ABC') } }
        try {
            Assert-Equal 'abc' (Get-CwlSessionMasker $s).Mask('abc')
            $s.Config.masking.customPatterns = @('abc')
            Assert-Match '^\[MASKED:' (Get-CwlSessionMasker $s).Mask('abc')
        } finally { Close-CwlSession $s }
    }
    It '置換済みの印に似た入力も規則に従って伏せる' {
        $masker = New-CwlMasker (Get-CwlConfig -Override @{ masking = @{ enabled = $true } })
        $once = $masker.Mask('Cookie: [MASKED:example-data]')
        Assert-Equal 'Cookie: [MASKED:COOKIE]' $once
        Assert-Equal $once $masker.Mask($once)
    }
}
Describe '実行記録に残すファイルのハッシュ' {
    It 'Get-FileHash を利用できない処理用の実行空間でも SHA-256 の全桁を記録する' {
        $p = Write-TestFile (Join-Path $dir '検証 [1].csv') "message${n}INFO hash"
        $expected = [Cwl.FileProbe]::Full($p, $null).Sha256
        $actual = & (Get-Module CwlAnalysis) {
            param($Path)
            function Get-FileHash { throw 'この実行空間では Get-FileHash を利用できません。' }
            Get-CwlFileHash $Path
        } $p
        Assert-Equal 64 $actual.Length
        Assert-Equal $expected $actual
    }
}
Complete-Tests
