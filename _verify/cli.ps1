# CLI の実行結果を、旧版 (2 回) と新版で比べる。
param([string]$OldSrc, [string]$NewSrc, [string]$OldFake, [string]$NewFake, [string]$Result, [string]$Only = '')
. "$PSScriptRoot\common.ps1"
$in = 'C:\v\in'
$cases = [ordered]@{}
foreach ($d in 'AggregatedLogs', 'JavaLogs', 'LogEvents', 'LogsInsights', 'StructuredLogs') { $cases["sample-$d"] = "-InputPath ""$in\samples\$d"" -NoExcel -Csv" }
$cases['all-samples-recurse'] = "-InputPath ""$in\samples"" -Recurse -NoExcel -Csv"
foreach ($f in 'fieldcount', 'unclosed', 'quote-middle', 'ctrl', 'empty', 'bom-only', 'header-only', 'blank-lines', 'cr-only', 'crlf', 'badtime', 'nocolumns', 'plain', 'utf16', 'utf16be', 'cp932', 'semicolon', 'dupheader', 'formula', 'epoch', 'longrecord', 'binary') { $cases["file-$f"] = "-InputPath ""$in\$f.csv"" -NoExcel -Csv" }
$cases['file-tsv'] = "-InputPath ""$in\tab.tsv"" -NoExcel -Csv"
$cases['mixed-good-and-bad'] = "-InputPath ""$in\empty.csv,$in\ids.csv,$in\binary.csv,$in\unclosed.csv"" -NoExcel -Csv"
$cases['ids-plain'] = "-InputPath ""$in\ids.csv"" -NoExcel -Csv"
$cases['regex'] = "-InputPath ""$in\mid.csv"" -SearchPattern ""ERROR|Timeout"" -Regex -ExcludePattern ELB-HealthChecker -StartTime ""2026-12-26 10:00:00"" -EndTime ""2026-12-26 10:30"" -IntervalMinutes 5 -NoExcel -Csv"
$cases['expression'] = "-InputPath ""$in\mid.csv"" -SearchExpression ""level >= WARN AND NOT (message:health OR \""slow query\"")"" -NoExcel -Csv"
$cases['case-field'] = "-InputPath ""$in\ids.csv"" -SearchPattern error -CaseSensitive -SearchField message -NoExcel -Csv"
$cases['exclude-many'] = "-InputPath ""$in\mid.csv"" -ExcludePattern ""GC\(\d+\)"" -ExcludeRegex -ExcludeLevel DEBUG,TRACE -ExcludeStream web/app -NoExcel -Csv"
$cases['timeofday'] = "-InputPath ""$in\mid.csv"" -TimeOfDayStart 10:10 -TimeOfDayEnd 10:20:30.5 -TimeZone UTC -IntervalSeconds 15 -NoExcel -Csv"
$cases['tz-offset'] = "-InputPath ""$in\cp932.csv"" -InputTimeZone +05:30 -TimeZone America/New_York -NoExcel -Csv"
$cases['displayed-threshold'] = "-InputPath ""$in\ids.csv"" -Target displayed -SearchPattern ERROR -ThresholdMs 1000 -NoExcel -Csv"
$cases['dedup-all'] = "-InputPath ""$in\samples\LogsInsights,$in\samples\LogsInsights\load-test-1.csv"" -Dedup all -NoExcel -Csv"
$cases['correlation'] = "-InputPath ""$in\ids.csv"" -CorrelationId req-7,req-8 -AroundTime ""2026-12-26 10:01:00"" -WindowSeconds 5 -NoExcel -Csv"
$cases['mask'] = "-InputPath ""$in\secrets.csv"" -Mask -SearchPattern hunter2 -NoExcel -Csv"
$cases['encoding-arg'] = "-InputPath ""$in\cp932.csv"" -Encoding shift_jis -NoExcel -Csv"
$cases['encoding-bad'] = "-InputPath ""$in\cp932.csv"" -Encoding no-such-encoding -NoExcel -Csv"
$cases['format-arg'] = "-InputPath ""$in\cp932.csv"" -TimestampFormat ""yyyy/MM/dd HH:mm:ss"" -NoExcel -Csv"
$cases['redos-partial'] = "-InputPath ""$in\redos.csv"" -SearchPattern ""^(a+)+$"" -Regex -NoExcel -Csv"
$cases['large'] = "-InputPath ""$in\large.csv"" -SearchPattern ""ERROR|Exception"" -Regex -NoExcel -Csv"
$cases['quiet'] = "-InputPath ""$in\ids.csv"" -NoExcel -Quiet"
$cases['title-filename'] = "-InputPath ""$in\ids.csv"" -Title ""題名 & <b>"" -FileName ""出力名 1"" -NoExcel -Csv"
$cases['jp-path'] = "-InputPath ""$in\日本語 フォルダー [1]"" -NoExcel -Csv"
$cases['jp-file'] = "-InputPath ""$in\日本語 フォルダー [1]\ログ (a) & b.csv"" -NoExcel -Csv"
$cases['wildcard'] = "-InputPath ""$in\sub\*.csv"" -NoExcel -Csv"
$cases['recurse'] = "-InputPath ""$in\sub"" -Recurse -NoExcel -Csv"
$cases['no-csv'] = "-InputPath ""$in\noCsv"" -NoExcel"
$cases['no-file'] = "-InputPath ""$in\nothing.csv"" -NoExcel"
$cases['bad-regex'] = "-InputPath ""$in\ids.csv"" -SearchPattern ""(abc"" -Regex -NoExcel"
$cases['bad-expression'] = "-InputPath ""$in\ids.csv"" -SearchExpression ""level >= AND (""  -NoExcel"
$cases['bad-time'] = "-InputPath ""$in\ids.csv"" -StartTime 2026-13-45 -NoExcel"
$cases['time-reversed'] = "-InputPath ""$in\ids.csv"" -StartTime 2026-12-27 -EndTime 2026-12-25 -NoExcel"
$cases['bad-timezone'] = "-InputPath ""$in\ids.csv"" -TimeZone Mars/Base -NoExcel"
$cases['bad-interval'] = "-InputPath ""$in\ids.csv"" -IntervalSeconds 0.5 -NoExcel"
$cases['bad-enum'] = "-InputPath ""$in\ids.csv"" -Dedup xxx -NoExcel"
$cases['unknown-param'] = "-NoSuchParameter"
$cases['positional'] = """$in\ids.csv"" -NoExcel"
foreach ($c in 'broken', 'array', 'badtype', 'range', 'enum', 'unknown', 'empty', 'job', 'temp', 'tempbad') { $cases["cfg-$c"] = "-ConfigPath ""$in\cfg\$c.json"" -InputPath ""$in\ids.csv"" -NoExcel" }
$cases['cfg-missing'] = "-ConfigPath ""$in\cfg\nothing.json"" -InputPath ""$in\ids.csv"" -NoExcel"
$cases['cfg-mapping'] = "-ConfigPath ""$in\cfg\mapping.json"" -InputPath ""$in\cp932.csv"" -NoExcel"
$cases['cfg-job-override'] = "-ConfigPath ""$in\cfg\job.json"" -InputPath ""$in\ids.csv"" -Title 引数の表題 -SearchPattern INFO -NoExcel"
$cases['excel-missing'] = "-InputPath ""$in\ids.csv"""
$cases['excel-missing-csv'] = "-InputPath ""$in\ids.csv"" -Csv"
$cases['check-excel'] = '-CheckExcel'
$cases['check-excel-quiet'] = '-CheckExcel -Quiet'
$cases['check-noexcel'] = '-CheckExcel -NoExcel'
$cases['version'] = '-Version'
$cases['no-args'] = ''
$cases['locked'] = "-InputPath ""$in\locked.csv,$in\ids.csv"" -NoExcel -Csv"
$cases['out-is-file'] = "-InputPath ""$in\ids.csv"" -NoExcel -Csv -OutputPath ""$in\ids.csv"""
$cases['out-long'] = "-InputPath ""$in\ids.csv"" -NoExcel -Csv -OutputPath ""C:\v\VERX\L\$('x' * 120)\$('y' * 110)"""
$cases['drop'] = '-NoExcel -Csv'
$cases['relative'] = '-InputPath .\sub\a.csv -NoExcel -Csv'
$fake = [ordered]@{}
$fake['fx-ids'] = "-InputPath ""$in\ids.csv"" -ThresholdMs 1000 -CorrelationId req-7 -AroundTime ""2026-12-26 10:01:00"""
$fake['fx-search-csv'] = "-InputPath ""$in\samples\LogsInsights"" -SearchPattern ""ERROR|Exception"" -Regex -ExcludePattern HealthCheck -Csv"
$fake['fx-java'] = "-InputPath ""$in\samples\JavaLogs"""
$fake['fx-events'] = "-InputPath ""$in\samples\LogEvents"" -IntervalMinutes 1"
$fake['fx-struct'] = "-InputPath ""$in\samples\StructuredLogs"" -Target displayed -SearchExpression ""level >= WARN"""
$fake['fx-aggregate'] = "-InputPath ""$in\samples\AggregatedLogs"""
$fake['fx-aggregate-mix'] = "-InputPath ""$in\samples\AggregatedLogs,$in\ids.csv"""
$fake['fx-mask'] = "-InputPath ""$in\secrets.csv"" -Mask -Csv"
$fake['fx-multibook'] = "-InputPath ""$in\mid.csv"" -ConfigPath ""$in\cfg\multibook.json"" -SearchPattern INFO"
$fake['fx-overflow'] = "-InputPath ""$in\mid.csv"" -ConfigPath ""$in\cfg\overflowcsv.json"" -SearchPattern INFO"
$fake['fx-allhidden'] = "-InputPath ""$in\longrecord.csv,$in\ids.csv"" -ConfigPath ""$in\cfg\allhidden.json"""
$fake['fx-header-only'] = "-InputPath ""$in\header-only.csv"""
$fake['fx-nomatch'] = "-InputPath ""$in\ids.csv"" -SearchPattern zzz-none"
$fake['fx-badtime'] = "-InputPath ""$in\badtime.csv,$in\fieldcount.csv"""
$fake['fx-notime'] = "-InputPath ""$in\nocolumns.csv"""
$fake['fx-overwrite'] = "-InputPath ""$in\ids.csv"" -FileName 同じ名前 -Overwrite"
$fake['fx-check'] = '-CheckExcel'
$fake['fx-fail-start'] = "-InputPath ""$in\ids.csv"" -Csv"
$fake['fx-fail-save'] = "-InputPath ""$in\ids.csv"" -Csv"
Copy-Item "$in\ids.csv" "$in\locked.csv" -Force
$lock = [IO.File]::Open("$in\locked.csv", 'Open', 'ReadWrite', 'None')
$times = New-Object 'System.Collections.Generic.List[string]'
foreach ($ver in 'old', 'ol2', 'new') {
    $src = if ($ver -eq 'new') { $NewSrc } else { $OldSrc }; $fsrc = if ($ver -eq 'new') { $NewFake } else { $OldFake }
    $tmp = "C:\v\$ver\temp"; [void](New-Item -ItemType Directory -Path $tmp -Force)
    foreach ($s in $src, $fsrc) { $r = Invoke-Tool -Arguments "-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -File ""$s\Main.ps1"" -Version" -Cwd 'C:\' -Env @{ TEMP = $tmp; TMP = $tmp; FAKEXL_SRC = "$PSScriptRoot\FakeExcel.cs" }; if ($r.Code -ne 0) { throw "warmup: $($r.Out) $($r.Err)" } }
    if ($Only -eq 'real') { $fake.Clear() } elseif ($Only -eq 'fake') { $cases.Clear() }
    $all = @($cases.Keys | ForEach-Object { , @($_, $cases[$_], $false) }) + @($fake.Keys | ForEach-Object { , @($_, $fake[$_], $true) })
    $q = New-Object Collections.Queue; foreach ($c in $all) { $q.Enqueue($c) }; $act = New-Object 'System.Collections.Generic.List[object]'
    while ($q.Count -or $act.Count) {
        while ($q.Count -and $act.Count -lt 4) {
            $c = $q.Dequeue(); $name = $c[0]; $root = "C:\v\$ver\$name"; $tool = "$root\ツール 配置 (1)"; $out = "$root\出力 先"
            Copy-Tree $(if ($c[2]) { $fsrc } else { $src }) $tool
            $a = $c[1].Replace('VERX', $ver)
            if ($name -eq 'no-args') { [void](New-Item -ItemType Directory "$tool\input" -Force); Copy-Item "$in\ids.csv" "$tool\input"; $a = '-NoExcel' }
            $o = if ($a -match '-OutputPath|-CheckExcel|-Version|NoSuch') { '' } elseif ($name -in 'no-args') { '' } else { " -OutputPath ""$out""" }
            $e = @{ TEMP = $tmp; TMP = $tmp; FAKEXL_SRC = "$PSScriptRoot\FakeExcel.cs"; FAKEXL_LOG = "$root\fake.log"; CWL_DROP = $null }
            if ($name -eq 'drop') { $e.CWL_DROP = """$in\日本語 フォルダー [1]\ログ (a) & b.csv"" $in\ids.csv" }
            if ($name -eq 'fx-fail-start') { $e.FAKEXL_FAIL = 'start' }; if ($name -eq 'fx-fail-save') { $e.FAKEXL_FAIL = 'save' }
            if ($name -eq 'fx-overwrite') { [void](New-Item -ItemType Directory $out -Force); Save-Text "$out\同じ名前.xlsx" 'original' }
            $h = Start-Tool -Arguments "-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -File ""$tool\Main.ps1"" -Mode CLI $a$o" -Cwd $in -Env $e
            $h.Name = $name; $h.Root = $root; $h.Tool = $tool; $h.OutDir = $out; $act.Add($h)
        }
        foreach ($h in @($act.ToArray() | Where-Object { $_.P.HasExited -or $_.W.Elapsed.TotalSeconds -gt 280 })) {
            [void]$act.Remove($h); $r = Wait-Tool $h 1; $dst = "$Result\$ver\$($h.Name)"
            $times.Add("$ver`t$($h.Name)`t$([int]$r.Ms)`t$(foreach ($j in Get-ChildItem -LiteralPath $h.Root -Recurse -Filter *.run.json) { [regex]::Match([IO.File]::ReadAllText($j.FullName), "peakWorkingSetMB.: (\d+)").Groups[1].Value })")
            Save-Text "$dst\code.txt" "$($r.Code)"; Save-Text "$dst\stdout.txt" (Get-Normal $r.Out); Save-Text "$dst\stderr.txt" (Get-Normal $r.Err)
            foreach ($base in $h.OutDir, "$($h.Tool)\output", "$($h.Tool)\logs", "C:\v\$ver\L") {
                if (-not (Test-Path -LiteralPath $base) -or ($base -like '*\L' -and $h.Name -ne 'out-long')) { continue }
                foreach ($f in Get-ChildItem -LiteralPath $base -Recurse -File) {
                    if ($f.Name -eq '.gitkeep') { continue }
                    $rel = Get-Normal ((Split-Path -Leaf $base).Replace('出力 先', 'out') + '\' + $f.Name)
                    if ($f.Extension -eq '.xlsx') { $z = $null; $t = 'XLSX '; try { Add-Type -AssemblyName System.IO.Compression.FileSystem; $z = [IO.Compression.ZipFile]::OpenRead($f.FullName); foreach ($en in $z.Entries) { $rd = New-Object IO.StreamReader $en.Open(); $t += "`n$($en.FullName): $($rd.ReadToEnd())"; $rd.Dispose() } } catch { $t += [IO.File]::ReadAllText($f.FullName) } finally { if ($z) { $z.Dispose() } } }
                    else { $t = [IO.File]::ReadAllText($f.FullName, [Text.Encoding]::UTF8) }
                    if ($f.Extension -eq '.csv') { Save-Text "$dst\$rel" ((Get-FileHash -LiteralPath $f.FullName).Hash + "`n" + $f.Length + "`n" + $t.Substring(0, [Math]::Min(4000, $t.Length))) }
                    else { Save-Text "$dst\$rel.txt" (Get-Normal $t) }
                }
            }
            if (Test-Path "$($h.Root)\fake.log") { Save-Text "$dst\fake.txt" (Get-Normal ([IO.File]::ReadAllText("$($h.Root)\fake.log"))) }
            $left = @(Get-ChildItem -LiteralPath $h.Root -Recurse -File | ForEach-Object { Get-Normal $_.FullName.Substring($h.Root.Length) } | Where-Object { $_ -notmatch '\\src\\|fake\.log|\\samples\\|\\docs\\' } | Sort-Object); Save-Text "$dst\files.txt" ($left -join "`n")
        }
        Start-Sleep -Milliseconds 40
    }
    Save-Text "$Result\$ver\temp-left.txt" ((Get-ChildItem $tmp -Recurse -File | ForEach-Object { $_.FullName.Substring($tmp.Length) -replace '[0-9a-f]{24}', 'HASH' } | Sort-Object) -join "`n")
}
$lock.Dispose()
Save-Text "$Result\cli-times.tsv" ($times -join "`n")
"cases: $($cases.Count) real + $($fake.Count) with recorder"
foreach ($v in 'old', 'ol2', 'new') { $m = @($times | Where-Object { $_ -like "$v`t*" } | ForEach-Object { ($_ -split "`t")[3] } | Where-Object { $_ -match '^\d+$' } | ForEach-Object { [int]$_ } | Sort-Object); if ($m.Count) { "peak memory $v : median $($m[[int]($m.Count / 2)]) MB, max $($m[-1]) MB (n=$($m.Count))" }; $q = @($times | Where-Object { $_ -like "$v`t*" } | ForEach-Object { [int]($_ -split "`t")[2] } | Sort-Object); "time $v : median $($q[[int]($q.Count / 2)]) ms, sum $(($q | Measure-Object -Sum).Sum) ms" }
