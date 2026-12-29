# 入力データを作る。旧版・新版で同じファイルを読む。
param([string]$Repo, [string]$In)
. "$PSScriptRoot\common.ps1"
[void](New-Item -ItemType Directory -Path $In -Force)
Copy-Tree "$Repo\samples" "$In\samples"
$u8 = New-Object Text.UTF8Encoding $false; $u8b = New-Object Text.UTF8Encoding $true; $n = "`n"
function W([string]$Name, [string]$Text, $Enc = $u8) { $p = Join-Path $In $Name; [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($p)); [IO.File]::WriteAllText($p, $Text, $Enc) }
$h = "@timestamp,@message,@logStream${n}"
W 'fieldcount.csv' ($h + "2026-12-26 01:00:00.000,ok,s1${n}" + "2026-12-26 01:00:01.000,too,many,fields,here${n}" + "2026-12-26 01:00:02.000${n}" + "2026-12-26 01:00:03.000,ERROR last,s1${n}")
W 'unclosed.csv' ($h + "2026-12-26 01:00:00.000,ok,s1${n}" + "2026-12-26 01:00:01.000,""never closed ERROR,s1${n}" + "2026-12-26 01:00:02.000,tail,s1${n}")
W 'quote-middle.csv' ($h + "2026-12-26 01:00:00.000,ab""c""d,s1${n}" + "2026-12-26 01:00:01.000,""x"" y,s1${n}")
W 'ctrl.csv' ($h + "2026-12-26 01:00:00.000,ab$([char]0)cd$([char]27)[31mred,s1${n}")
W 'empty.csv' ''
W 'bom-only.csv' '' $u8b
W 'header-only.csv' $h
W 'blank-lines.csv' ("${n}${n}" + $h + "${n}" + "2026-12-26 01:00:00.000,a,s1${n}${n}${n}" + "2026-12-26 01:00:01.000,b,s1${n}")
W 'cr-only.csv' ("@timestamp,@message`r2026-12-26 01:00:00.000,a`r2026-12-26 01:00:01.000,ERROR b`r")
W 'crlf.csv' ("@timestamp,@message`r`n2026-12-26 01:00:00.000,""multi`r`nline ERROR""`r`n2026-12-26 01:00:01.000,b`r`n")
W 'badtime.csv' ($h + "not-a-date,ERROR x,s1${n}" + "2026-13-45 99:99:99,y,s1${n}" + ",z,s1${n}" + "2026-12-26 01:00:00.000,ok,s1${n}")
W 'nocolumns.csv' ("foo${n}" + "bar${n}")
W 'plain.csv' "just some text without any commas${n}another line${n}"
W 'utf16.csv' ($h + "2026-12-26 01:00:00.000,日本語 ERROR 失敗,s1${n}") ([Text.Encoding]::Unicode)
W 'utf16be.csv' ($h + "2026-12-26 01:00:00.000,日本語 WARN 警告,s1${n}") ([Text.Encoding]::BigEndianUnicode)
W 'cp932.csv' ("日時,メッセージ,レベル${n}" + "2026/12/26 10:00:00,接続に失敗しました①,ERROR${n}" + "2026/12/26 10:00:01,正常終了,INFO${n}") ([Text.Encoding]::GetEncoding(932))
W 'semicolon.csv' ("timestamp;message${n}" + "2026-12-26T01:00:00Z;ERROR a;b${n}")
W 'tab.tsv' "timestamp`tmessage`tlevel${n}2026-12-26T01:00:00Z`tERROR a`tERROR${n}2026-12-26T01:00:05Z`tb`tINFO${n}"
W 'dupheader.csv' "@timestamp,@message,@message${n}2026-12-26 01:00:00.000,a,b${n}"
W 'formula.csv' ("@timestamp,@message,=1+1${n}" + "2026-12-26 01:00:00.000,=cmd|'/c calc'!A0,@x${n}" + "2026-12-26 01:00:01.000,+1,-2${n}")
W 'epoch.csv' "timestamp,message${n}1798246800000,ERROR epoch ms${n}1798246801,sec${n}"
W 'longrecord.csv' ($h + "2026-12-26 01:00:00.000," + ('あ' * 40000) + ",s1${n}" + "2026-12-26 01:00:01.000,ERROR short,s1${n}")
W 'redos.csv' ($h + ((0..30 | ForEach-Object { "2026-12-26 01:00:{0:00}.000,{1}!,s1" -f $_, ('a' * 40) }) -join ${n}) + ${n})
W 'secrets.csv' ("@timestamp,@message,password,note${n}" + "2026-12-26 01:00:00.000,ERROR login from 192.0.2.10 user a@example.com JSESSIONID=ABCDEF012345 key AKIAIOSFODNN7EXAMPLE,hunter2,memo${n}" + "2026-12-26 01:00:01.000,INFO from 198.51.100.7 token=abc123def,p@ss word,x${n}")
W 'ids.csv' ("@timestamp,@message,@logStream${n}" + ((0..199 | ForEach-Object { "2026-12-26 01:{0:00}:{1:00}.{2:000},""{3} [traceId=1-5e1c2a3b-4f5d6789abcdef0123{4:0000}] requestId=req-{5} took {6} ms"",web/app/{7:x8}" -f [int][Math]::Floor($_ / 60), ($_ % 60), (($_ * 37) % 1000), $(if ($_ % 7 -eq 0) { 'ERROR java.lang.IllegalStateException: boom' } elseif ($_ % 11 -eq 0) { 'WARN slow' } else { 'INFO ok' }), ($_ % 20), ($_ % 50), (($_ * 131) % 4000), ($_ % 3) }) -join ${n}) + ${n})
W '日本語 フォルダー [1]\ログ (a) & b.csv' ($h + "2026-12-26 01:00:00.000,ERROR 日本語パス,s1${n}")
W 'sub\a.csv' ($h + "2026-12-26 01:00:00.000,ERROR a,s1${n}"); W 'sub\deep\b.csv' ($h + "2026-12-26 01:00:01.000,ERROR b,s1${n}")
[IO.File]::WriteAllBytes("$In\binary.csv", [IO.File]::ReadAllBytes("$Repo\docs\images\gui-search.png"))
[void](New-Item -ItemType Directory -Path "$In\noCsv" -Force); W 'noCsv\readme.md' 'x'
# 大きな CSV (30 万件)
Add-Type -Path "$Repo\tests\Tools\LogGenerator.cs"
[void][CwlTest.LogGenerator]::Write("$In\large.csv", 300000, (New-Object DateTime 2026, 12, 26, 1, 0, 0), 7200, 7, $true, 'insights', $true, 1.0)
[void][CwlTest.LogGenerator]::Write("$In\mid.csv", 4000, (New-Object DateTime 2026, 12, 26, 1, 0, 0), 3600, 5, $true, 'insights', $true, 1.0)
# 設定ファイル
W 'cfg\broken.json' '{ "search": '
W 'cfg\array.json' '[1,2]'
W 'cfg\badtype.json' '{ "search": { "regex": "yes" } }'
W 'cfg\range.json' '{ "excel": { "cellLimit": 99999 } }'
W 'cfg\enum.json' '{ "dedup": "xxx" }'
W 'cfg\unknown.json' '{ "tpyo": 1, "search": { "patern": "x", "pattern": "ERROR" }, "csv": { "displayed": true } }'
W 'cfg\empty.json' ''
W 'cfg\job.json' '{ "report": { "title": "設定の表題", "author": "担当者" }, "search": { "conditions": [ { "mode": "regex", "value": "ERROR|WARN", "field": "message" }, { "mode": "contains", "value": "slow", "group": 2 } ] }, "exclude": { "rules": [ { "type": "contains", "value": "boom", "name": "既知" } ] }, "csv": { "displayed": true, "excluded": true }, "analysis": { "intervalSeconds": 30, "percentileMethod": "nearestRank" }, "metricThresholds": { "*": 1000 } }'
W 'cfg\mapping.json' '{ "input": { "timeZone": "Asia/Tokyo", "mapping": { "message": "レベル", "timestamp": "日時" } }, "csv": { "displayed": true } }'
W 'cfg\multibook.json' '{ "excel": { "maxRowsPerWorkbook": 1500, "maxRowsPerSheet": 600 } }'
W 'cfg\overflowcsv.json' '{ "excel": { "maxRowsPerWorkbook": 1500, "overflow": "csv", "sheets": { "guide": "hide", "issues": "omit", "cover": "omit" } } }'
W 'cfg\allhidden.json' ('{ "excel": { "cellLimit": 200, "sheets": { ' + ((@('cover', 'summary', 'conditions', 'matched', 'all', 'excluded', 'timeseries', 'levels', 'errors', 'streams', 'tasks', 'performance', 'correlation', 'anomaly', 'files', 'issues', 'guide') | ForEach-Object { """$_"": ""hide""" }) -join ', ') + ' } } }')
W 'cfg\temp.json' '{ "performance": { "tempDirectory": "C:\\v\\customtemp", "degreeOfParallelism": 1 }, "csv": { "displayed": true } }'
W 'cfg\tempbad.json' '{ "performance": { "tempDirectory": "Q:\\nothing" }, "csv": { "displayed": true } }'
