# 全シートを出力したブックを、分析結果・ログ生成ツールの既知の件数と照合する。
Set-StrictMode -Version 2.0
Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestHelpers.psm1'); Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestFramework.psm1'); Import-Module (Join-Path $PSScriptRoot 'ExcelHelpers.psm1')
if (-not (Test-ExcelInstalled)) { Describe 'Excel 出力 (全シート)' { It 'Excel でブックを作成して検証する' { Skip-Test 'Excel がインストールされていません' } }; Complete-Tests }
Import-Module (Join-Path (Get-RepoRoot) 'src\ExcelExporter.psm1')
Import-LogGenerator
$dir = New-TestDirectory; $n = "`n"
$gen = [CwlTest.LogGenerator]::Write((Join-Path $dir '試験1.csv'), 1500, (New-Object DateTime 2026, 12, 26, 1, 0, 0), 3600, 11, $true, 'insights', $true, 1.0)
$long = 'START ' + ('あいう abc ' * 5000) + ' END'
$formulaLong = '=' + ('x' * 9000)
$eventId = '37812345678901234567890123456789012345678901234567890123'
$special = @('=HYPERLINK("http://example.com","x")', '+1+2', '-5', '@SUM(A1)', "'quoted", "ctrl$([char]27)[31mred$([char]7) tab`tend", '😀 絵文字と漢字', $formulaLong, $long, '00123')
$i = 0; $lines = @($special | ForEach-Object { "{0},""{1}"",ecs/app/0123456789abcdef0123456789abcdef,{2},{3}" -f (1798246800123 + $i), $_.Replace('"', '""'), (1798246801123 + $i), $eventId.Replace('0123', ('{0:0000}' -f $i)); $i++ })
[void](Write-TestFile (Join-Path $dir '特殊な値.csv') ("timestamp,message,logStreamName,ingestionTime,eventId${n}" + ($lines -join $n) + "${n}broken,line"))
$session = Invoke-TestAnalysis (Resolve-CwlInputFiles -Path $dir) @{ analysis = @{ intervalSeconds = 300 }; exclude = @{ rules = @('ELB-HealthChecker') }; excel = @{ sheets = @{ guide = 'hide' }; fileName = '証跡 (試験1).xlsx' }; report = @{ title = '障害調査 <A&B>'; author = '=1+1' } }
$out = Join-Path $dir '出力 フォルダー'
$result = Export-CwlExcel $session $out
$path = $result.Files[0]; $a = $session.Analysis; $f = $session.Filter; $load = $session.Load
$pkg = Read-XlsxPackage $path
$book = Read-WorkbookValues $path -CheckText @('01_サマリー', '03_検索結果', '04_全ログ', '06_時系列分析', '07_ログレベル分析', '08_エラー分析', '09_ストリーム分析', '10_タスク分析', '11_性能分析', '13_異常検知', '14_ファイル情報') -MaxTextRows 45
$records = Get-TestRecords $session

Describe 'Excel 出力 (全シート)' {
    It '日本語と空白を含む出力先に、指定した名前で作成する' { Assert-Equal '証跡 (試験1).xlsx' (Split-Path -Leaf $path); Assert-True ((Get-Item -LiteralPath $path).Length -gt 50KB) }
    It '保存先のフォルダーと Office の利用者名を埋め込まない' { Assert-True ($pkg.Parts['xl/workbook.xml'] -notmatch 'absPath|AlternateContent[^>]*>\s*$'); $c = New-Object Xml.XmlDocument; $c.LoadXml($pkg.Parts['docProps/core.xml']); Assert-Equal '=1+1' $c.GetElementsByTagName('cp:lastModifiedBy')[0].InnerText; Assert-Equal '=1+1' $c.GetElementsByTagName('dc:creator')[0].InnerText }
    It 'Excel で開ける' { Assert-True $book.Opened }
    It 'Excel のプロセスを残さない' { Assert-True ($result.ExcelProcessId -gt 0); Assert-True (Wait-ExcelExit $result.ExcelProcessId 1) "PID $($result.ExcelProcessId) が残っています" }
    It '必要なシートが順に並び、出力しないシートは理由とともに目次に示す' { $want = '00_表紙', '01_サマリー', '02_分析条件', '03_検索結果', '04_全ログ', '05_除外ログ', '06_時系列分析', '07_ログレベル分析', '08_エラー分析', '09_ストリーム分析', '10_タスク分析', '11_性能分析', '12_相関分析', '13_異常検知', '14_ファイル情報', '15_解析エラー', '16_利用ガイド', '17_長文ログ', '90_グラフデータ'; Assert-Equal $want @($pkg.Sheets.Keys) }
    It '非表示の設定とグラフの元データのシートを非表示にする' { Assert-Equal 'hidden' $pkg.Sheets['16_利用ガイド'].State; Assert-Equal 'hidden' $pkg.Sheets['90_グラフデータ'].State; Assert-Equal '' $pkg.Sheets['01_サマリー'].State }
    It 'サマリーの指標が、分析結果と一致する' {
        $s = $book.Sheets['01_サマリー']; foreach ($p in @('総ログ件数', $load.TotalRecords), @('検索一致件数', $f.Matched), @('表示対象件数', $f.Displayed), @('除外件数', $f.Excluded), @('ERROR 件数', $a.Error), @('WARN 件数', $a.Warn), @('解析エラー件数', $load.ErrorRecords), @('対象ログストリーム数', $a.Streams.Count), @('対象 ECS タスク数', $a.Tasks.Count), @('エラーの種類', $a.ErrorKinds)) { Assert-Equal ([double]$p[1]) (Find-CellBelow $s $p[0]) $p[0] }
        Assert-Close $a.ErrorRate (Find-CellBelow $s 'エラー率') 1e-12
    }
    It 'ERROR・WARN・除外の件数が、ログ生成ツールの既知の件数と一致する' { Assert-Equal ([long]$gen.Error) ([long]$a.Error); Assert-Equal ([long]$gen.Warn) ([long]$a.Warn); Assert-Equal ([long]$gen.HealthCheck) ([long]$f.Excluded) }
    It '全ログ: 全件が時刻順に並び、本文が原文と一致する' {
        $rows = @(Get-TableRows $book.Sheets['04_全ログ'] @('No.', 'メッセージ', '元レコード番号')); Assert-Equal $load.ValidRecords $rows.Count; $order = $load.Order; $files = $load.Store.Files
        for ($k = 0; $k -lt $rows.Count; $k++) {
            $r = $records[$order[$k]]; Assert-Equal ([double]($k + 1)) $rows[$k]['No.']; Assert-Equal ([double]$r.Index.RecordNo) $rows[$k]['元レコード番号']
            if ($r.Message.Length -le 32000) { Assert-Equal ([Cwl.CellText]::Normalize($r.Message)) ([string]$rows[$k]['メッセージ']) "No. $($k + 1)" }
            $want = [DateTime]::new($r.Index.UtcTicks).AddHours(9); $got = [DateTime]::FromOADate($rows[$k]['日時']); Assert-True ([Math]::Abs(($want - $got).TotalMilliseconds) -lt 1) "日時: $want / $got"
        }
    }
    It '数式として解釈される値を、数式にせず原文のまま保持する' { foreach ($k in $pkg.Sheets.Keys) { $fx = @($pkg.Sheets[$k].Xml.GetElementsByTagName('f') | ForEach-Object { $_.InnerText }); if ($k -eq '02_分析条件') { foreach ($x in $fx) { Assert-Match '^IF\(C\d+=(C\d+\+C\d+|SUM\(C\d+:C\d+\)),"一致","不一致"\)$' $x } } else { Assert-Equal 0 $fx.Count $k } }; $all = @(Get-TableRows $book.Sheets['04_全ログ'] @('メッセージ') | ForEach-Object { [string]$_['メッセージ'] }); foreach ($t in $special[0..4] + $special[7]) { Assert-True ($all -ccontains $t) "「$($t.Substring(0, [Math]::Min(30, $t.Length)))」がありません" }; Assert-True ($result.GuardedCells -ge 6) }
    It '長い数字の識別子・先頭のゼロを文字列として保持する' { $rows = @(Get-TableRows $book.Sheets['04_全ログ'] @('メッセージ', 'イベント ID')); $ids = @($rows | ForEach-Object { $_['イベント ID'] } | Where-Object { $_ }); Assert-Equal 10 $ids.Count; foreach ($x in $ids) { Assert-True ($x -is [string] -and $x -match '^\d{50,}$') "$x" }; Assert-Equal 1 @($rows | Where-Object { $_['メッセージ'] -ceq '00123' }).Count }
    It '1 セルに収まらない本文を分割し、つなげると原文に戻る' { $t = -join @(Get-TableRows $book.Sheets['17_長文ログ'] @('分割数', '内容') | ForEach-Object { [string]$_['内容'] }); Assert-Equal $long $t; Assert-Equal 1 $result.LongTexts }
    It '時系列の合計とグラフの元データが、集計対象の件数と一致する' { $rows = @(Get-TableRows $book.Sheets['06_時系列分析'] @('区間の開始', '件数', 'ERROR 系')); Assert-Equal $a.Series.Buckets.Count $rows.Count; Assert-Equal ([double]$a.Total) ($rows | ForEach-Object { $_['件数'] } | Measure-Object -Sum).Sum; Assert-Equal ([double]$a.Error) ($rows | ForEach-Object { $_['ERROR 系'] } | Measure-Object -Sum).Sum }
    It 'レベル別の件数が一致する' { foreach ($r in (Get-TableRows $book.Sheets['07_ログレベル分析'] @('ログレベル', '件数'))) { Assert-Equal ([double]$a.LevelCounts[[int][Cwl.LogLevel]$r['ログレベル']]) $r['件数'] $r['ログレベル'] } }
    It 'タスク別の ERROR 件数が、ログ生成ツールの既知の件数と一致する' { $rows = @(Get-TableRows $book.Sheets['10_タスク分析'] @('タスク ID', 'ERROR 系')); foreach ($t in $gen.ErrorByTask.Keys) { $r = @($rows | Where-Object { $_['タスク ID'] -eq $t }); Assert-Equal 1 $r.Count $t; Assert-Equal ([double]$gen.ErrorByTask[$t]) $r[0]['ERROR 系'] $t } }
    It 'ストリーム・エラー・ファイルの表が分析結果と一致する' {
        $s = @(Get-TableRows $book.Sheets['09_ストリーム分析'] @('ログストリーム', '件数')); Assert-Equal $a.Streams.Count $s.Count; for ($k = 0; $k -lt $s.Count; $k++) { Assert-Equal $a.Streams[$k].Name $s[$k]['ログストリーム']; Assert-Equal ([double]$a.Streams[$k].Total) $s[$k]['件数'] }
        $e = @(Get-TableRows $book.Sheets['08_エラー分析'] @('順位', '件数', '原文の例')); Assert-Equal $a.Errors.Count $e.Count; for ($k = 0; $k -lt $e.Count; $k++) { Assert-Equal ([double]$a.Errors[$k].Count) $e[$k]['件数'] }
        $h = @(Get-TableRows $book.Sheets['14_ファイル情報'] @('ファイル名', 'SHA-256', '総レコード')); for ($k = 0; $k -lt $h.Count; $k++) { $file = $load.Store.Files[$k]; Assert-Equal (Get-FileHash -LiteralPath $file.Path -Algorithm SHA256).Hash.ToLowerInvariant() $h[$k]['SHA-256']; Assert-Equal ([double]($file.ValidRecords + $file.ErrorRecords)) $h[$k]['総レコード'] }
    }
    It '性能の統計値と時間帯別の表が一致し、行ごとに値が異なる (2 次元配列の平坦化の回帰)' {
        Import-Module (Join-Path (Get-RepoRoot) 'src\Findings.psm1'); $m = (Get-CwlFindings $session).MainMetric; $r = @(Get-TableRows $book.Sheets['11_性能分析'] @('指標', 'P95', '標準偏差') | Where-Object { $_['指標'] -eq $m.Rule.Name })[0]
        foreach ($p in @('最小', $m.All.Min), @('平均', $m.All.Mean), @('中央値', $m.All.Median), @('P90', $m.All.P90), @('P95', $m.All.P95), @('P99', $m.All.P99), @('最大', $m.All.Max), @('標準偏差', $m.All.StdDev)) { Assert-Close $p[1] $r[$p[0]] 1e-6 }
        $b = @(Get-TableRows $book.Sheets['11_性能分析'] @('区間の開始', 'P95', '最大')); Assert-Equal $m.Buckets.Count $b.Count; Assert-Equal $m.Buckets.Count @($b | ForEach-Object { $_['区間の開始'] } | Select-Object -Unique).Count; Assert-True ($b[0]['区間の開始'] -is [double]) '日時は数値で保存すること'; for ($k = 0; $k -lt $b.Count; $k++) { Assert-Equal ([double]$m.Buckets[$k].Count) $b[$k]['件数']; Assert-Close $m.Buckets[$k].P95 $b[$k]['P95'] 1e-6 }
    }
    It '解析できなかったレコードを、位置・理由・原文とともに記録する' { $r = @(Get-TableRows $book.Sheets['15_解析エラー'] @('ファイル名', '理由')); Assert-Equal 1 @($r | Where-Object { $_['ファイル名'] -eq '特殊な値.csv' -and ($_.Values -join ' ') -match 'broken,line' }).Count }
    It '件数の整合性を確かめる数式の結果が、すべて「一致」になる' { $v = $book.Sheets['02_分析条件'].Values; $t = @($v | Where-Object { $_ -is [string] -and $_ -in '一致', '不一致' }); Assert-Equal @('一致', '一致', '一致') $t }
    It '秒までを表示する時刻が、文章中の時刻と食い違わない (四捨五入で 1 秒進まない)' {
        $h = @(Get-TableRows $book.Sheets['13_異常検知'] @('期間', '開始', '終了') | Where-Object { $_['期間'] -eq '前半' })[0]; $c = New-Object Cwl.DisplayClock $session.DisplayZone
        Assert-Equal $c.Format($a.FirstHalf.From, 'yyyy/MM/dd HH:mm:ss') ([DateTime]::FromOADate($h['開始'] + 0.4 / 86400000).ToString('yyyy/MM/dd HH:mm:ss')); Assert-Close 0 (($h['開始'] * 86400) % 1) 0.001
    }
    It '数値や日時が「####」と表示されない' { Assert-Equal '' ($book.Hash -join ', ') }
}

Describe 'Excel の書式' {
    It 'すべてのフォントが Meiryo UI' { $st = New-Object Xml.XmlDocument; $st.LoadXml($pkg.Parts['xl/styles.xml']); Assert-Equal @('Meiryo UI') @($st.GetElementsByTagName('fonts')[0].ChildNodes | ForEach-Object { $_.GetElementsByTagName('name')[0].GetAttribute('val') } | Select-Object -Unique); foreach ($k in $book.Sheets.Keys) { Assert-Equal 'Meiryo UI' ([string]$book.Sheets[$k].Font) $k } }
    It '無彩色だけを使い、グラデーションと 3D を使わない' { foreach ($p in $pkg.Parts.Keys) { if ($p -match 'xl/(styles|theme/|charts/chart|drawings/drawing|worksheets/sheet).*\.xml$') { foreach ($m in [regex]::Matches($pkg.Parts[$p], '(?:srgbClr val|[^h]rgb|lastClr)="(?:FF)?([0-9A-Fa-f]{6})"')) { $c = $m.Groups[1].Value; Assert-True ($c.Substring(0, 2) -eq $c.Substring(2, 2) -and $c.Substring(2, 2) -eq $c.Substring(4, 2)) "$p に有彩色 $c" }; if ($p -like 'xl/charts/chart*') { Assert-True ($pkg.Parts[$p] -notmatch 'gradFill|view3D|bar3DChart|pie3DChart') $p } } } }
    It 'すべての表にオートフィルターがある' { foreach ($k in $pkg.Sheets.Keys) { foreach ($t in $pkg.Sheets[$k].Tables) { Assert-True $t.Filter "$k $($t.Name)" } } }
    It '一覧のシートで見出しを固定する' { foreach ($k in $pkg.Sheets.Keys) { if ($k -ne '00_表紙') { Assert-True $pkg.Sheets[$k].Frozen $k } } }
    It '横向き・1 ページ幅・印刷範囲・見出しの繰り返しを設定する' { $k = 0; foreach ($s in $pkg.Sheets.Values) { Assert-Equal 'landscape' $s.Orientation $s.Name; Assert-True $pkg.Names.ContainsKey("_xlnm.Print_Area|$k") "$($s.Name) の印刷範囲"; if ($s.Name -in '03_検索結果', '04_全ログ', '05_除外ログ') { Assert-True $pkg.Names.ContainsKey("_xlnm.Print_Titles|$k") "$($s.Name) の見出しの繰り返し"; Assert-Equal '0' $s.FitToHeight }; Assert-Match '&amp;P|&P' $s.Xml.DocumentElement.OuterXml; $k++ } }
    It '日時・割合・件数に適切な表示形式を使う' { $s = $pkg.Parts['xl/styles.xml']; foreach ($x in 'yyyy/mm/dd\ hh:mm:ss.000', '0.0%', '#,##0') { Assert-True $s.Contains("formatCode=""$x") $x } }
}

Describe 'グラフ' {
    $charts = @(foreach ($s in $pkg.Sheets.Values) { foreach ($c in $s.Charts) { @{ Sheet = $s.Name; Xml = $c } } })
    $titles = @($charts | ForEach-Object { -join @($_.Xml.GetElementsByTagName('c:title')[0].GetElementsByTagName('a:t') | ForEach-Object { $_.InnerText }) })
    It '必要なグラフがそろっている' { foreach ($p in 'ログ件数', 'ERROR', 'ログレベル', '頻出|種類', 'ストリーム', 'タスク', 'P95|推移', 'パーセンタイル|P9', '分布') { Assert-True (@($titles | Where-Object { $_ -match $p }).Count -gt 0) "「$p」のグラフがありません: $($titles -join ' / ')" } }
    It 'すべてのグラフにタイトル・対象期間・軸の単位がある' { for ($k = 0; $k -lt $charts.Count; $k++) { Assert-Match '\d{4}/\d{2}/\d{2}|試験|ラベル' $titles[$k]; $x = $charts[$k].Xml; $ax = @($x.GetElementsByTagName('c:valAx')) + @($x.GetElementsByTagName('c:catAx')); Assert-True (@($ax | Where-Object { $_.GetElementsByTagName('c:title').Count -gt 0 }).Count -ge 1) "$($charts[$k].Sheet): $($titles[$k]) に軸の説明がありません" } }
    It '複数の系列を持つグラフに凡例がある' { foreach ($c in $charts) { if ($c.Xml.GetElementsByTagName('c:ser').Count -gt 1) { Assert-True ($c.Xml.GetElementsByTagName('c:legend').Count -eq 1) $c.Sheet } } }
    It '元データの値が Excel に保存されている (空のグラフでない)' { foreach ($c in $charts) { Assert-True (@($c.Xml.GetElementsByTagName('c:numCache')).Count -gt 0) $c.Sheet; Assert-True (@($c.Xml.GetElementsByTagName('c:v')).Count -gt 2) $c.Sheet } }
    It 'グラフが印刷範囲からはみ出さない' { $k = 0; foreach ($s in $pkg.Sheets.Values) { $r = ConvertFrom-CellRef ($pkg.Names["_xlnm.Print_Area|$k"] -replace '^.*!'); foreach ($g in $s.Anchors) { Assert-True ($g.ToCol -le $r.Col2 -and $g.ToRow -le $r.Row2) "$($s.Name): グラフの右下 (列 $($g.ToCol + 1)、行 $($g.ToRow + 1))、印刷範囲の右下 (列 $($r.Col2)、行 $($r.Row2))" }; $k++ } }
    It 'グラフが表や他のグラフに重ならない' {
        foreach ($s in $pkg.Sheets.Values) {
            foreach ($g in $s.Anchors) { foreach ($t in $s.Tables) { $r = ConvertFrom-CellRef $t.Ref; $hit = $g.FromRow + 1 -le $r.Row2 -and $g.ToRow + 1 -gt $r.Row1 -and $g.FromCol + 1 -le $r.Col2 -and $g.ToCol + 1 -gt $r.Col1; Assert-True (-not $hit) "$($s.Name): グラフ (行 $($g.FromRow + 1)～$($g.ToRow + 1)) と表 $($t.Ref)" } }
            for ($p = 0; $p -lt $s.Anchors.Count; $p++) { for ($q = $p + 1; $q -lt $s.Anchors.Count; $q++) { $g = $s.Anchors[$p]; $h = $s.Anchors[$q]; Assert-True (-not ($g.FromRow -lt $h.ToRow -and $h.FromRow -lt $g.ToRow -and $g.FromCol -lt $h.ToCol -and $h.FromCol -lt $g.ToCol)) "$($s.Name): グラフ同士" } }
        }
    }
}
Close-CwlSession $session
Complete-Tests
