Set-StrictMode -Version 2.0
Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestHelpers.psm1'); Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestFramework.psm1')
$dir = New-TestDirectory
$n = "`n"
$utf8 = New-Object Text.UTF8Encoding $false; $bom = New-Object Text.UTF8Encoding $true

function Read-Csv2 {
    <# パーサーを直接使い、レコード・状態・行番号を返す。 #>
    param([string]$Text, [char]$Delimiter = ',', [int]$Max = 4194304, [string]$Shape)
    $p = New-Object Cwl.CsvParser (New-Object IO.StringReader $Text), $Delimiter, ([char]'"'), $Max
    if ($Shape) { $p.RecordStartShape = $Shape }
    $f = New-Object 'System.Collections.Generic.List[string]'
    $r = @(while ($p.Read($f)) { [pscustomobject]@{ Status = "$($p.Status)"; Fields = $f.ToArray(); Line = $p.RecordLine; End = $p.RecordEndLine; Raw = $p.GetRawText() } })
    return , $r
}

Describe 'CSV パーサー' {
    It 'カンマと引用符を含む項目' { $r = Read-Csv2 'a,"b,c","d ""q"" e"'; Assert-Equal @('a', 'b,c', 'd "q" e') $r[0].Fields }
    It '引用符内の改行と空行を保持する (TextFieldParser では空行が失われる)' {
        $r = Read-Csv2 "h1,h2`r`nx,""line1`r`n`r`n  line3`r`nline4""`r`ny,z`r`n"
        Assert-Equal 3 $r.Count; Assert-Equal "line1`r`n`r`n  line3`r`nline4" $r[1].Fields[1]; Assert-Equal 2 $r[1].Line; Assert-Equal 5 $r[1].End; Assert-Equal 6 $r[2].Line
    }
    It '前後の空白を保持する' { Assert-Equal '  a  ' (Read-Csv2 '"  a  ",b')[0].Fields[0] }
    It '末尾の空の項目を失わない' { Assert-Equal @('a', '', '') (Read-Csv2 'a,,')[0].Fields }
    It 'CRLF・LF・CR のどれでも区切る' { $r = Read-Csv2 "a,1`r`nb,2`nc,3`rd,4"; Assert-Equal 4 $r.Count; Assert-Equal 4 $r[3].Line }
    It 'レコード間の空行は Blank とし、レコードに数えない' { $r = Read-Csv2 "a,b`n`nc,d`n"; Assert-Equal @('Ok', 'Blank', 'Ok') @($r | ForEach-Object { $_.Status }) }
    It '引用符で囲まれた空文字は空行とみなさない' { $r = Read-Csv2 "h`n""""`nx"; Assert-Equal @('Ok', 'Ok', 'Ok') @($r | ForEach-Object { $_.Status }) }
    It '囲まれていない項目の途中の引用符は原文のまま' { Assert-Equal 'ab"cd' (Read-Csv2 'x,ab"cd')[0].Fields[1] }
    It 'タブ・セミコロン区切り' { Assert-Equal @('a', 'b,c') (Read-Csv2 "a`tb,c" "`t")[0].Fields; Assert-Equal @('a', 'b') (Read-Csv2 'a;b' ';')[0].Fields }
    It '日本語・絵文字・サロゲートペア' { $t = "日本語,""漢字、かな`n😀""`n"; $r = Read-Csv2 $t; Assert-Equal "漢字、かな`n😀" $r[0].Fields[1] }
    It '閉じ引用符の後の余分な文字を検出し、次の行から復帰する' {
        $r = Read-Csv2 "t,m`n1,""bad"" text`n2,good`n"
        Assert-Equal @('Ok', 'StrayAfterQuote', 'Ok') @($r | ForEach-Object { $_.Status }); Assert-Equal '1,"bad" text' $r[1].Raw; Assert-Equal @('2', 'good') $r[2].Fields; Assert-Equal 3 $r[2].Line
    }
    It '引用符の閉じ忘れでも、以降のレコードを巻き込まない' {
        $r = Read-Csv2 "t,m`n1,""never closed`n2,ok`n3,ok3"
        Assert-Equal 'UnclosedQuote' $r[1].Status; Assert-Equal 1 @($r | Where-Object { $_.Status -eq 'UnclosedQuote' }).Count; Assert-Equal @('2', 'ok') $r[2].Fields; Assert-Equal @('3', 'ok3') $r[3].Fields
    }
    It '行頭の形が分かる場合は、複数行の不正レコードを 1 件として扱う' {
        $r = Read-Csv2 "2026-01-01,""broken`n at x`n at y`n2026-01-02,fine" -Shape '9999-99-99'
        Assert-Equal 2 $r.Count; Assert-Equal 'UnclosedQuote' $r[0].Status; Assert-Equal 3 $r[0].End; Assert-Equal @('2026-01-02', 'fine') $r[1].Fields
    }
    It '上限を超える巨大な項目を検出して復帰する' { $r = Read-Csv2 ("a,""" + ('x' * 5000) + "`nb,ok") -Max 2000; Assert-Equal 'TooLong' $r[0].Status; Assert-Equal @('b', 'ok') $r[$r.Count - 1].Fields }
    It '上限を超える巨大な項目で、残りの文字を正常レコードとして漏らさない' {
        $r = Read-Csv2 ("a,""" + ('x' * 5000) + "`nb,ok`nc,good") -Max 2000
        Assert-Equal @('TooLong', 'Ok', 'Ok') @($r | ForEach-Object { $_.Status })
        Assert-Equal @('b', 'ok') $r[1].Fields
        Assert-Equal @('c', 'good') $r[2].Fields
        Assert-Equal 2 $r[1].Line
        Assert-Equal 3 $r[2].Line
    }
    It 'レコード長の上限ちょうどなら、改行の種類や末尾の改行の有無によらず読み取れる' {
        foreach ($row in ('a,' + ('x' * 1022)), ('a,"' + ('あ' * 1020) + '"'), (('x' * 1023) + ',')) {
            foreach ($eol in '', "`n", "`r", "`r`n") {
                $text = if ($eol) { $row + $eol + 'next,ok' } else { $row }
                $r = Read-Csv2 $text -Max 1024
                Assert-Equal 'Ok' $r[0].Status
                Assert-Equal $row $r[0].Raw
                if ($eol) { Assert-Equal 2 $r.Count; Assert-Equal 2 $r[1].Line; Assert-Equal 'next,ok' $r[1].Raw }
            }
        }
    }
    It '引用符の直後に不正な文字があり上限の位置で CRLF が分かれても、空行を作らない' {
        $bad = '"a"' + ('x' * 1021)
        $r = Read-Csv2 ($bad + "`r`nnext,ok") -Max 1024
        Assert-Equal 'StrayAfterQuote' $r[0].Status
        Assert-Equal $bad $r[0].Raw
        Assert-Equal 2 $r.Count
        Assert-Equal 2 $r[1].Line
        Assert-Equal 'next,ok' $r[1].Raw
    }
    It '小さな上限を超えた直後に大量の行が続いても、後続行を失わない' {
        foreach ($size in 1025, 1026, 1040) {
            $r = Read-Csv2 (('x' * $size) + "`r`n" + ("b,ok`r`n" * 800)) -Max 1024
            Assert-Equal 'TooLong' $r[0].Status
            Assert-Equal 801 $r.Count
            Assert-Equal 801 $r[-1].Line
            Assert-Equal @('b', 'ok') $r[1].Fields
        }
    }
    It 'バッファーの境目にある不正なレコードも、原文と行番号を正しく取り出す' {
        # 読み取りのバッファー (65,536 文字) をまたぐように、長さの異なる行の間へ不正なレコードを散らす。
        $sb = New-Object Text.StringBuilder; $want = New-Object 'System.Collections.Generic.List[string]'
        for ($i = 1; $i -le 3000; $i++) { if ($i % 37 -eq 0) { $bad = 'bad{0},"x"y{1}' -f $i, ('z' * ($i % 211)); $want.Add("$i=$bad"); [void]$sb.Append($bad) } else { [void]$sb.Append(('ok{0},"{1}"' -f $i, ('あ' * ($i % 97)))) }; [void]$sb.Append("`n") }
        $r = Read-Csv2 $sb.ToString(); Assert-Equal 3000 $r.Count; Assert-Equal $want.ToArray() @($r | Where-Object { $_.Status -ne 'Ok' } | ForEach-Object { "$($_.Line)=$($_.Raw)" })
    }
    It '1,000,000 文字の項目' { $big = 'あ' * 1000000; $r = Read-Csv2 "a,""$big""`nb,c"; Assert-Equal 1000000 $r[0].Fields[1].Length; Assert-Equal 2 $r.Count }
    It 'ランダムなデータを書いて読むと元に戻る (種を固定した 2,000 レコード)' {
        $rnd = New-Object Random 20261226; $alpha = @('a', 'B', '7', ',', '"', "`n", "`r`n", "`r", ' ', 'あ', '漢', "`t", ';', 'ERROR', '""', "`n`n")
        $rows = New-Object 'System.Collections.Generic.List[string[]]'; $sb = New-Object Text.StringBuilder
        for ($i = 0; $i -lt 2000; $i++) {
            $f = New-Object 'string[]' 3
            for ($c = 0; $c -lt 3; $c++) { $x = New-Object Text.StringBuilder; $len = $rnd.Next(0, 12); for ($k = 0; $k -lt $len; $k++) { [void]$x.Append($alpha[$rnd.Next($alpha.Count)]) }; $f[$c] = $x.ToString(); if ($c) { [void]$sb.Append(',') }; [void]$sb.Append('"').Append($f[$c].Replace('"', '""')).Append('"') }
            $rows.Add($f); [void]$sb.Append($(if ($i % 2) { "`n" } else { "`r`n" }))
        }
        $r = Read-Csv2 $sb.ToString(); Assert-Equal 2000 $r.Count
        for ($i = 0; $i -lt 2000; $i++) { if (($r[$i].Fields -join [char]1) -cne ($rows[$i] -join [char]1)) { throw "レコード $i が一致しません。" } }
    }
}

Describe '文字コードの判定' {
    $text = "@timestamp,@message${n}2026-12-26 01:00:00.123,""エラー: 接続失敗、再試行"""
    foreach ($c in @('UTF-8 BOM なし', $utf8, 'utf-8', 0), @('UTF-8 BOM あり', $bom, 'utf-8', 3), @('UTF-16 LE', [Text.Encoding]::Unicode, 'utf-16le', 2), @('UTF-16 BE', [Text.Encoding]::BigEndianUnicode, 'utf-16be', 2), @('CP932', [Text.Encoding]::GetEncoding(932), 'cp932', 0)) {
        It "$($c[0]) を判定し、日本語を正しく読む" {
            $p = Write-TestFile (Join-Path $dir "enc $($c[2])$($c[3]).csv") $text $c[1]
            $probe = [Cwl.FileProbe]::Full($p, $null); Assert-Equal $c[2] $probe.EncodingName; Assert-Equal $c[3] $probe.BomLength
            $s = Invoke-TestAnalysis $p; try { Assert-Equal 'エラー: 接続失敗、再試行' (Get-TestRecords $s)[0].Message } finally { Close-CwlSession $s }
        }.GetNewClosure()
    }
    It '手動指定で判定を上書きできる' {
        $p = Write-TestFile (Join-Path $dir 'manual.csv') $text ([Text.Encoding]::GetEncoding(932))
        $s = Invoke-TestAnalysis $p @{ input = @{ encoding = 'utf-8' } }
        try { Assert-True $s.Load.Store.Files[0].EncodingOverridden; Assert-True ($s.Load.Store.Files[0].ReplacementRecords -eq 1) '置換文字を含むレコードとして数えること' } finally { Close-CwlSession $s }
    }
    It '先頭が ASCII だけでも、後方の CP932 を全体の走査で判定する' {
        $b = New-Object 'System.Collections.Generic.List[byte]'; $b.AddRange([Text.Encoding]::ASCII.GetBytes("t,m`n" + ("2026-12-26 00:00:00,aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa`n" * 25000))); $b.AddRange([Text.Encoding]::GetEncoding(932).GetBytes("2026-12-26 00:00:01,日本語`n"))
        $p = Join-Path $dir 'late.csv'; [IO.File]::WriteAllBytes($p, $b.ToArray()); Assert-Equal 'utf-8' ([Cwl.FileProbe]::Sample($p, 1MB).EncodingName); Assert-Equal 'cp932' ([Cwl.FileProbe]::Full($p, $null).EncodingName)
    }
    It 'SHA-256 が標準の計算結果と一致する' { $p = Join-Path $dir 'late.csv'; Assert-Equal (Get-FileHash -LiteralPath $p -Algorithm SHA256).Hash.ToLowerInvariant() ([Cwl.FileProbe]::Full($p, $null).Sha256) }
    It '改行コードを数える (UTF-16 を含む)' { $p = Write-TestFile (Join-Path $dir 'nl.csv') "a`r`nb`nc" ([Text.Encoding]::Unicode); $x = [Cwl.FileProbe]::Full($p, $null); Assert-Equal 1 $x.CrLf; Assert-Equal 1 $x.Lf; Assert-Match '混在' $x.NewlineLabel }
    It 'UTF-16 BE の末尾文字の下位バイト 0x0A を改行と誤認しない' {
        $p = Write-TestFile (Join-Path $dir 'utf16be-end.csv') "@timestamp,@message${n}2026-12-26 01:00:00,《" ([Text.Encoding]::BigEndianUnicode)
        $s = Invoke-TestAnalysis $p
        try { Assert-Equal 2 $s.Load.Store.Files[0].PhysicalLines; Assert-Equal '《' (Get-TestRecords $s)[0].Message } finally { Close-CwlSession $s }
    }
}

Describe '読み込みと件数の整合' {
    It '空ファイル' { $p = Write-TestFile (Join-Path $dir 'empty.csv') ''; $s = Invoke-TestAnalysis $p; try { Assert-Equal 0 $s.Load.TotalRecords; Assert-True $s.Load.Store.Files[0].Format.IsEmptyFile; Assert-Equal 0 $s.Analysis.Total } finally { Close-CwlSession $s } }
    It 'ヘッダーだけの CSV' { $p = Write-TestFile (Join-Path $dir 'header.csv') "@timestamp,@message`n"; $s = Invoke-TestAnalysis $p; try { Assert-Equal 0 $s.Load.TotalRecords; Assert-Match 'ヘッダーのみ' ($s.Load.Store.Files[0].Warnings -join ' ') } finally { Close-CwlSession $s } }
    It '列数が合わないレコードを捨てずに記録し、件数が合う' {
        $p = Write-TestFile (Join-Path $dir 'bad.csv') "@timestamp,@message${n}2026-12-26 01:00:00.000,ok1${n}2026-12-26 01:00:01.000,a,b,c${n}only${n}2026-12-26 01:00:02.000,""x""y${n}2026-12-26 01:00:03.000,ok2"
        $s = Invoke-TestAnalysis $p
        try {
            Assert-Equal 5 $s.Load.TotalRecords; Assert-Equal 2 $s.Load.ValidRecords; Assert-Equal 3 $s.Load.ErrorRecords; $e = @($s.Load.Store.Issues | Where-Object { $_.IsError }); Assert-Equal 3 $e.Count
            Assert-Equal @(2, 3, 4) @($e | ForEach-Object { [int]$_.RecordNo }); Assert-Equal @(3, 4, 5) @($e | ForEach-Object { [int]$_.LineFrom }); Assert-Match '期待 2 列、実際 4 列' $e[0].Reason
            $rd = $s.Load.Store.OpenReader(); try { Assert-Equal '2026-12-26 01:00:01.000,a,b,c' $rd.ReadRaw($e[0]) } finally { $rd.Dispose() }
            Assert-Equal 5 (Get-TestRecords $s)[1].Index.RecordNo
        } finally { Close-CwlSession $s }
    }
    It 'lenient の設定では、不足を補い超過を最終列に連結して警告にする' {
        $s = Invoke-TestAnalysis (Join-Path $dir 'bad.csv') @{ input = @{ fieldCountPolicy = 'lenient' } }
        try { Assert-Equal 4 $s.Load.ValidRecords; Assert-Equal 'a,b,c' (Get-TestRecords $s)[1].Fields[1] } finally { Close-CwlSession $s }
    }
    It '重複した列名・空の列名を区別し、値を失わない' {
        $p = Write-TestFile (Join-Path $dir 'dup.csv') "@timestamp,@message,code,code,${n}2026-12-26 01:00:00.000,m,1,2,3"
        $s = Invoke-TestAnalysis $p; try { Assert-Equal @('@timestamp', '@message', 'code', 'code (2)', '列5') $s.Load.Store.Files[0].ColumnNames; Assert-Equal @('1', '2', '3') (Get-TestRecords $s)[0].Fields[2..4] } finally { Close-CwlSession $s }
    }
    It '列名の大文字・小文字と順序が違っても認識する' {
        $p = Write-TestFile (Join-Path $dir 'case.csv') "@MESSAGE,@TimeStamp${n}hello,2026-12-26 01:00:00.000"
        $s = Invoke-TestAnalysis $p; try { $r = (Get-TestRecords $s)[0]; Assert-Equal 'hello' $r.Message; Assert-True $r.HasTime } finally { Close-CwlSession $s }
    }
    It '物理行数と論理レコード数を区別する' {
        $p = Write-TestFile (Join-Path $dir 'lines.csv') "t,m${n}2026-12-26 01:00:00,""a${n}b${n}c""${n}2026-12-26 01:00:01,d"
        $s = Invoke-TestAnalysis $p; try { Assert-Equal 2 $s.Load.TotalRecords; Assert-Equal 5 $s.Load.Store.Files[0].PhysicalLines; Assert-Equal 1 $s.Load.Store.Files[0].MultiLineRecords } finally { Close-CwlSession $s }
    }
    It '入力ファイルの内容と更新日時を変更しない' {
        $p = Join-Path $dir 'lines.csv'; $h = (Get-FileHash -LiteralPath $p).Hash; $t = (Get-Item -LiteralPath $p).LastWriteTimeUtc
        $s = Invoke-TestAnalysis $p; Close-CwlSession $s; Assert-Equal $h (Get-FileHash -LiteralPath $p).Hash; Assert-Equal $t (Get-Item -LiteralPath $p).LastWriteTimeUtc
    }
    It '一時ファイルを残さない' { $s = Invoke-TestAnalysis (Join-Path $dir 'lines.csv'); $spool = $s.Load.Store.SpoolPath; Assert-True (Test-Path -LiteralPath $spool); Close-CwlSession $s; Assert-True (-not (Test-Path -LiteralPath $spool)) '終了後に一時ファイルが残っています' }
    It '読めないファイルがあっても、他のファイルの処理を続ける' {
        $s = New-CwlSession (Get-CwlConfig); try { Invoke-CwlLoad $s @((Join-Path $dir 'lines.csv'), (Join-Path $dir '存在しない.csv')); Assert-Equal 1 $s.Load.FailedFiles; Assert-Match '見つかりません' $s.Load.Store.Files[1].FatalError; Assert-Equal 2 $s.Load.ValidRecords } finally { Close-CwlSession $s }
    }
    It '連結した CSV の途中にある見出し行を、ログとして数えず位置を記録する' {
        $p = Write-TestFile (Join-Path $dir 'concat.csv') "@timestamp,@message${n}2026-12-26 01:00:00.000,a${n}@timestamp,@message${n}2026-12-26 01:00:01.000,b${n}"
        $s = Invoke-TestAnalysis $p; try { Assert-Equal 2 $s.Load.TotalRecords; Assert-Equal 0 $s.Load.TimestampFailures; Assert-Equal 1 @($s.Load.Store.Issues | Where-Object { $_.Kind -eq '見出し行の繰り返し' -and $_.LineFrom -eq 3 }).Count; Assert-Match '連結' ($s.Load.Store.Files[0].Warnings -join ' ') } finally { Close-CwlSession $s }
    }
    It '元データの長い数値の識別子を変化させない' {
        $id = '37812345678901234567890123456789012345678901234567890123'; $p = Write-TestFile (Join-Path $dir 'id.csv') "timestamp,message,eventId${n}1798246800123,m,$id"
        $s = Invoke-TestAnalysis $p; try { Assert-Equal $id (Get-TestRecords $s)[0].Fields[2] } finally { Close-CwlSession $s }
    }
}
Complete-Tests
