# 文書が実装と一致していることを確認する。利用ガイドのコマンドは、実際に実行する。
Set-StrictMode -Version 2.0
Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestHelpers.psm1'); Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestFramework.psm1')
$root = Get-RepoRoot; $dir = New-TestDirectory; $tool = Join-Path $dir 'tool'; Copy-TestTool $tool -Samples
Import-Module (Join-Path $root 'src\Cli.psm1')
$docs = @(Get-Item -LiteralPath (Join-Path $root 'README.md'), (Join-Path $root 'CHANGELOG.md')) + @(Get-ChildItem -LiteralPath (Join-Path $root 'docs') -Filter '*.md')
$text = @{}; foreach ($d in $docs) { $text[$d.Name] = [IO.File]::ReadAllText($d.FullName) }

Describe '文書と実装の一致' {
    It 'README の引数の一覧が、Main.ps1 の引数と過不足なく一致する' {
        $cmd = Get-Command (Join-Path $root 'Main.ps1'); $common = [Management.Automation.PSCmdlet]::CommonParameters; $want = @($cmd.Parameters.Keys | Where-Object { $common -notcontains $_ -and $_ -ne 'Mode' } | Sort-Object)
        $table = [regex]::Match($text['README.md'], '(?s)\| 引数 \| 内容 \|(.*?)\n\n').Groups[1].Value; $got = @([regex]::Matches(($table -split "`n" | ForEach-Object { ($_ -split '\|')[1] }) -join ' ', '`-(\w+)`') | ForEach-Object { $_.Groups[1].Value } | Sort-Object); Assert-Equal $want $got
    }
    It 'README の終了コードが、実装の定義と一致する' { $c = Get-CwlExitCodes; $t = [regex]::Match($text['README.md'], '(?s)\| コード \| 意味 \|(.*?)\n\n').Groups[1].Value; $got = @([regex]::Matches($t, '(?m)^\| (\d) \|') | ForEach-Object { [int]$_.Groups[1].Value }); Assert-Equal @($c.Values | ForEach-Object { [int]$_ }) $got }
    It '文書に書かれた設定項目が、すべて実在する' {
        $cfg = Get-CwlConfig; $names = @(foreach ($k in $text.Keys) { [regex]::Matches($text[$k], '`((?:input|display|search|time|exclude|analysis|anomaly|correlation|masking|excel|csv|performance|logging|report)\.[A-Za-z.]+)`') | ForEach-Object { $_.Groups[1].Value } }) | Select-Object -Unique; Assert-True ($names.Count -ge 5)
        foreach ($n in $names) { $v = $cfg; foreach ($p in $n -split '\.') { Assert-True ($v -is [Collections.IDictionary] -and $v.ContainsKey($p)) "設定項目 $n がありません"; $v = $v[$p] } }
    }
    It '相対リンクと画像の参照先が存在する' { foreach ($d in $docs) { foreach ($m in [regex]::Matches($text[$d.Name], '\]\((?!https?:|#)([^)#\s]+)')) { $p = Join-Path $d.DirectoryName $m.Groups[1].Value; Assert-True (Test-Path -LiteralPath $p) "$($d.Name): $($m.Groups[1].Value)" } } }
    It '未記入の箇所が残っていない' { foreach ($k in $text.Keys) { Assert-True ($text[$k] -notmatch '<!-- (PERF|RESULT)|TODO|TBD|未記入') $k } }
    It 'README の条件ファイルの例を、そのまま読み込める' { $j = [regex]::Match($text['README.md'], '(?s)```json\n(.*?)```').Groups[1].Value; $p = Write-TestFile (Join-Path $dir 'example.json') $j; $w = New-Object 'System.Collections.Generic.List[string]'; $c = Get-CwlConfig -Path $p -Warnings $w; Assert-Equal 0 $w.Count ($w -join ' '); Assert-Equal 'omit' $c.excel.sheets.all; $s = New-CwlSession $c; $s.Rules = Get-TestRules; Test-CwlConditions $s }
}

# README と利用ガイドのコマンド例を集め、出力先だけを変えて実行する。Excel の作成は別のテストで確認するため省く。
$commands = @(foreach ($k in 'README.md', 'UserGuide.md') { foreach ($m in [regex]::Matches($text[$k], '(?m)^\.\\Start-CLI\.bat (.+)$')) { $m.Groups[1].Value.Trim() } })
$queue = New-Object 'System.Collections.Generic.Queue[int]'; for ($i = 0; $i -lt $commands.Count; $i++) { $queue.Enqueue($i) }; $active = New-Object 'System.Collections.Generic.List[object]'; $result = @{}
while ($queue.Count -or $active.Count) {
    while ($queue.Count -and $active.Count -lt 4) {
        $i = $queue.Dequeue(); $psi = New-Object Diagnostics.ProcessStartInfo $env:ComSpec, ('/d /s /c ".\Start-CLI.bat {0} -NoExcel -OutputPath "{1}""' -f $commands[$i], (Join-Path $dir "o$i")); $psi.UseShellExecute = $false; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.CreateNoWindow = $true; $psi.WorkingDirectory = $tool; $psi.StandardErrorEncoding = (Get-CliEncoding)
        $p = [Diagnostics.Process]::Start($psi); $active.Add(@{ Key = $i; P = $p; Out = $p.StandardOutput.ReadToEndAsync(); Err = $p.StandardError.ReadToEndAsync() })
    }
    foreach ($a in @($active.ToArray() | Where-Object { $_.P.HasExited })) { [void]$active.Remove($a); $result[$a.Key] = @{ Code = $a.P.ExitCode; Err = $a.Err.Result } }
    Start-Sleep -Milliseconds 50
}
Describe '文書のコマンド例' {
    It '10 の利用場面すべてにコマンド例がある' { Assert-True ($commands.Count -ge 11) "$($commands.Count) 件" }
    for ($i = 0; $i -lt $commands.Count; $i++) {
        $c = $commands[$i]; $r = $result[$i]; $o = Join-Path $dir "o$i"
        It $c { Assert-Equal 0 $r.Code $r.Err; $m = Read-CwlJson @(Get-ChildItem -LiteralPath $o -Filter '*.run.json')[0].FullName; Assert-True ($m.counts.total -gt 0); if ($c -match '-Search|-Start') { Assert-True ($m.counts.displayed -gt 0 -and $m.counts.displayed -lt $m.counts.valid) "表示 $($m.counts.displayed) / 有効 $($m.counts.valid)" }; # 検索と併用した場合、除外の件数は検索に一致した中から数えるため 0 件のことがある。
            if ($c -match '-Exclude' -and $c -notmatch '-Search') { Assert-True ($m.counts.excluded -gt 0) '除外 0 件' } }.GetNewClosure()
    }
}
Describe 'PowerShell からの起動' {
    It '二重に囲んだ値を、BAT に正しく渡せる' {
        $o = Join-Path $dir 'ps'; Push-Location $tool
        try { & .\Start-CLI.bat -InputPath samples\LogsInsights -SearchPattern '"ERROR|Timeout"' -Regex -SearchExpression 'level >= WARN' -NoExcel -Quiet -OutputPath $o; Assert-Equal 0 $LASTEXITCODE } finally { Pop-Location }
        $m = Read-CwlJson @(Get-ChildItem -LiteralPath $o -Filter '*.run.json')[0].FullName; Assert-Match 'ERROR\|Timeout' $m.conditions.search; Assert-Match 'level>=' $m.conditions.search; Assert-True ($m.counts.displayed -gt 0)
    }
}
Complete-Tests
