# BAT からの起動を含む CLI の統合テスト。ツール一式を日本語・空白・括弧を含むフォルダーに複製して実行する。
Set-StrictMode -Version 2.0
Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestHelpers.psm1'); Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestFramework.psm1')
Import-LogGenerator
$dir = New-TestDirectory; $n = "`n"; $root = Get-RepoRoot
$tool = Join-Path $dir 'ツール 配置 (1)'; Copy-TestTool $tool
$in = Join-Path $dir '入力 データ'; [void](New-Item -ItemType Directory -Path $in)
$gen = [CwlTest.LogGenerator]::Write((Join-Path $in 'ログ 1.csv'), 800, (New-Object DateTime 2026, 12, 26, 1, 0, 0), 3600, 5, $true, 'insights', $true, 1.0)
[void](Write-TestFile (Join-Path $dir 'bad.csv') "@timestamp,@message${n}2026-12-26 01:00:00.000,ok${n}2026-12-26 01:00:01.000,too,many")
[void](Write-TestFile (Join-Path $dir 'broken.json') '{ "search": ')
[void](Write-TestFile (Join-Path $dir 'job.json') (@{ search = @{ conditions = @(@{ value = 'zzz-not-found' }) }; excel = @{ enabled = $false }; csv = @{ displayed = $true }; report = @{ title = '設定ファイルの表題' } } | ConvertTo-Json -Depth 6))
$hash = (Get-FileHash -LiteralPath (Join-Path $in 'ログ 1.csv')).Hash
$deep = Join-Path $dir ('深いフォルダー' + ('x' * 80)); $deep = Join-Path $deep ('y' * 60)

$runs = [ordered]@{
    success  = @('Start-CLI.bat', "-InputPath ""$in"" -OutputPath ""$dir\出力 先"" -SearchPattern ""ERROR|Timeout"" -Regex -ExcludePattern ELB-HealthChecker -StartTime ""2026-12-26 10:00:00"" -EndTime ""2026-12-26 11:00:00"" -IntervalMinutes 5 -NoExcel -Csv")
    partial  = @('Start-CLI.bat', "-InputPath ""$dir\bad.csv"" -OutputPath ""$dir\o2"" -NoExcel -Quiet")
    nofile   = @('Start-CLI.bat', "-InputPath ""$dir\なし.csv"" -OutputPath ""$dir\o3"" -NoExcel")
    badregex = @('Start-CLI.bat', "-InputPath ""$in"" -OutputPath ""$dir\o4"" -SearchPattern ""(abc"" -Regex -NoExcel")
    badtime  = @('Start-CLI.bat', "-InputPath ""$in"" -OutputPath ""$dir\o5"" -StartTime 2026-13-45 -NoExcel")
    badjson  = @('Start-CLI.bat', "-ConfigPath ""$dir\broken.json"" -InputPath ""$in""")
    config   = @('Start-CLI.bat', "-ConfigPath ""$dir\job.json"" -InputPath ""$in\ログ 1.csv,$dir\bad.csv"" -OutputPath ""$dir\o6"" -ExcludeLevel DEBUG,TRACE -Title 引数の表題")
    toolong  = @('Start-CLI.bat', "-InputPath ""$in"" -OutputPath ""$deep"" -Csv")
    conflict = @('Start-CLI.bat', '-CheckExcel -NoExcel')
    version  = @('Start.bat', '-Version')
    badguiarg = @('Start.bat', '-NoSuchParameter')
}
# 1 回の起動に数秒かかるため、互いに独立した実行を 4 つずつ同時に行う。
$result = @{}; $queue = New-Object 'System.Collections.Generic.Queue[string]'; foreach ($k in $runs.Keys) { $queue.Enqueue($k) }; $active = New-Object 'System.Collections.Generic.List[object]'
while ($queue.Count -or $active.Count) {
    while ($queue.Count -and $active.Count -lt 4) {
        $k = $queue.Dequeue(); $psi = New-Object Diagnostics.ProcessStartInfo $env:ComSpec, ('/d /s /c ""{0}" {1}"' -f (Join-Path $tool $runs[$k][0]), $runs[$k][1])
        $psi.UseShellExecute = $false; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.CreateNoWindow = $true; $psi.WorkingDirectory = [IO.Path]::GetTempPath(); $psi.StandardOutputEncoding = (Get-CliEncoding); $psi.StandardErrorEncoding = (Get-CliEncoding); $psi.EnvironmentVariables['CWL_NOPAUSE'] = '1'
        $p = [Diagnostics.Process]::Start($psi); $active.Add(@{ Key = $k; P = $p; Out = $p.StandardOutput.ReadToEndAsync(); Err = $p.StandardError.ReadToEndAsync() })
    }
    foreach ($a in @($active.ToArray() | Where-Object { $_.P.HasExited })) { [void]$active.Remove($a); $result[$a.Key] = @{ Code = $a.P.ExitCode; Out = $a.Out.Result; Err = $a.Err.Result } }
    Start-Sleep -Milliseconds 50
}

Describe 'CLI の実行' {
    It '正常終了 (0)。日本語・空白を含むパスで CSV と実行記録を出力する' {
        $r = $result.success; Assert-Equal 0 $r.Code $r.Err; $csv = @(Get-ChildItem -LiteralPath "$dir\出力 先" -Filter '*.csv'); $json = @(Get-ChildItem -LiteralPath "$dir\出力 先" -Filter '*.run.json'); Assert-Equal 1 $csv.Count; Assert-Equal 1 $json.Count
        $m = Read-CwlJson $json[0].FullName; Assert-Equal 'Success' $m.run.status; Assert-Equal ([long]800) $m.counts.total; Assert-Equal ([long]$gen.Error) $m.counts.error; Assert-Equal '5 分' $m.conditions.interval; Assert-Equal $hash.ToLowerInvariant() $m.inputs[0].sha256; Assert-Equal (Get-FileHash -LiteralPath $csv[0].FullName).Hash.ToLowerInvariant() $m.outputs[0].sha256
        $rows = @(Import-Csv -LiteralPath $csv[0].FullName -Encoding UTF8); Assert-Equal ([long]$rows.Count) $m.counts.displayed; Assert-Equal $m.counts.valid ($m.counts.duplicateRemoved + $m.counts.outOfRange + $m.counts.noTimestamp + $m.counts.unmatched + $m.counts.excluded + $m.counts.displayed)
    }
    It '出力した CSV のすべての行が検索条件に一致し、除外条件に一致しない' { $c = @(Get-ChildItem -LiteralPath "$dir\出力 先" -Filter '*.csv')[0]; foreach ($x in (Import-Csv -LiteralPath $c.FullName -Encoding UTF8)) { $t = ($x.PSObject.Properties | ForEach-Object { $_.Value }) -join ' '; Assert-Match 'ERROR|Timeout' $t; Assert-True ($t -notmatch 'ELB-HealthChecker') } }
    It '入力ファイルを変更しない' { Assert-Equal $hash (Get-FileHash -LiteralPath (Join-Path $in 'ログ 1.csv')).Hash }
    It '解析できないレコードがある場合は部分成功 (3)。-Quiet では標準出力に何も出さない' { Assert-Equal 3 $result.partial.Code $result.partial.Err; Assert-Equal '' $result.partial.Out.Trim() }
    It '入力・条件・設定の誤りは 2 とし、日本語で理由を示す' { foreach ($k in @('nofile', 'なし\.csv'), @('badregex', '正規表現'), @('badtime', '開始日時'), @('badjson', 'broken\.json')) { Assert-Equal 2 $result[$k[0]].Code $k[0]; Assert-Match $k[1] $result[$k[0]].Err } }
    It 'Excel 起動診断と起動禁止の同時指定は、入力を読み込まずに終了コード 2 で拒否する' {
        Assert-Equal 2 $result.conflict.Code
        Assert-Match 'CheckExcel.*NoExcel' $result.conflict.Err
        Assert-Equal '' $result.conflict.Out.Trim()
    }
    It '条件の誤りは、ファイルを読み込む前に知らせる' { Assert-True ($result.badregex.Out -notmatch '読み込み中') $result.badregex.Out }
    It '設定ファイルと引数を併用でき、引数を優先する。カンマ区切りの複数指定も受け付ける' {
        $r = $result.config; Assert-Equal 3 $r.Code $r.Err; $m = Read-CwlJson @(Get-ChildItem -LiteralPath "$dir\o6" -Filter '*.run.json')[0].FullName; Assert-Equal 2 @($m.inputs).Count; Assert-Equal ([long]0) $m.counts.matched; Assert-Equal 2 @($m.conditions.excludes).Count; Assert-Equal 1 @(Get-ChildItem -LiteralPath "$dir\o6" -Filter '*.csv').Count '0 件でも見出しだけの CSV を出力すること'
    }
    It 'Excel を出力できない場合は 4 とし、CSV と実行記録は残す' { $r = $result.toolong; Assert-Equal 4 $r.Code "$($r.Out) $($r.Err)"; Assert-Match 'Excel' $r.Err; Assert-Equal 1 @(Get-ChildItem -LiteralPath $deep -Filter '*.run.json').Count; Assert-Equal 1 @(Get-ChildItem -LiteralPath $deep -Filter '*.csv').Count }
    It 'Start.bat も日本語・空白・括弧を含む場所から起動でき、起動に失敗した場合は対処方法を表示する' { Assert-Equal 0 $result.version.Code $result.version.Err; Assert-Match ([IO.File]::ReadAllText((Join-Path $root 'VERSION')).Trim()) $result.version.Out; Assert-Equal 1 $result.badguiarg.Code; Assert-Match '実行ポリシー' $result.badguiarg.Out }
    It 'Start.bat にドロップした複数のファイルを受け取れる' {
        # 画面を開かずに確認するため、Main.ps1 の代わりに受け取った値を書き出すスクリプトを置く。
        $d = Join-Path $dir 'ドロップ 確認'; [void](New-Item -ItemType Directory -Path $d); Copy-Item -LiteralPath (Join-Path $root 'Start.bat') -Destination $d; $o = Join-Path $d 'got.txt'
        [IO.File]::WriteAllText((Join-Path $d 'Main.ps1'), "param([string]`$Mode) [IO.File]::WriteAllText('$o', `$Mode + '|' + `$env:CWL_DROP)", (New-Object Text.UTF8Encoding $true)); $a = 'C:\ログ 1\a b.csv'; $b = 'C:\logs\c.csv'
        $psi = New-Object Diagnostics.ProcessStartInfo $env:ComSpec, ('/d /s /c ""{0}" "{1}" {2}"' -f (Join-Path $d 'Start.bat'), $a, $b); $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true; $psi.EnvironmentVariables['CWL_NOPAUSE'] = '1'; $p = [Diagnostics.Process]::Start($psi); $p.WaitForExit(); Assert-Equal 0 $p.ExitCode; Assert-Equal ('GUI|"{0}" {1}' -f $a, $b) ([IO.File]::ReadAllText($o))
        $r = [regex]::Match([IO.File]::ReadAllText((Join-Path $root 'Main.ps1')), "CWL_DROP, '([^']+)'").Groups[1].Value; Assert-Equal @($a, $b) @([regex]::Matches(('"{0}" {1}' -f $a, $b), $r) | ForEach-Object { $_.Groups[1].Value + $_.Groups[2].Value })
    }
    It '必要なフォルダーを自動で作り、実行ログを残す' { foreach ($x in 'input', 'output', 'logs') { Assert-True (Test-Path -LiteralPath (Join-Path $tool $x)) $x }; Assert-True (@(Get-ChildItem -LiteralPath (Join-Path $tool 'logs') -Filter 'run_*.log').Count -ge 6) }
    It '実行ログにログ本文を書かない' { $t = (Get-ChildItem -LiteralPath (Join-Path $tool 'logs') -Filter 'run_*.log' | ForEach-Object { [IO.File]::ReadAllText($_.FullName) }) -join "`n"; Assert-True ($t -notmatch 'java\.net\.|\[com\.example') }
}
Complete-Tests
