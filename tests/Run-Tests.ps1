<#
.SYNOPSIS
  テストを実行する。テストファイルごとに別のプロセスで並列に実行し、結果を集計する。
.PARAMETER Suite
  Unit / Integration / Excel / Gui / All。既定は All。
.PARAMETER Parallel
  同時に実行するプロセスの数 (1 以上)。
.PARAMETER MaxExcel
  そのうち、Excel を使うテストを同時に実行する数 (1 以上)。
.PARAMETER FailOnSkip
  未実施のテストがある場合も失敗として扱う。
.NOTES
  Excel がない環境では、Excel のテストは「未実施」と表示する (成功には数えない)。
  終了コード: 0=失敗なし、1=失敗あり、2=未実施あり (-FailOnSkip 指定時)
#>
param([ValidateSet('Unit', 'Integration', 'Excel', 'Gui', 'All')][string[]]$Suite = @('All'), [ValidateRange(1, 2147483647)][int]$Parallel = 4, [ValidateRange(1, 2147483647)][int]$MaxExcel = 2, [string]$ResultPath, [switch]$FailOnSkip, [string]$Filter = '*')
Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = if ([Text.Encoding]::Default.CodePage -eq 932 -and -not $env:GITHUB_ACTIONS) { [Text.Encoding]::Default } else { New-Object Text.UTF8Encoding $false } } catch { Write-Verbose $_.Exception.Message }
$sw = [Diagnostics.Stopwatch]::StartNew()
$exe = (Get-Process -Id $PID).Path
$all = @(Get-ChildItem -LiteralPath $PSScriptRoot -Filter '*.Tests.ps1' -Recurse -File | Sort-Object FullName | Where-Object { $_.Name -like $Filter })
$kind = { param($f) if ($f.Name -like 'Excel*') { 'Excel' } elseif ($f.Name -like 'Gui*') { 'Gui' } else { $f.Directory.Name } }
$files = @($all | Where-Object { $Suite -contains 'All' -or $Suite -contains (& $kind $_) })
if ($files.Count -eq 0) { [Console]::Error.WriteLine('対象のテストがありません。'); exit 1 }
# 時間のかかる Excel と GUI を先に開始し、全体の待ち時間を短くする。
$queue = New-Object 'System.Collections.Generic.Queue[object]'
foreach ($f in ($files | Sort-Object @{ Expression = { switch (& $kind $_) { 'Excel' { 0 } 'Gui' { 1 } default { 2 } } } }, FullName)) { $queue.Enqueue($f) }
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('cwltest_' + [Guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $tmp)
$running = New-Object 'System.Collections.Generic.List[object]'; $results = New-Object 'System.Collections.Generic.List[object]'; $broken = 0
[Console]::Out.WriteLine("PowerShell $($PSVersionTable.PSVersion) でテストを開始 ($($files.Count) ファイル、同時実行 $Parallel)")
while ($queue.Count -gt 0 -or $running.Count -gt 0) {
    # Excel を使うテストは同時に $MaxExcel 個まで。メモリの使用量と、COM の応答の遅れを抑える。
    while ($queue.Count -gt 0 -and $running.Count -lt $Parallel) {
        if ((& $kind $queue.Peek()) -eq 'Excel' -and @($running | Where-Object { $_.Name -like 'Excel*' }).Count -ge $MaxExcel) {
            $other = @($queue | Where-Object { (& $kind $_) -ne 'Excel' }); if ($other.Count -eq 0) { break }
            $rest = @($queue | Where-Object { $_.FullName -ne $other[0].FullName }); $queue.Clear(); $queue.Enqueue($other[0]); foreach ($x in $rest) { $queue.Enqueue($x) }
        }
        $f = $queue.Dequeue(); $id = $f.BaseName
        $out = Join-Path $tmp "$id.txt"; $json = Join-Path $tmp "$id.json"
        $psi = New-Object Diagnostics.ProcessStartInfo $exe, ('-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -File "{0}"' -f $f.FullName)
        if ($PSVersionTable.PSEdition -eq 'Core') { $psi.Arguments = '-NoProfile -NonInteractive -File "{0}"' -f $f.FullName }
        $psi.UseShellExecute = $false; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.CreateNoWindow = $true
        $psi.StandardOutputEncoding = [Text.Encoding]::UTF8; $psi.StandardErrorEncoding = [Text.Encoding]::UTF8
        $psi.EnvironmentVariables['CWL_TEST_RESULT'] = $json; $psi.EnvironmentVariables['CWL_TEST_UTF8'] = '1'; $psi.EnvironmentVariables['CWL_NOPAUSE'] = '1'
        $p = [Diagnostics.Process]::Start($psi)
        $running.Add([pscustomobject]@{ Process = $p; Name = $id; Json = $json; Out = $p.StandardOutput.ReadToEndAsync(); Err = $p.StandardError.ReadToEndAsync(); Watch = [Diagnostics.Stopwatch]::StartNew() })
    }
    foreach ($r in @($running | Where-Object { $_.Process.HasExited })) {
        [void]$running.Remove($r)
        [Console]::Out.WriteLine(('{0}  ({1:0.0} 秒)' -f $r.Name, $r.Watch.Elapsed.TotalSeconds)); [Console]::Out.Write($r.Out.Result)
        if (Test-Path -LiteralPath $r.Json) { foreach ($x in @([IO.File]::ReadAllText($r.Json, [Text.Encoding]::UTF8) | ConvertFrom-Json)) { foreach ($y in @($x)) { $results.Add(($y | Add-Member -NotePropertyName File -NotePropertyValue $r.Name -PassThru)) } } }
        else { $broken++; [Console]::Out.WriteLine("  [失敗] テストを最後まで実行できませんでした。`r`n$($r.Err.Result)"); $results.Add([pscustomobject]@{ File = $r.Name; Group = '(実行)'; Name = 'テストファイルの実行'; Status = 'Failed'; Detail = $r.Err.Result; Milliseconds = 0 }) }
    }
    Start-Sleep -Milliseconds 60
}
try { [IO.Directory]::Delete($tmp, $true) } catch { Write-Verbose $_.Exception.Message }
$n = @{}; foreach ($s in 'Passed', 'Failed', 'Skipped') { $n[$s] = @($results | Where-Object { $_.Status -eq $s }).Count }
[Console]::Out.WriteLine('')
foreach ($r in ($results | Where-Object { $_.Status -ne 'Passed' })) { [Console]::Out.WriteLine("[$(if ($r.Status -eq 'Failed') { '失敗' } else { '未実施' })] $($r.File): $($r.Group) / $($r.Name)") }
[Console]::Out.WriteLine(('結果: 成功 {0} / 失敗 {1} / 未実施 {2}  (合計 {3} 件、{4:0.0} 秒)' -f $n.Passed, $n.Failed, $n.Skipped, $results.Count, $sw.Elapsed.TotalSeconds))
if ($n.Skipped -gt 0) { [Console]::Out.WriteLine('※ 未実施のテストは成功に含めていません。') }
if ($ResultPath) { [IO.File]::WriteAllText($ResultPath, (ConvertTo-Json @{ powershell = "$($PSVersionTable.PSVersion)"; passed = $n.Passed; failed = $n.Failed; skipped = $n.Skipped; seconds = [Math]::Round($sw.Elapsed.TotalSeconds, 1); results = $results.ToArray() } -Depth 5), (New-Object Text.UTF8Encoding $false)) }
if ($n.Failed -gt 0) { exit 1 }
if ($FailOnSkip -and $n.Skipped -gt 0) { exit 2 }
exit 0
