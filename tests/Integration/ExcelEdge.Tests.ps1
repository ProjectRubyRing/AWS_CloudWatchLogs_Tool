# 集計結果だけ、日時なし、該当 0 件など、値を算出できないデータでも、全シートを最後まで出力できることを確認する。
Set-StrictMode -Version 2.0
Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestHelpers.psm1'); Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestFramework.psm1'); Import-Module (Join-Path $PSScriptRoot 'ExcelHelpers.psm1')
if (-not (Test-ExcelInstalled)) { Describe 'Excel 出力 (特殊なデータ)' { It '算出できない値があるデータの出力' { Skip-Test 'Excel がインストールされていません' } }; Complete-Tests }
$dir = New-TestDirectory; $n = "`n"; $root = Join-Path $dir 'tool'; Copy-TestTool $root -Samples
[void](Write-TestFile (Join-Path $dir 'notime.csv') "message,code${n}ERROR first failure,A1${n}INFO second,B2${n}ERROR third failure,C3")
$runs = [ordered]@{ agg = "-InputPath ""$root\samples\AggregatedLogs"""; notime = "-InputPath ""$dir\notime.csv"""; zero = "-InputPath ""$root\samples\JavaLogs"" -SearchPattern zzzz -StartTime 2030-01-01" }
$exe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'; $procs = @{}
foreach ($k in $runs.Keys) { $psi = New-Object Diagnostics.ProcessStartInfo $exe, ('-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -File "{0}" -Mode CLI {1} -OutputPath "{2}" -FileName {3}' -f (Join-Path $root 'Main.ps1'), $runs[$k], $dir, $k); $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.StandardOutputEncoding = (Get-CliEncoding); $psi.StandardErrorEncoding = (Get-CliEncoding); $p = [Diagnostics.Process]::Start($psi); $procs[$k] = @{ P = $p; Out = $p.StandardOutput.ReadToEndAsync(); Err = $p.StandardError.ReadToEndAsync() } }
foreach ($k in $runs.Keys) { $procs[$k].P.WaitForExit() }

Describe 'Excel 出力 (特殊なデータ)' {
    foreach ($k in $runs.Keys) { It "${k}: 正常に終了し、Excel を強制終了せずに閉じる" { Assert-Equal 0 $procs[$k].P.ExitCode "$($procs[$k].Err.Result) $($procs[$k].Out.Result)"; Assert-True ($procs[$k].Out.Result -notmatch '強制終了') $procs[$k].Out.Result }.GetNewClosure() }
    It '集計結果だけの場合は、ログの分析を「算出不可」とし、CSV の値をそのまま掲載する' {
        $b = Read-WorkbookValues (Join-Path $dir 'agg.xlsx'); Assert-Equal ([double]0) (Find-CellBelow $b.Sheets['01_サマリー'] '総ログ件数'); Assert-Equal '算出不可' (Find-CellBelow $b.Sheets['01_サマリー'] 'エラー率')
        $src = @(Import-Csv -LiteralPath (Join-Path $root 'samples\AggregatedLogs\errors-by-5m.csv')); $t = @(Get-TableRows $b.Sheets['18_集計結果_1'] @('bin(5m)', 'errorCount', 'pct(duration, 95)')); Assert-Equal $src.Count $t.Count; for ($i = 0; $i -lt $src.Count; $i++) { foreach ($c in 'requestCount', 'errorCount', 'avg(duration)', 'pct(duration, 95)') { Assert-Close ([double]$src[$i].$c) $t[$i][$c] 1e-9 } }
        $m = @(Get-TableRows $b.Sheets['18_集計結果_1'] @('列名', '全体の値', '全体の値の種類')); Assert-Close (($src | ForEach-Object { [double]$_.errorCount } | Measure-Object -Sum).Sum) @($m | Where-Object { $_['列名'] -eq 'errorCount' })[0]['全体の値']; foreach ($c in 'avg(duration)', 'pct(duration, 95)') { $r = @($m | Where-Object { $_['列名'] -eq $c })[0]; Assert-Equal $null $r['全体の値'] $c; Assert-Equal '算出不可' $r['全体の値の種類'] $c }
    }
    It '集計結果のグラフが印刷範囲に収まる' { $p = Read-XlsxPackage (Join-Path $dir 'agg.xlsx'); $k = 0; foreach ($s in $p.Sheets.Values) { $r = ConvertFrom-CellRef ($p.Names["_xlnm.Print_Area|$k"] -replace '^.*!'); foreach ($g in $s.Anchors) { Assert-True ($g.ToCol -le $r.Col2) $s.Name }; $k++ } }
    It '日時がない場合も件数とエラーを集計し、時系列は算出できないことを示す' { $b = Read-WorkbookValues (Join-Path $dir 'notime.xlsx'); Assert-Equal ([double]2) (Find-CellBelow $b.Sheets['01_サマリー'] 'ERROR 件数'); Assert-Match '日時を持つログ' ((@($b.Sheets['06_時系列分析'].Values) | Where-Object { $_ }) -join ' ') }
    It '該当 0 件の場合は、その旨を記載する' { $b = Read-WorkbookValues (Join-Path $dir 'zero.xlsx'); Assert-Match '一致するログはありません' ((@($b.Sheets['03_検索結果'].Values) | Where-Object { $_ }) -join ' '); Assert-Equal ([double]56) (Find-CellBelow $b.Sheets['01_サマリー'] '総ログ件数') }
}
Complete-Tests
