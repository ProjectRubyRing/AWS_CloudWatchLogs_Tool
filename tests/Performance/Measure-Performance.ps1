<#
.SYNOPSIS
  件数ごとに処理時間・最大メモリ・出力サイズを測定する。
.DESCRIPTION
  ログ生成ツールで CSV を作り、CLI を別プロセスで実行して測定する。結果は画面と JSON に出力する。
  件数が生成時の既知の値と一致しない場合は、測定を中止する。
  測定値は実行した環境だけのものであり、他の環境での性能を保証しない。
.PARAMETER Records
  測定する件数の一覧。
.PARAMETER ExcelUpTo
  この件数以下の場合だけ、Excel 出力も測定する。
.PARAMETER WorkDirectory
  測定データの保存先。実行ごとにこの下に専用のフォルダーを作成する。
.PARAMETER KeepData
  測定後も生成した CSV と出力ファイルを残す。
.EXAMPLE
  powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File tests\Performance\Measure-Performance.ps1 -Records 10000,100000
#>
param([string[]]$Records = @('10000', '100000'), [int]$ExcelUpTo = 0, [string]$WorkDirectory, [string]$ResultPath, [switch]$KeepData)
Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
if ($env:CWL_TEST_UTF8) { [Console]::OutputEncoding = [Text.Encoding]::UTF8 }
$root = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
Import-Module (Join-Path $root 'src\ConfigManager.psm1')
Add-Type -Path (Join-Path (Split-Path -Parent $PSScriptRoot) 'Tools\LogGenerator.cs')
$counts = @($Records | ForEach-Object { $_ -split ',' } | Where-Object { $_ } | ForEach-Object { [int]$_ })
if (-not $counts.Count -or @($counts | Where-Object { $_ -le 0 }).Count) { throw 'Records には 1 以上の件数を指定してください。' }
# 既存の perf_*.csv や out_* を上書き・削除しないよう、毎回空のフォルダーで測定する。
if (-not $WorkDirectory) { $WorkDirectory = [IO.Path]::GetTempPath() }
$parent = (New-Item -ItemType Directory -Path $WorkDirectory -Force).FullName
$WorkDirectory = (New-Item -ItemType Directory -Path (Join-Path $parent ('cwlperf_' + [Guid]::NewGuid().ToString('N')))).FullName
if ($KeepData) { [Console]::Out.WriteLine("測定データの保存先: $WorkDirectory") }
$exe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'

function New-PerfData {
    <# メモリを使いすぎないように 10 万件ずつ生成して連結する。時刻は全体で 24 時間分とする。 #>
    param([string]$Path, [int]$Count)
    $w = New-Object IO.FileStream $Path, 'Create'; $start = New-Object DateTime 2026, 12, 25, 15, 0, 0; $errors = 0; $warn = 0
    try {
        $part = 0; $slice = 86400.0 * [Math]::Min([int]100000, $Count) / $Count
        for ($at = 0; $at -lt $Count; $at += 100000) {
            $n = [Math]::Min([int]100000, $Count - $at); $tmp = "$Path.part"
            $g = [CwlTest.LogGenerator]::Write($tmp, $n, $start.AddSeconds($part * $slice), $slice * $n / [Math]::Min([int]100000, $Count), 100 + $part, ($part % 3 -eq 1 -or $Count -le 100000), 'insights', $false, 1.0); $errors += $g.Error; $warn += $g.Warn
            $r = [IO.File]::OpenRead($tmp)
            # 2 つ目以降は見出し行を除く。生成したファイルは末尾に改行がないため、間に改行を補う。
            try {
                if ($part -gt 0) {
                    do { $b = $r.ReadByte() } while ($b -ge 0 -and $b -ne 10)
                    if ($b -lt 0) { throw "測定用 CSV の見出し行の末尾が見つかりません: $tmp" }
                    $w.WriteByte(10)
                }
                $r.CopyTo($w, 1MB)
            } finally { $r.Dispose() }
            [IO.File]::Delete($tmp); $part++
        }
    }
    finally { $w.Dispose() }
    return @{ Error = $errors; Warn = $warn }
}

function Measure-Cli {
    param([string]$Csv, [string]$Out, [string[]]$Extra)
    $arg = '-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -File "{0}" -Mode CLI -InputPath "{1}" -OutputPath "{2}" -Quiet {3}' -f (Join-Path $root 'Main.ps1'), $Csv, $Out, ($Extra -join ' ')
    $psi = New-Object Diagnostics.ProcessStartInfo $exe, $arg; $psi.UseShellExecute = $false; $psi.RedirectStandardError = $true; $psi.CreateNoWindow = $true
    $sw = [Diagnostics.Stopwatch]::StartNew(); $p = [Diagnostics.Process]::Start($psi); $err = $p.StandardError.ReadToEndAsync(); $peak = 0L
    while (-not $p.WaitForExit(200)) { try { $p.Refresh(); $peak = [Math]::Max($peak, $p.PeakWorkingSet64) } catch { Write-Verbose $_.Exception.Message } }
    $seconds = $sw.Elapsed.TotalSeconds
    $m = @(Get-ChildItem -LiteralPath $Out -Filter '*.run.json' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime)
    if ($p.ExitCode -ne 0 -or $m.Count -eq 0) { throw "CLI が終了コード $($p.ExitCode) で失敗しました: $($err.Result)" }
    $files = @(Get-ChildItem -LiteralPath $Out -File | Where-Object { $_.Extension -eq '.xlsx' })
    return @{ Seconds = $seconds; PeakMB = $peak / 1MB; Manifest = (Read-CwlJson $m[$m.Count - 1].FullName); Xlsx = $files }
}

try {
    $cs = Get-CimInstance Win32_ComputerSystem; $cpu = @(Get-CimInstance Win32_Processor)[0]; $os = Get-CimInstance Win32_OperatingSystem
    $envText = "$($cpu.Name.Trim()) ($($cs.NumberOfLogicalProcessors) スレッド) / メモリ $([Math]::Round($cs.TotalPhysicalMemory / 1GB)) GB (開始時の空き $([Math]::Round($os.FreePhysicalMemory / 1MB, 1)) GB) / $($os.Caption) $($os.Version) / PowerShell 5.1"
}
catch [Microsoft.Management.Infrastructure.CimException], [System.Management.Automation.CommandNotFoundException] {
    Write-Warning "機種とメモリの情報を取得できないため、取得できた環境情報だけを記録します。$($_.Exception.Message)"
    $envText = "$([Environment]::ProcessorCount) スレッド / $([Environment]::OSVersion.VersionString) / PowerShell 5.1"
}
[Console]::Out.WriteLine("環境: $envText")
# 正規表現による検索と除外を行う、実際の利用に近い条件で測定する。
$condition = @('-SearchPattern', '"ERROR|Exception|Timeout"', '-Regex', '-ExcludePattern', '"HealthCheck"')
$result = New-Object 'System.Collections.Generic.List[object]'
foreach ($count in $counts) {
    $csv = Join-Path $WorkDirectory "perf_$count.csv"
    $sw = [Diagnostics.Stopwatch]::StartNew(); $known = New-PerfData $csv $count; $gen = $sw.Elapsed.TotalSeconds
    $size = (Get-Item -LiteralPath $csv).Length
    # 画面でファイルを追加したときの形式判定
    $cfg = Get-CwlConfig; $sw.Restart(); $lo = New-Object Cwl.LoadOptions; $lo.Rules = New-Object Cwl.RuleSet; $spec = New-Object Cwl.InputFileSpec; $spec.Path = $csv; [void][Cwl.Loader]::Inspect($spec, $lo); $inspect = $sw.Elapsed.TotalSeconds
    $a = Measure-Cli $csv (Join-Path $WorkDirectory "out_$count") ($condition + '-NoExcel')
    $m = $a.Manifest
    # ヘルスチェックのログは INFO のため、除外しても ERROR の件数は変わらない。
    if ($m.counts.total -ne $count -or $m.counts.error -ne $known.Error) { throw "件数が一致しません: 総件数 $($m.counts.total) / $count、ERROR $($m.counts.error) / $($known.Error)" }
    $row = [ordered]@{ records = $count; csvMB = [Math]::Round($size / 1MB, 1); inspectSeconds = [Math]::Round($inspect, 2); loadSeconds = $m.run.loadSeconds; filterSeconds = $m.run.filterSeconds; analyzeSeconds = $m.run.analyzeSeconds; totalSeconds = [Math]::Round($a.Seconds, 1); peakMB = [Math]::Round($a.PeakMB); excelTotalSeconds = $null; excelPeakMB = $null; xlsxMB = $null; xlsxFiles = $null; generateSeconds = [Math]::Round($gen, 1) }
    [Console]::Out.WriteLine(('{0,9:#,##0} 件 / CSV {1,7:#,##0.0} MB: 形式判定 {2:0.00} 秒 / 読み込み {3:0.0} / 検索 {4:0.0} / 分析 {5:0.0} / 起動から終了まで {6:0.0} 秒 / 最大メモリ {7:#,##0} MB' -f $count, ($size / 1MB), $inspect, $m.run.loadSeconds, $m.run.filterSeconds, $m.run.analyzeSeconds, $a.Seconds, $a.PeakMB))
    if ($count -le $ExcelUpTo) {
        $e = Measure-Cli $csv (Join-Path $WorkDirectory "xl_$count") $condition
        $row.excelTotalSeconds = [Math]::Round($e.Seconds, 1); $row.excelPeakMB = [Math]::Round($e.PeakMB); $row.xlsxMB = [Math]::Round(($e.Xlsx | Measure-Object Length -Sum).Sum / 1MB, 1); $row.xlsxFiles = $e.Xlsx.Count
        [Console]::Out.WriteLine(('{0,9} Excel 出力を含む合計 {1:0.0} 秒 / 最大メモリ {2:#,##0} MB (Excel のプロセスを除く) / {3} ファイル {4:0.0} MB' -f '', $e.Seconds, $e.PeakMB, $e.Xlsx.Count, $row.xlsxMB))
    }
    $result.Add($row)
    if (-not $KeepData) { [IO.File]::Delete($csv); foreach ($d in "out_$count", "xl_$count") { $dp = Join-Path $WorkDirectory $d; if (Test-Path -LiteralPath $dp) { [IO.Directory]::Delete($dp, $true) } } }
}
if (-not $KeepData -and @(Get-ChildItem -LiteralPath $WorkDirectory).Count -eq 0) { [IO.Directory]::Delete($WorkDirectory) }
if ($ResultPath) { [IO.File]::WriteAllText($ResultPath, (ConvertTo-Json ([ordered]@{ measuredAt = (Get-Date -Format 'yyyy-MM-ddTHH:mm:sszzz'); environment = $envText; results = $result.ToArray() }) -Depth 5), (New-Object Text.UTF8Encoding $false)) }
exit 0
