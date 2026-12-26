# 上書きの防止、使用中のファイル、保存の失敗、キャンセル。
Set-StrictMode -Version 2.0
Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestHelpers.psm1'); Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestFramework.psm1'); Import-Module (Join-Path $PSScriptRoot 'ExcelHelpers.psm1')
if (-not (Test-ExcelInstalled)) { Describe 'Excel 出力 (保存の失敗)' { It '保存の失敗・キャンセル' { Skip-Test 'Excel がインストールされていません' } }; Complete-Tests }
Import-Module (Join-Path (Get-RepoRoot) 'src\ExcelExporter.psm1')
$dir = New-TestDirectory; $n = "`n"
$csv = Write-TestFile (Join-Path $dir 'many.csv') ("@timestamp,@message${n}" + ((0..49 | ForEach-Object { '2026-12-26 01:{0:00}:{1:00}.000,INFO message {2}' -f [Math]::Floor($_ / 60), ($_ % 60), $_ }) -join $n))
$omit = @{}; foreach ($k in 'cover', 'summary', 'conditions', 'matched', 'excluded', 'timeseries', 'levels', 'errors', 'streams', 'tasks', 'performance', 'correlation', 'anomaly', 'files', 'issues', 'guide') { $omit[$k] = 'omit' }
$pids = New-Object 'System.Collections.Generic.List[int]'
function Export-Limited { param([hashtable]$Excel, [string]$To = 'out') $x = @{ sheets = $omit }; foreach ($k in $Excel.Keys) { $x[$k] = $Excel[$k] }; $s = Invoke-TestAnalysis $csv @{ excel = $x }; try { $r = Export-CwlExcel $s (Join-Path $dir $To); $pids.Add($r.ExcelProcessId); return $r } finally { Close-CwlSession $s } }

[void](Export-Limited @{ fileName = 'sheets' })

Describe 'Excel 出力 (保存の失敗)' {
    It '同じ名前のファイルを上書きせず、番号を付ける' { $p = Join-Path $dir 'out\sheets.xlsx'; $h = (Get-FileHash -LiteralPath $p).Hash; $r = Export-Limited @{ fileName = 'sheets' }; Assert-True ($r.Files[0] -ne $p) $r.Files[0]; Assert-Equal $h (Get-FileHash -LiteralPath $p).Hash }
    It '上書きを許可したファイルが使用中の場合は、内容を失わず別名で保存するか、理由を示して失敗する' {
        $p = Join-Path $dir 'out\sheets.xlsx'; $lock = [IO.File]::Open($p, 'Open', 'Read', 'Read')
        try { $msg = ''; $files = @(); try { $r = Export-Limited @{ fileName = 'sheets'; overwrite = $true }; $files = $r.Files; $msg = $r.Notices -join ' ' } catch { $msg = $_.Exception.Message }; Assert-True ($msg -match '使用中|開かれ|保存') "説明: $msg"; if ($files.Count) { Assert-True (Test-Path -LiteralPath $files[0]) } } finally { $lock.Dispose() }
    }
    It '保存できない出力先では、理由を示して失敗する' { $f = Write-TestFile (Join-Path $dir 'file.txt') 'x'; Assert-Throws { Export-Limited @{} 'file.txt' } }
    It 'キャンセルすると処理を中断し、途中のファイルを残さない' { $s = Invoke-TestAnalysis $csv @{ excel = @{ sheets = $omit; fileName = 'cancel' } }; try { $s.Progress.Cancel(); Assert-Throws { Export-CwlExcel $s (Join-Path $dir 'out') }; Assert-Equal 0 @(Get-ChildItem -LiteralPath (Join-Path $dir 'out') -Filter 'cancel*').Count } finally { Close-CwlSession $s } }
    It '失敗やキャンセルの後も、Excel のプロセスを残さない' { Assert-True ($pids.Count -ge 2); foreach ($p in $pids) { Assert-True (Wait-ExcelExit $p 1) "PID $p" }; $mine = @(Get-CimInstance Win32_Process -Filter "Name='EXCEL.EXE'" | Where-Object { $_.ParentProcessId -eq $PID }); Assert-Equal 0 $mine.Count }
}
Complete-Tests
