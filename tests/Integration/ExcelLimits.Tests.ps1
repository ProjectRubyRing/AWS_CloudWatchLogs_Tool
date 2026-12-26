# 行数の上限によるシート・ブックの分割。
Set-StrictMode -Version 2.0
Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestHelpers.psm1'); Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestFramework.psm1'); Import-Module (Join-Path $PSScriptRoot 'ExcelHelpers.psm1')
if (-not (Test-ExcelInstalled)) { Describe 'Excel 出力 (行数の上限)' { It '上限を超える行の分割' { Skip-Test 'Excel がインストールされていません' } }; Complete-Tests }
Import-Module (Join-Path (Get-RepoRoot) 'src\ExcelExporter.psm1')
$dir = New-TestDirectory; $n = "`n"
$csv = Write-TestFile (Join-Path $dir 'many.csv') ("@timestamp,@message${n}" + ((0..449 | ForEach-Object { '2026-12-26 01:{0:00}:{1:00}.000,INFO message {2}' -f [Math]::Floor($_ / 60), ($_ % 60), $_ }) -join $n))
$omit = @{}; foreach ($k in 'cover', 'summary', 'conditions', 'matched', 'excluded', 'timeseries', 'levels', 'errors', 'streams', 'tasks', 'performance', 'correlation', 'anomaly', 'files', 'issues', 'guide') { $omit[$k] = 'omit' }
$pids = New-Object 'System.Collections.Generic.List[int]'
function Export-Limited { param([hashtable]$Excel, [string]$To = 'out') $x = @{ sheets = $omit }; foreach ($k in $Excel.Keys) { $x[$k] = $Excel[$k] }; $s = Invoke-TestAnalysis $csv @{ excel = $x }; try { $r = Export-CwlExcel $s (Join-Path $dir $To); $pids.Add($r.ExcelProcessId); return $r } finally { Close-CwlSession $s } }

Describe 'Excel 出力 (行数の上限)' {
    It '1 シートの上限を超える行を、連番のシートに分けて全件出力する' {
        $r = Export-Limited @{ maxRowsPerSheet = 200; fileName = 'sheets' }; Assert-Equal 1 $r.Files.Count; $b = Read-WorkbookValues $r.Files[0]; $names = @($b.Sheets.Keys | Where-Object { $_ -like '04_全ログ*' }); Assert-Equal 3 $names.Count
        $no = @(foreach ($k in $names) { Get-TableRows $b.Sheets[$k] @('No.', 'メッセージ') | ForEach-Object { [int]$_['No.'] } }); Assert-Equal @(1..450) $no
    }
    It '1 冊の上限を超える行を、続きのブックに分けて全件出力する' {
        $r = Export-Limited @{ maxRowsPerSheet = 200; maxRowsPerWorkbook = 200; fileName = 'books' }; Assert-Equal 3 $r.Files.Count; $m = @(foreach ($p in $r.Files) { $b = Read-WorkbookValues $p; foreach ($k in $b.Sheets.Keys) { if ($k -like '04_全ログ*') { Get-TableRows $b.Sheets[$k] @('No.', 'メッセージ') | ForEach-Object { "$($_['No.'])=$($_['メッセージ'])" } } } })
        Assert-Equal 450 $m.Count; Assert-Equal '1=INFO message 0' $m[0]; Assert-Equal '450=INFO message 449' $m[449]; Assert-True (($r.Notices -join ' ') -match '続き') '分割したことを知らせる'
    }
    It '超過分を CSV に出力する設定でも、全件がそろう' { $r = Export-Limited @{ maxRowsPerWorkbook = 200; overflow = 'csv'; fileName = 'csv' }; $c = @($r.Files | Where-Object { $_ -like '*.csv' }); Assert-Equal 1 $c.Count; Assert-Equal 450 @(Import-Csv -LiteralPath $c[0] -Encoding UTF8).Count }
    It 'Excel のプロセスを残さない' { Assert-True ($pids.Count -ge 3); foreach ($p in $pids) { Assert-True (Wait-ExcelExit $p 1) "PID $p" }; $mine = @(Get-CimInstance Win32_Process -Filter "Name='EXCEL.EXE'" | Where-Object { $_.ParentProcessId -eq $PID }); Assert-Equal 0 $mine.Count }
}
Complete-Tests
