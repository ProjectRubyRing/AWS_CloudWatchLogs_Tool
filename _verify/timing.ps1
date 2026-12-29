param([string]$Result, [int]$N = 9)
. "$PSScriptRoot\common.ps1"
$in = 'C:\v\in'; $out = New-Object 'System.Collections.Generic.List[string]'
function Med($a) { $s = @($a | Sort-Object); return [int]$s[[int][Math]::Floor($s.Count / 2)] }
$jobs = [ordered]@{ '-Version' = '-Version'; 'CLI (200件)' = "-InputPath $in\ids.csv -NoExcel -Quiet"; 'CLI + CSV (200件)' = "-InputPath $in\ids.csv -NoExcel -Csv -Quiet"; 'CLI (30万件)' = "-InputPath $in\large.csv -NoExcel -Csv -Quiet -SearchPattern ERROR" }
foreach ($j in $jobs.Keys) {
    $m = @{ old = @(); new = @() }; $cnt = if ($j -like '*30万*') { 3 } else { $N }
    for ($i = 0; $i -lt $cnt; $i++) { foreach ($v in $(if ($i % 2) { 'new', 'old' } else { 'old', 'new' })) { $t = "C:\s\tmp\$v-first"; $r = Invoke-Tool -Arguments "-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -File C:\t\$v\tool\Main.ps1 -Mode CLI $($jobs[$j]) -OutputPath C:\s\time\$v" -Cwd 'C:\' -Env @{ TEMP = $t; TMP = $t }; if ($r.Code -notin 0, 3) { "code $($r.Code) $($r.Err)" }; $m[$v] += $r.Ms } }
    $out.Add("$j : old $(Med $m.old) ms, new $(Med $m.new) ms")
}
$m = @{ old = @(); new = @() }
for ($i = 0; $i -lt 3; $i++) { foreach ($v in 'old', 'new') { $t = "C:\s\tmp\time-$v-$i"; [void](New-Item -ItemType Directory $t -Force); $m[$v] += (Invoke-Tool -Arguments "-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -File C:\t\$v\tool\Main.ps1 -Mode CLI -Version" -Cwd 'C:\' -Env @{ TEMP = $t; TMP = $t }).Ms } }
$out.Add("初回起動 (コンパイルあり) : old $(Med $m.old) ms, new $(Med $m.new) ms")
# モジュールの読み込みだけの時間 (画面で使う分)
$m = @{ old = @(); new = @() }
for ($i = 0; $i -lt $N; $i++) { foreach ($v in 'old', 'new') { $t = "C:\s\tmp\$v-first"; $first = if ($v -eq 'old') { 'ConfigManager' } else { 'CwlAnalysis' }; $r = Invoke-Tool -Arguments "-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -Command ""`$s=[Diagnostics.Stopwatch]::StartNew(); Import-Module C:\t\$v\tool\src\$first.psm1; Import-Module C:\t\$v\tool\src\Gui.psm1; [Console]::Out.Write(`$s.ElapsedMilliseconds)""" -Cwd 'C:\' -Env @{ TEMP = $t; TMP = $t }; $m[$v] += [int]$r.Out } }
$out.Add("画面のモジュールの読み込み : old $(Med $m.old) ms, new $(Med $m.new) ms")
Save-Text "$Result\timing.txt" ($out -join "`n"); $out
