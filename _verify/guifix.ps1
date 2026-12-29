# GUI の修正の前後で、配置以外 (文言・データ・操作の結果) が変わっていないか。
param([string]$Result)
. "$PSScriptRoot\common.ps1"
function Slim([string]$p) { return @([IO.File]::ReadAllLines($p) | ForEach-Object { $_ -replace '^\S*/(\w+)(\[\d+\])? ', '$1 ' -replace ' b=\{[^}]*\}', '' -replace ' tab=\d+', '' -replace ' bg=-?\d+', '' }) }
foreach ($k in 'txt', 'log.txt', 'fake.txt', 'files.txt') {
    $a = Slim "$Result\gui\new.$k"; $b = Slim "$Result\gui\fix.$k"; $d = @(Compare-Object $a $b -SyncWindow 60 -CaseSensitive)
    "$k : new=$($a.Count) fix=$($b.Count) lines, different=$($d.Count)"
    $d | Group-Object { $_.SideIndicator + ' ' + ($_.InputObject -replace '\d+', '#') } | Sort-Object Count -Descending | Select-Object -First 25 | ForEach-Object { "   $($_.Count) x $($_.Name.Substring(0, [Math]::Min(330, $_.Name.Length)))" }
}
