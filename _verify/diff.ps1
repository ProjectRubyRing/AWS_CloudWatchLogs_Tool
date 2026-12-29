# 旧版 (2 回分) と新版の結果を、ファイルごと・行ごとに比べる。
param([string]$Result, [string]$Prefix = '')
. "$PSScriptRoot\common.ps1"
function Files([string]$v) { $r = if ($Prefix) { "$Result\$Prefix" } else { "$Result\$v" }; $d = @{}; if ($Prefix) { foreach ($f in Get-ChildItem $r -File | Where-Object { $_.Name -like "$v.*" -or $_.Name -like "$v-*" }) { $d[$f.Name.Substring($v.Length)] = $f.FullName } } else { foreach ($f in Get-ChildItem -LiteralPath $r -Recurse -File) { $d[$f.FullName.Substring($r.Length)] = $f.FullName } }; return $d }
$a = Files 'old'; $b = Files 'ol2'; $c = Files 'new'
$same = 0; $noise = 0; $diff = 0; $lines = 0
foreach ($k in @($a.Keys) + @($b.Keys) + @($c.Keys) | Sort-Object -Unique) {
    if (-not $a.ContainsKey($k) -or -not $c.ContainsKey($k)) { $diff++; "MISSING $k old=$($a.ContainsKey($k)) ol2=$($b.ContainsKey($k)) new=$($c.ContainsKey($k))"; continue }
    $x = [IO.File]::ReadAllText($a[$k]); $z = [IO.File]::ReadAllText($c[$k]); $lines += ($x -split "`n").Count
    if ($x -ceq $z) { $same++; continue }
    $xl = $x -split "`n"; $zl = $z -split "`n"; $yl = if ($b.ContainsKey($k)) { [IO.File]::ReadAllText($b[$k]) -split "`n" } else { @() }
    $out = New-Object 'System.Collections.Generic.List[string]'
    if ($xl.Count -ne $zl.Count) { $out.Add("  line count old=$($xl.Count) ol2=$($yl.Count) new=$($zl.Count)") }
    for ($i = 0; $i -lt [Math]::Min($xl.Count, $zl.Count); $i++) {
        if ($xl[$i] -cne $zl[$i]) {
            if ($yl.Count -eq $xl.Count -and $yl[$i] -cne $xl[$i]) { continue }
            $p = 0; while ($p -lt $xl[$i].Length -and $p -lt $zl[$i].Length -and $xl[$i][$p] -ceq $zl[$i][$p]) { $p++ }; $s = [Math]::Max(0, $p - 60)
            $out.Add("  @$($i + 1) old: $($xl[$i].Substring($s, [Math]::Min(260, $xl[$i].Length - $s)))"); $out.Add("  @$($i + 1) new: $($zl[$i].Substring($s, [Math]::Min(260, $zl[$i].Length - $s)))"); if ($out.Count -ge 14) { break }
        }
    }
    if ($out.Count) { $diff++; "DIFF $k"; $out } else { $noise++ }
}
"files old=$($a.Count) ol2=$($b.Count) new=$($c.Count): identical=$same, only run-to-run noise=$noise, different=$diff, lines compared=$lines"
