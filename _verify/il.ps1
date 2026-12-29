# 実際にツールがコンパイルした DLL を逆アセンブルし、型ごとに比べる。
param([string]$Result)
. "$PSScriptRoot\common.ps1"
$ildasm = @(Get-ChildItem 'C:\Program Files (x86)\Microsoft SDKs\Windows' -Recurse -Filter ildasm.exe -ErrorAction SilentlyContinue | Where-Object { $_.FullName -match 'NETFX 4' } | Sort-Object FullName -Descending)[0].FullName
"ildasm: $ildasm"
$types = @{}
foreach ($v in $script:Vers) {
    $il = "C:\s\dll\$v.il"; & $ildasm "C:\s\dll\$v.dll" /text /nobar /utf8 /out=$il | Out-Null
    $t = [IO.File]::ReadAllLines($il); $d = [ordered]@{}; $cur = $null; $buf = $null; $head = New-Object 'System.Collections.Generic.List[string]'
    foreach ($s in $t) {
        $s = $s -replace '\$\$method0x[0-9a-f]+-(\d+)', '$$method-$1' -replace '<PrivateImplementationDetails>\{[0-9A-F-]+\}', '<PID>' -replace "'<PrivateImplementationDetails>\{[^}]+\}'", "'<PID>'" -replace '\bI_[0-9A-F]{8}\b', 'I_X' -replace '__StaticArrayInitTypeSize=(\d+)', 'SAI=$1'
        if ($s -match '^\.class ' -and $null -eq $cur) { $cur = $s; $buf = New-Object 'System.Collections.Generic.List[string]' }
        if ($null -ne $cur) { $buf.Add($s); if ($s -match '^\} // end of class (.+)$') { $d[$matches[1]] = @($d[$matches[1]]) + ($buf -join "`n"); $cur = $null } } else { $head.Add($s) }
    }
    $types[$v] = $d; Save-Text "$Result\il-$v-head.txt" (($head | Where-Object { $_ -notmatch 'MVID|Image base|^// Time|\.data|\.module|\.assembly |bytearray' }) -join "`n")
    "$v : types=$($d.Count) methods=$(([regex]::Matches(($d.Values | ForEach-Object { $_ -join '' }) -join '', '(?m)// end of method')).Count) size=$((Get-Item "C:\s\dll\$v.dll").Length) refs=$((([Reflection.Assembly]::ReflectionOnlyLoadFrom("C:\s\dll\$v.dll")).GetReferencedAssemblies() | ForEach-Object { $_.Name } | Sort-Object) -join ',')"
}
$bad = 0
foreach ($k in @($types.old.Keys) + @($types.new.Keys) | Sort-Object -Unique) {
    $a = @($types.old[$k]) -join "`n"; $b = @($types.new[$k]) -join "`n"
    if ($k -match '<PID>|PrivateImplementationDetails') { $a = (($a -split "`n") | Sort-Object) -join "`n"; $b = (($b -split "`n") | Sort-Object) -join "`n" }
    if ($a -cne $b) { $bad++; "DIFF $k"; Save-Text "$Result\il\old\$($k -replace '[^\w.]', '_').il" $a; Save-Text "$Result\il\new\$($k -replace '[^\w.]', '_').il" $b }
}
"types with different IL: $bad"
