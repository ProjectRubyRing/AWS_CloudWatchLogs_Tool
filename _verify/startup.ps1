# 起動・コンパイル・キャッシュ・配置の条件を、旧版と新版で比べる。
param([string]$Result)
. "$PSScriptRoot\common.ps1"
$in = 'C:\v\in'; $rows = New-Object 'System.Collections.Generic.List[string]'
function Note([string]$s) { $rows.Add($s); [Console]::Out.WriteLine($s) }
function One([string]$s) { return ((Get-Normal $s) -replace '\s+', ' ').Trim() }
function Run([string]$Folder, [string]$A, [string]$Tmp, [hashtable]$X = @{}, [string]$Mode = '-Mode CLI') { $e = @{ TEMP = $Tmp; TMP = $Tmp }; foreach ($k in $X.Keys) { $e[$k] = $X[$k] }; return Invoke-Tool -Arguments "-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -File ""$Folder\Main.ps1"" $Mode $A" -Cwd 'C:\' -Env $e }
function NewTmp([string]$n) { $t = "C:\s\tmp\$n"; [void](New-Item -ItemType Directory $t -Force); return $t }
function Cache([string]$t) { return @(Get-ChildItem "$t\CwlAnalysisTool\cache" -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime) }
function Show([string]$label, $r) { Note ("{0} : code={1} ms={2} out=[{3}] err=[{4}]" -f $label, $r.Code, [int]$r.Ms, (One $r.Out).Substring(0, [Math]::Min(260, (One $r.Out).Length)), (One $r.Err).Substring(0, [Math]::Min(420, (One $r.Err).Length))) }
$csv = "-InputPath ""$in\ids.csv"" -NoExcel -Csv"
foreach ($v in $script:Vers) {
    $tool = "C:\t\$v\tool"
    Note "=== $v"
    # 1 初回と 2 回目
    $t = NewTmp "$v-first"; $r1 = Run $tool '-Version' $t; $r2 = Run $tool '-Version' $t; Show 'S1 first -Version' $r1; Show 'S1 second -Version' $r2; Note ("S1 cache: " + ((Cache $t | ForEach-Object { "$($_.Name -replace '[0-9a-f]{24}', 'HASH') $($_.Length)" }) -join ', '))
    [void](New-Item -ItemType Directory "C:\s\dll" -Force); Copy-Item (Cache $t)[0].FullName "C:\s\dll\$v.dll" -Force
    # 2 壊れたキャッシュ (同じ名前で中身が不正)
    $t2 = NewTmp "$v-corrupt"; [void](New-Item -ItemType Directory "$t2\CwlAnalysisTool\cache" -Force); $dll = "$t2\CwlAnalysisTool\cache\$((Cache $t)[0].Name)"; [IO.File]::WriteAllText($dll, 'garbage'); $r = Run $tool $csv" -OutputPath C:\s\o\$v-corrupt" $t2; Show 'S2 corrupted cache' $r; Note "S2 dll size after: $((Get-Item $dll).Length)"
    # 0 バイトのキャッシュ
    $t2b = NewTmp "$v-zero"; [void](New-Item -ItemType Directory "$t2b\CwlAnalysisTool\cache" -Force); [IO.File]::WriteAllBytes("$t2b\CwlAnalysisTool\cache\$((Cache $t)[0].Name)", [byte[]]@()); Show 'S2b zero-byte cache' (Run $tool $csv" -OutputPath C:\s\o\$v-zero" $t2b)
    # 3 キャッシュのフォルダーに書き込めない
    $t3 = NewTmp "$v-ro"; [void](New-Item -ItemType Directory "$t3\CwlAnalysisTool" -Force); [IO.File]::WriteAllText("$t3\CwlAnalysisTool\cache", 'a file, not a folder'); Show 'S3 cache folder unusable' (Run $tool $csv" -OutputPath C:\s\o\$v-ro" $t3)
    # 4 一時フォルダーがない
    Show 'S4 TEMP missing' (Run $tool $csv" -OutputPath C:\s\o\$v-notemp" 'C:\s\no\such\temp')
    # 5 同時に 6 個を初回起動
    $t5 = NewTmp "$v-par"; $hs = @(1..6 | ForEach-Object { Start-Tool -Arguments "-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -File ""$tool\Main.ps1"" -Mode CLI $csv -OutputPath C:\s\o\$v-par$_" -Cwd 'C:\' -Env @{ TEMP = $t5; TMP = $t5 } }); $rs = @($hs | ForEach-Object { Wait-Tool $_ }); Note "S5 6 parallel first starts: codes=$(($rs | ForEach-Object { $_.Code }) -join ',') err=[$(One (($rs | ForEach-Object { $_.Err }) -join ' '))] cache files=$((Cache $t5).Count)"
    # 6 ソースの欠落
    $drop = if ($v -eq 'old') { 'src\Core\Loader.cs', 'src\Core\LogGridView.cs', 'src\Core', 'src\CwlCore.psm1', 'src\ConfigManager.psm1', 'src\ExcelDesigner.psm1', 'config\default.json' } else { 'src\Core\CwlCore.cs', 'src\Core\CwlCoreGui.cs', 'src\Core', 'src\CwlAnalysis.psm1', 'config\default.json' }
    foreach ($d in $drop) { $k = "C:\s\miss\$v\$($d -replace '[\\.]', '_')"; Copy-Tree $tool $k; Remove-Item "$k\$d" -Recurse; Show "S6 missing $d" (Run $k $csv" -OutputPath C:\s\o\$v-miss" (NewTmp "$v-miss")) }
    # 6b ソースの構文エラー (コンパイルのエラー表示)
    $k = "C:\s\bad\$v"; Copy-Tree $tool $k; $f = if ($v -eq 'old') { "$k\src\Core\Loader.cs" } else { "$k\src\Core\CwlCore.cs" }; $x = [IO.File]::ReadAllText($f); [IO.File]::WriteAllText($f, $x.Replace('public static class Loader', 'public static clas Loader'), (New-Object Text.UTF8Encoding $true)); Show 'S6b compile error' (Run $k $csv" -OutputPath C:\s\o\$v-bad" (NewTmp "$v-bad"))
    # 7 .NET が古い環境のまねと、制限付きの言語モード
    $pre = "function global:Get-ItemProperty { param([string]`$LiteralPath, `$ErrorAction) return @{ Release = 394802 } }; "
    Show 'S7 old .NET (File)' (Invoke-Tool -Arguments "-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -Command ""$pre& '$tool\Main.ps1' -Mode CLI -NoExcel -InputPath $in\ids.csv; exit `$LASTEXITCODE""" -Cwd 'C:\' -Env @{ TEMP = $t; TMP = $t })
    Show 'S7 old .NET, EAP Stop' (Invoke-Tool -Arguments "-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -Command ""`$ErrorActionPreference = 'Stop'; $pre& '$tool\Main.ps1' -Mode CLI -NoExcel -InputPath $in\ids.csv; exit `$LASTEXITCODE""" -Cwd 'C:\' -Env @{ TEMP = $t; TMP = $t })
    Show 'S7 old .NET, -Version' (Invoke-Tool -Arguments "-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -Command ""$pre& '$tool\Main.ps1' -Mode CLI -Version; exit `$LASTEXITCODE""" -Cwd 'C:\' -Env @{ TEMP = $t; TMP = $t })
    # 8 同じ PowerShell の中で続けて 2 回 (対話的な使い方)
    Show 'S8 twice in one session' (Invoke-Tool -Arguments "-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -Command ""& '$tool\Main.ps1' -Mode CLI $($csv.Replace('"', '')) -OutputPath C:\s\o\$v-twice; `$LASTEXITCODE; `$ErrorActionPreference; & '$tool\Main.ps1' -Mode CLI $($csv.Replace('"', '')) -OutputPath C:\s\o\$v-twice -SearchPattern ERROR; `$LASTEXITCODE; (Get-Module).Name -join ','""" -Cwd 'C:\' -Env @{ TEMP = $t; TMP = $t })
    Show 'S8b dot-sourced' (Invoke-Tool -Arguments "-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -Command "". '$tool\Main.ps1' -Mode CLI $($csv.Replace('"', '')) -OutputPath C:\s\o\$v-dot""" -Cwd 'C:\' -Env @{ TEMP = $t; TMP = $t })
    # 9 MTA で GUI、BAT、32 ビット、UNC
    Show 'S9 GUI in MTA' (Invoke-Tool -Arguments "-NoProfile -NonInteractive -MTA -ExecutionPolicy RemoteSigned -Command ""function global:Add-Type { if (`$args -contains 'System.Windows.Forms') { throw 'no dialog' }; Microsoft.PowerShell.Utility\Add-Type @args }; & '$tool\Main.ps1' -Mode GUI; exit `$LASTEXITCODE""" -Cwd 'C:\' -Env @{ TEMP = $t; TMP = $t } -Seconds 60)
    $sp = "C:\s\空白 と (括弧) & 記号\$v"; Copy-Tree $tool $sp
    Show 'S9 Start.bat -Version' (Invoke-Tool -Exe $env:ComSpec -Arguments "/d /s /c """"$sp\Start.bat"" -Version""" -Cwd 'C:\' -Env @{ TEMP = $t; TMP = $t })
    Show 'S9 Start-CLI.bat' (Invoke-Tool -Exe $env:ComSpec -Arguments "/d /s /c """"$sp\Start-CLI.bat"" -InputPath $in\ids.csv -NoExcel -Csv""" -Cwd 'C:\' -Env @{ TEMP = $t; TMP = $t })
    Show 'S9 Start.bat bad arg' (Invoke-Tool -Exe $env:ComSpec -Arguments "/d /s /c """"$sp\Start.bat"" -NoSuch""" -Cwd 'C:\' -Env @{ TEMP = $t; TMP = $t })
    Show 'S9 32-bit' (Invoke-Tool -Exe "$env:SystemRoot\SysWOW64\WindowsPowerShell\v1.0\powershell.exe" -Arguments "-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -File ""$tool\Main.ps1"" -Mode CLI $csv -OutputPath C:\s\o\$v-x86" -Cwd 'C:\' -Env @{ TEMP = $t; TMP = $t })
    Show 'S9 UNC' (Invoke-Tool -Arguments "-NoProfile -NonInteractive -STA -ExecutionPolicy Bypass -File ""\\localhost\C$\t\$v\tool\Main.ps1"" -Mode CLI $csv -OutputPath C:\s\o\$v-unc" -Cwd 'C:\' -Env @{ TEMP = $t; TMP = $t })
    # 10 csc を使えない環境 (Excel を使わない実行で、不要なコンパイルをしないか)
    $noCsc = "function global:Add-Type { param([Parameter(Position=0)]`$TypeDefinition,`$Namespace,`$Name,`$MemberDefinition,`$AssemblyName,`$Path,`$ErrorAction,`$ReferencedAssemblies,[switch]`$IgnoreWarnings,`$OutputAssembly) if (`$MemberDefinition) { throw 'csc blocked' }; Microsoft.PowerShell.Utility\Add-Type @PSBoundParameters }; "
    foreach ($a in @('CLI only', '-NoExcel'), @('CLI + CSV', '-NoExcel -Csv'), @('CLI + Excel + CSV', '-Csv'), @('CheckExcel', '-CheckExcel')) { Show "S10 csc blocked, $($a[0])" (Invoke-Tool -Arguments "-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -Command ""`$ErrorActionPreference='Stop'; $noCsc& '$tool\Main.ps1' -Mode CLI -InputPath $in\ids.csv -OutputPath C:\s\o\$v-nocsc $($a[1]); exit `$LASTEXITCODE""" -Cwd 'C:\' -Env @{ TEMP = $t; TMP = $t }) }
    # 11 ツールのフォルダーが読み取り専用
    $ro = "C:\s\ro\$v"; Copy-Tree $tool $ro; & icacls $ro /deny "$($env:USERNAME):(OI)(CI)(WD,AD)" | Out-Null; Show 'S11 tool folder not writable' (Run $ro $csv" -OutputPath C:\s\o\$v-rotool" $t); & icacls $ro /remove:d $env:USERNAME | Out-Null
}
# 12 版の入れ替え
Note '=== overlay'
$t = NewTmp 'upgrade'; Show 'S12 old first' (Run 'C:\t\old\tool' $csv' -OutputPath C:\s\o\up-old' $t); Show 'S12 then new, same TEMP' (Run 'C:\t\new\tool' $csv' -OutputPath C:\s\o\up-new' $t); Show 'S12 then old again' (Run 'C:\t\old\tool' $csv' -OutputPath C:\s\o\up-old2' $t); Note "S12 cache files: $((Cache $t).Count)"
$k = 'C:\s\overlay-up'; Copy-Tree 'C:\t\old\tool' $k; Copy-Tree 'C:\t\new\tool' $k; Note "S13 files in src/Core: $((Get-ChildItem "$k\src\Core").Count), src: $((Get-ChildItem "$k\src" -File).Count)"; Show 'S13 new copied over old' (Run $k $csv' -OutputPath C:\s\o\over-up' (NewTmp 'over-up'))
$k = 'C:\s\overlay-down'; Copy-Tree 'C:\t\new\tool' $k; Copy-Tree 'C:\t\old\tool' $k; Show 'S14 old copied over new (rollback by copy)' (Run $k $csv' -OutputPath C:\s\o\over-down' (NewTmp 'over-down'))
# 15 制限付きの言語モード (この PC 全体の環境変数。最後に必ず戻す)
Note '=== constrained language'
try {
    [Environment]::SetEnvironmentVariable('__PSLockdownPolicy', '4', 'Machine')
    foreach ($v in $script:Vers) { $e = @{ TEMP = "C:\s\tmp\$v-first"; TMP = "C:\s\tmp\$v-first"; '__PSLockdownPolicy' = '4' }
        Show "S15 $v mode" (Invoke-Tool -Arguments '-NoProfile -Command "$ExecutionContext.SessionState.LanguageMode"' -Cwd 'C:\' -Env $e)
        Show "S15 $v CLI" (Invoke-Tool -Arguments "-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -File C:\t\$v\tool\Main.ps1 -Mode CLI $csv -OutputPath C:\s\o\$v-clm" -Cwd 'C:\' -Env $e) }
} finally { [Environment]::SetEnvironmentVariable('__PSLockdownPolicy', $null, 'Machine') }
Save-Text "$Result\startup.txt" ($rows -join "`n")
