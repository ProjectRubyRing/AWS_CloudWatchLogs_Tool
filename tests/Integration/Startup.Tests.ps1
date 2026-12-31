# 起動、分析エンジンのキャッシュ、作業ファイルの掃除の統合テスト。利用者のキャッシュに触れないように、専用の一時フォルダー (TEMP) を使う。
Set-StrictMode -Version 2.0
Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestHelpers.psm1'); Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestFramework.psm1')
$dir = New-TestDirectory; $n = "`n"; $tool = Join-Path $dir 'ツール 配置'; Copy-TestTool $tool
$exe = (Get-Process -Id $PID).Path; $main = Join-Path $tool 'Main.ps1'
$csv = Write-TestFile (Join-Path $dir 'a.csv') "@timestamp,@message${n}2026-12-26 01:00:00.000,ERROR x${n}2026-12-26 01:00:01.000,INFO y"

# TEMP の名前は英数字だけにする。日本語版以外の Windows でも、コンパイル用のフォルダーを切り替えない通常の動作を確かめるため。
$tempBase = Join-Path ([IO.Path]::GetTempPath()) ('cwlstart ' + [Guid]::NewGuid().ToString('N').Substring(0, 8))
function New-TempRoot { $t = Join-Path $tempBase ([Guid]::NewGuid().ToString('N').Substring(0, 8)); [void](New-Item -ItemType Directory -Path $t -Force); return $t }
function Start-Child {
    param([string]$Temp, [string]$Arguments, [Text.Encoding]$Encoding = (Get-CliEncoding))
    $psi = New-Object Diagnostics.ProcessStartInfo $exe, "-NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned $Arguments"
    $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true; $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.StandardOutputEncoding = $Encoding; $psi.StandardErrorEncoding = $Encoding
    $psi.EnvironmentVariables['TEMP'] = $Temp; $psi.EnvironmentVariables['TMP'] = $Temp
    return [Diagnostics.Process]::Start($psi)
}
function Wait-Child { param($Process) $o = $Process.StandardOutput.ReadToEndAsync(); $e = $Process.StandardError.ReadToEndAsync(); $Process.WaitForExit(); return @{ Code = $Process.ExitCode; Out = $o.Result; Err = $e.Result } }
function Start-Tool { param([string]$Temp, [string]$Arguments) return Start-Child $Temp "-File ""$main"" -Mode CLI $Arguments" }
function Invoke-Tool { param([string]$Temp, [string]$Arguments) return Wait-Child (Start-Tool $Temp $Arguments) }
function Get-Cache { param([string]$Temp) return , @(Get-ChildItem -LiteralPath (Join-Path $Temp 'CwlAnalysisTool\cache') -File | Sort-Object Name) }
function Set-OldFile { param([string]$Path, [int]$Days) [void](New-Item -ItemType Directory -Path (Split-Path -Parent $Path) -Force); if (-not (Test-Path -LiteralPath $Path)) { [IO.File]::WriteAllText($Path, 'x') }; [IO.File]::SetLastWriteTime($Path, (Get-Date).AddDays(-$Days)) }
function Invoke-Clear {
    <# TEMP を切り替えて、製品の掃除の処理だけを呼び出す。 #>
    param([string]$Temp, [string]$Custom)
    $old = $env:TEMP, $env:TMP
    try { $env:TEMP = $Temp; $env:TMP = $Temp; Clear-CwlTempDirectory (Get-CwlConfig -Override @{ performance = @{ tempDirectory = $Custom } }) } finally { $env:TEMP, $env:TMP = $old }
}
# 使用中の作業ファイルの更新日時を古くする。[IO.File]::SetLastWriteTime は削除を共有せずに開くため、使用中のファイルには使えない。
if (-not ('CwlTest.FileTime' -as [type])) { Add-Type -Namespace CwlTest -Name FileTime -MemberDefinition '[DllImport("kernel32.dll", SetLastError = true)] public static extern bool SetFileTime(Microsoft.Win32.SafeHandles.SafeFileHandle file, IntPtr created, IntPtr accessed, ref long written);' }
function Set-OldSpool {
    param([string]$Path, [double]$Days)
    $fs = New-Object IO.FileStream $Path, ([IO.FileMode]::Open), ([IO.FileAccess]::Write), ([IO.FileShare]'ReadWrite, Delete')
    try { $time = (Get-Date).AddDays(-$Days).ToFileTime(); Assert-True ([CwlTest.FileTime]::SetFileTime($fs.SafeFileHandle, [IntPtr]::Zero, [IntPtr]::Zero, [ref]$time)) '更新日時を変えられません' } finally { $fs.Dispose() }
    Assert-Close $Days ((Get-Date) - (Get-Item -LiteralPath $Path).LastWriteTime).TotalDays 0.01
}

Describe '制限付きの言語モードでの起動' {
    # AppLocker などの設定を変えずに確かめるため、起動した PowerShell の言語モードを切り替えてから Main.ps1 を呼び出す。
    $temp = New-TempRoot; $utf8 = New-Object Text.UTF8Encoding $false
    $run = { param([string]$a) Wait-Child (Start-Child $temp "-Command ""[Console]::OutputEncoding = [Text.Encoding]::UTF8; `$ExecutionContext.SessionState.LanguageMode = 'ConstrainedLanguage'; & '$main' $a; exit `$LASTEXITCODE""" $utf8) }
    It 'CLI では、理由と確認先を標準エラーに日本語で示し、終了コード 6 で終わる' { $r = & $run '-Mode CLI -Version'; $t = $r.Err -replace '\s'; Assert-Equal 6 $r.Code $r.Err; Assert-Match '制限付きの言語モード\(ConstrainedLanguage\)' $t; Assert-Match '管理者に、このフォルダーのスクリプトの実行可否を確認してください。' $t; Assert-True ($t -notmatch 'Cannotinvokemethod|Show-CwlStartError') $r.Err; Assert-Equal '' $r.Out.Trim() }
    It '画面の起動では、同じ説明をコンソールに示し、終了コード 6 で終わる' { $r = & $run '-Mode GUI'; Assert-Equal 6 $r.Code $r.Err; Assert-Match '制限付きの言語モード \(ConstrainedLanguage\).*管理者に、このフォルダーのスクリプトの実行可否を確認してください。' $r.Out; Assert-Equal '' $r.Err.Trim() }
    It 'Main.ps1 だけが制限されている場合も検出する' { Assert-Equal 0 (Test-CwlPlatform).Count; $p = Test-CwlPlatform -CallerLanguageMode 'ConstrainedLanguage'; Assert-Equal 1 $p.Count; Assert-Match '制限付きの言語モード' $p[0] }
}

Describe '分析エンジンのキャッシュ' {
    $temp = New-TempRoot; $first = Invoke-Tool $temp '-Version'; $good = Get-Cache $temp
    It '初回の起動で 1 つだけ作り、2 回目の起動では作り直さずに使う' { Assert-Equal 0 $first.Code $first.Err; Assert-Equal 1 $good.Count; $r = Invoke-Tool $temp '-Version'; Assert-Equal 0 $r.Code $r.Err; $c = Get-Cache $temp; Assert-Equal 1 $c.Count; Assert-Equal $good[0].Name $c[0].Name; Assert-Equal $good[0].LastWriteTimeUtc $c[0].LastWriteTimeUtc }
    $bytes = [IO.File]::ReadAllBytes($good[0].FullName)
    $half = New-Object byte[] ([int]($bytes.Length / 2)); [Array]::Copy($bytes, $half, $half.Length)
    # 読み込みには成功し、分析を始めてから失敗する壊れ方。
    $partial = [byte[]]$bytes.Clone(); [Array]::Clear($partial, 16384, 4096)
    foreach ($case in @(@('空になった', (New-Object byte[] 0)), @('途中で切れた', $half), @('一部が書き換わった', $partial))) {
        It "壊れたキャッシュ ($($case[0])) を作り直し、次の起動からはそれを使う" {
            $t = New-TempRoot; $path = Join-Path $t ('CwlAnalysisTool\cache\' + $good[0].Name); [void](New-Item -ItemType Directory -Path (Split-Path -Parent $path)); [IO.File]::WriteAllBytes($path, $case[1]); $broken = (Get-FileHash -LiteralPath $path).Hash
            $r = Invoke-Tool $t "-InputPath ""$csv"" -OutputPath ""$t\out"" -NoExcel -Csv"; Assert-Equal 0 $r.Code $r.Err
            $c = Get-Cache $t; Assert-Equal 1 $c.Count; Assert-True ((Get-FileHash -LiteralPath $c[0].FullName).Hash -ne $broken) '壊れたまま残っています'; [void][Reflection.AssemblyName]::GetAssemblyName($c[0].FullName)
            $r = Invoke-Tool $t '-Version'; Assert-Equal 0 $r.Code $r.Err; $d = Get-Cache $t; Assert-Equal 1 $d.Count; Assert-Equal $c[0].Name $d[0].Name; Assert-Equal $c[0].LastWriteTimeUtc $d[0].LastWriteTimeUtc
        }.GetNewClosure()
    }
    It 'キャッシュが壊れた状態で同時に起動しても、すべて正常に動き、壊れたものや作業中のファイルを残さない' {
        $t = New-TempRoot; $path = Join-Path $t ('CwlAnalysisTool\cache\' + $good[0].Name); [void](New-Item -ItemType Directory -Path (Split-Path -Parent $path)); [IO.File]::WriteAllBytes($path, $half); $broken = (Get-FileHash -LiteralPath $path).Hash
        $p = @(1..4 | ForEach-Object { Start-Tool $t "-InputPath ""$csv"" -OutputPath ""$t\out$_"" -NoExcel" }); foreach ($x in $p) { $r = Wait-Child $x; Assert-Equal 0 $r.Code $r.Err }
        $c = Get-Cache $t; Assert-True ($c.Count -ge 1 -and $c.Count -le 4) "$($c.Count) 件"; foreach ($f in $c) { Assert-True ((Get-FileHash -LiteralPath $f.FullName).Hash -ne $broken) '壊れたまま残っています'; Assert-True ($f.Name -notlike '*.tmp.dll') $f.Name; [void][Reflection.AssemblyName]::GetAssemblyName($f.FullName) }
    }
    It 'キャッシュを読み込めない環境でも起動し、起動のたびに作り直さない' {
        # DLL の読み込みがポリシーで拒否される環境の代わりに、ハッシュは合っていて、読み込みには失敗するファイルを置く。
        $t = New-TempRoot; $x = Write-TestFile (Join-Path $t 'x') 'x'; $key = (Get-FileHash -LiteralPath $x).Hash.ToLowerInvariant().Substring(0, 24); $path = Join-Path $t ('CwlAnalysisTool\cache\' + ($good[0].Name -replace '_[0-9a-f]{24}\.dll$', "_$key.dll")); [void](New-Item -ItemType Directory -Path (Split-Path -Parent $path)); [IO.File]::Move($x, $path)
        $r = Invoke-Tool $t "-InputPath ""$csv"" -OutputPath ""$t\out"" -NoExcel"; Assert-Equal 0 $r.Code $r.Err; $c = Get-Cache $t; Assert-Equal 1 $c.Count; Assert-Equal 'x' ([IO.File]::ReadAllText($c[0].FullName))
    }
    It 'キャッシュを書き込めない環境でも起動する' { $t = New-TempRoot; [void](Write-TestFile (Join-Path $t 'CwlAnalysisTool') 'フォルダーを作れないようにするためのファイル'); $r = Invoke-Tool $t '-Version'; Assert-Equal 0 $r.Code $r.Err }
}

Describe '古いキャッシュの掃除' {
    $a = '0' * 24; $b = '1' * 24
    foreach ($custom in $false, $true) {
        It "一時フォルダーの設定が$(if ($custom) { 'ある' } else { 'ない' })場合に、このツールが作った古いキャッシュだけを消す" {
            $t = New-TempRoot; $cache = Join-Path $t 'CwlAnalysisTool\cache'; $user = Join-Path $t '利用者のフォルダー'
            $remove = @("$cache\CwlCore_${a}_${b}.dll", 31), @("$cache\CwlCore_$a.dll", 31), @("$cache\CwlCore_${a}_01234567.tmp.dll", 2)
            $keep = @("$cache\CwlCore_${b}_${a}.dll", 29), @("$cache\CwlCore_${b}_01234567.tmp.dll", 0), @("$cache\memo.dll", 400), @("$cache\CwlCore_memo.txt", 400), @("$t\CwlAnalysisTool\memo.txt", 400), @("$t\memo.tmp", 400), @("$t\CwlCore_$a.dll", 400), @("$user\memo.txt", 400), @("$user\cache\CwlCore_$a.dll", 400)
            foreach ($x in $remove + $keep) { Set-OldFile $x[0] $x[1] }
            Invoke-Clear $t $(if ($custom) { $user } else { '' })
            foreach ($x in $remove) { Assert-True (-not (Test-Path -LiteralPath $x[0])) "残っています: $($x[0])" }; foreach ($x in $keep) { Assert-True (Test-Path -LiteralPath $x[0]) "消えています: $($x[0])" }
        }.GetNewClosure()
    }
    It 'ほかのプロセスが使っているキャッシュは、古くても消さない' {
        $t = New-TempRoot; $r = Invoke-Tool $t '-Version'; Assert-Equal 0 $r.Code $r.Err; $f = (Get-Cache $t)[0].FullName; Set-OldFile $f 400
        $p = Start-Child $t "-Command ""Import-Module '$tool\src\CwlAnalysis.psm1' -DisableNameChecking; 'ready'; [void][Console]::In.ReadLine(); ('Cwl.Loader' -as [type]).Assembly.Location; exit (Test-CwlPlatform).Count"""
        try { Assert-Equal 'ready' $p.StandardOutput.ReadLine(); Invoke-Clear $t (Join-Path $t 'custom'); Assert-True (Test-Path -LiteralPath $f) '使用中のキャッシュが消えています' }
        finally { $p.StandardInput.WriteLine(); $r = Wait-Child $p }
        Assert-Equal 0 $r.Code $r.Err; Assert-Match ([regex]::Escape((Split-Path -Leaf $f))) $r.Out
        Invoke-Clear $t (Join-Path $t 'custom'); Assert-True (-not (Test-Path -LiteralPath $f)) '使い終わった古いキャッシュが残っています'
    }
}

Describe '一時フォルダーの名前' {
    # 日本語・ハングル・タイ文字・アクセント付きの文字を混ぜ、どの言語の Windows でも、既定の文字コード (ANSI) では表せない名前にする。
    $name = '一時 한글 ไทย é'; $module = Get-Module CwlAnalysis
    function New-NamedTemp { $t = Join-Path (New-TempRoot) $name; [void](New-Item -ItemType Directory -Path $t); return $t }
    function Get-CompilerDirectory { return , @("$env:LOCALAPPDATA\Temp", "$env:SystemRoot\Temp", $env:ProgramData | ForEach-Object { Get-ChildItem -LiteralPath $_ -Directory -Filter 'CwlAnalysisTool_*' -ErrorAction SilentlyContinue } | ForEach-Object { $_.FullName }) }
    It '既定の文字コードで表せない名前でも起動して分析でき、キャッシュを次の起動でも使い、コンパイル用のフォルダーを残さない' {
        $t = New-NamedTemp; $before = Get-CompilerDirectory
        $existing = Write-TestFile (Join-Path $t '保持.txt') 'keep'
        $r = Invoke-Tool $t "-InputPath ""$csv"" -OutputPath ""$t\out"" -NoExcel -Csv"; Assert-Equal 0 $r.Code $r.Err; $c = Get-Cache $t; Assert-Equal 1 $c.Count
        $r = Invoke-Tool $t '-Version'; Assert-Equal 0 $r.Code $r.Err; $d = Get-Cache $t; Assert-Equal 1 $d.Count; Assert-Equal $c[0].Name $d[0].Name; Assert-Equal $c[0].LastWriteTimeUtc $d[0].LastWriteTimeUtc
        Assert-Equal 'keep' ([IO.File]::ReadAllText($existing).Trim())
        Assert-Equal $before (Get-CompilerDirectory)
    }
    It '既定の文字コードで表せない名前で、キャッシュも作れない場合に起動する' { $t = New-NamedTemp; $before = Get-CompilerDirectory; [void](Write-TestFile (Join-Path $t 'CwlAnalysisTool') 'フォルダーを作れないようにするためのファイル'); $r = Invoke-Tool $t '-Version'; Assert-Equal 0 $r.Code $r.Err; Assert-Equal $before (Get-CompilerDirectory) }
    It 'Excel を使うときのコンパイルにも成功し、環境変数を元に戻す' {
        $t = New-NamedTemp; $r = Wait-Child (Start-Child $t "-Command ""`$ErrorActionPreference = 'Stop'; `$old = `$env:TMP, `$env:TEMP; `$m = Import-Module '$tool\src\CwlAnalysis.psm1' -DisableNameChecking -PassThru; & `$m { [void](Test-CwlRestrictedToken) }; ('CwlNative.Window' -as [type]).Name; `$env:TMP -ceq `$old[0]; `$env:TEMP -ceq `$old[1]; exit 0""")
        Assert-Equal 0 $r.Code $r.Err; Assert-Equal @('Window', 'True', 'True') @($r.Out.Trim() -split '\r?\n')
    }
    It '切り替えるのは、既定の文字コードで表せない文字がある場合だけにする' {
        foreach ($x in @(932, 'C:\一時 ソ表', $true), @(932, 'C:\森鷗外', $false), @(932, 'C:\café', $false), @(1252, 'C:\café', $true), @(1252, 'C:\日本語', $false), @(65001, "C:\$name", $true)) { Assert-Equal $x[2] (& $module { param($t, $e) Test-CwlAnsiText $t $e } $x[1] ([Text.Encoding]::GetEncoding($x[0]))) "$($x[0]) $($x[1])" }
    }
    It 'コンパイル用のフォルダーは、使える場所に毎回別の名前で作り、ほかの利用者に見せない' {
        $a = New-TempRoot; $parents = @('', (Join-Path $a 'ない'), $a); if (-not (& $module { param($t) Test-CwlAnsiText $t } $name)) { $parents = @(New-NamedTemp) + $parents }
        $d = @(1..2 | ForEach-Object { & $module { param($p) New-CwlCompilerDirectory $p } $parents }); Assert-Equal 2 $d.Count; Assert-True ($d[0] -ne $d[1]); foreach ($x in $d) { Assert-Equal $a (Split-Path -Parent $x) }
        $acl = Get-Acl -LiteralPath $d[0]; Assert-True $acl.AreAccessRulesProtected; $me = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        $sids = @($acl.GetAccessRules($true, $true, [Security.Principal.SecurityIdentifier]) | ForEach-Object { $_.IdentityReference.Value } | Sort-Object -Unique); Assert-Equal @(@('S-1-5-18', 'S-1-5-32-544', $me) | Sort-Object -Unique) $sids
    }
}

Describe '作業ファイルの掃除' {
    It '1 日以上開いたままの画面があるときに別の起動で読み込んでも、その画面のログを読める' {
        $t = New-TempRoot
        $p = Start-Child $t "-Command ""`$ErrorActionPreference = 'Stop'; Import-Module '$tool\src\CwlAnalysis.psm1' -DisableNameChecking; `$s = New-CwlSession (Get-CwlConfig); Invoke-CwlLoad `$s '$csv'; Split-Path -Leaf `$s.Load.Store.SpoolPath; [void][Console]::In.ReadLine(); `$r = `$s.Load.Store.OpenReader(); `$r.Read(0).Message; `$r.Read(1).Message; `$r.Dispose(); Close-CwlSession `$s; exit 0"""
        try { $spool = Join-Path $t ('CwlAnalysisTool\' + $p.StandardOutput.ReadLine()); Set-OldSpool $spool 2; $r = Invoke-Tool $t "-InputPath ""$csv"" -OutputPath ""$t\out"" -NoExcel"; Assert-Equal 0 $r.Code $r.Err; Assert-True (Test-Path -LiteralPath $spool) '使用中の作業ファイルが消えています' }
        finally { $p.StandardInput.WriteLine(); $r = Wait-Child $p }
        Assert-Equal 0 $r.Code $r.Err; Assert-Equal @('ERROR x', 'INFO y') @($r.Out.Trim() -split '\r?\n'); Assert-True (-not (Test-Path -LiteralPath $spool)) '使い終わった作業ファイルが残っています'
    }
    It '使用中の作業ファイルは、ほかのプログラムからも消せない' {
        $t = New-TempRoot; $store = New-Object Cwl.LogStore $t, (Get-TestRules)
        try { Set-OldSpool $store.SpoolPath 2; Assert-Throws { [IO.File]::Delete($store.SpoolPath) }; Assert-True (Test-Path -LiteralPath $store.SpoolPath); $store.OpenReader().Dispose() } finally { $store.Dispose() }
        Assert-True (-not (Test-Path -LiteralPath $store.SpoolPath)) '使い終わった作業ファイルが残っています'
    }
    foreach ($custom in $false, $true) {
        It "一時フォルダーの設定が$(if ($custom) { 'ある' } else { 'ない' })場合に、以前の版の画面が使っているものを残し、異常終了で残った 1 日より前のものを消す" {
            $t = New-TempRoot; $user = Join-Path $t '利用者 のフォルダー'; $d = if ($custom) { $user } else { Join-Path $t 'CwlAnalysisTool' }
            $left = "$d\cwl_$('a' * 32).tmp"; $recent = "$d\cwl_$('b' * 32).tmp"; $memo = "$d\memo.tmp"; $used = "$d\cwl_$('c' * 32).tmp"; Set-OldFile $left 2; Set-OldFile $recent 0; Set-OldFile $memo 400
            # 以前の版は、使用中でも削除できる共有の指定 (FileShare.Delete) で開いている。
            $fs = New-Object IO.FileStream $used, ([IO.FileMode]::CreateNew), ([IO.FileAccess]::ReadWrite), ([IO.FileShare]'ReadWrite, Delete'); $clear = { Invoke-Clear $t $(if ($custom) { $user } else { '' }) }
            try { $fs.WriteByte(1); $fs.Flush(); Set-OldSpool $used 2; & $clear; Assert-True (Test-Path -LiteralPath $used) '使用中のファイルが消えています' } finally { $fs.Dispose() }
            Assert-True (-not (Test-Path -LiteralPath $left)) '異常終了で残ったファイルが消えていません'; Assert-True (Test-Path -LiteralPath $recent) '新しいファイルが消えています'; Assert-True (Test-Path -LiteralPath $memo) '関係のないファイルが消えています'
            Set-OldFile $used 2; & $clear; Assert-True (-not (Test-Path -LiteralPath $used)) '使い終わったファイルが残っています'
        }.GetNewClosure()
    }
}
try { [IO.Directory]::Delete($tempBase, $true) } catch { Write-Verbose $_.Exception.Message }
Complete-Tests
