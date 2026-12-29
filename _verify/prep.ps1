# 旧版 (d3e1d11) と新版 (c1df29f) を取り出し、確認用に同じ書き換えをした写しも作る。
param([string]$Repo, [string]$Old, [string]$New, [string]$Fix)
. "$PSScriptRoot\common.ps1"
foreach ($p in @(@('old', $Old), @('new', $New), @('fix', $Fix))) {
    $dst = "C:\t\$($p[0])\repo"; [void](New-Item -ItemType Directory -Path $dst -Force)
    & cmd /c "git -C $Repo worktree add --detach --force $dst $($p[1]) 2>nul" | Out-Null; if ($LASTEXITCODE) { throw 'worktree' }
    $m = "C:\t\$($p[0])\tool"; foreach ($d in 'src', 'config', 'docs') { Copy-Tree "$dst\$d" "$m\$d" }; foreach ($f in 'Main.ps1', 'Start.bat', 'Start-CLI.bat', 'VERSION') { Copy-Item "$dst\$f" $m }
    # 記録用の部品を使う写し。Excel の生成・値の代入・部品の読み込みの 3 か所だけを、両方の版で同じ文字列に置き換える。
    $k = "C:\t\$($p[0])\fake"; Copy-Tree $m $k
    $edits = @(
        @('Main.ps1', '(?m)^try \{\r\n    Import-Module', "Add-Type -Path `$env:FAKEXL_SRC -ReferencedAssemblies System, System.Core, Microsoft.CSharp, System.IO.Compression, System.IO.Compression.FileSystem, ([psobject].Assembly.Location)`r`ntry {`r`n    Import-Module"),
        @($(if ($p[0] -eq 'old') { 'src\ExcelDesigner.psm1' } else { 'src\CwlAnalysis.psm1' }), 'New-Object -ComObject Excel\.Application -ErrorAction Stop', '[FakeXl.Rec]::Start()'),
        @($(if ($p[0] -eq 'old') { 'src\Core\ExcelCom.cs' } else { 'src\Core\CwlCore.cs' }), '(?m)^(\s*)try \{ target\.GetType\(\)\.InvokeMember\(property, BindingFlags\.SetProperty', '$1MethodInfo fake = target.GetType().GetMethod("FakeSet"); if (fake != null) { fake.Invoke(target, new object[] { property, value }); return; }$0')
    )
    foreach ($e in $edits) { $f = "$k\$($e[0])"; $t = [IO.File]::ReadAllText($f); $n = [regex]::Matches($t, $e[1]).Count; if ($n -ne 1) { throw "$f : $n matches" }; [IO.File]::WriteAllText($f, [regex]::Replace($t, $e[1], $e[2]), (New-Object Text.UTF8Encoding $true)) }
}
"PowerShell $($PSVersionTable.PSVersion) / $((Get-CimInstance Win32_OperatingSystem).Caption) / culture $((Get-Culture).Name) / ANSI $([Text.Encoding]::Default.CodePage) / TZ $((Get-TimeZone).Id)"
