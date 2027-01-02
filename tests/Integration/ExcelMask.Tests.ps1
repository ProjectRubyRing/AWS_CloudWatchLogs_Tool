# 提出用のマスキング。ブックの全部品・CSV・実行ログ・実行記録を調べ、伏せるべき値がどこにも残っていないことを確認する。
Set-StrictMode -Version 2.0
Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestHelpers.psm1'); Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestFramework.psm1'); Import-Module (Join-Path $PSScriptRoot 'ExcelHelpers.psm1')
if (-not (Test-ExcelInstalled)) { Describe 'Excel 出力 (マスキング)' { It 'マスキングした資料に原文が残らない' { Skip-Test 'Excel がインストールされていません' } }; Complete-Tests }
$dir = New-TestDirectory; $n = "`n"
$secrets = '192.0.2.77', 'taro.yamada@example.co.jp', 'dG9wc2VjcmV0dG9rZW4', 'A1B2C3D4E5F6SESSION', 'AKIAIOSFODNN7EXAMPLE', 'Sup3rS3cret!', 'EMP-778899', '2001:db8:85a3::7334'
$msg = @("ERROR login failed for $($secrets[1]) from $($secrets[0])", "ERROR java.lang.IllegalStateException: token $($secrets[0])${n}`tat a.B.c(B.java:1)${n}Caused by: java.io.IOException: Authorization: Bearer $($secrets[2])", "WARN JSESSIONID=$($secrets[3]) expired", "ERROR key $($secrets[4]) password=$($secrets[5])", "INFO user $($secrets[6]) traceId=1-5759e988-bd862e3fe1be46a994272793 $($secrets[7])", "=ERROR $($secrets[0])")
$rows = @(0..299 | ForEach-Object { '2026-12-26 01:{0:00}:{1:00}.000,"{2}",app-{3}/{4}' -f [Math]::Floor($_ / 60), ($_ % 60), $msg[$_ % 6].Replace('"', '""'), $secrets[0], $secrets[6] })
[void](Write-TestFile (Join-Path $dir "log_$($secrets[6]).csv") ("@timestamp,@message,@logStream${n}" + ($rows -join $n) + "${n}bad record $($secrets[1])"))
$secrets += '73925861'
[void](Write-TestFile (Join-Path $dir 'agg.csv') "bin(5m),count(*),clientIp,password${n}2026-12-26 01:00:00,3,$($secrets[0]),73925861${n}2026-12-26 01:05:00,4,$($secrets[0]),73925861")
$out = Join-Path $dir 'out'; $logs = Join-Path $dir 'logs'
$c = Get-CwlConfig -Override @{ masking = @{ enabled = $true; numbered = $true; customPatterns = @('EMP-\d+') }; search = @{ expression = "ERROR OR ""$($secrets[0])""" }; exclude = @{ rules = @(@{ field = 'message'; value = $secrets[6] }) }; correlation = @{ ids = @('1-5759e988-bd862e3fe1be46a994272793') }; csv = @{ displayed = $true; excluded = $true }; report = @{ title = "調査 $($secrets[1])" }; excel = @{ sheets = @{ guide = 'omit'; streams = 'show' } } }
$code = Invoke-CwlCli -Config $c -InputPath @($dir) -OutputPath $out -LogDirectory $logs -Quiet
$files = @(Get-ChildItem -LiteralPath $out -File)

Describe 'Excel 出力 (マスキング)' {
    It '解析エラーがあるため、部分成功 (終了コード 3) として完了する' { Assert-Equal 3 $code ((@(Get-ChildItem -LiteralPath $logs -File | ForEach-Object { Get-Content -LiteralPath $_.FullName -Encoding UTF8 }) | Where-Object { $_ -match 'ERROR ' }) -join ' / '); Assert-Equal @('.csv', '.csv', '.json', '.xlsx') @($files | ForEach-Object { $_.Extension } | Sort-Object) }
    $xlsx = @($files | Where-Object { $_.Extension -eq '.xlsx' })[0]; $pkg = Read-XlsxPackage $xlsx.FullName
    foreach ($s in $secrets) {
        It "「$s」が、ブックのどの部品にも残っていない" { foreach ($p in $pkg.Parts.Keys) { Assert-True ($pkg.Parts[$p].IndexOf($s, [StringComparison]::OrdinalIgnoreCase) -lt 0) "$p に残っています" }; foreach ($p in $pkg.Sheets.Keys) { Assert-True (-not $p.Contains($s)) $p } }.GetNewClosure()
        It "「$s」が、CSV・実行記録・実行ログ・ファイル名にも残っていない" { foreach ($f in $files + @(Get-ChildItem -LiteralPath $logs -File)) { Assert-True ([IO.File]::ReadAllText($f.FullName).IndexOf($s, [StringComparison]::OrdinalIgnoreCase) -lt 0) "$($f.Name) に残っています"; Assert-True (-not $f.Name.Contains($s)) $f.Name } }.GetNewClosure()
    }
    It 'Office の利用者名、保存先のフォルダー、Windows の利用者名が残っていない' {
        foreach ($p in $pkg.Parts.Keys) { Assert-True ($pkg.Parts[$p] -notmatch 'absPath') "$p に保存先のフォルダーが残っています"; Assert-True ($pkg.Parts[$p].IndexOf('\' + $env:USERNAME + '\', [StringComparison]::OrdinalIgnoreCase) -lt 0) $p }
        Assert-Match '<cp:lastModifiedBy>(AWS CloudWatch Logs Analysis Tool)?</cp:lastModifiedBy>|^(?!.*lastModifiedBy)' $pkg.Parts['docProps/core.xml']; $u = (Get-ItemProperty 'HKCU:\Software\Microsoft\Office\Common\UserInfo' -ErrorAction SilentlyContinue); if ($u -and $u.PSObject.Properties['UserName'] -and $u.UserName.Length -gt 1) { foreach ($p in $pkg.Parts.Keys) { Assert-True (-not $pkg.Parts[$p].Contains($u.UserName)) $p } }
    }
    It '同じ値には同じ番号を付け、対応関係を追える' { $t = $pkg.Parts['xl/sharedStrings.xml']; Assert-Match '\[IP-1\]' $t; Assert-Match '\[EMAIL-1\]' $t }
    It 'マスキングを適用したことと、完全な匿名化ではないことを資料に示す' { $t = $pkg.Parts['xl/sharedStrings.xml']; Assert-Match 'マスキング' $t; Assert-Match '完全な匿名化' $t }
    It '入力ファイルと件数は変わらない' { $b = Read-WorkbookValues $xlsx.FullName; Assert-Equal ([double]301) (Find-CellBelow $b.Sheets['01_サマリー'] '総ログ件数'); Assert-True ([IO.File]::ReadAllText((Join-Path $dir "log_$($secrets[6]).csv")).Contains($secrets[1])) }
}
Complete-Tests
