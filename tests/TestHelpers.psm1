# テストで共通に使う補助関数。
Set-StrictMode -Version 2.0
$root = Split-Path -Parent $PSScriptRoot
# テストのスクリプトから製品の関数を直接呼び出せるように、グローバルに読み込む。
Import-Module (Join-Path $root 'src\ConfigManager.psm1') -Global
Import-Module (Join-Path $root 'src\AnalysisSession.psm1') -Global
Import-Module (Join-Path $PSScriptRoot 'TestFramework.psm1') -Global
if ($env:CWL_TEST_UTF8) { [Console]::OutputEncoding = [Text.Encoding]::UTF8 }

function Get-RepoRoot { return $root }

function Get-CliEncoding {
    <# CLI の標準出力の文字コード。Main.ps1 と同じ規則。 #>
    if ([Text.Encoding]::Default.CodePage -in 932, 65001) { return [Text.Encoding]::Default }
    return New-Object Text.UTF8Encoding $false
}

$script:rules = $null
function Get-TestRules {
    <# 規則のコンパイルには時間がかかるため、テストファイルごとに 1 回だけ行う。 #>
    if ($null -eq $script:rules) { $script:rules = New-CwlRuleSet (Get-CwlConfig) }
    return $script:rules
}

function Invoke-TestAnalysis {
    <# CSV を読み込み、検索・分析まで行ったセッションを返す。呼び出し側で Close-CwlSession を行う。 #>
    param([string[]]$Path, [hashtable]$Override = @{})
    $s = New-CwlSession (Get-CwlConfig -Override $Override)
    $s.Rules = Get-TestRules
    Invoke-CwlLoad $s $Path
    Invoke-CwlFilter $s
    Invoke-CwlAnalyze $s
    return $s
}

function Get-TestRecords {
    <# 読み込んだ全レコードを、読み込み順に返す。 #>
    param($Session)
    $rd = $Session.Load.Store.OpenReader()
    try { return @(for ($i = 0; $i -lt $Session.Load.Store.Count; $i++) { $rd.Read($i) }) } finally { $rd.Dispose() }
}

function Copy-TestTool {
    <# ツール一式を複製する。実行ログなどを、利用者のフォルダーに残さないため。 #>
    param([Parameter(Mandatory)][string]$Destination, [switch]$Samples)
    [void](New-Item -ItemType Directory -Path $Destination -Force)
    foreach ($x in @('src', 'config', 'docs') + $(if ($Samples) { 'samples' } else { @() })) { Copy-Item -LiteralPath (Join-Path $root $x) -Destination $Destination -Recurse }
    foreach ($x in 'Main.ps1', 'Start.bat', 'Start-CLI.bat', 'VERSION') { Copy-Item -LiteralPath (Join-Path $root $x) -Destination $Destination }
}

function Import-LogGenerator { if (-not ('CwlTest.LogGenerator' -as [type])) { Add-Type -Path (Join-Path $PSScriptRoot 'Tools\LogGenerator.cs') } }

function Get-Ticks { param([string]$Text) return [DateTimeOffset]::Parse($Text, [Globalization.CultureInfo]::InvariantCulture).UtcTicks }

Export-ModuleMember -Function Get-RepoRoot, Get-CliEncoding, Get-TestRules, Invoke-TestAnalysis, Get-TestRecords, Copy-TestTool, Import-LogGenerator, Get-Ticks
