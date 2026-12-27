# 分析エンジン (src/Core/*.cs) の読み込み。
# ソースを起動時にコンパイルするため、配布物にバイナリを含めず、処理内容をすべて確認できる。
Set-StrictMode -Version 2.0

$script:CoreDir = Join-Path $PSScriptRoot 'Core'

function Test-CwlPlatform {
    <# 実行に必要な環境を確認し、問題があれば説明の一覧を返す。 #>
    $problems = New-Object 'System.Collections.Generic.List[string]'
    if ($PSVersionTable.PSVersion.Major -lt 5) {
        $problems.Add("Windows PowerShell 5.1 が必要です (現在のバージョン: $($PSVersionTable.PSVersion))。")
    }
    if ($ExecutionContext.SessionState.LanguageMode -ne 'FullLanguage') {
        $problems.Add("PowerShell が制限付きの言語モード ($($ExecutionContext.SessionState.LanguageMode)) で動作しています。組織のセキュリティポリシー (AppLocker / App Control for Business) による制限のため、本ツールは実行できません。管理者に、このフォルダーのスクリプトの実行可否を確認してください。")
    }
    if ($PSVersionTable.PSEdition -ne 'Core') {
        $release = 0
        try { $release = (Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction Stop).Release } catch { $release = 0 }
        if ($release -lt 461808) { $problems.Add('.NET Framework 4.7.2 以降が必要です。Windows 11 には 4.8 以降が標準で含まれています。') }
    }
    return , $problems.ToArray()
}

function Get-CwlCoreHash {
    param([IO.FileInfo[]]$Files)
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        $ms = New-Object IO.MemoryStream
        try {
            $enc = [Text.Encoding]::UTF8
            $header = $enc.GetBytes("v1|$($PSVersionTable.PSEdition)|$([Environment]::Version)|")
            $ms.Write($header, 0, $header.Length)
            foreach ($f in $Files) {
                $name = $enc.GetBytes($f.Name + ':')
                $ms.Write($name, 0, $name.Length)
                $bytes = [IO.File]::ReadAllBytes($f.FullName)
                $ms.Write($bytes, 0, $bytes.Length)
                $ms.WriteByte(0)
            }
            $ms.Position = 0
            return ([BitConverter]::ToString($sha.ComputeHash($ms)).Replace('-', '').ToLowerInvariant()).Substring(0, 24)
        }
        finally { $ms.Dispose() }
    }
    finally { $sha.Dispose() }
}

function Import-CwlCore {
    <# 分析エンジンを現在のプロセスに読み込む。読み込み済みなら何もしない。 #>
    if ('Cwl.Loader' -as [type]) { return }
    $problems = Test-CwlPlatform
    if ($problems.Count -gt 0) { throw ($problems -join "`n") }

    $files = @(Get-ChildItem -LiteralPath $script:CoreDir -Filter '*.cs' | Sort-Object Name)
    if ($files.Count -eq 0) { throw "分析エンジンのソースが見つかりません: $script:CoreDir" }
    $params = @{ IgnoreWarnings = $true; ErrorAction = 'Stop' }
    if ($PSVersionTable.PSEdition -eq 'Core') {
        # PowerShell 7 は補助的な互換性確認のみ。GUI 部品は読み込まない。新しい .NET で「旧形式」とされる API の警告は、対象が .NET Framework のため表示しない。
        $params.WarningAction = 'SilentlyContinue'
        $params.Path = @($files | Where-Object { $_.Name -notin 'LogGridView.cs', 'FontMetrics.cs' } | ForEach-Object { $_.FullName })
    }
    else {
        $params.Path = @($files | ForEach-Object { $_.FullName })
        $params.ReferencedAssemblies = @('System', 'System.Core', 'System.Drawing', 'System.Windows.Forms')
        # ソースの SHA-256 をキーにして一時フォルダーへコンパイル結果をキャッシュし、2 回目以降の起動を高速化する。
        # キャッシュが使えない環境 (書き込み制限・実行制御など) では、通常のインメモリコンパイルへ自動的にフォールバックする。
        $cacheDir = Join-Path ([IO.Path]::GetTempPath()) 'CwlAnalysisTool\cache'
        $tmpDll = $null
        try {
            $hash = Get-CwlCoreHash $files
            $cacheDll = Join-Path $cacheDir "CwlCore_$hash.dll"
            if (-not [IO.File]::Exists($cacheDll)) {
                [void][IO.Directory]::CreateDirectory($cacheDir)
                $tmpDll = Join-Path $cacheDir ("CwlCore_{0}_{1}.tmp.dll" -f $hash, [Guid]::NewGuid().ToString('N').Substring(0, 8))
                Add-Type @params -OutputAssembly $tmpDll
                try { [IO.File]::Move($tmpDll, $cacheDll); $tmpDll = $null }
                catch [IO.IOException] {
                    if (-not [IO.File]::Exists($cacheDll)) { throw }
                }
            }
            Add-Type -Path $cacheDll -ErrorAction Stop
            if ('Cwl.Loader' -as [type]) { return }
        }
        catch {
            Write-Verbose "分析エンジンのキャッシュ読み込みをスキップしました: $($_.Exception.Message)"
        }
        finally {
            if ($null -ne $tmpDll -and [IO.File]::Exists($tmpDll)) {
                try { [IO.File]::Delete($tmpDll) } catch { Write-Verbose $_.Exception.Message }
            }
        }
    }
    try { Add-Type @params }
    catch {
        throw "分析エンジンの読み込みに失敗しました。セキュリティソフトによる一時フォルダーへの書き込み制限や、ファイルの欠落がないか確認してください。詳細: $($_.Exception.Message)"
    }
}

Export-ModuleMember -Function Import-CwlCore, Test-CwlPlatform
