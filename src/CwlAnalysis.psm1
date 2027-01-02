# 画面以外のすべての処理: 分析エンジンの読み込み、設定、読み込みから分析までの流れ、証跡、観測事項、Excel / CSV の出力、CLI。
# 画面 (Gui.psm1) と Main.ps1 から使う。処理のまとまりごとに #region で区切り、使われる側を先に並べている。
Set-StrictMode -Version 2.0

#region CwlCore
# 分析エンジン (src/Core/*.cs) の読み込み。
# ソースを起動時にコンパイルするため、配布物にバイナリを含めず、処理内容をすべて確認できる。

$script:CoreDir = Join-Path $PSScriptRoot 'Core'
# 画面の部品を使うソースは、PowerShell 7 では読み込まないため分けている。
$script:CoreSources = @('CwlCore.cs', 'CwlCoreGui.cs')

function Test-CwlPlatform {
    <#
      実行に必要な環境を確認し、問題があれば説明の一覧を返す。
      制限付きの言語モードでも最後まで動くように、New-Object とメソッドの呼び出しを使わない。
      CallerLanguageMode は呼び出し元の言語モード。ファイルごとに許可が異なると、このモジュールとは違うことがある。
    #>
    param([string]$CallerLanguageMode = 'FullLanguage')
    $problems = @()
    if ($PSVersionTable.PSVersion.Major -lt 5) {
        $problems += "Windows PowerShell 5.1 が必要です (現在のバージョン: $($PSVersionTable.PSVersion))。"
    }
    $languageMode = [string]$ExecutionContext.SessionState.LanguageMode
    if ($languageMode -eq 'FullLanguage') { $languageMode = $CallerLanguageMode }
    if ($languageMode -ne 'FullLanguage') {
        $problems += "PowerShell が制限付きの言語モード ($languageMode) で動作しています。組織のセキュリティポリシー (AppLocker / App Control for Business) による制限のため、本ツールは実行できません。管理者に、このフォルダーのスクリプトの実行可否を確認してください。"
    }
    if ($PSVersionTable.PSEdition -ne 'Core') {
        $release = 0
        try { $release = (Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction Stop).Release } catch { $release = 0 }
        if ($release -lt 461808) { $problems += '.NET Framework 4.7.2 以降が必要です。Windows 11 には 4.8 以降が標準で含まれています。' }
    }
    return , $problems
}

function Get-CwlCacheDirectory {
    <# 分析エンジンのコンパイル結果を置くフォルダー。設定 performance.tempDirectory の影響を受けない (設定を読み込む前に使うため)。 #>
    return Join-Path ([IO.Path]::GetTempPath()) 'CwlAnalysisTool\cache'
}

function Get-CwlStreamHash {
    <# 実行記録には SHA-256 の全桁を使い、キャッシュのファイル名には先頭 24 桁を使う。 #>
    param([IO.Stream]$Stream)
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return [BitConverter]::ToString($sha.ComputeHash($Stream)).Replace('-', '').ToLowerInvariant() }
    finally { $sha.Dispose() }
}

function Get-CwlCoreHash {
    param([IO.FileInfo[]]$Files)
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
        return (Get-CwlStreamHash $ms).Substring(0, 24)
    }
    finally { $ms.Dispose() }
}

function Get-CwlCacheKey {
    param([string]$Path)
    $fs = New-Object IO.FileStream $Path, 'Open', 'Read', 'Read, Delete'
    try { return (Get-CwlStreamHash $fs).Substring(0, 24) }
    finally { $fs.Dispose() }
}

function Find-CwlCoreCache {
    <#
      壊れていないキャッシュのパスを返す。なければ何も返さない。
      ファイル名の末尾にある内容のハッシュと、実際の内容を比べる。読み込んで確かめる方法では、処理の一部だけが壊れたものを見つけられない。
      壊れたものは消す。消せなくても、作り直したものは別の名前になるため支障はない。
    #>
    param([string]$Directory, [string]$SourceKey)
    if (-not [IO.Directory]::Exists($Directory)) { return }
    foreach ($path in [IO.Directory]::GetFiles($Directory, "CwlCore_${SourceKey}_*.dll")) {
        # 別のプロセスがコンパイルしている途中のファイル (.tmp.dll) には触れない。
        $m = [regex]::Match([IO.Path]::GetFileName($path), '^CwlCore_[0-9a-f]{24}_([0-9a-f]{24})\.dll$')
        if (-not $m.Success) { continue }
        # 一時的に読み取れないだけのものは、壊れたとはみなさない。
        try { $broken = (Get-CwlCacheKey $path) -ne $m.Groups[1].Value } catch { $broken = $false }
        if (-not $broken) { return $path }
        try { [IO.File]::Delete($path) } catch { Write-Verbose "壊れたキャッシュを削除できません: $($_.Exception.Message)" }
    }
}

function Test-CwlAnsiText {
    <# Windows の既定の文字コード (ANSI) で表せる文字だけの文字列なら $true。 #>
    param([string]$Text, [Text.Encoding]$Encoding = [Text.Encoding]::Default)
    return [string]::Equals($Encoding.GetString($Encoding.GetBytes($Text)), $Text, [StringComparison]::Ordinal)
}

function New-CwlCompilerDirectory {
    <#
      C# のコンパイラが使える名前の、専用の一時フォルダーを作ってパスを返す。作れなければ何も返さない。
      ほかの利用者と共有する場所にも作るため、名前を毎回変え、ほかの利用者が読み書きできない権限にする。
    #>
    param([string[]]$Parent = @($(if ($env:LOCALAPPDATA) { "$env:LOCALAPPDATA\Temp" }), "$env:SystemRoot\Temp", $env:ProgramData))
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    try { $user = $identity.User } finally { $identity.Dispose() }
    $acl = New-Object Security.AccessControl.DirectorySecurity
    $acl.SetAccessRuleProtection($true, $false)
    # 利用者のほかは、SYSTEM と Administrators だけに許可する (強制終了で残ったものを、Windows の掃除で消せるようにするため)。
    foreach ($sid in $user, (New-Object Security.Principal.SecurityIdentifier 'S-1-5-18'), (New-Object Security.Principal.SecurityIdentifier 'S-1-5-32-544')) {
        $acl.AddAccessRule((New-Object Security.AccessControl.FileSystemAccessRule $sid, 'FullControl', 'ContainerInherit, ObjectInherit', 'None', 'Allow'))
    }
    foreach ($p in $Parent) {
        if (-not $p -or -not (Test-CwlAnsiText $p) -or -not [IO.Directory]::Exists($p)) { continue }
        $dir = Join-Path $p ('CwlAnalysisTool_' + [Guid]::NewGuid().ToString('N'))
        try { [void][IO.Directory]::CreateDirectory($dir, $acl); return $dir }
        catch { Write-Verbose "コンパイル用の一時フォルダーを作れません: $($_.Exception.Message)" }
    }
}

function Get-CwlShortTempPath {
    <# 新たにフォルダーを作らず、同じ一時フォルダーを ANSI で表せる短い名前で参照する。 #>
    param([string]$Path)
    $fs = $folder = $null
    try {
        $fs = New-Object -ComObject Scripting.FileSystemObject -ErrorAction Stop
        $folder = $fs.GetFolder($Path)
        $short = [string]$folder.ShortPath
        if ($short -and (Test-CwlAnsiText $short) -and [IO.Directory]::Exists($short)) { return $short }
    }
    catch { Write-Verbose "一時フォルダーの短い名前を取得できません: $($_.Exception.Message)" }
    finally {
        if ($null -ne $folder) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($folder) }
        if ($null -ne $fs) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($fs) }
    }
}

function Add-CwlType {
    <#
      C# のソースをコンパイルして読み込む。引数は Add-Type と同じものをハッシュテーブルで渡す。
      Windows PowerShell 5.1 のコンパイラ (csc.exe) は、環境変数 TMP / TEMP を ANSI で読む。ANSI で表せない文字
      (日本語版以外の Windows での日本語、日本語版での「鷗」など) があるとコンパイルに失敗するため、その間だけ ANSI で表せるパスに切り替える。
      ソースと出力先のパスには、この制限はない。
    #>
    param([Parameter(Mandatory)][hashtable]$Parameter)
    $temp = @($env:TMP, $env:TEMP, $env:USERPROFILE | Where-Object { $_ }) | Select-Object -First 1
    $dir = $created = $null
    if ($PSVersionTable.PSEdition -ne 'Core' -and -not (Test-CwlAnsiText $temp)) {
        $dir = Get-CwlShortTempPath $temp
        if (-not $dir) { $created = New-CwlCompilerDirectory; $dir = $created }
    }
    if (-not $dir) { Add-Type @Parameter; return }
    $old = $env:TMP, $env:TEMP
    try { $env:TMP = $dir; $env:TEMP = $dir; Add-Type @Parameter }
    finally {
        $env:TMP, $env:TEMP = $old
        # 短い名前は既存の一時フォルダー自身を指す。削除対象は今回新規に作ったものだけ。
        if ($created) {
            try { [IO.Directory]::Delete($created, $true) } catch { Write-Verbose "コンパイル用の一時フォルダーを削除できません: $($_.Exception.Message)" }
        }
    }
}

function Import-CwlCore {
    <# 分析エンジンを現在のプロセスに読み込む。読み込み済みなら何もしない。 #>
    if ('Cwl.Loader' -as [type]) { return }
    $problems = Test-CwlPlatform
    if ($problems.Count -gt 0) { throw ($problems -join "`n") }

    # 以前の版のソースが同じフォルダーに残っていても二重に読み込まないように、名前を指定する。
    $files = @(foreach ($name in $script:CoreSources) { Get-Item -LiteralPath (Join-Path $script:CoreDir $name) -ErrorAction SilentlyContinue })
    if ($files.Count -ne $script:CoreSources.Count) { throw "分析エンジンのソースが見つかりません: $script:CoreDir" }
    $params = @{ IgnoreWarnings = $true; ErrorAction = 'Stop' }
    if ($PSVersionTable.PSEdition -eq 'Core') {
        # PowerShell 7 は補助的な互換性確認のみ。GUI 部品は読み込まない。新しい .NET で「旧形式」とされる API の警告は、対象が .NET Framework のため表示しない。
        $params.WarningAction = 'SilentlyContinue'
        $params.Path = @($files | Where-Object { $_.Name -ne 'CwlCoreGui.cs' } | ForEach-Object { $_.FullName })
    }
    else {
        $params.Path = @($files | ForEach-Object { $_.FullName })
        $params.ReferencedAssemblies = @('System', 'System.Core', 'System.Drawing', 'System.Windows.Forms')
        # コンパイル結果を「CwlCore_ソースのハッシュ_DLL のハッシュ.dll」の名前で一時フォルダーへキャッシュし、2 回目以降の起動を高速化する。
        # キャッシュが使えない環境 (書き込み制限・実行制御など) では、通常のインメモリコンパイルへ自動的にフォールバックする。
        $cacheDir = Get-CwlCacheDirectory
        $tmpDll = $null
        try {
            $hash = Get-CwlCoreHash $files
            $cacheDll = Find-CwlCoreCache $cacheDir $hash
            if (-not $cacheDll) {
                [void][IO.Directory]::CreateDirectory($cacheDir)
                $tmpDll = Join-Path $cacheDir ("CwlCore_{0}_{1}.tmp.dll" -f $hash, [Guid]::NewGuid().ToString('N').Substring(0, 8))
                Add-CwlType ($params + @{ OutputAssembly = $tmpDll })
                # コンパイルしている間に別のプロセスが作り終えていれば、それを使う。
                $cacheDll = Find-CwlCoreCache $cacheDir $hash
                if (-not $cacheDll) {
                    $cacheDll = Join-Path $cacheDir "CwlCore_${hash}_$(Get-CwlCacheKey $tmpDll).dll"
                    [IO.File]::Move($tmpDll, $cacheDll); $tmpDll = $null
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
    try { Add-CwlType $params }
    catch {
        throw "分析エンジンの読み込みに失敗しました。セキュリティソフトによる一時フォルダーへの書き込み制限や、ファイルの欠落がないか確認してください。詳細: $($_.Exception.Message)"
    }
}

# 実行環境が要件を満たさない場合は読み込まない。Main.ps1 が Test-CwlPlatform の説明を表示して終了する。
if ((Test-CwlPlatform).Count -eq 0) { Import-CwlCore }

#endregion

#region ConfigManager
# 設定の読み込み・統合・検証と、分析エンジンの設定オブジェクトへの変換。

$script:ToolRoot = Split-Path -Parent $PSScriptRoot
$script:ConfigDir = Join-Path $script:ToolRoot 'config'

# 項目名を自由に決められる設定。未知の項目としての警告を出さない。
$script:FreeForm = @('input.columnAliases', 'input.mapping', 'input.metricColumns', 'metricThresholds')

$script:ZoneAliases = @{
    'jst' = 'Tokyo Standard Time'; 'asia/tokyo' = 'Tokyo Standard Time'; 'japan' = 'Tokyo Standard Time'
    'utc' = 'UTC'; 'gmt' = 'UTC'; 'z' = 'UTC'; 'etc/utc' = 'UTC'
    'asia/singapore' = 'Singapore Standard Time'; 'asia/seoul' = 'Korea Standard Time'; 'asia/shanghai' = 'China Standard Time'; 'asia/hong_kong' = 'China Standard Time'
    'asia/kolkata' = 'India Standard Time'; 'australia/sydney' = 'AUS Eastern Standard Time'
    'europe/london' = 'GMT Standard Time'; 'europe/paris' = 'Romance Standard Time'; 'europe/berlin' = 'W. Europe Standard Time'
    'america/new_york' = 'Eastern Standard Time'; 'america/chicago' = 'Central Standard Time'; 'america/denver' = 'Mountain Standard Time'; 'america/los_angeles' = 'Pacific Standard Time'
}

function Get-CwlToolRoot { return $script:ToolRoot }

function Get-CwlVersion {
    $path = Join-Path $script:ToolRoot 'VERSION'
    if (Test-Path -LiteralPath $path) { return ([IO.File]::ReadAllText($path)).Trim() }
    return '0.0.0'
}

function Read-CwlJson {
    param([Parameter(Mandatory)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw (New-Object Cwl.CwlException 'CONFIG', "設定ファイルが見つかりません: $Path") }
    $text = [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8)
    return , [Cwl.JsonTree]::Parse($text, [IO.Path]::GetFileName($Path))
}

function Write-CwlJson {
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)]$Value)
    [IO.File]::WriteAllText($Path, ([Cwl.JsonTree]::Write($Value) + "`n"), (New-Object Text.UTF8Encoding $false))
}

function Copy-CwlValue {
    param($Value)
    if ($Value -is [Collections.IDictionary]) {
        $d = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([StringComparer]::OrdinalIgnoreCase)
        foreach ($k in $Value.Keys) { $d[[string]$k] = Copy-CwlValue $Value[$k] }
        return $d
    }
    if ($Value -is [Collections.IList] -and $Value -isnot [string]) {
        $l = New-Object 'System.Collections.Generic.List[object]'
        foreach ($x in $Value) { $l.Add((Copy-CwlValue $x)) }
        return , $l.ToArray()
    }
    return $Value
}

function Merge-CwlConfig {
    <# Override の値を Base に重ねる。Base にない項目名は誤記の可能性があるため Warnings に記録する。 #>
    param([Parameter(Mandatory)]$Base, $Override, [string]$Prefix = '', $Warnings)
    if ($null -eq $Override) { return }
    foreach ($key in @($Override.Keys)) {
        $name = if ($Prefix) { "$Prefix.$key" } else { [string]$key }
        $value = $Override[$key]
        if (-not $Base.ContainsKey([string]$key)) {
            if (($script:FreeForm -notcontains $Prefix) -and $key -ne 'description' -and $null -ne $Warnings) { $Warnings.Add("設定項目「$name」は認識できないため無視しました。") }
            if ($script:FreeForm -contains $Prefix) { $Base[[string]$key] = Copy-CwlValue $value }
            continue
        }
        $current = $Base[[string]$key]
        if ($current -is [Collections.IDictionary]) {
            if ($value -isnot [Collections.IDictionary]) { throw (New-Object Cwl.CwlException 'CONFIG', "設定項目「$name」には { } で囲んだ設定を指定してください。") }
            if ($script:FreeForm -contains $name) { foreach ($k in $value.Keys) { $current[[string]$k] = Copy-CwlValue $value[$k] } }
            else { Merge-CwlConfig -Base $current -Override $value -Prefix $name -Warnings $Warnings }
            continue
        }
        $isList = $current -is [Collections.IList] -and $current -isnot [string]
        if ($isList) { $Base[[string]$key] = Copy-CwlValue @($value); continue }
        if ($current -is [bool] -and $value -isnot [bool]) { throw (New-Object Cwl.CwlException 'CONFIG', "設定項目「$name」には true または false を指定してください (指定値: $value)。") }
        if (($current -is [long] -or $current -is [double]) -and ($value -isnot [ValueType] -or $value -is [bool])) { throw (New-Object Cwl.CwlException 'CONFIG', "設定項目「$name」には数値を指定してください (指定値: $value)。") }
        if ($current -is [string] -and $null -eq $value) { $value = '' }
        if ($current -is [string] -and ($value -is [Collections.IDictionary] -or ($value -is [Collections.IList] -and $value -isnot [string]))) { throw (New-Object Cwl.CwlException 'CONFIG', "設定項目「$name」には文字列を指定してください。") }
        $Base[[string]$key] = $value
    }
}

function Get-CwlConfig {
    <# 既定値に、設定ファイルと個別の上書きを重ねた設定を返す。 #>
    param([string]$Path, $Override, $Warnings)
    if ($null -eq $Warnings) { $Warnings = New-Object 'System.Collections.Generic.List[string]' }
    # Parse は毎回新しい辞書・配列を作るため、既定値の再帰コピーは不要。
    $config = Read-CwlJson (Join-Path $script:ConfigDir 'default.json')
    if ($Path) {
        $user = Read-CwlJson $Path
        if ($user -isnot [Collections.IDictionary]) { throw (New-Object Cwl.CwlException 'CONFIG', "設定ファイルの最上位は { } で囲んでください: $Path") }
        Merge-CwlConfig -Base $config -Override $user -Warnings $Warnings
    }
    if ($Override) { Merge-CwlConfig -Base $config -Override $Override -Warnings $Warnings }
    Assert-CwlConfig $config
    return $config
}

function Assert-CwlConfig {
    param($Config)
    function Check([string]$Name, $Value, [string[]]$Allowed) {
        if ($Allowed -notcontains ([string]$Value).ToLowerInvariant()) { throw (New-Object Cwl.CwlException 'CONFIG', "設定項目「$Name」の値「$Value」は指定できません。指定できる値: $($Allowed -join ' / ')") }
    }
    function Range([string]$Name, $Value, [double]$Min, [double]$Max) {
        $v = [double]$Value
        if ([double]::IsNaN($v) -or [double]::IsInfinity($v) -or $v -lt $Min -or $v -gt $Max) { throw (New-Object Cwl.CwlException 'CONFIG', "設定項目「$Name」の値 $Value は範囲外です ($Min ～ $Max)。") }
    }
    function CountRange([string]$Name, $Value, [int]$Min, [int]$Max = [int]::MaxValue) {
        Range $Name $Value $Min $Max
        if ([double]$Value % 1 -ne 0) { throw (New-Object Cwl.CwlException 'CONFIG', "設定項目「$Name」には整数を指定してください。") }
    }
    Check 'input.fieldCountPolicy' $Config.input.fieldCountPolicy @('error', 'lenient')
    Check 'input.labelBy' $Config.input.labelBy @('file', 'folder')
    Check 'input.kind' $Config.input.kind @('auto', 'log', 'aggregate')
    Check 'input.epochUnit' $Config.input.epochUnit @('auto', 'seconds', 'milliseconds', 'microseconds', 'nanoseconds')
    Check 'dedup' $Config.dedup @('none', 'byid', 'acrossfiles', 'all')
    Check 'analysis.target' $Config.analysis.target @('population', 'displayed')
    Check 'analysis.percentileMethod' $Config.analysis.percentileMethod @('inclusive', 'nearestrank')
    Check 'search.withinGroup' $Config.search.withinGroup @('and', 'or')
    Check 'search.betweenGroups' $Config.search.betweenGroups @('and', 'or')
    Check 'excel.overflow' $Config.excel.overflow @('files', 'csv')
    foreach ($k in $Config.excel.sheets.Keys) { Check "excel.sheets.$k" $Config.excel.sheets[$k] @('show', 'hide', 'omit') }
    CountRange 'excel.maxRowsPerSheet' $Config.excel.maxRowsPerSheet 100 1048000
    CountRange 'excel.maxRowsPerWorkbook' $Config.excel.maxRowsPerWorkbook 100 5000000
    CountRange 'excel.cellLimit' $Config.excel.cellLimit 200 32766
    Range 'analysis.intervalSeconds' $Config.analysis.intervalSeconds 0 31536000
    if ([double]$Config.analysis.intervalSeconds % 1 -ne 0) { throw (New-Object Cwl.CwlException 'CONFIG', "集計間隔は 1 秒単位で指定してください (指定値: $($Config.analysis.intervalSeconds) 秒)。") }
    foreach ($k in $Config.metricThresholds.Keys) { if ($Config.metricThresholds[$k] -isnot [ValueType] -or $Config.metricThresholds[$k] -is [bool]) { throw (New-Object Cwl.CwlException 'CONFIG', "設定項目「metricThresholds.$k」には数値を指定してください。") }; Range "metricThresholds.$k" $Config.metricThresholds[$k] 0 1e12 }
    CountRange 'analysis.maxBuckets' $Config.analysis.maxBuckets 10 500000
    CountRange 'analysis.topErrors' $Config.analysis.topErrors 1
    CountRange 'analysis.topExceptions' $Config.analysis.topExceptions 0
    CountRange 'analysis.slowRecords' $Config.analysis.slowRecords 0
    CountRange 'anomaly.minCount' $Config.anomaly.minCount 1
    CountRange 'anomaly.maxGaps' $Config.anomaly.maxGaps 1
    CountRange 'correlation.groups' $Config.correlation.groups 0
    CountRange 'correlation.recordsPerGroup' $Config.correlation.recordsPerGroup 0
    Range 'anomaly.concentrationShare' $Config.anomaly.concentrationShare 0 1
    Range 'anomaly.errorRateThreshold' $Config.anomaly.errorRateThreshold 0 100
    Range 'anomaly.errorCountThreshold' $Config.anomaly.errorCountThreshold 0 ([int]::MaxValue)
    Range 'analysis.continuationGapSeconds' $Config.analysis.continuationGapSeconds 0 ([TimeSpan]::MaxValue.TotalSeconds - 1)
    Range 'correlation.windowSeconds' $Config.correlation.windowSeconds 0 ([DateTime]::MaxValue.Ticks / [TimeSpan]::TicksPerSecond)
    foreach ($k in 'gapMinSeconds', 'gapFactor', 'zScore', 'iqrFactor', 'movingRatio') { Range "anomaly.$k" $Config.anomaly[$k] 0 ([double]::MaxValue) }
    CountRange 'search.regexTimeoutMs' $Config.search.regexTimeoutMs 10 60000
    CountRange 'search.maxRegexTimeouts' $Config.search.maxRegexTimeouts 1 100000
    CountRange 'input.maxRecordChars' $Config.input.maxRecordChars 1024 268435456
    CountRange 'anomaly.movingWindow' $Config.anomaly.movingWindow 2 1000
    CountRange 'anomaly.minBuckets' $Config.anomaly.minBuckets 4 100000
    CountRange 'performance.degreeOfParallelism' $Config.performance.degreeOfParallelism 0 64
    CountRange 'logging.keepDays' $Config.logging.keepDays 0 36500
}

function Resolve-CwlTimeZone {
    <# Windows のタイムゾーン ID、代表的な IANA 名、JST / UTC などの略称から TimeZoneInfo を得る。 #>
    param([Parameter(Mandatory)][string]$Id)
    $key = [Cwl.TimestampParser]::NormalizeDigits($Id.Trim()).Replace('：', ':')
    if ($script:ZoneAliases.ContainsKey($key.ToLowerInvariant())) { $key = $script:ZoneAliases[$key.ToLowerInvariant()] }
    if ($key -eq 'UTC') { return [TimeZoneInfo]::Utc }
    $m = [regex]::Match($key, '^(?:UTC|GMT)?\s*(?<s>[+-])(?<h>\d{1,2})(?::?(?<m>\d{2}))?$', 'IgnoreCase')
    if ($m.Success) {
        $minPart = if ($m.Groups['m'].Success) { [int]$m.Groups['m'].Value } else { 0 }
        $minutes = [int]$m.Groups['h'].Value * 60 + $minPart
        if ($m.Groups['s'].Value -eq '-') { $minutes = - $minutes }
        if ($minPart -lt 60 -and [Math]::Abs($minutes) -le 840) {
            $name = 'UTC{0}{1:00}:{2:00}' -f $m.Groups['s'].Value, [Math]::Floor([Math]::Abs($minutes) / 60), ([Math]::Abs($minutes) % 60)
            return [TimeZoneInfo]::CreateCustomTimeZone($name, [TimeSpan]::FromMinutes($minutes), $name, $name)
        }
    }
    try { return [TimeZoneInfo]::FindSystemTimeZoneById($key) }
    catch { throw (New-Object Cwl.CwlException 'TIMEZONE', "タイムゾーン「$Id」を認識できません。Tokyo Standard Time、UTC、+09:00 などを指定してください。") }
}

function ConvertTo-CwlTicks {
    <#
      利用者が指定した日時を UTC の Ticks に変換する。オフセットのない日時は表示タイムゾーンの時刻とみなす。
      日付だけを終了に指定した場合は、その日の終わりまでを含める。
    #>
    param([Parameter(Mandatory)][string]$Text, [Parameter(Mandatory)][TimeZoneInfo]$Zone, [switch]$End, [string]$Name = '日時')
    $parser = New-Object Cwl.TimestampParser $Zone, ([Cwl.EpochUnit]::Auto), $null
    [long]$ticks = 0; $kind = [Cwl.TsKind]::None; [string]$reason = $null
    if (-not $parser.TryParse($Text, [ref]$ticks, [ref]$kind, [ref]$reason)) { throw (New-Object Cwl.CwlException 'TIME', "$Name「$Text」を解釈できません: $reason") }
    if ($End -and [Cwl.TimestampParser]::IsDateOnly($Text)) {
        $clock = New-Object Cwl.DisplayClock $Zone
        $date = $clock.ToLocal($ticks).Date
        # 最大日には翌日がない。UTC に換算できる範囲でその日の末尾まで含める。
        if ($date -eq [DateTime]::MaxValue.Date) {
            $offset = $Zone.GetUtcOffset([DateTime]::MaxValue).Ticks
            return [DateTime]::MaxValue.Ticks - [Math]::Max([long]0, $offset)
        }
        $local = $date.AddDays(1)
        [long]$next = 0
        if ($parser.TryParse($local.ToString('yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture), [ref]$next, [ref]$kind, [ref]$reason)) { return $next - 1 }
        # 翌日の午前 0 時が夏時間への切り替えで存在しない場合。
        $last = $local.AddTicks(-1)
        if ($Zone.IsInvalidTime($last)) { throw (New-Object Cwl.CwlException 'TIME', "$Name「$Text」の日付の末尾を特定できません。") }
        return $last.Ticks - $Zone.GetUtcOffset($last).Ticks
    }
    return $ticks
}

function ConvertTo-CwlTimeOfDay {
    param([Parameter(Mandatory)][string]$Text, [string]$Name = '時刻')
    $value = [Cwl.TimestampParser]::NormalizeDigits($Text.Trim()).Replace('：', ':')
    $m = [regex]::Match($value, '^(?<h>\d{1,2}):(?<m>\d{2})(?::(?<s>\d{2})(?:[.,](?<f>\d{1,7}))?)?$')
    if (-not $m.Success) { throw (New-Object Cwl.CwlException 'TIME', "$Name「$Text」を解釈できません。HH:mm、HH:mm:ss、HH:mm:ss.fff の形で指定してください。") }
    $h = [int]$m.Groups['h'].Value; $mi = [int]$m.Groups['m'].Value; $s = 0; [long]$f = 0
    if ($m.Groups['s'].Success) { $s = [int]$m.Groups['s'].Value }
    if ($m.Groups['f'].Success) { $f = [long]$m.Groups['f'].Value.PadRight(7, '0') }
    if ($h -gt 24 -or $mi -gt 59 -or $s -gt 59 -or ($h -eq 24 -and ($mi -gt 0 -or $s -gt 0 -or $f -gt 0))) { throw (New-Object Cwl.CwlException 'TIME', "$Name「$Text」は存在しない時刻です。") }
    return [long]$h * [TimeSpan]::TicksPerHour + [long]$mi * [TimeSpan]::TicksPerMinute + [long]$s * [TimeSpan]::TicksPerSecond + $f
}

function Get-CwlField {
    <# 項目がなければ既定値を返す。配列は要素に分解して返すため、呼び出し側は @( ) で受ける。 #>
    param($Map, [string]$Name, $Default)
    if ($Map -is [Collections.IDictionary] -and $Map.ContainsKey($Name) -and $null -ne $Map[$Name]) { return $Map[$Name] }
    return $Default
}

function New-CwlRuleSet {
    <# 設定ファイルの分析プリセット・識別子・性能指標・ログレベル規則を分析エンジンの形式へ変換する。 #>
    param([Parameter(Mandatory)]$Config, [string]$Directory = $script:ConfigDir)
    $rules = New-Object Cwl.RuleSet
    $p = Read-CwlJson (Join-Path $Directory 'analysis-presets.json')
    foreach ($x in @(Get-CwlField $p 'presets' @())) {
        if ((Get-CwlField $x 'enabled' $true) -eq $false) { continue }
        $r = New-Object Cwl.PresetRule
        $r.Id = [string]$x.id; $r.Name = [string]$x.name; $r.Category = [string](Get-CwlField $x 'category' '')
        $r.Kind = [string](Get-CwlField $x 'kind' 'error'); $r.Note = [string](Get-CwlField $x 'note' ''); $r.Pattern = [string](Get-CwlField $x 'pattern' '')
        $r.Keywords = [string[]]@(Get-CwlField $x 'keywords' @())
        $rules.Presets.Add($r)
    }
    foreach ($x in @(Get-CwlField $p 'identifiers' @())) {
        $r = New-Object Cwl.IdRule
        $r.Id = [string]$x.id; $r.Name = [string]$x.name; $r.Pattern = [string](Get-CwlField $x 'pattern' '')
        $r.Names = [string[]]@(Get-CwlField $x 'names' @()); $r.Hints = [string[]]@(Get-CwlField $x 'hints' @())
        $rules.IdRules.Add($r)
    }
    foreach ($x in @(Get-CwlField $p 'metrics' @())) {
        $r = New-Object Cwl.MetricRule
        $r.Id = [string]$x.id; $r.Name = [string]$x.name; $r.Category = [string](Get-CwlField $x 'category' '')
        $r.Names = [string[]]@(Get-CwlField $x 'names' @()); $r.Patterns = [string[]]@(Get-CwlField $x 'patterns' @()); $r.Hints = [string[]]@(Get-CwlField $x 'hints' @())
        $r.DefaultUnit = [string](Get-CwlField $x 'defaultUnit' 'ms'); $r.IsTime = [bool](Get-CwlField $x 'isTime' $true); $r.Unit = [string](Get-CwlField $x 'unit' 'ms')
        $r.DefaultThreshold = [double](Get-CwlField $x 'threshold' 0)
        $rules.Metrics.Add($r)
    }
    foreach ($x in @(Get-CwlField $p 'streamPatterns' @())) { $rules.StreamPatterns.Add([string]$x) }
    $cont = [string](Get-CwlField $p 'continuationPattern' '')
    if ($cont) { $rules.ContinuationPattern = $cont }

    $l = Read-CwlJson (Join-Path $Directory 'log-level-rules.json')
    foreach ($x in @(Get-CwlField $l 'rules' @())) {
        if ((Get-CwlField $x 'enabled' $true) -eq $false) { continue }
        $r = New-Object Cwl.LevelRule
        $r.Id = [string]$x.id; $r.Name = [string]$x.name; $r.Pattern = [string]$x.pattern
        $r.IgnoreCase = [bool](Get-CwlField $x 'ignoreCase' $false); $r.FixedLevel = [string](Get-CwlField $x 'level' ''); $r.Confidence = [string](Get-CwlField $x 'confidence' '中')
        $rules.LevelRules.Add($r)
    }
    $rules.Validate()
    return $rules
}

function Get-CwlContainerRoles {
    param([string]$Directory = $script:ConfigDir)
    $p = Read-CwlJson (Join-Path $Directory 'analysis-presets.json')
    $list = New-Object 'System.Collections.Generic.List[Cwl.ContainerRole]'
    foreach ($x in @(Get-CwlField $p 'containerRoles' @())) { $c = New-Object Cwl.ContainerRole; $c.Role = [string]$x.role; $c.Pattern = [string]$x.pattern; $list.Add($c) }
    return , $list
}

function New-CwlNormalizationRules {
    param([string]$Directory = $script:ConfigDir)
    $set = New-Object Cwl.NormalizationRuleSet
    $n = Read-CwlJson (Join-Path $Directory 'normalization-rules.json')
    foreach ($x in @(Get-CwlField $n 'protect' @())) { $set.Protect.Add([string]$x) }
    foreach ($x in @(Get-CwlField $n 'rules' @())) {
        $r = New-Object Cwl.NormalizationRule
        $r.Id = [string]$x.id; $r.Name = [string]$x.name; $r.Pattern = [string]$x.pattern; $r.Replacement = [string]$x.replacement
        $r.IgnoreCase = [bool](Get-CwlField $x 'ignoreCase' $false); $r.Enabled = [bool](Get-CwlField $x 'enabled' $true)
        $set.Rules.Add($r)
    }
    $set.Validate()
    return $set
}

function New-CwlMasker {
    <# マスキングが無効なら $null を返す。 #>
    param([Parameter(Mandatory)]$Config, [string]$Directory = $script:ConfigDir)
    if (-not $Config.masking.enabled) { return $null }
    $rules = New-Object 'System.Collections.Generic.List[Cwl.MaskRule]'
    $i = 0
    foreach ($x in @($Config.masking.customPatterns)) {
        if ([string]::IsNullOrWhiteSpace([string]$x)) { continue }
        $i++
        $r = New-Object Cwl.MaskRule
        $r.Id = "custom$i"; $r.Name = "利用者指定 $i"; $r.Label = "CUSTOM$i"; $r.Pattern = [string]$x
        $rules.Add($r)
    }
    $m = Read-CwlJson (Join-Path $Directory 'masking-rules.json')
    foreach ($x in @(Get-CwlField $m 'rules' @())) {
        $r = New-Object Cwl.MaskRule
        $r.Id = [string]$x.id; $r.Name = [string]$x.name; $r.Pattern = [string]$x.pattern; $r.Label = [string]$x.label; $r.Enabled = [bool](Get-CwlField $x 'enabled' $true)
        $rules.Add($r)
    }
    return New-Object Cwl.Masker $rules, ([bool]$Config.masking.numbered), 2000
}

function Get-CwlExcelDesign {
    param([string]$Directory = $script:ConfigDir)
    return Read-CwlJson (Join-Path $Directory 'excel-design.json')
}

#endregion

#region AnalysisSession
# 読み込み → フィルタ → 分析の流れを、GUI と CLI の両方から同じ手順で実行するための層。
# 設定 (辞書) を分析エンジンの設定オブジェクトへ変換し、結果を 1 つの「セッション」にまとめる。

$script:DedupLabels = @{ none = '検出のみ (除外しない)'; byid = 'イベント ID / @ptr が一致するものを除外'; acrossfiles = 'ID 一致と、別ファイル間で内容が一致するものを除外'; all = '同一ファイル内の繰り返しも含めてすべて除外' }

function New-CwlSession {
    <# Progress は GUI と共有する進捗オブジェクト (省略時は新規作成)。 #>
    param([Parameter(Mandatory)]$Config, $Progress)
    if ($null -eq $Progress) { $Progress = New-Object Cwl.ProgressState }
    return [pscustomobject]@{
        Config       = $Config
        Progress     = $Progress
        Rules        = $null
        Load         = $null
        Filter       = $null
        Analysis     = $null
        DisplayZone  = (Resolve-CwlTimeZone $Config.display.timeZone)
        InputZone    = $null
        InputZoneAssumed = $true
        Warnings     = (New-Object 'System.Collections.Generic.List[string]')
        StartedAt    = (Get-Date)
        LoadSeconds  = 0.0
        FilterSeconds = 0.0
        AnalyzeSeconds = 0.0
        Output       = $null
        Masker       = $null   # この実行のすべての出力で共有する (番号付きの置き換えを、資料・CSV・実行記録でそろえるため)
        MaskerKey    = ''
    }
}

function Close-CwlSession {
    param($Session)
    if ($null -ne $Session -and $null -ne $Session.Load) { $Session.Load.Dispose(); $Session.Load = $null }
}

function Get-CwlTempDirectory {
    param([Parameter(Mandatory)]$Config)
    $dir = [string]$Config.performance.tempDirectory
    if ([string]::IsNullOrWhiteSpace($dir)) { $dir = Join-Path ([IO.Path]::GetTempPath()) 'CwlAnalysisTool' }
    return $dir
}

function Clear-CwlTempDirectory {
    <# 過去の異常終了で残った一時ファイルや古いキャッシュを消す。使用中のファイルは残す。 #>
    param([Parameter(Mandatory)]$Config)
    $dir = Get-CwlTempDirectory $Config
    if (Test-Path -LiteralPath $dir -PathType Container) {
        foreach ($f in @(Get-ChildItem -LiteralPath $dir -Filter 'cwl_*.tmp' -File -ErrorAction SilentlyContinue)) {
            if ($f.LastWriteTime -ge (Get-Date).AddDays(-1)) { continue }
            # 1 日以上開いたままの画面が使っているものは消さない。以前の版の画面が使っているファイルは、使用中でも File.Delete で消えてしまう。
            # 誰も使っていないときにだけ開ける方法で開き、閉じると同時に消えるようにする。
            try { (New-Object IO.FileStream $f.FullName, ([IO.FileMode]::Open), ([IO.FileAccess]::Read), ([IO.FileShare]::None), 1, ([IO.FileOptions]::DeleteOnClose)).Dispose() }
            catch { Write-Verbose "使用中の、または削除できない一時ファイルを残します: $($f.Name)" }
        }
    }
    # キャッシュは、一時フォルダーの設定にかかわらず同じ場所にある。
    $cache = Get-CwlCacheDirectory
    if (Test-Path -LiteralPath $cache -PathType Container) {
        foreach ($f in @(Get-ChildItem -LiteralPath $cache -Filter 'CwlCore_*.tmp.dll' -File -ErrorAction SilentlyContinue)) {
            if ($f.LastWriteTime -lt (Get-Date).AddDays(-1)) { try { [IO.File]::Delete($f.FullName) } catch { Write-Verbose "キャッシュ一時ファイルを削除できません: $($f.Name)" } }
        }
        foreach ($f in @(Get-ChildItem -LiteralPath $cache -Filter 'CwlCore_*.dll' -File -ErrorAction SilentlyContinue)) {
            if ($f.LastWriteTime -lt (Get-Date).AddDays(-30)) { try { [IO.File]::Delete($f.FullName) } catch { Write-Verbose "古いキャッシュを削除できません: $($f.Name)" } }
        }
    }
}

function Resolve-CwlInputFiles {
    <# ファイルとフォルダーの指定を、重複のないファイル一覧へ展開する。並びは名前順 (同じ入力なら同じ順序)。 #>
    param([Parameter(Mandatory)][AllowEmptyCollection()][string[]]$Path, [string[]]$Pattern = @('*.csv', '*.tsv'), [switch]$Recurse)
    $result = New-Object 'System.Collections.Generic.List[string]'
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($p in $Path) {
        if ([string]::IsNullOrWhiteSpace($p)) { continue }
        $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($p)
        if (Test-Path -LiteralPath $full -PathType Container) {
            $found = New-Object 'System.Collections.Generic.List[string]'
            foreach ($pt in $Pattern) { foreach ($f in @(Get-ChildItem -LiteralPath $full -Filter $pt -File -Recurse:$Recurse -ErrorAction SilentlyContinue)) { $found.Add($f.FullName) } }
            $sorted = $found.ToArray(); [Array]::Sort($sorted, [StringComparer]::OrdinalIgnoreCase)
            foreach ($f in $sorted) { if ($seen.Add($f)) { $result.Add($f) } }
        }
        elseif (Test-Path -LiteralPath $full -PathType Leaf) { if ($seen.Add($full)) { $result.Add($full) } }
        elseif ($p.IndexOfAny([char[]]'*?') -ge 0) {
            $parent = Split-Path -Parent $full; $leaf = Split-Path -Leaf $full
            if ($parent -and (Test-Path -LiteralPath $parent -PathType Container)) {
                $found = @(Get-ChildItem -LiteralPath $parent -Filter $leaf -File -Recurse:$Recurse | ForEach-Object { $_.FullName })
                [Array]::Sort($found, [StringComparer]::OrdinalIgnoreCase)
                foreach ($f in $found) { if ($seen.Add($f)) { $result.Add($f) } }
            }
        }
        else { throw (New-Object Cwl.CwlException 'INPUT', "入力ファイルまたはフォルダーが見つかりません: $p") }
    }
    return , $result.ToArray()
}

function Set-CwlFileSpec {
    <# 入力ファイルの設定 1 件分を InputFileSpec に反映する。 #>
    param([Cwl.InputFileSpec]$Spec, $Settings)
    foreach ($pair in @(@('encoding', 'Encoding'), @('delimiter', 'Delimiter'), @('hasHeader', 'HasHeader'), @('kind', 'Kind'), @('timestampFormat', 'TimestampFormat'), @('label', 'Label'))) {
        $v = [string](Get-CwlField $Settings $pair[0] '')
        if ($v -ne '') { $Spec.($pair[1]) = $v }
    }
    $unit = [string](Get-CwlField $Settings 'epochUnit' '')
    if ($unit -ne '') { $Spec.EpochUnit = [Cwl.EpochUnit]$unit }
    $zone = [string](Get-CwlField $Settings 'timeZone' '')
    if ($zone -ne '') { $Spec.InputTimeZone = Resolve-CwlTimeZone $zone }
    $map = Get-CwlField $Settings 'mapping' $null
    if ($map -is [Collections.IDictionary]) { foreach ($k in $map.Keys) { if ($null -ne $map[$k]) { $Spec.Mapping[[string]$k] = [string]$map[$k] } } }
    $metrics = Get-CwlField $Settings 'metricColumns' $null
    if ($metrics -is [Collections.IDictionary]) { foreach ($k in $metrics.Keys) { $Spec.MetricColumns[[string]$k] = [string]$metrics[$k] } }
}

function Get-CwlFileOverrides {
    <# GUI と CLI で同じ基準で相対パスを解決する。同一ファイルは後の設定を優先する。 #>
    param($Config)
    $byPath = @{}
    foreach ($f in @($Config.input.files)) {
        if ($f -isnot [Collections.IDictionary]) { continue }
        $fp = [string](Get-CwlField $f 'path' '')
        if ($fp) { $byPath[$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($fp)] = $f }
    }
    return $byPath
}

function New-CwlLoadOptions {
    param([Parameter(Mandatory)]$Session, [string[]]$Path)
    $c = $Session.Config
    $o = New-Object Cwl.LoadOptions
    $o.Rules = $Session.Rules
    $zone = [string]$c.input.timeZone
    if ([string]::IsNullOrWhiteSpace($zone)) { $Session.InputZone = [TimeZoneInfo]::Utc; $Session.InputZoneAssumed = $true }
    else { $Session.InputZone = Resolve-CwlTimeZone $zone; $Session.InputZoneAssumed = $false }
    $o.InputTimeZone = $Session.InputZone
    $o.InputTimeZoneAssumed = $Session.InputZoneAssumed
    $o.TempDirectory = Get-CwlTempDirectory $c
    if ([int]$c.performance.degreeOfParallelism -gt 0) { $o.Degree = [int]$c.performance.degreeOfParallelism }
    $o.MaxRecordChars = [int]$c.input.maxRecordChars
    $o.FieldCountPolicy = [string]$c.input.fieldCountPolicy
    foreach ($k in $c.input.columnAliases.Keys) { $o.ColumnAliases[[string]$k] = [string[]]@($c.input.columnAliases[$k]) }

    $byPath = Get-CwlFileOverrides $c
    foreach ($p in $Path) {
        $s = New-Object Cwl.InputFileSpec
        $s.Path = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($p)
        Set-CwlFileSpec $s $c.input
        if ($c.input.labelBy -eq 'folder') { $s.Label = Split-Path -Leaf (Split-Path -Parent $s.Path) }
        if ($byPath.ContainsKey($s.Path)) { Set-CwlFileSpec $s $byPath[$s.Path] }
        $o.Files.Add($s)
    }
    return $o
}

function Invoke-CwlLoad {
    <# CSV を読み込む。読み込み済みのデータは破棄する。 #>
    param([Parameter(Mandatory)]$Session, [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$Path)
    if ($Path.Count -eq 0) { throw (New-Object Cwl.CwlException 'INPUT', '対象の CSV ファイルがありません。') }
    if ($null -eq $Session.Rules) { $Session.Rules = New-CwlRuleSet $Session.Config }
    Clear-CwlTempDirectory $Session.Config
    $options = New-CwlLoadOptions $Session $Path
    Close-CwlSession $Session
    $Session.Filter = $null; $Session.Analysis = $null
    $Session.Load = [Cwl.Loader]::Load($options, $Session.Progress)
    $Session.LoadSeconds = $Session.Load.Seconds
    $failed = $Session.Load.FailedFiles
    if ($failed -eq $Session.Load.Store.Files.Count) {
        $reason = ($Session.Load.Store.Files | Select-Object -First 5 | ForEach-Object { "$($_.Name): $($_.FatalError)" }) -join ' / '
        Close-CwlSession $Session
        throw (New-Object Cwl.CwlException 'INPUT', "すべての入力ファイルを読み込めませんでした。$reason")
    }
}

function Get-CwlSessionColumns {
    <# 読み込んだ全ファイルの列名。読み込み前は $null (列の有無を調べない)。 #>
    param([Parameter(Mandatory)]$Session)
    if ($null -eq $Session.Load) { return $null }
    $columns = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($f in $Session.Load.Store.Files) { foreach ($n in $f.ColumnNames) { [void]$columns.Add($n) } }
    return , $columns
}

function Test-CwlField {
    param([string]$Field, $Columns, $Rules)
    return $null -eq $Columns -or $Field -eq '*' -or $Columns.Contains($Field) -or [Cwl.SearchExpression]::IsVirtual($Field, $Rules)
}

function New-CwlSearchExpression {
    <# 設定の検索条件 (条件式 / 単純な検索文字列 / 条件一覧) を 1 つの条件にまとめる。併用した場合はすべてを満たすもの (AND)。条件がなければ $null。 #>
    param([Parameter(Mandatory)]$Session)
    $s = $Session.Config.search
    $columns = Get-CwlSessionColumns $Session
    $parts = New-Object 'System.Collections.Generic.List[Cwl.SearchExpression]'
    if (-not [string]::IsNullOrWhiteSpace([string]$s.expression)) {
        $e = [Cwl.SearchExpression]::Parse([string]$s.expression, [bool]$s.caseSensitive, $columns, $Session.Rules)
        foreach ($n in $e.Notes) { $Session.Warnings.Add("検索条件: $n") }
        $parts.Add($e)
    }
    $list = New-Object 'System.Collections.Generic.List[Cwl.SearchCondition]'
    if (-not [string]::IsNullOrEmpty([string]$s.pattern)) {
        $c = New-Object Cwl.SearchCondition
        if (-not [string]::IsNullOrWhiteSpace($s.field) -and -not (Test-CwlField $s.field $columns $Session.Rules)) {
            throw (New-Object Cwl.CwlException 'SEARCH', "検索条件の対象列「$($s.field)」が見つかりません。")
        }
        $c.Field = [string]$s.field; $c.Value = [string]$s.pattern; $c.CaseSensitive = [bool]$s.caseSensitive; $c.Multiline = [bool]$s.multiline; $c.Singleline = [bool]$s.singleline
        if ($s.regex) { $c.Mode = [Cwl.MatchMode]::Regex }
        $list.Add($c)
        $parts.Add([Cwl.SearchExpression]::FromConditions($list, $true, $true))
        $list = New-Object 'System.Collections.Generic.List[Cwl.SearchCondition]'
    }
    foreach ($x in @($s.conditions)) {
        $c = New-Object Cwl.SearchCondition
        $c.Group = [int](Get-CwlField $x 'group' 1); $c.Not = [bool](Get-CwlField $x 'not' $false); $c.Field = [string](Get-CwlField $x 'field' '*'); $c.Value = [string](Get-CwlField $x 'value' '')
        $c.Mode = ConvertTo-CwlMatchMode ([string](Get-CwlField $x 'mode' 'contains'))
        $c.CaseSensitive = [bool](Get-CwlField $x 'caseSensitive' $false); $c.Enabled = [bool](Get-CwlField $x 'enabled' $true)
        $c.Multiline = [bool](Get-CwlField $x 'multiline' ([bool]$s.multiline)); $c.Singleline = [bool](Get-CwlField $x 'singleline' ([bool]$s.singleline))
        if ($c.Enabled -and -not (Test-CwlField $c.Field $columns $Session.Rules)) { throw (New-Object Cwl.CwlException 'SEARCH', "検索条件の対象列「$($c.Field)」が見つかりません。") }
        $list.Add($c)
    }
    if ($list.Count -gt 0) { $parts.Add([Cwl.SearchExpression]::FromConditions($list, ($s.withinGroup -eq 'or'), ($s.betweenGroups -eq 'and'))) }
    return [Cwl.SearchExpression]::All($parts)
}

function ConvertTo-CwlMatchMode {
    param([string]$Name)
    switch ($Name.ToLowerInvariant()) {
        { $_ -in '', 'contains', '部分一致' } { return [Cwl.MatchMode]::Contains }
        { $_ -in 'equals', 'equal', '完全一致' } { return [Cwl.MatchMode]::Equal }
        { $_ -in 'startswith', '前方一致' } { return [Cwl.MatchMode]::StartsWith }
        { $_ -in 'endswith', '後方一致' } { return [Cwl.MatchMode]::EndsWith }
        { $_ -in 'regex', '正規表現' } { return [Cwl.MatchMode]::Regex }
        { $_ -in 'greater', 'より大きい' } { return [Cwl.MatchMode]::Greater }
        { $_ -in 'greaterorequal', '以上' } { return [Cwl.MatchMode]::GreaterOrEqual }
        { $_ -in 'less', 'より小さい' } { return [Cwl.MatchMode]::Less }
        { $_ -in 'lessorequal', '以下' } { return [Cwl.MatchMode]::LessOrEqual }
        default { throw (New-Object Cwl.CwlException 'SEARCH', "一致方法「$Name」は使用できません。") }
    }
}

function New-CwlFilterSpec {
    param([Parameter(Mandatory)]$Session)
    $c = $Session.Config
    $f = New-Object Cwl.FilterSpec
    $f.DisplayZone = $Session.DisplayZone
    $f.Search = New-CwlSearchExpression $Session
    $f.RegexTimeoutMs = [int]$c.search.regexTimeoutMs
    $f.MaxRegexTimeouts = [int]$c.search.maxRegexTimeouts
    if ([int]$c.performance.degreeOfParallelism -gt 0) { $f.Degree = [int]$c.performance.degreeOfParallelism }
    if ($c.time.start) { $f.StartUtc = [long](ConvertTo-CwlTicks -Text $c.time.start -Zone $Session.DisplayZone -Name '開始日時') }
    if ($c.time.end) { $f.EndUtc = [long](ConvertTo-CwlTicks -Text $c.time.end -Zone $Session.DisplayZone -End -Name '終了日時') }
    if ($null -ne $f.StartUtc -and $null -ne $f.EndUtc -and $f.StartUtc -gt $f.EndUtc) { throw (New-Object Cwl.CwlException 'TIME', "開始日時が終了日時より後になっています ($($c.time.start) ～ $($c.time.end))。") }
    # 日付だけの終了指定は「その日の最後の瞬間」に変換済みのため、常に端を含める。
    $f.EndInclusive = [bool]$c.time.endInclusive -or [Cwl.TimestampParser]::IsDateOnly([string]$c.time.end)
    $f.TimeOfDayEndInclusive = [bool]$c.time.endInclusive
    if ($c.time.timeOfDayStart) { $f.TimeOfDayStart = [long](ConvertTo-CwlTimeOfDay $c.time.timeOfDayStart '開始時刻') }
    if ($c.time.timeOfDayEnd) { $f.TimeOfDayEnd = [long](ConvertTo-CwlTimeOfDay $c.time.timeOfDayEnd '終了時刻') }
    $f.IncludeUnknownTime = [bool]$c.time.includeUnknown
    $f.ExcludesEnabled = [bool]$c.exclude.enabled
    $f.Dedup = switch ([string]$c.dedup) { 'byid' { [Cwl.DedupMode]::ById } 'acrossfiles' { [Cwl.DedupMode]::AcrossFiles } 'all' { [Cwl.DedupMode]::All } default { [Cwl.DedupMode]::None } }
    foreach ($x in @($c.exclude.rules)) {
        $r = New-Object Cwl.ExcludeRule
        if ($x -is [string]) { $r.Value = $x }
        else {
            $r.Name = [string](Get-CwlField $x 'name' ''); $r.Field = [string](Get-CwlField $x 'field' '*'); $r.Value = [string](Get-CwlField $x 'value' '')
            $type = [string](Get-CwlField $x 'type' 'contains')
            $r.Type = switch ($type.ToLowerInvariant()) { 'contains' { 'contains' } 'equals' { 'equals' } 'startswith' { 'startsWith' } 'endswith' { 'endsWith' } 'regex' { 'regex' } 'level' { 'level' } 'stream' { 'stream' } 'expression' { 'expression' } default { throw (New-Object Cwl.CwlException 'FILTER', "除外条件の種類「$type」は使用できません。") } }
            $r.CaseSensitive = [bool](Get-CwlField $x 'caseSensitive' $false); $r.Enabled = [bool](Get-CwlField $x 'enabled' $true)
        }
        $f.Excludes.Add($r)
    }
    if ($f.ExcludesEnabled) {
        $columns = Get-CwlSessionColumns $Session
        foreach ($r in $f.Excludes) { if ($r.Enabled -and $r.Value -and -not (Test-CwlField $r.Field $columns $Session.Rules)) { $Session.Warnings.Add("除外条件「$($r.Describe())」の対象列「$($r.Field)」は、読み込んだファイルにありません。この条件では何も除外されません。") } }
    }
    foreach ($x in @($c.exclude.levels)) { if ($x) { $r = New-Object Cwl.ExcludeRule; $r.Type = 'level'; $r.Value = ([string]$x).ToUpperInvariant(); $f.Excludes.Add($r) } }
    foreach ($x in @($c.exclude.streams)) { if ($x) { $r = New-Object Cwl.ExcludeRule; $r.Type = 'stream'; $r.Value = [string]$x; $f.Excludes.Add($r) } }
    return $f
}

function Test-CwlConditions {
    <# 検索・日時・除外・分析の指定に誤りがないかを、読み込みの前に確認する。誤りがあれば例外を投げる。 #>
    param([Parameter(Mandatory)]$Session)
    if ($null -eq $Session.Rules) { $Session.Rules = New-CwlRuleSet $Session.Config }
    $before = $Session.Warnings.Count
    try {
        $spec = New-CwlFilterSpec $Session
        if ($spec.ExcludesEnabled) { [Cwl.FilterEngine]::CheckRules($spec.Excludes, (Get-CwlSessionColumns $Session), $Session.Rules) }
        [void](New-CwlAnalysisOptions $Session)
    }
    finally {
        if ($Session.Warnings.Count -gt $before) { $Session.Warnings.RemoveRange($before, $Session.Warnings.Count - $before) }
    }
}

function Invoke-CwlFilter {
    param([Parameter(Mandatory)]$Session)
    $Session.Warnings.Clear()
    $spec = New-CwlFilterSpec $Session
    $Session.Analysis = $null
    # マスキングで照合した条件は直前の検索結果に依存する。
    $Session.Masker = $null
    $Session.Filter = [Cwl.FilterEngine]::Run($Session.Load, $spec, $Session.Progress)
    $Session.FilterSeconds = $Session.Filter.Seconds
    if (-not $Session.Filter.IsConsistent) { throw '内部エラー: 件数の整合性検査に失敗しました。' }
}

function New-CwlAnalysisOptions {
    param([Parameter(Mandatory)]$Session)
    $c = $Session.Config
    $o = New-Object Cwl.AnalysisOptions
    $o.Target = ([string]$c.analysis.target).ToLowerInvariant()
    $o.DisplayZone = $Session.DisplayZone
    $o.IntervalTicks = [long]([double]$c.analysis.intervalSeconds * [TimeSpan]::TicksPerSecond)
    $o.MaxBuckets = [int]$c.analysis.maxBuckets
    $o.TopErrors = [int]$c.analysis.topErrors
    $o.TopExceptions = [int]$c.analysis.topExceptions
    $o.ContinuationGapSeconds = [double]$c.analysis.continuationGapSeconds
    $o.SlowRecords = [int]$c.analysis.slowRecords
    if ($c.analysis.percentileMethod -eq 'nearestRank') { $o.Percentile = [Cwl.PercentileMethod]::NearestRank }
    $o.RegexTimeoutMs = [int]$c.search.regexTimeoutMs
    $o.Normalization = New-CwlNormalizationRules
    foreach ($r in (Get-CwlContainerRoles)) { $o.ContainerRoles.Add($r) }
    $o.MovingWindow = [int]$c.anomaly.movingWindow; $o.MovingRatio = [double]$c.anomaly.movingRatio; $o.ZScore = [double]$c.anomaly.zScore; $o.IqrFactor = [double]$c.anomaly.iqrFactor
    $o.MinCount = [int]$c.anomaly.minCount; $o.MinBuckets = [int]$c.anomaly.minBuckets; $o.ErrorCountThreshold = [double]$c.anomaly.errorCountThreshold; $o.ErrorRateThreshold = [double]$c.anomaly.errorRateThreshold
    $o.ConcentrationShare = [double]$c.anomaly.concentrationShare; $o.GapMinSeconds = [double]$c.anomaly.gapMinSeconds; $o.GapFactor = [double]$c.anomaly.gapFactor; $o.MaxGaps = [int]$c.anomaly.maxGaps
    $o.CorrelationGroups = [int]$c.correlation.groups; $o.CorrelationRecords = [int]$c.correlation.recordsPerGroup; $o.FocusWindowSeconds = [double]$c.correlation.windowSeconds
    foreach ($x in @($c.correlation.ids)) { if ($x) { $o.FocusIds.Add([string]$x) } }
    foreach ($x in @($c.correlation.times)) { if ($x) { $o.FocusTimes.Add([long](ConvertTo-CwlTicks -Text ([string]$x) -Zone $Session.DisplayZone -Name '基準時刻')) } }
    if ([int]$c.performance.degreeOfParallelism -gt 0) { $o.Degree = [int]$c.performance.degreeOfParallelism }
    return $o
}

function Set-CwlThresholds {
    <# 測定値の閾値を設定する。指標の ID または名称 (利用者が指定した列なら列名) で指定し、「*」は時間を表すすべての指標に適用する。 #>
    param([Parameter(Mandatory)]$Session)
    $t = $Session.Config.metricThresholds
    foreach ($r in $Session.Load.Store.Rules.Metrics) {
        if ($r.Id -eq 'ingestionDelay') { continue }
        $key = @($r.Id, $r.Name) | Where-Object { $t.ContainsKey($_) } | Select-Object -First 1
        $r.Threshold = if ($key) { [double]$t[$key] } elseif ($r.IsTime -and $t.ContainsKey('*')) { [double]$t['*'] } else { $r.DefaultThreshold }
    }
}

function Invoke-CwlAnalyze {
    param([Parameter(Mandatory)]$Session)
    Set-CwlThresholds $Session
    $o = New-CwlAnalysisOptions $Session
    $Session.Analysis = [Cwl.AnalysisEngine]::Run($Session.Load, $Session.Filter, $o, $Session.Progress)
    $Session.AnalyzeSeconds = $Session.Analysis.Seconds
}

function Get-CwlDedupLabel { param([string]$Mode) return $script:DedupLabels[$Mode.ToLowerInvariant()] }

function Get-CwlSessionWarnings {
    <# 結果の解釈に影響する注意事項の一覧。Excel・実行記録・画面で共通に使う。 #>
    param([Parameter(Mandatory)]$Session)
    $w = New-Object 'System.Collections.Generic.List[string]'
    foreach ($x in $Session.Warnings) { $w.Add($x) }
    $load = $Session.Load
    if ($null -eq $load) { return , $w.ToArray() }
    [long]$assumed = 0
    foreach ($file in $load.Store.Files) { if ($file.Spec.InputTimeZoneAssumed) { $assumed += $file.TimestampWithoutZone } }
    if ($assumed -gt 0) {
        $w.Add("タイムゾーンの記載がない $($assumed.ToString('#,##0')) 件は、入力タイムゾーンの指定がないため UTC と仮定しました。実際の時刻と異なる場合は、入力タイムゾーンを指定して再実行してください。")
    }
    foreach ($f in $load.Store.Files) {
        if ($f.FatalError) { $w.Add("$($f.Name): $($f.FatalError)") }
        foreach ($x in $f.Warnings) { $w.Add("$($f.Name): $x") }
    }
    if ($load.ErrorRecords -gt 0) { $w.Add("解析できなかったレコードが $($load.ErrorRecords.ToString('#,##0')) 件あります (集計対象外。入力ファイルの区切り文字や引用符を確認してください)。") }
    if ($load.TimestampFailures -gt 0) { $w.Add("日時を解析できなかったレコードが $($load.TimestampFailures.ToString('#,##0')) 件あります (時系列分析の対象外)。") }
    if ($load.RegexTimeouts -gt 0) { $w.Add("ログの解釈中に正規表現の制限時間を超えた照合が $($load.RegexTimeouts.ToString('#,##0')) 回ありました (該当の判定は「不一致」として扱いました)。") }
    if ($null -ne $Session.Filter -and $Session.Filter.RegexTimeouts -gt 0) { $w.Add("検索・除外の正規表現が制限時間を超えたレコードが $($Session.Filter.RegexTimeouts.ToString('#,##0')) 件あります (該当の条件は「不一致」として扱いました)。") }
    $a = $Session.Analysis
    if ($null -ne $a) {
        if ($a.RegexTimeouts -gt 0) { $w.Add("エラーの分類中に正規表現の照合が $($a.RegexTimeouts.ToString('#,##0')) 回タイムアウトしました。一部のメッセージは正規化が不完全なため、同じ種類のエラーが別々に集計されている可能性があります。") }
        if ($a.UnclassifiedErrors -gt 0) { $w.Add("エラーの種類が $($a.ErrorKinds.ToString('#,##0')) 種類を超えたため、$($a.UnclassifiedErrors.ToString('#,##0')) 件は個別に分類していません。正規化の規則 (config/normalization-rules.json) の追加を検討してください。") }
        if ($null -ne $a.Series -and $a.Series.Coarsened) { $w.Add("指定した集計間隔では区間数が上限を超えるため、$($a.Series.IntervalLabel) に変更しました。") }
        foreach ($m in $a.Metrics) { if ($m.UnitAssumed -gt 0) { $w.Add("「$($m.Rule.Name)」の $($m.UnitAssumed.ToString('#,##0')) 件は単位の記載がないため、$($m.Rule.DefaultUnit) と仮定しました。") } }
    }
    return , $w.ToArray()
}

#endregion

#region EvidenceManager
# 証跡の管理: 実行ログ、実行記録 (JSON)、出力ファイルのハッシュ。
# 実行ログにはログ本文を書かない。該当箇所はファイル名とレコード番号で示す。

$script:ToolName = 'AWS CloudWatch Logs Analysis Tool'

function Get-CwlToolName { return $script:ToolName }

function New-CwlRunLog {
    <# 実行ログを作成する。保存期間を過ぎた古いログは削除する。 #>
    param([Parameter(Mandatory)][string]$Directory, [int]$KeepDays = 90)
    [void](New-Item -ItemType Directory -Path $Directory -Force)
    if ($KeepDays -gt 0) {
        foreach ($f in @(Get-ChildItem -LiteralPath $Directory -Filter 'run_*.log' -File -ErrorAction SilentlyContinue)) {
            if ($f.LastWriteTime -lt (Get-Date).AddDays(-$KeepDays)) { try { [IO.File]::Delete($f.FullName) } catch { Write-Verbose $_.Exception.Message } }
        }
    }
    $path = Join-Path $Directory ('run_{0}_{1}.log' -f (Get-Date -Format 'yyyyMMdd_HHmmss_fff'), $PID)
    [IO.File]::WriteAllText($path, '', (New-Object Text.UTF8Encoding $true))
    return [pscustomobject]@{ Path = $path; Masker = $null }
}

function Write-CwlRunLog {
    param($Log, [Parameter(Mandatory)][AllowEmptyString()][string]$Message, [ValidateSet('INFO', 'WARN', 'ERROR')][string]$Level = 'INFO')
    if ($null -eq $Log) { return }
    $text = if ($null -ne $Log.Masker) { $Log.Masker.Mask($Message) } else { $Message }
    $line = '{0} {1,-5} {2}{3}' -f (Get-Date -Format 'yyyy-MM-ddTHH:mm:ss.fffzzz'), $Level, ($text -replace '\r?\n', ' / '), "`r`n"
    try { [IO.File]::AppendAllText($Log.Path, $line, (New-Object Text.UTF8Encoding $true)) } catch { Write-Verbose "実行ログへの書き込みに失敗: $($_.Exception.Message)" }
}

function Get-CwlSessionMasker {
    <# この実行で使うマスキング処理を返す。無効なら $null。検索条件などに機密情報そのものが指定されている場合も伏せられるように、実際のログで確かめる。 #>
    param([Parameter(Mandatory)]$Session)
    if (-not $Session.Config.masking.enabled) { return $null }
    $key = [Cwl.JsonTree]::Write($Session.Config.masking)
    if ($null -ne $Session.Masker -and [string]::Equals($Session.MaskerKey, $key, [StringComparison]::Ordinal)) { return $Session.Masker }
    $m = New-CwlMasker $Session.Config
    if ($null -ne $Session.Filter) {
        $values = New-Object 'System.Collections.Generic.List[string]'
        if ($null -ne $Session.Filter.Spec.Search) { foreach ($t in $Session.Filter.Spec.Search.Terms) { $values.Add($t.Value) } }
        foreach ($e in $Session.Filter.Spec.Excludes) { $values.Add($e.Value) }
        foreach ($i in @($Session.Config.correlation.ids)) { if ($i) { $values.Add([string]$i) } }
        if ($values.Count) {
            $limit = 20000
            $views = New-Object 'System.Collections.Generic.List[int[]]'
            foreach ($k in 'displayed', 'excluded', 'unmatched') {
                if ($Session.Filter.$k -gt 0) { $views.Add([Cwl.FilterEngine]::View($Session.Load, $k, $limit)) }
            }
            $m.Learn($values, $Session.Load, $views, $limit)
        }
    }
    $Session.Masker = $m; $Session.MaskerKey = $key
    return $m
}

function Get-CwlFileHash {
    param([Parameter(Mandatory)][string]$Path)
    # GUI の処理用 Runspace では Get-FileHash を読み込めない環境がある。
    $fs = [IO.File]::OpenRead($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path))
    try { return Get-CwlStreamHash $fs }
    finally { $fs.Dispose() }
}

function Get-CwlConditionText {
    <# 検索・除外・日時の条件を、資料と実行記録で共通に使う文にする。 #>
    param([Parameter(Mandatory)]$Session)
    $spec = $Session.Filter.Spec; $masker = Get-CwlSessionMasker $Session
    $clock = New-Object Cwl.DisplayClock $Session.DisplayZone
    $search = if ($null -eq $spec.Search) { '指定なし' } else { $spec.Search.Describe($masker) }
    $end = if ($spec.EndInclusive) { '以前' } else { 'より前' }
    $range = New-Object 'System.Collections.Generic.List[string]'
    $formatDate = {
        param([long]$Ticks)
        if ($Ticks % [TimeSpan]::TicksPerMillisecond) { return $clock.Format($Ticks, 'yyyy/MM/dd HH:mm:ss.fffffff') }
        return $clock.Format($Ticks)
    }
    if ($null -ne $spec.StartUtc) { $range.Add((& $formatDate $spec.StartUtc) + ' 以降') }
    if ($null -ne $spec.EndUtc) { $range.Add((& $formatDate $spec.EndUtc) + " $end") }
    $tod = ''
    if ($null -ne $spec.TimeOfDayStart -or $null -ne $spec.TimeOfDayEnd) {
        $formatTime = {
            param([long]$Ticks)
            if ($Ticks -eq [TimeSpan]::TicksPerDay) { return '24:00:00.000' }
            if ($Ticks % [TimeSpan]::TicksPerMillisecond) { return ([TimeSpan]$Ticks).ToString('hh\:mm\:ss\.fffffff') }
            return ([TimeSpan]$Ticks).ToString('hh\:mm\:ss\.fff')
        }
        $a = if ($null -ne $spec.TimeOfDayStart) { & $formatTime $spec.TimeOfDayStart } else { '00:00:00.000' }
        $b = if ($null -ne $spec.TimeOfDayEnd) { & $formatTime $spec.TimeOfDayEnd } else { '24:00:00.000' }
        $timeEnd = if ($spec.TimeOfDayEndInclusive) { '以前' } else { 'より前' }
        $tod = "毎日 $a 以降、$b $timeEnd"
        if ($null -ne $spec.TimeOfDayStart -and $null -ne $spec.TimeOfDayEnd -and [long]$spec.TimeOfDayStart -gt [long]$spec.TimeOfDayEnd) { $tod += ' (日をまたぐ時間帯)' }
    }
    return [pscustomobject]@{
        Search    = $search
        TimeRange = if ($range.Count) { $range -join '、' } else { '指定なし' }
        TimeOfDay = if ($tod) { $tod } else { '指定なし' }
        Unknown   = if (-not $spec.HasTimeCondition) { '日時条件なし (対象に含む)' } elseif ($spec.IncludeUnknownTime) { '対象に含む' } else { '対象に含めない' }
    }
}

function Get-CwlThresholdText {
    <# 測定値の閾値の指定を、資料と実行記録で共通に使う文にする。 #>
    param([Parameter(Mandatory)]$Session)
    $t = $Session.Config.metricThresholds
    $list = @(foreach ($k in ($t.Keys | Sort-Object)) { if ([double]$t[$k] -gt 0) { "$(if ($k -eq '*') { '時間の指標すべて' } else { $k }) = $(([double]$t[$k]).ToString('#,##0.###', [Globalization.CultureInfo]::InvariantCulture))" } })
    if ($list.Count) { return $list -join '、' }
    return '指定なし'
}

function New-CwlManifest {
    <# 実行条件と結果の要約。同じ入力と設定で再実行したときに比較できるよう、機械可読な形で残す。 #>
    param([Parameter(Mandatory)]$Session, [string[]]$OutputFiles = @(), [string]$Status = '')
    $masker = Get-CwlSessionMasker $Session
    $mask = { param($s) if ($null -ne $masker -and $s) { $masker.Mask([string]$s) } else { [string]$s } }
    $files = New-Object 'System.Collections.Generic.List[object]'
    foreach ($f in $Session.Load.Store.Files) {
        $map = [ordered]@{}
        foreach ($c in $f.Format.Columns) { if ($c.Role) { $map[$c.Role] = & $mask $c.Name } }
        $probe = $f.Probe
        $files.Add([ordered]@{
                name = (& $mask $f.Name); label = (& $mask $f.Label); error = (& $mask $f.FatalError)
                size = $(if ($probe) { $probe.Size } else { $null }); lastWriteUtc = $(if ($probe) { $probe.LastWriteUtc } else { $null }); sha256 = $(if ($probe) { $probe.Sha256 } else { $null })
                encoding = $(if ($probe) { $probe.EncodingLabel } else { '' }); encodingBasis = $(if ($probe) { $probe.EncodingBasis } else { '' })
                inputTimeZone = $f.Spec.InputTimeZone.Id; inputTimeZoneAssumed = $f.Spec.InputTimeZoneAssumed
                format = (& $mask $f.Format.Summary); formatConfidence = $f.Format.Confidence; delimiter = $f.Format.DelimiterLabel; hasHeader = $f.Format.HasHeader; mapping = $map; mappingOverridden = $f.MappingOverridden
                records = $f.TotalRecords; valid = $f.ValidRecords; unparsable = $f.ErrorRecords; timestampFailures = $f.TimestampFailures; aggregated = $f.IsAggregated
            })
    }
    $flt = $Session.Filter; $a = $Session.Analysis
    $cond = Get-CwlConditionText $Session
    $out = New-Object 'System.Collections.Generic.List[object]'
    foreach ($p in $OutputFiles) { if (Test-Path -LiteralPath $p) { $i = Get-Item -LiteralPath $p; $out.Add([ordered]@{ name = (& $mask $i.Name); size = $i.Length; sha256 = (Get-CwlFileHash $p) }) } }
    $levels = [ordered]@{}
    for ($i = 9; $i -ge 0; $i--) { $levels[[Cwl.Levels]::Name($i)] = $a.LevelCounts[$i] }
    $clock = New-Object Cwl.DisplayClock $Session.DisplayZone
    return [ordered]@{
        tool       = [ordered]@{ name = $script:ToolName; version = (Get-CwlVersion); powershell = $PSVersionTable.PSVersion.ToString() }
        run        = [ordered]@{ startedAt = $Session.StartedAt.ToString('yyyy-MM-ddTHH:mm:sszzz'); status = $Status; loadSeconds = [Math]::Round($Session.LoadSeconds, 3); filterSeconds = [Math]::Round($Session.FilterSeconds, 3); analyzeSeconds = [Math]::Round($Session.AnalyzeSeconds, 3); peakWorkingSetMB = [Math]::Round($Session.Progress.PeakWorkingSet / 1MB) }
        inputs     = $files.ToArray()
        conditions = [ordered]@{
            search = $cond.Search; timeRange = $cond.TimeRange; timeOfDay = $cond.TimeOfDay; unknownTimestamp = $cond.Unknown
            excludesEnabled = $flt.Spec.ExcludesEnabled; excludes = @($flt.Rules | ForEach-Object { $_.Rule.Describe($masker) }); dedup = [string]$flt.Spec.Dedup
            inputTimeZone = $Session.InputZone.Id; inputTimeZoneAssumed = $Session.InputZoneAssumed; displayTimeZone = $Session.DisplayZone.Id
            interval = $(if ($a.Series) { $a.Series.IntervalLabel } else { '' }); target = $a.Options.Target; percentile = [string]$a.Options.Percentile; thresholds = (& $mask (Get-CwlThresholdText $Session)); masking = [bool]$Session.Config.masking.enabled
        }
        counts     = [ordered]@{
            total = $Session.Load.TotalRecords; valid = $Session.Load.ValidRecords; unparsable = $Session.Load.ErrorRecords; aggregateRows = $Session.Load.AggregateRows
            duplicateRemoved = $flt.Duplicate; outOfRange = $flt.OutOfRange; noTimestamp = $flt.NoTimestamp; inRange = $flt.InRange; matched = $flt.Matched; unmatched = $flt.Unmatched; excluded = $flt.Excluded; displayed = $flt.Displayed
            analysisTarget = $a.Total; unknownTimeInTarget = $a.NoTime
            population = $flt.Population; error = $a.Error; warn = $a.Warn; levels = $levels; errorEvents = $a.ErrorEvents; errorKinds = $a.ErrorKinds
            duplicateCandidates = [ordered]@{ byId = $Session.Load.DuplicateById; acrossFiles = $Session.Load.DuplicateAcrossFiles; repeatInFile = $Session.Load.RepeatInFile }
        }
        period     = [ordered]@{ first = $(if ($a.HasTime) { $clock.Format($a.MinTicks) } else { '' }); last = $(if ($a.HasTime) { $clock.Format($a.MaxTicks) } else { '' }) }
        warnings   = @(foreach ($warning in (Get-CwlSessionWarnings $Session)) { & $mask $warning })
        outputs    = $out.ToArray()
    }
}

function Test-CwlPartial {
    param([Parameter(Mandatory)]$Session)
    return $Session.Load.FailedFiles -gt 0 -or $Session.Load.ErrorRecords -gt 0 -or $Session.Load.RegexTimeouts -gt 0 -or $Session.Filter.RegexTimeouts -gt 0 -or $Session.Analysis.RegexTimeouts -gt 0
}

function Write-CwlManifest {
    <# 同時実行でも別の実行記録を上書きしない。引数は拡張子を除いた出力名。 #>
    param([Parameter(Mandatory)]$Session, [string[]]$Files, [string]$BasePath, [string]$Status)
    if (-not $Status) { $Status = if (Test-CwlPartial $Session) { 'Partial' } else { 'Success' } }
    $data = New-CwlManifest $Session $Files $Status
    $tmp = Join-Path (Split-Path -Parent $BasePath) ([IO.Path]::GetRandomFileName())
    try {
        Write-CwlJson $tmp $data
        for ($i = 1; $i -lt 10000; $i++) {
            $path = if ($i -eq 1) { "$BasePath.run.json" } else { "$BasePath ($i).run.json" }
            if ([IO.File]::Exists($path)) { continue }
            try { [IO.File]::Move($tmp, $path); return $path }
            catch [IO.IOException] { if (-not [IO.File]::Exists($path)) { throw } }
        }
        throw '実行記録を保存できません。同名のファイルが多いため、出力先またはファイル名を変更してください。'
    }
    finally { if ([IO.File]::Exists($tmp)) { [IO.File]::Delete($tmp) } }
}

function Write-CwlSessionLog {
    <# 入力・条件・結果の要約を実行ログへ記録する。 #>
    param($Log, [Parameter(Mandatory)]$Session)
    if ($null -eq $Log) { return }
    $Log.Masker = Get-CwlSessionMasker $Session
    foreach ($f in $Session.Load.Store.Files) {
        $sha = if ($f.Probe) { $f.Probe.Sha256 } else { '-' }
        Write-CwlRunLog $Log "入力: $($f.Name) / $($f.Format.Summary) / $($f.TotalRecords) 件 (解析不能 $($f.ErrorRecords)) / SHA-256 $sha"
    }
    $c = Get-CwlConditionText $Session
    Write-CwlRunLog $Log "条件: 検索=$($c.Search) / 日時=$($c.TimeRange) / 時刻=$($c.TimeOfDay)"
    $r = $Session.Filter
    Write-CwlRunLog $Log "件数: 有効 $($r.Valid) = 重複除外 $($r.Duplicate) + 日時範囲外 $($r.OutOfRange) + 日時不明 $($r.NoTimestamp) + 検索不一致 $($r.Unmatched) + 除外 $($r.Excluded) + 表示 $($r.Displayed)"
    Write-CwlRunLog $Log ('処理時間: 読み込み {0:0.00} 秒 / 検索 {1:0.00} 秒 / 分析 {2:0.00} 秒 / 最大メモリ {3:#,##0} MB' -f $Session.LoadSeconds, $Session.FilterSeconds, $Session.AnalyzeSeconds, ($Session.Progress.PeakWorkingSet / 1MB))
    foreach ($w in (Get-CwlSessionWarnings $Session)) { Write-CwlRunLog $Log $w 'WARN' }
}

#endregion

#region Findings
# 分析結果の要点を文章にする。
# 必ず算出済みの数値だけから文を作り、値がない項目は書かない。原因の推定や断定は行わない。

function Format-CwlCount { param($Value) return ([long]$Value).ToString('#,##0', [Globalization.CultureInfo]::InvariantCulture) }
function Format-CwlNumber { param($Value, [string]$Format = '#,##0.0') return ([double]$Value).ToString($Format, [Globalization.CultureInfo]::InvariantCulture) }
function Format-CwlPercent {
    param($Ratio)
    if ($null -eq $Ratio) { return '算出不可' }
    $percent = [double]$Ratio * 100
    if ($percent -gt 0 -and $percent -lt 0.05) { return '0.1% 未満' }
    if ($percent -ge 99.95 -and $percent -lt 100) { return '99.9% 超' }
    return (Format-CwlNumber $percent '0.0') + '%'
}

function Format-CwlDuration {
    param([Parameter(Mandatory)][double]$Seconds)
    if ($Seconds -gt 0 -and $Seconds -lt 0.001) { return '1 ミリ秒未満' }
    if ($Seconds -lt 1) { return (Format-CwlNumber ($Seconds * 1000) '0') + ' ミリ秒' }
    if ($Seconds -lt 60) { return (Format-CwlNumber $Seconds '0.#') + ' 秒' }
    $t = [TimeSpan]::FromSeconds([Math]::Round($Seconds))
    $parts = @()
    if ($t.Days) { $parts += "$($t.Days) 日" }
    if ($t.Hours) { $parts += "$($t.Hours) 時間" }
    if ($t.Minutes) { $parts += "$($t.Minutes) 分" }
    if ($t.Seconds -and -not $t.Days) { $parts += "$($t.Seconds) 秒" }
    return ($parts -join ' ')
}

function Get-CwlEmptyResultText {
    param($Filter)
    if (-not $Filter.Valid) { return '分析できるログがありません。入力ファイルの形式と解析結果を確認してください。' }
    if (-not $Filter.InRange) { return '指定した日時・時間帯に一致するログはありません。期間とタイムゾーンの設定を確認してください。' }
    if (-not $Filter.Matched) {
        $reason = '検索条件に一致するログはありません。検索語と対象列を確認してください。'
        if (-not $Filter.Population) { $reason += "日時範囲内の $(Format-CwlCount $Filter.InRange) 件はすべて除外条件にも該当しています。" }
        return $reason
    }
    if ($null -eq $Filter.Spec.Search) { return "日時範囲内の $(Format-CwlCount $Filter.InRange) 件は、すべて除外条件に該当しました。" }
    return "検索条件に一致した $(Format-CwlCount $Filter.Matched) 件は、すべて除外条件に該当しました。"
}

function Get-CwlFindings {
    <# Overview=概要 / Observations=観測事項 / FollowUps=追加調査が必要な事項 / Limits=分析上の制約 #>
    param([Parameter(Mandatory)]$Session, [Cwl.Masker]$Masker)
    $a = $Session.Analysis; $f = $Session.Filter; $load = $Session.Load
    $clock = New-Object Cwl.DisplayClock $Session.DisplayZone
    $short = { param([long]$t) $clock.Format($t, 'yyyy/MM/dd HH:mm:ss.FFFFFFF') }
    $time = { param([long]$t) $clock.Format($t, 'HH:mm:ss.FFFFFFF') }
    $sameDay = $a.HasTime -and $clock.Format($a.RangeStart, 'yyyyMMdd') -eq $clock.Format($a.RangeEnd, 'yyyyMMdd')
    $span = {
        param([long]$x, [long]$y)
        if ($sameDay -and $clock.Format($x, 'yyyyMMdd') -eq $clock.Format($y, 'yyyyMMdd')) { (& $time $x) + ' ～ ' + (& $time $y) }
        else { (& $short $x) + ' ～ ' + (& $short $y) }
    }
    $overview = New-Object 'System.Collections.Generic.List[string]'
    $obs = New-Object 'System.Collections.Generic.List[string]'
    $follow = New-Object 'System.Collections.Generic.List[string]'
    $limits = New-Object 'System.Collections.Generic.List[string]'
    $namedStreams = @($a.Streams | Where-Object { $_.Name -ne '' }).Count

    # ---- 概要
    if ($a.Total -eq 0) {
        if ($load.HasAggregates -and $load.ValidRecords -eq 0) { $overview.Add("集計済み CSV から $(Format-CwlCount $load.AggregateRows) 行読み込みました。各行は時間帯やグループごとの集計結果です。個々のログがないため、ログ単位のエラー率や処理時間の P95 は算出できません。") }
        else { $overview.Add((Get-CwlEmptyResultText $f)) }
    }
    else {
        $where = "入力 $(Format-CwlCount $load.Store.Files.Count) ファイル"
        if ($namedStreams -gt 0) { $where += "、ログストリーム $(Format-CwlCount $namedStreams) 本" }
        if ($a.Options.Target -eq 'displayed' -and $null -ne $f.Spec.Search) {
            $overview.Add("検索に一致し、除外条件に該当しなかった $(Format-CwlCount $a.Total) 件だけを集計しました ($where)。")
        }
        else {
            $scope = if ($null -ne $f.Spec.Search) { '検索条件に一致しないログも含めて、' } else { '' }
            $overview.Add("${scope}日時範囲内で除外条件に該当しなかった $(Format-CwlCount $a.Total) 件を集計しました ($where)。")
        }
        if ($a.HasTime -and $a.MinTicks -eq $a.MaxTicks) {
            $overview.Add("ログの記録時刻は $(& $short $a.MinTicks) です。")
        }
        elseif ($a.HasTime) {
            $elapsed = $a.MaxTicks - $a.MinTicks
            $duration = Format-CwlDuration ($elapsed / [TimeSpan]::TicksPerSecond)
            if ($elapsed -lt [TimeSpan]::TicksPerMillisecond) { $duration = '1 ミリ秒未満' }
            elseif ($elapsed % [TimeSpan]::TicksPerSecond -or ($elapsed -ge [TimeSpan]::TicksPerDay -and $elapsed % [TimeSpan]::TicksPerMinute)) { $duration = "約 $duration" }
            $overview.Add("ログの記録期間は $(& $short $a.MinTicks) ～ $(& $short $a.MaxTicks) ($duration) です。")
        }
        if ($load.HasAggregates) { $overview.Add("集計済み CSV の $(Format-CwlCount $load.AggregateRows) 行は、個々のログの件数やエラー率に含めていません。") }
        if ($a.NoTime) { $overview.Add("日時不明の $(Format-CwlCount $a.NoTime) 件は全体の件数に含め、時系列の集計からは除きました。") }
        $overview.Add("集計対象 $(Format-CwlCount $a.Total) 件のうち、ERROR 系は $(Format-CwlCount $a.Error) 件 (エラー率 $(Format-CwlPercent $a.ErrorRate))、WARN 系は $(Format-CwlCount $a.Warn) 件です。")
        if ($null -ne $f.Spec.Search) {
            if (-not $f.Displayed) { $overview.Add((Get-CwlEmptyResultText $f)) }
            elseif ($f.Excluded) { $overview.Add("検索に一致した $(Format-CwlCount $f.Matched) 件のうち、$(Format-CwlCount $f.Excluded) 件を除外しました。一覧の表示対象は $(Format-CwlCount $f.Displayed) 件です。") }
            else { $overview.Add("検索に一致した $(Format-CwlCount $f.Displayed) 件すべてが一覧の表示対象です。") }
        }
        if ($f.ExcludeHits -gt $f.Excluded) {
            $overview.Add("除外条件に該当したのは合計 $(Format-CwlCount $f.ExcludeHits) 件です。このうち検索に一致しなかった $(Format-CwlCount ($f.ExcludeHits - $f.Excluded)) 件は「検索不一致」に数え、「除外件数」には含めていません。")
        }
        elseif ($null -eq $f.Spec.Search -and $f.ExcludeHits) { $overview.Add("除外条件に該当した $(Format-CwlCount $f.ExcludeHits) 件は集計から除きました。") }
        if ($a.ErrorEvents -gt 0) {
            $kindText = if ($a.UnclassifiedErrors -gt 0) { "$(Format-CwlCount $a.ErrorKinds) 種類まで分類し、$(Format-CwlCount $a.UnclassifiedErrors) 件は未分類" } else { "$(Format-CwlCount $a.ErrorKinds) 種類" }
            $overview.Add("エラー・例外の分類対象は $(Format-CwlCount $a.ErrorEvents) 件 ($kindText) です。ERROR 系に加え、スタックトレースがあるログや、例外クラス名を含む WARN 系・レベル不明のログも対象です。")
        }
        else { $overview.Add('エラー・例外の分類条件に該当するログはありませんでした。') }
    }

    # ---- 観測事項
    if ($a.Errors.Count -gt 0 -and $a.UnclassifiedErrors -eq 0) {
        $e = $a.Errors[0]
        $example = if ($null -ne $Masker) { $Masker.MaskExcerpt($load, $e.FirstSeq, $e.Normalized) } else { $e.Normalized }
        $s = "最も多いエラー・例外は「$([Cwl.Text]::Ellipsis($example, 140))」で、$(Format-CwlCount $e.Count) 件 (分類対象の $(Format-CwlPercent ($e.Count / $a.ErrorEvents))) です。"
        if ($e.First -ne [long]::MaxValue) {
            if ($e.First -eq $e.Last) { $s += "記録時刻は $(& $short $e.First) です。" }
            else { $s += "発生期間は $(& $span $e.First $e.Last) です。" }
        }
        if ($e.DeepestCause) { $s += "例外の連鎖で最後に記録された Caused by は $($e.DeepestCause) です。" }
        $obs.Add($s)
    }
    if ($null -ne $a.Series -and $null -ne $a.Series.PeakError -and $a.Series.TotalErrors -gt 1) {
        $p = $a.Series.PeakError
        $avg = $a.Series.TotalErrors / [Math]::Max([int]1, $a.Series.Buckets.Count)
        $average = if ($avg -lt 0.05) { '0.1 件未満' } else { "$(Format-CwlNumber $avg '0.0') 件" }
        $obs.Add("ERROR 系が最も多い時間帯は $(& $span $p.Start $p.End) (終了時刻を含まない) で、$(Format-CwlCount $p.Error) 件でした。ログがない区間も含め、1 区間 ($($a.Series.IntervalLabel)) あたりの平均は ${average}です。")
    }
    $biased = @($a.Tasks | Where-Object { $a.Tasks.Count -ge 2 -and $_.Error -ge 10 -and $null -ne $_.Bias -and $_.Bias -ge 1.5 })
    foreach ($t in ($biased | Select-Object -First 2)) { $obs.Add("タスク $($t.Name) に ERROR 系の $(Format-CwlPercent $t.ErrorShare) が集中しています (ログ件数の構成比は $(Format-CwlPercent $t.LogShare)、偏り倍率 $(Format-CwlNumber $t.Bias '0.0') 倍)。") }
    if ($a.HttpRecords -gt 0) {
        [long]$n5 = 0; foreach ($k in $a.HttpStatus.Keys) { if ($k -ge 500) { $n5 += $a.HttpStatus[$k] } }
        if ($n5 -gt 0) { $obs.Add("HTTP ステータス 5xx は $(Format-CwlCount $n5) 件で、ステータスを持つログ $(Format-CwlCount $a.HttpRecords) 件の $(Format-CwlPercent ($n5 / $a.HttpRecords)) です。") }
    }
    $main = @($a.Metrics | Where-Object { $_.Rule.IsTime -and $_.Rule.Id -in 'responseTime', 'duration' } | Select-Object -First 1)
    if ($main.Count -eq 0) { $main = @($a.Metrics | Where-Object { $_.Rule.IsTime -and $_.Rule.Id -ne 'timeoutElapsed' } | Select-Object -First 1) }
    foreach ($m in $main) {
        $u = $m.Rule.Unit
        $s = "$($m.Rule.Name)の測定値は $(Format-CwlCount $m.All.Count) 件で、平均 $(Format-CwlNumber $m.All.Mean) $u、中央値 $(Format-CwlNumber $m.All.Median) $u、P95 $(Format-CwlNumber $m.All.P95) $u、最大 $(Format-CwlNumber $m.All.Max) $u です。"
        if ($m.All.Threshold -gt 0) { $s += "閾値 ($(Format-CwlNumber $m.All.Threshold '#,##0.##') $u) を超えた測定値は $(Format-CwlCount $m.All.OverThreshold) 件 ($(Format-CwlPercent $m.All.OverRate)) です。" }
        $obs.Add($s)
    }
    $burst = @($a.Anomalies | Where-Object { $_.Kind -eq '急増' -and $_.Metric -eq 'ERROR 系件数' } | Sort-Object -Property @{ Expression = 'Value'; Descending = $true }, From)
    if ($burst.Count -gt 0) { $obs.Add("ERROR 系の急増候補が見つかりました。該当期間 $(& $span $burst[0].From $burst[0].To) では、1 区間あたり最大 $(Format-CwlNumber $burst[0].Value '#,##0') 件です。") }
    if ($a.GapCount -gt 0) {
        $g = @($a.Gaps | Sort-Object -Property @{ Expression = 'Seconds'; Descending = $true } | Select-Object -First 1)[0]
        $obs.Add("集計対象のログが $(Format-CwlDuration $a.GapThresholdSeconds)以上途切れた時間帯は $(Format-CwlCount $a.GapCount) か所ありました。最も長く途切れたのは $(& $span $g.From $g.To) の $(Format-CwlDuration $g.Seconds)です。")
    }
    if ($a.MaxErrorRun -ge 5 -and $load.Store.Sources[$a.MaxErrorRunSource].Stream) { $obs.Add("同一ストリーム内で ERROR 系が最大 $(Format-CwlCount $a.MaxErrorRun) 件連続しました ($(& $span $a.MaxErrorRunFrom $a.MaxErrorRunTo))。") }
    if ($null -ne $a.FirstHalf -and $a.Series.TotalErrors -ge 10 -and $a.RangeStart -lt $a.RangeEnd) {
        $h1 = $a.FirstHalf; $h2 = $a.SecondHalf
        $obs.Add("期間を前半と後半に分けると、ERROR 系は前半 $(Format-CwlCount $h1.Error) 件 (エラー率 $(Format-CwlPercent $h1.ErrorRate))、後半 $(Format-CwlCount $h2.Error) 件 (エラー率 $(Format-CwlPercent $h2.ErrorRate)) です。")
    }

    # ---- 追加調査
    foreach ($p in ($a.Presets | Where-Object { $_.Rule.Kind -eq 'error' } | Sort-Object -Property @{ Expression = 'Count'; Descending = $true } | Select-Object -First 5)) { $follow.Add("$($p.Rule.Name) ($(Format-CwlCount $p.Count) 件): $($p.Rule.Note)") }
    if ($biased.Count -gt 0) { $follow.Add('エラーが集中しているタスクについて、配置先・起動時刻・停止理由を ECS のイベントで確認してください。ログだけではタスクの状態を判定できません。') }
    if ($a.GapCount -gt 0) { $follow.Add('ログがない時間帯は、検索・除外条件や指定した時間帯の影響も受けます。収集範囲、ログの出力頻度、転送の遅れを確認してください。') }
    if ($a.OrphanContinuations -gt 0) { $follow.Add("先頭のレコードを特定できないスタックトレースの行が $(Format-CwlCount $a.OrphanContinuations) 件あります。検索・日時の条件で先頭行が対象外になっていないか確認してください。") }
    if ($a.Error -gt 0 -and $a.Correlations.Count -eq 0 -and $a.Ids.Count -eq 0) { $follow.Add('関連付けに使える Request ID や Trace ID などを検出できませんでした。時刻やログストリーム、スレッド名も手掛かりにしてください。') }

    # ---- 制約
    $limits.Add('本資料は、入力された CSV の範囲でログを集計したものです。根本原因を確定するものではありません。')
    if ($a.Total -gt 0) {
        $u = $a.LevelCounts[0]
        if ($u -gt 0) { $limits.Add("ログレベルを判定できなかったのは $(Format-CwlCount $u) 件 (集計対象の $(Format-CwlPercent ($u / $a.Total))) です。ERROR 系の件数には含まれません。") }
        $limits.Add('1 回のリクエストで複数のログが出る場合があります。リクエスト数や毎秒の処理件数 (TPS) はログ件数だけでは判断できません。')
        if ($a.SplitMedium + $a.SplitLow -gt 0) { $limits.Add("複数のレコードに分かれたスタックトレースの関連付けのうち、$(Format-CwlCount ($a.SplitMedium + $a.SplitLow)) 件は確度が高くありません (別スレッドのログの割り込み、またはストリーム情報の不足)。") }
    }
    foreach ($file in $load.Store.Files) {
        if (-not $file.IsAggregated -and $file.TotalRecords -in 1000, 10000, 100000) { $limits.Add("$($file.Name) のレコード数がちょうど $(Format-CwlCount $file.TotalRecords) 件です。取得時の件数上限で打ち切られている可能性があります。") }
    }
    foreach ($w in (Get-CwlSessionWarnings $Session)) { $limits.Add($w) }
    if ($Session.Config.masking.enabled) { $limits.Add('マスキングを適用しています。設定した規則に一致した箇所だけを伏せており、完全な匿名化を保証するものではありません。') }
    $anomalyNote = if ($a.Anomalies.Count) { '' }
    elseif (-not $a.Total) { '集計対象のログがないため、異常の有無は判定できません。' }
    elseif (-not $a.HasTime) { '集計対象のログから日時を取得できないため、時系列の異常は判定できません。' }
    elseif (-not @($a.AnomalyMethods | Where-Object { $_.Status -eq '判定済み' }).Count) { '比較できる区間やログが不足しているため、異常の有無は判定できません。' }
    else { '実施できた判定では、異常の候補は見つかりませんでした。' }
    return [pscustomobject]@{ AnomalyNote = $anomalyNote; Overview = $overview.ToArray(); Observations = $obs.ToArray(); FollowUps = $follow.ToArray(); Limits = $limits.ToArray(); MainMetric = $(if ($main.Count) { $main[0] } else { $null }) }
}

#endregion

#region ExcelDesigner
# Excel の起動・終了と、書式・表・グラフ・印刷設定の共通部品。
# 色・フォント・大きさは config/excel-design.json で定義し、全シートで共通に使う。

$script:Xl = @{
    WorkbookSingle = -4167; OpenXml = 51; CalcManual = -4135; CalcAutomatic = -4105
    Left = -4131; Center = -4108; Right = -4152; Top = -4160; CenterAcross = 7; Bottom = -4107
    Continuous = 1; Thin = 2; Medium = -4138; Hairline = 1
    EdgeLeft = 7; EdgeTop = 8; EdgeBottom = 9; EdgeRight = 10; InsideV = 11; InsideH = 12
    ColumnClustered = 51; ColumnStacked = 52; BarClustered = 57; BarStacked = 58; Line = 4; LineMarkers = 65
    AxisCategory = 1; AxisValue = 2; LegendBottom = -4107; Hidden = 0; Visible = -1
    Landscape = 2; Portrait = 1; PaperA4 = 9; SrcRange = 1; Yes = 1; CategoryScale = 2; TickLow = -4134
}

function Import-CwlNative {
    <# Excel のプロセスと権限を調べる Windows API の定義を読み込む。コンパイルに時間がかかるため、Excel を使うときにだけ行う。 #>
    if ('CwlNative.Window' -as [type]) { return }
    Add-CwlType @{ Namespace = 'CwlNative'; Name = 'Window'; MemberDefinition = @'
[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
[DllImport("advapi32.dll")] public static extern bool IsTokenRestricted(IntPtr token);
'@
    }
}

function ConvertTo-CwlColor {
    <# #RRGGBB を Excel の色番号 (BGR) へ変換する。 #>
    param([Parameter(Mandatory)][string]$Hex)
    $h = $Hex.TrimStart('#')
    return [Convert]::ToInt32($h.Substring(0, 2), 16) + 256 * [Convert]::ToInt32($h.Substring(2, 2), 16) + 65536 * [Convert]::ToInt32($h.Substring(4, 2), 16)
}

function ConvertTo-CwlColumnName {
    param([Parameter(Mandatory)][int]$Index)
    $n = $Index; $s = ''
    while ($n -gt 0) { $r = ($n - 1) % 26; $s = [string][char](65 + $r) + $s; $n = [int](($n - 1 - $r) / 26) }
    return $s
}

function Get-CwlAddress {
    param([int]$Row, [int]$Column, [int]$LastRow = 0, [int]$LastColumn = 0, [switch]$Absolute)
    $d = if ($Absolute) { '$' } else { '' }
    $a = $d + (ConvertTo-CwlColumnName $Column) + $d + $Row
    if ($LastRow -gt 0) { $a += ':' + $d + (ConvertTo-CwlColumnName $LastColumn) + $d + $LastRow }
    return $a
}

function Test-CwlRestrictedToken {
    Import-CwlNative
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    try { return [CwlNative.Window]::IsTokenRestricted($identity.Token) }
    finally { $identity.Dispose() }
}

function New-CwlExcelStartException {
    # メッセージの言語や PowerShell のラッパーに依存せず、COM が返した HRESULT で対処を分ける。
    param([Exception]$Cause, [bool]$Restricted)
    $base = $Cause.GetBaseException()
    $hr = $base.HResult.ToString('X8')
    $message = switch ($hr) {
        '80080005' {
            if ($Restricted -or -not [Environment]::UserInteractive) {
                'Excel の自動操作を開始できませんでした。現在の実行環境には制限があります。Windows にサインインした通常のデスクトップで「.\Start-CLI.bat -CheckExcel」を実行し、結果を比較してください。'
            }
            else {
                'Excel の自動操作を開始できませんでした。Excel を単独で起動し、初回設定や確認画面が残っていないか確認してください。作業中のブックを保存して Excel を閉じ、「.\Start-CLI.bat -CheckExcel」で再確認してください。'
            }
        }
        '80040154' { 'Excel の自動操作に必要な COM クラスが登録されていません。デスクトップ版 Excel のインストール状態を確認してください。' }
        '80070005' { 'Excel の自動操作が拒否されました。実行環境で Office の自動操作が許可されているか確認してください。' }
        default { "Excel を起動できませんでした。$($base.Message)" }
    }
    return [Cwl.CwlException]::new('EXCEL_START', "$message (0x$hr) 詳しくは docs\Troubleshooting.md の「Excel の起動診断」を参照してください。", $Cause)
}

$script:ActiveContext = $null

function Start-CwlExcel {
    <#
      Excel を専用のプロセスとして起動し、出力処理で共有する状態を返す。
      PowerShell の COM 呼び出しは現在のカルチャに依存するため (日本語環境では NumberFormat に "General" を指定できないなど)、
      処理中はスレッドのカルチャを en-US に固定する。
    #>
    param([Parameter(Mandatory)]$Design, [string]$HeaderText = '', [string]$FooterText = '')
    if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { throw 'Excel の操作は STA スレッドで実行する必要があります。' }
    Import-CwlNative
    $ctx = [pscustomobject]@{
        App = $null; Workbook = $null; ProcessId = 0; ProcessStart = $null; Culture = [Threading.Thread]::CurrentThread.CurrentCulture
        Design = $Design; Color = @{}; Sheets = (New-Object 'System.Collections.Generic.List[string]'); TableNo = 0; PrinterAvailable = $true; ThemeApplied = $false
        Template = '~template'; HeaderText = $HeaderText; FooterText = $FooterText; PrintDeferred = $false
        CreatedStyles = (New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal))
        SectionRows = (New-Object 'System.Collections.Generic.List[int]')
        ChartSheet = $null; ChartColumn = 2; Warnings = (New-Object 'System.Collections.Generic.List[string]'); ChartCount = 0
    }
    foreach ($k in @('title', 'header', 'headerText', 'subHeader', 'background', 'stripe', 'border', 'strong', 'text', 'muted')) { $ctx.Color[$k] = ConvertTo-CwlColor $Design.colors[$k] }
    $ctx.Color['chart'] = @($Design.colors.chart | ForEach-Object { ConvertTo-CwlColor $_ })
    [Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::GetCultureInfo('en-US')
    try {
        try { $app = New-Object -ComObject Excel.Application -ErrorAction Stop }
        catch { throw (New-CwlExcelStartException $_.Exception (Test-CwlRestrictedToken)) }
        $ctx.App = $app
        [uint32]$procId = 0
        [void][CwlNative.Window]::GetWindowThreadProcessId([IntPtr]$app.Hwnd, [ref]$procId)
        $ctx.ProcessId = [int]$procId
        try { $ctx.ProcessStart = (Get-Process -Id $ctx.ProcessId -ErrorAction Stop).StartTime } catch { $ctx.ProcessStart = $null }
        $app.Visible = $false
        $app.DisplayAlerts = $false
        $app.ScreenUpdating = $false
        $app.EnableEvents = $false
        $app.AutomationSecurity = 3
        $ctx.Workbook = $app.Workbooks.Add($script:Xl.WorkbookSingle)
        $app.Calculation = $script:Xl.CalcManual
        Initialize-CwlWorkbook $ctx
    }
    catch { Stop-CwlExcel $ctx; throw }
    return $ctx
}

function Test-CwlExcelStartup {
    <# 出力と同じ COM 起動・ブック初期化・終了処理を、入力 CSV や保存先に依存せずに確認する。 #>
    param([switch]$Quiet)
    if (-not $Quiet) {
        $bits = if ([Environment]::Is64BitProcess) { 64 } else { 32 }
        $registered = if ($null -ne [Type]::GetTypeFromProgID('Excel.Application')) { 'あり' } else { 'なし' }
        $restricted = if (Test-CwlRestrictedToken) { 'あり' } else { 'なし' }
        [Console]::Out.WriteLine("PowerShell $($PSVersionTable.PSVersion) ($bits ビット) / Excel の COM 登録 $registered / 実行トークンの制限 $restricted")
        [Console]::Out.WriteLine('Excel の起動とブックの作成を確認しています。応答がない場合は Windows のタイムアウトまで待ちます。')
    }
    $ctx = Start-CwlExcel (Get-CwlExcelDesign)
    try {
        $version = [string]$ctx.App.Version
        # プリンター未設定など、起動時の注意事項は終了処理の失敗と区別する。
        $beforeStop = $ctx.Warnings.Count
        if (-not $Quiet) { foreach ($warning in $ctx.Warnings) { [Console]::Out.WriteLine("注意: $warning") } }
    }
    finally { Stop-CwlExcel $ctx }
    if ($ctx.Warnings.Count -gt $beforeStop) { throw [Cwl.CwlException]::new('EXCEL_STOP', ($ctx.Warnings[$beforeStop..($ctx.Warnings.Count - 1)] -join ' ')) }
    if (-not $Quiet) { [Console]::Out.WriteLine("Excel $version の起動、ブックの作成と終了を確認しました。ファイルは保存していません。") }
}

function Use-CwlStyle {
    <# 名前付きスタイルを初回使用時だけブックに作成する (続きのブックや部分出力で不要な COM 呼び出しを避ける)。 #>
    param($Context, [Parameter(Mandatory)][string]$Name)
    if ($Name -eq 'Cwl_num3') { $Name = 'Cwl_num' }
    elseif ($Name -eq 'Cwl_num3_top') { $Name = 'Cwl_num_top' }
    if ($Context.CreatedStyles.Contains($Name)) { return $Name }
    $wb = $Context.Workbook; $d = $Context.Design; $col = $Context.Color; $x = $script:Xl; $z = $d.sizes
    if ($Name.StartsWith('Cwl_', [StringComparison]::Ordinal)) {
        $top = $Name.EndsWith('_top', [StringComparison]::Ordinal)
        $kind = if ($top) { $Name.Substring(4, $Name.Length - 8) } else { $Name.Substring(4) }
        $spec = switch ($kind) {
            'text'    { @('@', $x.Left) }
            'center'  { @('@', $x.Center) }
            'wrap'    { @('@', $x.Left, 1) }
            'int'     { @('#,##0_ ', $x.Right) }
            'id'      { @('0_ ', $x.Right) }
            'num'     { @('#,##0.00_ ', $x.Right) }
            'num1'    { @('#,##0.0_ ', $x.Right) }
            'pct'     { @('0.0%_ ', $x.Right) }
            'date'    { @('yyyy/mm/dd hh:mm:ss.000', $x.Center) }
            'datesec' { @('yyyy/mm/dd hh:mm:ss', $x.Center) }
            default   { throw "内部エラー: 未定義の表スタイルです ($Name)。" }
        }
        $s = $wb.Styles.Add($Name)
        $s.IncludeFont = $false; $s.IncludeBorder = $false; $s.IncludePatterns = $false; $s.IncludeProtection = $false
        $s.NumberFormat = $spec[0]; $s.HorizontalAlignment = $spec[1]
        if ($kind -in 'text', 'wrap') { $s.IndentLevel = 1 }
        if ($top) { $s.VerticalAlignment = $x.Top }
        if ($spec.Count -gt 2) { $s.WrapText = $true }
    }
    else {
        $part = $Name.Substring(3)
        $v = switch ($part) {
            'Title'       { @($z.title, 1, 'headerText', 'title', $x.Left, 0, 0, '@') }
            'Sub'         { @(9, 0, 'text', '', $x.Left, 0, 0, '@') }
            'Note'        { @($z.note, 0, 'muted', '', $x.Left, 0, 0, '@') }
            'NoteLine'    { @($z.note, 0, 'muted', '', $x.Left, 0, 1, '@') }
            'Section'     { @($z.section, 1, 'strong', 'subHeader', $x.Left, 0, 0, '@') }
            'Para'        { @($z.body, 0, 'text', '', $x.Left, 1, 0, '@') }
            'Notice'      { @($z.body, 0, 'text', 'stripe', $x.Left, 1, 1, '@') }
            'Label'       { @($z.body, 0, 'strong', 'stripe', $x.Left, 1, 1, '@') }
            'Fact'        { @($z.body, 0, 'text', '', $x.Left, 1, 1, '@') }
            'FactNumber'  { @($z.body, 0, 'text', '', $x.Right, 0, 1, '#,##0') }
            'FactPercent' { @($z.body, 0, 'text', '', $x.Right, 0, 1, '0.00%') }
            'FactMuted'   { @($z.body, 0, 'muted', '', $x.Left, 0, 1, '@') }
            'Check'       { @($z.body, 1, 'strong', '', $x.Right, 0, 1, '') }
            'KpiLabel'    { @($z.body, 1, 'muted', 'stripe', $x.Center, 0, 0, '@') }
            'KpiValue'    { @($z.kpiValue, 1, 'strong', 'stripe', $x.Center, 0, 0, '#,##0') }
            'KpiRate'     { @($z.kpiValue, 1, 'strong', 'stripe', $x.Center, 0, 0, '0.00%') }
            'KpiText'     { @($z.kpiValue, 1, 'strong', 'stripe', $x.Center, 0, 0, '@') }
            'KpiNote'     { @($z.note, 0, 'muted', 'stripe', $x.Center, 0, 0, '@') }
            'Cover'       { @(24, 1, 'strong', '', $x.Left, 0, 0, '@') }
            'CoverSub'    { @(11, 0, 'muted', '', $x.Left, 0, 0, '@') }
            'CoverMark'   { @(11, 1, 'strong', '', $x.Right, 0, 0, '@') }
            'CoverLabel'  { @($z.body, 0, 'muted', '', $x.Left, 0, 1, '@') }
            'CoverFact'   { @(10, 0, 'text', '', $x.Left, 0, 1, '@') }
            'Head'        { @($z.body, 1, 'headerText', 'header', $x.Center, 0, 0, '@') }
            'Link'        { @($z.body, 0, 'text', '', $x.Left, 0, 0, '@') }
            'Muted'       { @($z.body, 0, 'muted', '', $x.Left, 0, 0, '@') }
            default       { throw "内部エラー: 未定義のスタイルです ($Name)。" }
        }
        $s = $wb.Styles.Add($Name)
        if ([double]$v[0] -ne [double]$z.body) { $s.Font.Size = [double]$v[0] }
        if ($v[1]) { $s.Font.Bold = $true }
        if ($v[2] -ne 'text') { $s.Font.Color = $col[$v[2]] }
        if ($v[3]) { $s.Interior.Color = $col[$v[3]] }
        $s.HorizontalAlignment = $v[4]
        if ($v[5]) { $s.WrapText = $true }
        if ($v[6]) { $b = $s.Borders.Item($x.Bottom); $b.LineStyle = $x.Continuous; $b.Weight = $x.Thin; $b.Color = $col.border }
        if ($v[7]) { $s.NumberFormat = $v[7] }
        if ($part -eq 'Link') { $s.Font.Underline = 2 }
        if ($part -in 'KpiLabel', 'KpiValue', 'KpiRate', 'KpiText', 'KpiNote') {
            foreach ($e in -4131, -4152) { $b = $s.Borders.Item($e); $b.LineStyle = $x.Continuous; $b.Weight = 4; $b.Color = $col.background }
            if ($part -eq 'KpiLabel') { $b = $s.Borders.Item($x.Top); $b.LineStyle = $x.Continuous; $b.Weight = -4138; $b.Color = $col.header }
        }
    }
    [void]$Context.CreatedStyles.Add($Name)
    return $Name
}

function Initialize-CwlWorkbook {
    <#
      標準フォント、表スタイル、ひな形シートを定義する。
      名前付きスタイルは初回使用時 (Use-CwlStyle) に作成し、起動時・続きのブック作成時の COM 呼び出しを抑える。
    #>
    param($Context)
    $script:ActiveContext = $Context
    if (-not $Context.PSObject.Properties['CreatedStyles']) { Add-Member -InputObject $Context -NotePropertyName CreatedStyles -NotePropertyValue (New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)) }
    if (-not $Context.PSObject.Properties['PrintDeferred']) { Add-Member -InputObject $Context -NotePropertyName PrintDeferred -NotePropertyValue $false }
    $Context.CreatedStyles.Clear()
    $Context.PrintDeferred = $false
    $wb = $Context.Workbook; $d = $Context.Design; $col = $Context.Color; $x = $script:Xl
    [void][Cwl.FontMetrics]::Apply($d.font, [single]$d.sizes.body)
    $normal = $wb.Styles.Item('Normal')
    $normal.Font.Name = $d.font
    $normal.Font.Size = [double]$d.sizes.body
    $normal.Font.Color = $col.text
    $normal.VerticalAlignment = $x.Center

    # テーマの色とフォントを変えておくと、グラフの既定の配色もモノトーンになり、系列ごとの設定が不要になる。
    try {
        $scheme = $wb.Theme.ThemeColorScheme
        $chart = $col.chart
        for ($i = 0; $i -lt 6; $i++) { $scheme.Colors(5 + $i).RGB = $chart[$i % $chart.Count] }
        $scheme.Colors(3).RGB = $col.title; $scheme.Colors(4).RGB = $col.subHeader; $scheme.Colors(11).RGB = $col.text; $scheme.Colors(12).RGB = $col.muted
        foreach ($f in $wb.Theme.ThemeFontScheme.MinorFont, $wb.Theme.ThemeFontScheme.MajorFont) { $f.Item(1).Name = $d.font; $f.Item(3).Name = $d.font }
        $Context.ThemeApplied = $true
    }
    catch { $Context.ThemeApplied = $false; Write-Verbose "テーマを変更できません: $($_.Exception.Message)" }

    # 見出し・交互行・罫線をまとめた表スタイル。絞り込みをしても縞模様が崩れない。
    $style = $wb.TableStyles.Add('CwlTable')
    $style.ShowAsAvailableTableStyle = $true
    $whole = $style.TableStyleElements.Item(0)
    foreach ($edge in 7, 8, 9, 10, 11, 12) { $b = $whole.Borders.Item($edge); $b.LineStyle = $x.Continuous; $b.Weight = $x.Thin; $b.Color = $col.border }
    $head = $style.TableStyleElements.Item(1)
    $head.Interior.Color = $col.header; $head.Font.Color = $col.headerText; $head.Font.Bold = $true
    $style.TableStyleElements.Item(6).Interior.Color = $col.stripe

    # 印刷設定は 1 枚あたり 1 秒近くかかるため、設定済みのひな形シートを複製して使う。
    $t = $wb.Worksheets.Item(1)
    $t.Name = $Context.Template
    [Cwl.ExcelCom]::Set($t.Range('A:A'), 'ColumnWidth', [double]1.5)
    $Context.App.ActiveWindow.DisplayGridlines = $false
    Set-CwlPageSetup $Context $t
    # 印刷設定の後は改ページ位置の点線が表示され、行の高さを変えるたびに再計算されて約 6 倍遅くなる。見た目にも不要なため消す。
    $t.DisplayPageBreaks = $false
}

function Set-CwlPageSetup {
    param($Context, $Sheet)
    $app = $Context.App; $x = $script:Xl
    $batched = $false
    try {
        try { $app.PrintCommunication = $false; $batched = $true } catch { $batched = $false }
        $p = $Sheet.PageSetup
        $p.Orientation = $x.Landscape
        $p.PaperSize = $x.PaperA4
        $p.Zoom = $false
        $p.FitToPagesWide = 1
        $p.FitToPagesTall = $false
        $p.LeftMargin = 34; $p.RightMargin = 34; $p.TopMargin = 45; $p.BottomMargin = 42; $p.HeaderMargin = 20; $p.FooterMargin = 18
        $p.CenterHorizontally = $true
        $font = '&"' + $Context.Design.font + ',標準"&8'
        $p.LeftHeader = $font + $Context.HeaderText.Replace('&', '&&')
        $p.RightHeader = $font + '&A'
        $p.LeftFooter = $font + $Context.FooterText.Replace('&', '&&')
        $p.RightFooter = $font + $Context.Design.page.footer
        if ($batched) { $app.PrintCommunication = $true; $batched = $false }
    }
    catch {
        # プリンターが 1 台も登録されていない環境では設定できない。資料の内容には影響しないため続行する。
        $Context.PrinterAvailable = $false
        $Context.Warnings.Add("印刷設定を適用できませんでした (プリンターが登録されていない可能性があります): $($_.Exception.Message)")
    }
    finally { if ($batched) { try { $app.PrintCommunication = $true } catch { Write-Verbose $_.Exception.Message } } }
}

function Remove-CwlTemplate {
    <# 保存の前に、保留していた印刷設定を確定してひな形シートを取り除く。 #>
    param($Context)
    if ($Context.PrintDeferred) {
        try { $Context.App.PrintCommunication = $true } catch { Write-Verbose $_.Exception.Message }
        $Context.PrintDeferred = $false
    }
    $Context.App.DisplayAlerts = $false
    [void]$Context.Workbook.Worksheets.Item($Context.Template).Delete()
}

function Stop-CwlExcel {
    <#
      ブックを閉じて Excel を終了し、COM オブジェクトを解放する。
      解放後もプロセスが残った場合に限り、本ツールが起動したプロセスであることを PID と開始時刻で確認して終了する。
      利用者が開いている Excel には影響しない。
    #>
    param($Context)
    if ($null -eq $Context) { return }
    if ([object]::ReferenceEquals($script:ActiveContext, $Context)) { $script:ActiveContext = $null }
    if ($Context.PrintDeferred -and $null -ne $Context.App) { try { $Context.App.PrintCommunication = $true } catch { Write-Verbose $_.Exception.Message }; $Context.PrintDeferred = $false }
    $procId = $Context.ProcessId
    $started = $Context.ProcessStart
    if ($null -ne $Context.Workbook) { try { $Context.Workbook.Close($false) } catch { Write-Verbose "ブックを閉じる処理で例外: $($_.Exception.Message)" } }
    if ($null -ne $Context.App) { try { $Context.App.DisplayAlerts = $false; $Context.App.Quit() } catch { Write-Verbose "Excel の終了処理で例外: $($_.Exception.Message)" } }
    foreach ($name in 'ChartSheet', 'Workbook', 'App') {
        $o = $Context.$name
        $Context.$name = $null
        if ($null -ne $o -and [Runtime.InteropServices.Marshal]::IsComObject($o)) { try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($o) } catch { Write-Verbose $_.Exception.Message } }
        $o = $null
    }
    [Threading.Thread]::CurrentThread.CurrentCulture = $Context.Culture
    # 途中で生成された Range や Chart などの参照は、ガベージコレクションで解放する。
    $Error.Clear()
    for ($i = 0; $i -lt 2; $i++) { [GC]::Collect(); [GC]::WaitForPendingFinalizers() }
    if ($procId -le 0) { return }
    $limit = [DateTime]::UtcNow.AddSeconds(15)
    while ([DateTime]::UtcNow -lt $limit) {
        if (-not (Get-Process -Id $procId -ErrorAction SilentlyContinue)) { return }
        Start-Sleep -Milliseconds 100
    }
    $p = Get-Process -Id $procId -ErrorAction SilentlyContinue
    if ($null -ne $p -and $p.ProcessName -eq 'EXCEL' -and $null -ne $started -and $p.StartTime -eq $started) {
        try { $p.Kill(); $Context.Warnings.Add('Excel が終了しなかったため、本ツールが起動した Excel プロセスを強制終了しました。') } catch { $Context.Warnings.Add("Excel プロセス (PID $procId) を終了できませんでした。タスクマネージャーで確認してください。") }
    }
}

function Set-CwlRange {
    <# 範囲に値 (単一の値または 2 次元配列) とスタイルをまとめて設定する。 #>
    param($Sheet, [string]$Address, $Value, [string]$Style = '')
    $r = $Sheet.Range($Address)
    if ($Style) { [Cwl.ExcelCom]::Set($r, 'Style', (Use-CwlStyle $script:ActiveContext "Cwl$Style")) }
    if ($null -ne $Value) {
        if ($Value -is [string]) {
            # 日付や数値への自動変換を防ぐため、常に「'」を付けて文字列として書き込む。
            $t = [Cwl.CellText]::Normalize($Value)
            if ($t.Length -gt [Cwl.CellText]::ExcelLimit) { $t = [Cwl.Text]::Left($t, [Cwl.CellText]::ExcelLimit - 1) + '…' }
            [Cwl.ExcelCom]::Value($r, "'" + $t)
        }
        else { [Cwl.ExcelCom]::Value($r, $Value) }
    }
}

function Set-CwlHeights {
    <# 行ごとの高さを、同じ高さの行をまとめて設定する。 #>
    param($Sheet, [int]$FirstRow, [double[]]$Heights, [double]$Skip = -1)
    foreach ($p in [Cwl.ExcelCom]::RowHeightPlan($FirstRow, $Heights, $Skip)) { [Cwl.ExcelCom]::Set($Sheet.Range($p.Value), 'RowHeight', [double]$p.Key) }
}

function Add-CwlSheet {
    <# シートを末尾に追加し、題名と対象期間の行を作る。 #>
    param($Context, [Parameter(Mandatory)][string]$Name, [string]$Title, [string]$Subtitle = '', [string]$Note = '', [double[]]$Widths = @(), [int]$TitleColumns = 0, [switch]$NoHeader)
    $wb = $Context.Workbook
    [void]$wb.Worksheets.Item($Context.Template).Copy([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
    $ws = $wb.Worksheets.Item($wb.Worksheets.Count)
    $ws.Name = $Name
    $ws.DisplayPageBreaks = $false
    $Context.Sheets.Add($Name)
    $Context.SectionRows.Clear()
    # 同じ幅の列が続く場合はまとめて設定する。
    $i = 0
    while ($i -lt $Widths.Count) {
        $j = $i
        while ($j + 1 -lt $Widths.Count -and $Widths[$j + 1] -eq $Widths[$i]) { $j++ }
        [Cwl.ExcelCom]::Set($ws.Range("$(ConvertTo-CwlColumnName ($i + 2)):$(ConvertTo-CwlColumnName ($j + 2))"), 'ColumnWidth', [double][Math]::Min([double]250, $Widths[$i]))
        $i = $j + 1
    }
    if (-not $NoHeader) {
        $last = if ($TitleColumns -gt 0) { $TitleColumns + 1 } else { $Widths.Count + 1 }
        Set-CwlRange $ws (Get-CwlAddress 1 2 1 $last) $null 'Title'
        Set-CwlRange $ws 'B1' (' ' + $Title)
        Set-CwlRange $ws 'B2' $Subtitle 'Sub'
        Set-CwlRange $ws (Get-CwlAddress 3 2 3 $last) $null 'NoteLine'
        if ($Note) { Set-CwlRange $ws 'B3' $Note }
        Set-CwlHeights $ws 1 @(30, 18, 16, 8)
    }
    return $ws
}

function Add-CwlSection {
    <# 節の見出し。次に書き込む行番号を返す。 #>
    param($Context, $Sheet, [int]$Row, [string]$Text, [int]$LastColumn, [string]$Note = '')
    $Context.SectionRows.Add($Row)
    Set-CwlRange $Sheet (Get-CwlAddress $Row 2 $Row $LastColumn) $null 'Section'
    Set-CwlRange $Sheet (Get-CwlAddress $Row 2) ('■ ' + $Text)
    if ($Note) {
        Set-CwlRange $Sheet (Get-CwlAddress ($Row + 1) 2) $Note 'Note'
        Set-CwlHeights $Sheet $Row @(20, 15)
        return $Row + 2
    }
    Set-CwlHeights $Sheet $Row @(, 20)
    return $Row + 1
}

function Add-CwlParagraphs {
    <# 複数列にまたがる文章。結合は文章の行だけに限定し、折り返し後の行数に合わせて高さを決める。Width は合計の列幅。 #>
    param($Context, $Sheet, [int]$Row, [AllowEmptyCollection()][string[]]$Texts, [int]$LastColumn, [double]$Width, [string]$Mark = '・', [switch]$Numbered, [string]$Style = 'Para')
    if ($Texts.Count -eq 0) { return $Row }
    $m = New-Object 'object[,]' $Texts.Count, 1
    $h = New-Object 'double[]' $Texts.Count
    for ($i = 0; $i -lt $Texts.Count; $i++) {
        $t = [Cwl.CellText]::Normalize($(if ($Numbered) { "($($i + 1)) " } elseif ($Mark) { "$Mark " } else { '' }) + $Texts[$i])
        $m[$i, 0] = "'" + $t
        $h[$i] = [Math]::Min([double]400, 5 + 13.5 * [Cwl.CellText]::Lines($t, $Width * 0.95, 25))
    }
    $last = $Row + $Texts.Count - 1
    $r = $Sheet.Range((Get-CwlAddress $Row 2 $last $LastColumn))
    [void]$r.Merge($true)
    [Cwl.ExcelCom]::Set($r, 'Style', (Use-CwlStyle $Context "Cwl$Style"))
    Set-CwlRange $Sheet (Get-CwlAddress $Row 2 $last 2) $m
    Set-CwlHeights $Sheet $Row $h
    return $last + 1
}

function Add-CwlFacts {
    <# 項目名と説明を並べた一覧。Items は @(名前, 値) の配列。 #>
    param($Context, $Sheet, [int]$Row, [object[]]$Items, [int]$LastColumn, [double]$ValueWidth, [int]$MaxLines = 8)
    $n = $Items.Count
    $labels = New-Object 'object[,]' $n, 1; $values = New-Object 'object[,]' $n, 1; $h = New-Object 'double[]' $n
    for ($i = 0; $i -lt $n; $i++) {
        $labels[$i, 0] = "'" + [string]$Items[$i][0]
        $v = [string]$Items[$i][1]; if ($v -eq '') { $v = '-' }
        $v = [Cwl.CellText]::Normalize($v)
        if ($v.Length -gt 32000) { $v = [Cwl.Text]::Left($v, 31999) + '…' }
        $values[$i, 0] = "'" + $v
        $h[$i] = [Math]::Max([double]$Context.Design.row.body, 4 + 12.75 * [Cwl.CellText]::Lines($v, $ValueWidth * 0.95, $MaxLines))
    }
    $last = $Row + $n - 1
    Set-CwlRange $Sheet (Get-CwlAddress $Row 2 $last 2) $labels 'Label'
    $r = $Sheet.Range((Get-CwlAddress $Row 3 $last $LastColumn))
    if ($LastColumn -gt 3) { [void]$r.Merge($true) }
    [Cwl.ExcelCom]::Set($r, 'Style', (Use-CwlStyle $Context 'CwlFact'))
    Set-CwlRange $Sheet (Get-CwlAddress $Row 3 $last 3) $values
    Set-CwlHeights $Sheet $Row $h
    return $last + 1
}

function Add-CwlNotice {
    <# 対象データがない場合などの説明。 #>
    param($Context, $Sheet, [int]$Row, [string]$Text, [int]$LastColumn, [double]$Width)
    return (Add-CwlParagraphs $Context $Sheet $Row @($Text) $LastColumn $Width -Mark '' -Style 'Notice') + 1
}

function Add-CwlTable {
    <#
      見出しつきの表を作る。Columns は @{ Name; Kind; Align } の配列。
      Kind: text / int / num / num1 / num3 / pct / date / center / wrap
      データは 2 次元配列、または RowProvider (開始位置と件数を受け取り 2 次元配列を返す処理) で渡す。
      戻り値: 見出し行・最終行・列範囲。
    #>
    param($Context, $Sheet, [int]$Row, [int]$Column, [object[]]$Columns, $Data, [scriptblock]$RowProvider, [int]$RowCount = -1, [double]$RowHeight = 0, [int]$HeaderLines = 1,
        [int]$MaxLines = 1, [double[]]$WrapWidths = @(), [int]$ChunkSize = 5000, $Progress, [switch]$NoFilter, [switch]$FixedRows, [int]$ExtendTo = 0)
    $n = $Columns.Count
    if ($null -ne $Data) {
        if ($Data.Rank -ne 2) { throw '内部エラー: 表のデータは 2 次元配列で渡してください。' }
        $RowCount = $Data.GetLength(0)
    }
    if ($RowHeight -le 0) { $RowHeight = [double]$Context.Design.row.body }
    $lastCol = $Column + $n - 1
    $wraps = New-Object 'double[]' $WrapWidths.Count
    for ($i = 0; $i -lt $wraps.Length; $i++) { $wraps[$i] = $WrapWidths[$i] * 0.955 } # 印刷時は画面より文字が広くなるため、余裕を見込む
    $body = [Math]::Max([int]1, $RowCount)
    $first = $Row + 1; $last = $Row + $body

    $head = New-Object 'object[,]' 1, $n
    for ($c = 0; $c -lt $n; $c++) { $head[0, $c] = [Cwl.CellText]::Guard([string]$Columns[$c].Name) }
    $hr = $Sheet.Range((Get-CwlAddress $Row $Column $Row $lastCol))
    $hr.NumberFormat = '@'
    [Cwl.ExcelCom]::Value($hr, $head)

    # 値を書き込む前に行の高さを固定する。折り返しのある列で Excel が自動調整を繰り返すことを防ぐため。
    [Cwl.ExcelCom]::Set($Sheet.Range("${first}:${last}"), 'RowHeight', $RowHeight)
    $suffix = if ($MaxLines -gt 1) { '_top' } else { '' }
    $wrapIdx = New-Object 'System.Collections.Generic.List[int]'
    $c = 0
    while ($c -lt $n) {
        $kind = [string]$Columns[$c].Kind
        $e = $c
        while ($e + 1 -lt $n -and [string]$Columns[$e + 1].Kind -eq $kind) { $e++ }
        [Cwl.ExcelCom]::Set($Sheet.Range((Get-CwlAddress $first ($Column + $c) $last ($Column + $e))), 'Style', (Use-CwlStyle $Context "Cwl_$kind$suffix"))
        if ($kind -eq 'wrap') { for ($i = $c; $i -le $e; $i++) { $wrapIdx.Add($i) } }
        $c = $e + 1
    }

    $done = 0
    while ($done -lt $RowCount) {
        $take = [Math]::Min($ChunkSize, $RowCount - $done)
        if ($null -ne $Progress) { $Progress.ThrowIfCancelled() }
        if ($null -ne $Data) {
            if ($done -eq 0 -and $take -eq $RowCount) { $block = $Data }
            else { $block = New-Object 'object[,]' $take, $n; [Array]::Copy($Data, $done * $n, $block, 0, $take * $n) }
        }
        else { $block = & $RowProvider $done $take }
        for ($c = 0; $c -lt $n; $c++) { if ([string]$Columns[$c].Kind -eq 'datesec') { [Cwl.ExcelCom]::TruncateToSeconds($block, $c) } }
        [Cwl.ExcelCom]::Value($Sheet.Range((Get-CwlAddress ($first + $done) $Column ($first + $done + $take - 1) $lastCol)), $block)
        if ($MaxLines -gt 1 -and $wrapIdx.Count -gt 0 -and -not $FixedRows) {
            $lines = [Cwl.RowSource]::EstimateLines($block, $wrapIdx.ToArray(), $wraps, $MaxLines)
            $h = New-Object 'double[]' $lines.Length
            for ($i = 0; $i -lt $lines.Length; $i++) { $h[$i] = if ($lines[$i] -le 1) { $RowHeight } else { 4 + 12.75 * $lines[$i] } }
            Set-CwlHeights $Sheet ($first + $done) $h $RowHeight
        }
        $done += $take
        if ($null -ne $Progress) { $Progress.Add($take) }
    }

    $Context.TableNo++
    $lo = $Sheet.ListObjects.Add($script:Xl.SrcRange, $Sheet.Range((Get-CwlAddress $Row $Column $last $lastCol)), $null, $script:Xl.Yes)
    $lo.Name = 'T{0:000}' -f $Context.TableNo
    $lo.TableStyle = 'CwlTable'
    if ($NoFilter -or $RowCount -le 0) { $lo.ShowAutoFilterDropDown = $false }
    $hr.HorizontalAlignment = $script:Xl.Center
    $hr.WrapText = $true
    Set-CwlHeights $Sheet $Row @(, (6 + 13.5 * $HeaderLines))
    if ($ExtendTo -gt $lastCol) {
        # 最終列の文字が右へはみ出す表では、見出しの帯と罫線も右端まで伸ばす。
        Set-CwlRange $Sheet (Get-CwlAddress $Row ($lastCol + 1) $Row $ExtendTo) $null 'Head'
        $b = $Sheet.Range((Get-CwlAddress $first ($lastCol + 1) $last $ExtendTo)).Borders
        foreach ($e in $script:Xl.EdgeBottom, $script:Xl.InsideH) { if ($e -eq $script:Xl.InsideH -and $body -lt 2) { continue }; $b.Item($e).LineStyle = $script:Xl.Continuous; $b.Item($e).Color = $Context.Color.border }
    }
    return [pscustomobject]@{ HeaderRow = $Row; FirstRow = $first; LastRow = $last; FirstColumn = $Column; LastColumn = $lastCol; RowCount = $RowCount; Next = $last + 2 }
}

# ---------------------------------------------------------------- グラフ

function Add-CwlChartData {
    <#
      グラフの元データを専用シートに書き込む。グラフは本文の表ではなくこの写しを参照するため、
      表の並べ替えや絞り込みを行ってもグラフは変わらない。
    #>
    param($Context, [string]$Title, [string[]]$Headers, [object[,]]$Data)
    $ws = $Context.ChartSheet
    $c = $Context.ChartColumn
    $rows = $Data.GetLength(0); $cols = $Data.GetLength(1)
    Set-CwlRange $ws (Get-CwlAddress 5 $c) $Title
    $h = New-Object 'object[,]' 1, $cols
    for ($i = 0; $i -lt $cols; $i++) { $h[0, $i] = "'" + $Headers[$i] }
    Set-CwlRange $ws (Get-CwlAddress 6 $c 6 ($c + $cols - 1)) $h 'Head'
    $ws.Range((Get-CwlAddress 7 $c (6 + $rows) $c)).NumberFormat = '@'
    if ($cols -gt 1) { $ws.Range((Get-CwlAddress 7 ($c + 1) (6 + $rows) ($c + $cols - 1))).NumberFormat = '#,##0.###' }
    Set-CwlRange $ws (Get-CwlAddress 7 $c (6 + $rows) ($c + $cols - 1)) $Data
    [Cwl.ExcelCom]::Set($ws.Columns.Item($c), 'ColumnWidth', [double]24)
    $Context.ChartColumn = $c + $cols + 1
    return [pscustomobject]@{ Column = $c; First = 7; Last = 6 + $rows; Rows = $rows; Series = $cols - 1; Headers = $Headers }
}

function Add-CwlChart {
    <#
      Series: @{ Column = データ内の列 (1 始まり); Type = 'column' / 'line' / 'bar'; Style = 系列の見た目の番号; Secondary = 第 2 軸 }
      位置と大きさはポイント単位で固定し、データ量が増えてもグラフは広がらない。
    #>
    param($Context, $Sheet, $Source, [string]$Title, [string]$Subtitle = '', [ValidateSet('column', 'stacked', 'bar', 'stackedbar', 'line')][string]$Type, [object[]]$Series, [double]$Left, [double]$Top, [double]$Width, [double]$Height,
        [string]$CategoryTitle = '', [string]$ValueTitle = '', [string]$SecondaryTitle = '', [string]$ValueFormat = '#,##0', [switch]$DataLabels, [string]$LabelFormat = '#,##0', [int]$MaxTicks = 12, [switch]$NoLegend)
    $xlType = switch ($Type) { 'column' { $script:Xl.ColumnClustered } 'stacked' { $script:Xl.ColumnStacked } 'bar' { $script:Xl.BarClustered } 'stackedbar' { $script:Xl.BarStacked } 'line' { $script:Xl.Line } }
    $co = $Sheet.ChartObjects().Add($Left, $Top, $Width, $Height)
    $Context.ChartCount++
    $co.Name = 'Chart{0:00}' -f $Context.ChartCount
    $co.Placement = 1 # セルに合わせて伸縮させ、印刷時も表の端と揃える
    $ch = $co.Chart
    $ch.ChartType = $xlType
    while ($ch.SeriesCollection().Count -gt 0) { [void]$ch.SeriesCollection(1).Delete() }
    $data = $Context.ChartSheet
    $sheetName = "'" + $data.Name.Replace("'", "''") + "'!"
    $catAddr = $sheetName + (Get-CwlAddress $Source.First $Source.Column $Source.Last $Source.Column -Absolute)
    $palette = $Context.Color.chart
    $dashes = @(1, 4, 3, 5, 2)
    $index = 0
    $hasSecondary = $false
    foreach ($s in $Series) {
        $ns = $ch.SeriesCollection().NewSeries()
        $col = $Source.Column + [int]$s.Column
        $ns.Values = '=' + $sheetName + (Get-CwlAddress $Source.First $col $Source.Last $col -Absolute)
        $ns.XValues = '=' + $catAddr
        $ns.Name = '=' + $sheetName + (Get-CwlAddress ($Source.First - 1) $col -Absolute)
        $kind = if ($s.ContainsKey('Type')) { $s.Type } else { $Type }
        $style = if ($s.ContainsKey('Style')) { [int]$s.Style } else { $index }
        $color = $palette[$style % $palette.Count]
        if ($s.ContainsKey('Secondary') -and $s.Secondary) { $ns.AxisGroup = 2; $hasSecondary = $true }
        # テーマの配色は系列の順番に従うため、順番と異なる色を使う系列だけを個別に設定する。
        if ($kind -eq 'line') {
            $ns.ChartType = $script:Xl.Line
            $ns.Format.Line.ForeColor.RGB = $color
            $ns.Format.Line.Weight = 1.75
            if ($dashes[$style % $dashes.Count] -ne 1) { $ns.Format.Line.DashStyle = $dashes[$style % $dashes.Count] }
            $ns.MarkerStyle = -4142
        }
        elseif ($style -ne $index -or -not $Context.ThemeApplied) { $ns.Format.Fill.ForeColor.RGB = $color }
        if ($DataLabels -and $kind -ne 'line') {
            $ns.HasDataLabels = $true
            $dl = $ns.DataLabels()
            $dl.NumberFormat = $LabelFormat
        }
        $index++
    }
    $ch.HasTitle = $true
    $ct = $ch.ChartTitle
    $ct.Text = if ($Subtitle) { "$Title`n$Subtitle" } else { $Title }
    if ($Type -in 'column', 'stacked', 'bar', 'stackedbar') { $ch.ChartGroups(1).GapWidth = if ($Source.Rows -gt 60) { 10 } elseif ($Type -in 'bar', 'stackedbar') { 55 } else { 40 } }
    $ch.HasLegend = -not $NoLegend
    if (-not $NoLegend) { $ch.Legend.Position = $script:Xl.LegendBottom }

    if ($Context.ThemeApplied) {
        $ch.ChartArea.Font.Size = [double]$Context.Design.sizes.chartText
    }
    else {
        $font = $ch.ChartArea.Format.TextFrame2.TextRange.Font
        $font.Name = $Context.Design.font; try { $font.NameFarEast = $Context.Design.font } catch { Write-Verbose $_.Exception.Message }
        $font.Size = [double]$Context.Design.sizes.chartText
    }
    if ($Subtitle) {
        $ct.Font.Bold = $false
        $ct.Font.Size = [double]$Context.Design.sizes.note
        $head = $ct.Characters(1, $Title.Length).Font
        $head.Size = [double]$Context.Design.sizes.chartTitle
        $head.Bold = $true
    }
    else {
        $ct.Font.Size = [double]$Context.Design.sizes.chartTitle
        $ct.Font.Bold = $true
    }
    $ch.ChartArea.Format.Line.ForeColor.RGB = $Context.Color.border

    $cat = $ch.Axes($script:Xl.AxisCategory)
    $cat.CategoryType = $script:Xl.CategoryScale
    $cat.TickLabelPosition = $script:Xl.TickLow
    if ($Type -in 'bar', 'stackedbar') { $cat.ReversePlotOrder = $true; $cat.Crosses = 2; $cat.TickLabelSpacing = 1 } # 上から順に並べ、数値軸は下に置く
    else {
        $step = [Math]::Max([int]1, [int][Math]::Ceiling($Source.Rows / $MaxTicks))
        $cat.TickLabelSpacing = $step
        $cat.TickMarkSpacing = $step
        if ($Source.Rows -gt 1) { $cat.TickLabels.Orientation = 0 }
    }
    if ($CategoryTitle) { $cat.HasTitle = $true; $cat.AxisTitle.Text = $CategoryTitle; $cat.AxisTitle.Font.Bold = $false }
    $val = $ch.Axes($script:Xl.AxisValue)
    $val.TickLabels.NumberFormat = $ValueFormat
    $val.HasMajorGridlines = $true
    $val.MajorGridlines.Border.Color = $Context.Color.border
    $val.MinimumScale = 0
    if ($ValueTitle) { $val.HasTitle = $true; $val.AxisTitle.Text = $ValueTitle; $val.AxisTitle.Font.Bold = $false }
    if ($hasSecondary) {
        $v2 = $ch.Axes($script:Xl.AxisValue, 2)
        $v2.MinimumScale = 0
        $v2.TickLabels.NumberFormat = '#,##0.##'
        if ($SecondaryTitle) { $v2.HasTitle = $true; $v2.AxisTitle.Text = $SecondaryTitle }
    }
    $ch.PlotVisibleOnly = $false
    return $co
}

# ---------------------------------------------------------------- 仕上げ

function Get-CwlPageBreaks {
    <#
      節の途中で改ページされないように、改ページを入れる行を決める。
      1 ページに収まる節は次のページへ丸ごと送り、収まらない節は残りが少ないときだけ次のページから始める。
    #>
    param([double[]]$Tops, [int[]]$Rows, [double]$End, [double]$Capacity)
    $breaks = New-Object 'System.Collections.Generic.List[int]'
    [double]$page = 0
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        while ($Tops[$i] - $page -ge $Capacity) { $page += $Capacity }
        $y = $Tops[$i] - $page
        $next = if ($i + 1 -lt $Rows.Count) { $Tops[$i + 1] } else { $End }
        $h = $next - $Tops[$i]
        if ($y -lt $Capacity * 0.12) { continue } # ページの先頭付近にある節の前では改ページしない
        $over = $y + $h -gt $Capacity
        if (($over -and $h -le $Capacity) -or ($h -gt $Capacity -and $y -gt $Capacity * 0.6)) { $breaks.Add($Rows[$i]); $page = $Tops[$i] }
    }
    return , $breaks.ToArray()
}

function Complete-CwlSheet {
    <# ウィンドウ枠の固定と印刷範囲。用紙・余白・ヘッダーなどは、ひな形シートから引き継いでいる。 #>
    param($Context, $Sheet, [int]$FreezeRow = 0, [int]$FreezeColumn = 0, [int]$LastRow, [int]$LastColumn, [int]$TitleRowFrom = 0, [int]$TitleRowTo = 0, [switch]$PageBreaks, [switch]$OnePage)
    [void]$Sheet.Activate()
    if ($FreezeRow -gt 0 -or $FreezeColumn -gt 0) {
        $w = $Context.App.ActiveWindow
        $w.SplitRow = $FreezeRow
        $w.SplitColumn = $FreezeColumn
        $w.FreezePanes = $true
    }
    # PageSetup を経由すると 1 回ごとにプリンターとの通信が発生するため、印刷範囲は定義名として直接追加する。
    $quoted = "='" + $Sheet.Name.Replace("'", "''") + "'!"
    [void]$Sheet.Names.Add('Print_Area', $quoted + (Get-CwlAddress 1 2 ([Math]::Max([int]3, $LastRow)) $LastColumn -Absolute))
    if ($TitleRowFrom -gt 0) { [void]$Sheet.Names.Add('Print_Titles', $quoted + '$' + $TitleRowFrom + ':$' + $TitleRowTo) }
    if (-not $Context.PrinterAvailable) { return }
    try {
        if ($OnePage) {
            if (-not $Context.PrintDeferred) { try { $Context.App.PrintCommunication = $false; $Context.PrintDeferred = $true } catch { Write-Verbose $_.Exception.Message } }
            $Sheet.PageSetup.FitToPagesTall = 1
            return
        }
        if (-not $PageBreaks -or $Context.SectionRows.Count -lt 2) { return }
        # 「1 ページの幅に合わせる」設定では改ページの指定が無視されるため、同じ縮小率を倍率で指定する。
        # 印刷時の列幅は画面より数 % 広くなるため、余裕を見込む。
        $width = [double]$Sheet.Columns.Item($LastColumn + 1).Left - [double]$Sheet.Columns.Item(2).Left
        $zoom = [int][Math]::Max([double]10, [Math]::Min([double]100, [Math]::Floor(720 / $width * 100)))
        $rows = $Context.SectionRows.ToArray()
        $tops = New-Object 'double[]' $rows.Count
        for ($i = 0; $i -lt $rows.Count; $i++) { $tops[$i] = [double]$Sheet.Rows.Item($rows[$i]).Top }
        $breaks = Get-CwlPageBreaks $tops $rows ([double]$Sheet.Rows.Item($LastRow + 1).Top) (500 / ($zoom / 100) * 0.97)
        if ($breaks.Count -eq 0) { return }
        if (-not $Context.PrintDeferred) { try { $Context.App.PrintCommunication = $false; $Context.PrintDeferred = $true } catch { Write-Verbose $_.Exception.Message } }
        $Sheet.PageSetup.Zoom = $zoom
        foreach ($r in $breaks) { [void]$Sheet.HPageBreaks.Add($Sheet.Range("A$r")) }
    }
    catch { $Context.Warnings.Add("「$($Sheet.Name)」の改ページを設定できませんでした: $($_.Exception.Message)") }
    finally { $Sheet.DisplayPageBreaks = $false }
}

#endregion

#region ExcelExporter
# Excel 資料の組み立て。シートごとの関数が、分析結果を表・グラフ・文章へ配置する。
# マスキングは必ず RowSource (Cell / Mask) を通し、どのシートにも伏せる前の値が残らないようにする。

$script:LongSheet = '17_長文ログ'
$script:ChartSheetName = '90_グラフデータ'
$script:SheetNames = [ordered]@{
    cover = '00_表紙'; summary = '01_サマリー'; conditions = '02_分析条件'; matched = '03_検索結果'; all = '04_全ログ'; excluded = '05_除外ログ'; timeseries = '06_時系列分析'; levels = '07_ログレベル分析'
    errors = '08_エラー分析'; streams = '09_ストリーム分析'; tasks = '10_タスク分析'; performance = '11_性能分析'; correlation = '12_相関分析'; anomaly = '13_異常検知'; files = '14_ファイル情報'; issues = '15_解析エラー'; guide = '16_利用ガイド'
}
$script:SheetNotes = @{
    cover = '分析名称、対象ファイル、目次'; summary = '主要な指標、要点、グラフ'; conditions = '検索・除外・日時・集計の条件と件数の内訳'; matched = '条件に一致したログの一覧'; all = '読み込んだ有効なログの一覧'; excluded = '除外条件に該当したログと理由'
    timeseries = '時間帯別の件数とグラフ'; levels = 'ログレベル別の集計と判定根拠'; errors = 'エラー・例外の種類別ランキング、事象の検出'; streams = 'ログストリーム別の集計'; tasks = 'ECS タスク・コンテナ別の集計'
    performance = '処理時間、パーセンタイル、HTTP ステータス'; correlation = '識別子・時刻による関連ログ'; anomaly = '統計的な異常候補、期間・試験の比較'; files = '入力ファイルの情報とハッシュ値'; issues = '解析できなかったレコードと警告'; guide = '資料の見方と指標の定義'
}

function New-CwlMatrix {
    <# 行の一覧 (配列の List) を 2 次元配列に変換する。 #>
    param([Collections.IList]$Rows, [int]$Columns)
    $m = New-Object 'object[,]' $Rows.Count, $Columns
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        $r = $Rows[$i]
        # 配列の中で文字列を「+」で連結すると、「,」が優先されて要素数が変わる。列のずれを防ぐため検査する。
        if ($r.Count -ne $Columns) { throw "内部エラー: 表の列数が一致しません (期待 $Columns、実際 $($r.Count))。" }
        for ($c = 0; $c -lt $Columns; $c++) { $m[$i, $c] = $r[$c] }
    }
    return , $m
}

function New-CwlColumn { param([string]$Name, [string]$Kind = 'text') return @{ Name = $Name; Kind = $Kind } }

function Get-CwlSerial {
    <# UTC Ticks を表示タイムゾーンの Excel 日付値にする。値がなければ $null。 #>
    param($X, [long]$Ticks)
    if ($Ticks -eq [long]::MaxValue -or $Ticks -eq [long]::MinValue) { return $null }
    return $X.Clock.ToLocal($Ticks).ToOADate()
}

function Get-CwlSampleRefRaw {
    param($X, [int]$Seq)
    if ($Seq -lt 0) { return $null }
    $ix = $X.Load.Store.Index[$Seq]
    return "$($X.Load.Store.Files[$ix.FileId].Name) #$($ix.RecordNo)"
}

function Get-CwlSampleRef {
    param($X, [int]$Seq)
    $raw = Get-CwlSampleRefRaw $X $Seq
    if ($null -eq $raw) { return $null }
    return $X.Rows.Cell($raw)
}

function Add-CwlReportSheet {
    <#
      共通の題名を持つシートを作り、以後の部品で使う列数と合計幅を記録する。
      PrintColumns を指定すると、先頭からその列数だけを印刷範囲とし、残りは画面での確認・絞り込み用とする。
    #>
    param($X, [string]$Key, [string]$Title, [double[]]$Widths, [string]$Note = '', [string]$Name = '', [string]$Subtitle = '', [int]$PrintColumns = 0)
    if (-not $Name) { $Name = $script:SheetNames[$Key] }
    if (-not $Subtitle) { $Subtitle = $X.Period }
    if ($PrintColumns -le 0) { $PrintColumns = $Widths.Count }
    $X.Last = $PrintColumns + 1
    $X.Width = ($Widths[0..($PrintColumns - 1)] | Measure-Object -Sum).Sum
    return Add-CwlSheet $X.Ctx -Name $Name -Title $Title -Subtitle $Subtitle -Note $Note -Widths $Widths -TitleColumns $PrintColumns
}

function Add-CwlSheetSection { param($X, $Sheet, [int]$Row, [string]$Text, [string]$Note = '') return Add-CwlSection $X.Ctx $Sheet $Row $Text $X.Last $Note }

function Add-CwlSheetNotice { param($X, $Sheet, [int]$Row, [string]$Text) return Add-CwlNotice $X.Ctx $Sheet $Row $Text $X.Last $X.Width }

function Add-CwlSheetFacts { param($X, $Sheet, [int]$Row, [object[]]$Items, [double]$LabelWidth) return Add-CwlFacts $X.Ctx $Sheet $Row $Items $X.Last ($X.Width - $LabelWidth) }

function Add-CwlSheetTexts {
    <# 文章の一覧。マスキングを通してから書き込む。 #>
    param($X, $Sheet, [int]$Row, [AllowEmptyCollection()][string[]]$Texts, [string]$Empty = '該当なし', [switch]$Numbered)
    $list = @(foreach ($t in $Texts) { $X.Rows.Mask($t) })
    if ($list.Count -eq 0) { $list = @($Empty); $Numbered = $false }
    return Add-CwlParagraphs $X.Ctx $Sheet $Row $list $X.Last $X.Width -Numbered:$Numbered
}

function Add-CwlSheetTable {
    param($X, $Sheet, [int]$Row, [object[]]$Columns, $Rows, [int]$MaxLines = 1, [double[]]$WrapWidths = @(), [int]$HeaderLines = 1, [switch]$NoFilter, [switch]$Extend)
    # 「$a = if (...) { 配列 }」と書くと 2 次元配列が 1 次元に展開されて値がずれるため、必ず文として代入する。
    if ($Rows -is [Array]) { $data = $Rows } else { $data = New-CwlMatrix $Rows $Columns.Count }
    if ($data.Rank -ne 2 -or $data.GetLength(1) -ne $Columns.Count) { throw '内部エラー: 表のデータが 2 次元配列ではないか、列数が一致しません。' }
    return Add-CwlTable $X.Ctx $Sheet $Row 2 $Columns $data -MaxLines $MaxLines -WrapWidths $WrapWidths -HeaderLines $HeaderLines -NoFilter:$NoFilter -ExtendTo $(if ($Extend) { $X.Last } else { 0 })
}

function Complete-CwlReportSheet {
    param($X, $Sheet, [int]$LastRow, [int]$LastColumn = 0, [int]$FreezeRow = 3, [int]$FreezeColumn = 0, [int]$TitleFrom = 0, [int]$TitleTo = 0)
    if ($LastColumn -le 0) { $LastColumn = $X.Last }
    Complete-CwlSheet $X.Ctx $Sheet -FreezeRow $FreezeRow -FreezeColumn $FreezeColumn -LastRow $LastRow -LastColumn $LastColumn -TitleRowFrom $TitleFrom -TitleRowTo $TitleTo -PageBreaks
}

function Get-CwlColumnLeft { param($Sheet, [int]$Column) return [double]$Sheet.Columns.Item($Column).Left }
function Get-CwlRowTop { param($Sheet, [int]$Row) return [double]$Sheet.Rows.Item($Row).Top }

function Add-CwlChartBand {
    <# グラフを置く行をまとめて確保し、上端の位置と次の行番号を返す。表とグラフが重ならないようにする。 #>
    param($Sheet, [int]$Row, [double]$Height)
    $rows = [int][Math]::Ceiling(($Height + 10) / 15)
    [Cwl.ExcelCom]::Set($Sheet.Range("$($Row):$($Row + $rows - 1)"), 'RowHeight', [double]15)
    return [pscustomobject]@{ Top = (Get-CwlRowTop $Sheet $Row) + 4; Next = $Row + $rows + 1 }
}

# ======================================================================== 00 表紙

function Add-CwlCoverSheet {
    param($X)
    $c = $X.Ctx
    $X.Last = 6; $X.Width = 150
    $ws = Add-CwlSheet $c -Name $script:SheetNames.cover -Widths @(6, 44, 40, 14, 46) -NoHeader
    $s = $X.Session; $r = $s.Config.report
    if ($r.classification) { Set-CwlRange $ws 'F2' ('【' + $X.Rows.Mask([string]$r.classification) + '】') 'CoverMark' }
    Set-CwlHeights $ws 6 @(44, 20, 14)
    Set-CwlRange $ws 'B6' $X.Rows.Mask($X.Title) 'Cover'
    Set-CwlRange $ws 'B7' 'AWS CloudWatch Logs のログ分析資料' 'CoverSub'
    $edge = $ws.Range('B7:F7').Borders.Item(9); $edge.LineStyle = 1; $edge.Weight = 4; $edge.Color = $c.Color.title
    $items = New-Object 'System.Collections.Generic.List[object]'
    $items.Add(@('分析対象期間', $X.PeriodOnly)); $items.Add(@('分析実行日時', $s.StartedAt.ToString('yyyy/MM/dd HH:mm:ss (zzz)')))
    $items.Add(@('表示タイムゾーン', [Cwl.DisplayClock]::Label($s.DisplayZone)))
    $items.Add(@('入力ファイル', "$($s.Load.Store.Files.Count) 件 / 総ログ $(Format-CwlCount $s.Load.TotalRecords) 件"))
    if ($r.organization) { $items.Add(@('所属', $X.Rows.Mask([string]$r.organization))) }
    $items.Add(@('作成者', $(if ($r.author) { $X.Rows.Mask([string]$r.author) } else { '-' })))
    $items.Add(@('作成ツール', "$(Get-CwlToolName) $(Get-CwlVersion)"))
    if ($null -ne $X.Masker) { $items.Add(@('マスキング', '適用済み (完全な匿名化を保証するものではありません)')) }
    $n = $items.Count
    $lab = New-Object 'object[,]' $n, 1; $val = New-Object 'object[,]' $n, 1
    for ($i = 0; $i -lt $n; $i++) { $lab[$i, 0] = "'" + $items[$i][0]; $val[$i, 0] = "'" + $items[$i][1] }
    $end = 8 + $n
    Set-CwlRange $ws "B9:F$end" $null 'CoverLabel'
    Set-CwlRange $ws "B9:B$end" $lab
    Set-CwlRange $ws "D9:F$end" $null 'CoverFact'
    Set-CwlRange $ws "D9:D$end" $val
    [Cwl.ExcelCom]::Set($ws.Range("9:$end"), 'RowHeight', [double]19)
    $row = Add-CwlSheetSection $X $ws ($end + 2) '対象ファイル'
    $rows = New-Object 'System.Collections.Generic.List[object]'
    $no = 0
    foreach ($f in ($s.Load.Store.Files | Select-Object -First 100)) {
        $no++
        $p = if ($f.MinTicks -ne [long]::MaxValue) { $X.Clock.Format($f.MinTicks, 'yyyy/MM/dd HH:mm:ss') + ' ～ ' + $X.Clock.Format($f.MaxTicks, 'yyyy/MM/dd HH:mm:ss') } else { '-' }
        $rows.Add(@([double]$no, $X.Rows.Cell($f.Name), $(if ($f.FatalError) { $X.Rows.Cell('読み込み失敗: ' + $f.FatalError) } else { $X.Rows.Cell($f.Format.Summary) }), [double]$(if ($f.IsAggregated) { $f.ValidRecords } else { $f.TotalRecords }), $p))
    }
    $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn 'No.' 'int'), (New-CwlColumn 'ファイル名'), (New-CwlColumn '形式'), (New-CwlColumn '件数' 'int'), (New-CwlColumn 'ログの期間' 'center')) $rows -NoFilter
    $row = $t.Next
    if ($s.Load.Store.Files.Count -gt 100) { $row = (Add-CwlSheetTexts $X $ws ($row - 1) @("ほか $($s.Load.Store.Files.Count - 100) 件は「$($script:SheetNames.files)」に記載")) + 1 }
    $X.TocRow = $row
    return $ws
}

function Complete-CwlCoverSheet {
    <# 目次は全シートの作成後に書く。 #>
    param($X, $Sheet)
    $c = $X.Ctx
    $X.Last = 6; $X.Width = 150
    $first = Add-CwlSheetSection $X $Sheet $X.TocRow '目次'
    $n = $X.Toc.Count
    $notes = New-Object 'object[,]' $n, 1
    for ($i = 0; $i -lt $n; $i++) {
        $e = $X.Toc[$i]
        [void]$Sheet.Hyperlinks.Add($Sheet.Range((Get-CwlAddress ($first + $i) 3)), '', "'$($e.Name)'!A1", '', $e.Name)
        $notes[$i, 0] = "'" + $e.Note
    }
    $last = $first + $n - 1
    Set-CwlRange $Sheet (Get-CwlAddress $first 3 $last 3) $null 'Link'
    Set-CwlRange $Sheet (Get-CwlAddress $first 4 $last 4) $notes 'Muted'
    $row = $last + 1
    if ($X.Omitted.Count -gt 0) {
        $m = New-Object 'object[,]' $X.Omitted.Count, 2
        for ($i = 0; $i -lt $X.Omitted.Count; $i++) { $m[$i, 0] = "'" + $X.Omitted[$i].Name; $m[$i, 1] = "'出力なし: " + $X.Omitted[$i].Reason }
        Set-CwlRange $Sheet (Get-CwlAddress $row 3 ($row + $X.Omitted.Count - 1) 4) $m 'Muted'
        $row += $X.Omitted.Count
    }
    Complete-CwlSheet $c $Sheet -LastRow $row -LastColumn 6 -OnePage
}

# ======================================================================== 01 サマリー

function Add-CwlSummarySheet {
    param($X)
    $c = $X.Ctx; $a = $X.A; $f = $X.Filter; $s = $X.Session; $fd = $X.Findings
    $ws = Add-CwlReportSheet $X 'summary' 'サマリー' @(41, 41, 41, 41) $X.TargetNote
    $na = '算出不可'
    $named = @($a.Streams | Where-Object { $_.Name -ne '' }).Count
    $duration = if ($a.HasTime) { Format-CwlDuration (($a.RangeEnd - $a.RangeStart) / 1e7) } else { $na }
    $cards = @(
        @('総ログ件数', [double]$s.Load.TotalRecords, '#,##0', "有効 $(Format-CwlCount $s.Load.ValidRecords) / 解析不能 $(Format-CwlCount $s.Load.ErrorRecords)"),
        @('検索一致件数', [double]$f.Matched, '#,##0', $(if ($null -eq $f.Spec.Search) { '検索条件の指定なし (範囲内の全件)' } else { "日時範囲内の $(Format-CwlPercent $f.MatchRate)" })),
        @('表示対象件数', [double]$f.Displayed, '#,##0', '検索一致件数から除外件数を引いた数'),
        @('除外件数', [double]$f.Excluded, '#,##0', "検索一致分のみ (全体で $(Format-CwlCount $f.ExcludeHits) 件が該当)"),
        @('ERROR 件数', [double]$a.Error, '#,##0', 'ERROR + CRITICAL + FATAL'),
        @('WARN 件数', [double]$a.Warn, '#,##0', 'WARN + WARNING'),
        @('エラー率', $(if ($null -ne $a.ErrorRate) { [double]$a.ErrorRate } else { $na }), '0.00%', $(if ($a.Total) { "ERROR 系の件数 ÷ 集計対象 $(Format-CwlCount $a.Total) 件" } else { '集計対象のログがありません' })),
        @('解析エラー件数', [double]$s.Load.ErrorRecords, '#,##0', "ほかに日時を解析できなかったログ $(Format-CwlCount $s.Load.TimestampFailures) 件"),
        @('対象ログストリーム数', $(if ($named) { [double]$named } else { $na }), '#,##0', $(if ($named) { '集計対象のログを持つストリーム' } else { '集計対象からストリームを識別できませんでした' })),
        @('対象 ECS タスク数', $(if ($a.Tasks.Count) { [double]$a.Tasks.Count } else { $na }), '#,##0', $(if ($a.Tasks.Count) { 'ストリーム名などから識別' } else { 'タスク ID を識別できませんでした' })),
        @('分析対象期間', $duration, '@', $(if ($a.HasTime) { $X.Clock.Format($a.RangeStart, 'MM/dd HH:mm:ss') + ' ～ ' + $X.Clock.Format($a.RangeEnd, 'MM/dd HH:mm:ss') } else { '日時を持つログがありません' })),
        @('エラーの種類', $(if ($a.Total) { [double]$a.ErrorKinds } else { $na }), '#,##0', "エラー・例外 $(Format-CwlCount $a.ErrorEvents) 件を分類")
    )
    $row = 5
    for ($i = 0; $i -lt $cards.Count; $i += 4) {
        $lab = New-Object 'object[,]' 1, 4; $val = New-Object 'object[,]' 1, 4; $note = New-Object 'object[,]' 1, 4
        for ($k = 0; $k -lt 4; $k++) { $card = $cards[$i + $k]; $lab[0, $k] = "'" + $card[0]; $val[0, $k] = if ($card[1] -is [string]) { "'" + $card[1] } else { $card[1] }; $note[0, $k] = "'" + $card[3] }
        Set-CwlRange $ws "B$($row):E$($row)" $lab 'KpiLabel'
        Set-CwlRange $ws "B$($row + 1):E$($row + 1)" $val 'KpiValue'
        Set-CwlRange $ws "B$($row + 2):E$($row + 2)" $note 'KpiNote'
        for ($k = 0; $k -lt 4; $k++) { if ($cards[$i + $k][2] -eq '0.00%') { Set-CwlRange $ws (Get-CwlAddress ($row + 1) (2 + $k)) $null 'KpiRate' } }
        Set-CwlHeights $ws $row @(17, 28, 16, 7)
        $row += 4
    }
    $row = Add-CwlSheetSection $X $ws $row '分析結果の概要'
    $row = (Add-CwlSheetTexts $X $ws $row $fd.Overview) + 1
    $row = Add-CwlSheetSection $X $ws $row '主な分析結果'
    $row = (Add-CwlSheetTexts $X $ws $row $fd.Observations -Empty '補足する分析結果はありません。' -Numbered) + 1
    if ($null -ne $a.Series) {
        $row = Add-CwlSheetSection $X $ws $row 'ログ件数とエラーの推移'
        $band = Add-CwlChartBand $ws $row 185
        $left = Get-CwlColumnLeft $ws 2; $w = (Get-CwlColumnLeft $ws 4) - $left
        $src = Get-CwlSeriesSource $X
        [void](Add-CwlChart $c $ws $src -Title '時系列ログ件数' -Subtitle $X.ChartNote -Type column -Series @(@{ Column = 1; Style = 1 }) -Left $left -Top $band.Top -Width ($w - 5) -Height 185 -CategoryTitle '時刻' -ValueTitle '件数 (件)' -NoLegend)
        [void](Add-CwlChart $c $ws $src -Title 'ERROR 系件数の推移' -Subtitle $X.ChartNote -Type column -Series @(@{ Column = 3; Style = 0 }) -Left ($left + $w + 5) -Top $band.Top -Width ($w - 5) -Height 185 -CategoryTitle '時刻' -ValueTitle '件数 (件)' -NoLegend)
        $row = $band.Next
    }
    $row = Add-CwlSheetSection $X $ws $row '頻出エラー (上位 5 種類)'
    if ($a.Errors.Count -gt 0) {
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($e in ($a.Errors | Select-Object -First 5)) {
            $when = if ($e.First -ne [long]::MaxValue) { $X.Clock.Format($e.First, 'MM/dd HH:mm:ss') + ' ～ ' + $X.Clock.Format($e.Last, 'MM/dd HH:mm:ss') } else { '-' }
            $cls = if ($e.ExceptionClass) { $e.ExceptionClass + $(if ($e.DeepestCause) { "`nCaused by: " + $e.DeepestCause } else { '' }) } else { '(例外クラスなし)' }
            $rows.Add(@($X.Rows.CellExcerpt($e.FirstSeq, $e.Normalized, 150, $false, "$($e.Rank). ", $null), $X.Rows.Cell($cls), "$(Format-CwlCount $e.Count) 件 ($(Format-CwlPercent ($e.Count / $a.ErrorEvents)))", $when))
        }
        $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn '順位・メッセージ (正規化後)' 'wrap'), (New-CwlColumn '例外クラス / 最も下層の Caused by' 'wrap'), (New-CwlColumn '件数 (構成比)' 'center'), (New-CwlColumn '発生期間' 'center')) $rows -MaxLines 5 -WrapWidths @(39, 39) -NoFilter
        $row = $t.Next
    }
    else { $row = Add-CwlSheetNotice $X $ws $row 'エラー・例外に分類されるログはありません。' }
    $row = Add-CwlSheetSection $X $ws $row '異常候補 (主なもの)' '設定した条件や統計に基づく候補です。障害の有無は関連ログと照らし合わせて判断してください。'
    $top = @($a.Anomalies | Sort-Object -Property @{ Expression = { Get-CwlAnomalyRank $_ } }, @{ Expression = 'Value'; Descending = $true } | Select-Object -First 6)
    if ($top.Count -gt 0) {
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($an in $top) {
            $u = if ($an.Unit -eq '%') { '%' } else { " $($an.Unit)" }
            $rows.Add(@("$($an.Kind): $($an.Metric)", ($X.Clock.Format($an.From, 'MM/dd HH:mm:ss') + ' ～ ' + $X.Clock.Format($an.To, 'MM/dd HH:mm:ss')), "$(Format-CwlNumber $an.Value '#,##0.##')$u$(if ($null -ne $an.Limit) { " (基準 $(Format-CwlNumber $an.Limit '#,##0.##')$u)" })", $X.Rows.Cell("$($an.Method)。$($an.Note)")))
        }
        $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn '種類'), (New-CwlColumn '期間' 'center'), (New-CwlColumn '値と基準' 'center'), (New-CwlColumn '判定方法と補足' 'wrap')) $rows -MaxLines 5 -WrapWidths @(, 39) -NoFilter
        $row = $t.Next
    }
    else { $row = Add-CwlSheetNotice $X $ws $row $fd.AnomalyNote }
    $row = Add-CwlSheetSection $X $ws $row '次に確認すること'
    $row = (Add-CwlSheetTexts $X $ws $row $fd.FollowUps) + 1
    $row = Add-CwlSheetSection $X $ws $row '分析上の制約'
    $row = Add-CwlSheetTexts $X $ws $row $fd.Limits
    Complete-CwlReportSheet $X $ws ($row - 1)
    return $ws
}

function Get-CwlAnomalyRank {
    <# サマリーに載せる順序。利用者が設定した閾値、集中、ERROR 系の急増の順に優先する。 #>
    param($Item)
    if ($Item.Kind -eq '閾値以上') { return 0 }
    if ($Item.Kind -eq '集中') { return 1 }
    if ($Item.Kind -ne '急増') { return 5 }
    if ($Item.Metric -eq 'ERROR 系件数') { return 2 }
    if ($Item.Metric -eq 'エラー率') { return 3 }
    return 4
}

function Get-CwlSeriesSource {
    <# 時系列グラフの元データ。複数のシートで共用する。 #>
    param($X)
    if ($null -eq $X.SeriesSource) {
        $s = $X.A.ChartSeries
        $fmt = [Cwl.AnalysisTables]::LabelFormat($X.A.RangeEnd - $X.A.RangeStart, $s.IntervalTicks)
        $X.SeriesSource = Add-CwlChartData $X.Ctx "時系列 ($($s.IntervalLabel)ごと)" @('時刻', 'ログ件数', '検索一致', 'ERROR', 'WARN', 'その他') ([Cwl.AnalysisTables]::SeriesChart($s, $X.Clock, $fmt))
    }
    return $X.SeriesSource
}

# ======================================================================== 02 分析条件

function Add-CwlConditionSheet {
    param($X)
    $c = $X.Ctx; $s = $X.Session; $f = $X.Filter; $cfg = $s.Config; $a = $X.A
    $ws = Add-CwlReportSheet $X 'conditions' '分析条件' @(34, 46, 18, 18, 18, 40) '同じ入力ファイル・同じツールのバージョン・同じ条件であれば、実行日時などを除き同じ結果になります。'
    $cond = Get-CwlConditionText $s
    $row = Add-CwlSheetSection $X $ws 5 '実行情報'
    $row = (Add-CwlSheetFacts $X $ws $row @(
            @('ツール', "$(Get-CwlToolName) $(Get-CwlVersion)"), @('分析実行日時', $s.StartedAt.ToString('yyyy/MM/dd HH:mm:ss (zzz)')),
            @('処理時間', "読み込み $(Format-CwlNumber $s.LoadSeconds '0.00') 秒 / 検索・除外 $(Format-CwlNumber $s.FilterSeconds '0.00') 秒 / 分析 $(Format-CwlNumber $s.AnalyzeSeconds '0.00') 秒"),
            @('実行環境', "Windows PowerShell $($PSVersionTable.PSVersion) / Excel $($c.App.Version) (ビルド $($c.App.Build))"), @('出力ファイル', $X.Rows.Mask($X.FileName))) 34) + 1
    $row = Add-CwlSheetSection $X $ws $row '日時の条件'
    $zoneText = [Cwl.DisplayClock]::Label($s.InputZone) + $(if ($s.InputZoneAssumed) { ' (既定値)' } else { ' (共通設定)' })
    $zoneText += '。タイムゾーンの記載がない日時に適用します。ファイル別の指定がある場合はそちらを優先します。'
    $row = (Add-CwlSheetFacts $X $ws $row @(@('日時範囲', $cond.TimeRange), @('時刻の範囲', $cond.TimeOfDay), @('日時を解析できないログ', $cond.Unknown), @('入力タイムゾーン', $zoneText), @('表示タイムゾーン', [Cwl.DisplayClock]::Label($s.DisplayZone))) 34) + 1
    $row = Add-CwlSheetSection $X $ws $row '検索条件' '条件ごとの件数は、日時範囲内の全レコードに対するものです。1 件のログが複数の条件に一致した場合は、それぞれの条件に数えます。'
    $row = (Add-CwlSheetFacts $X $ws $row @(, @('条件式', $cond.Search)) 34) + 1
    if ($f.Terms.Count -gt 0) {
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($t in $f.Terms) { $rows.Add(@($(if ($t.Term.Field -eq '*') { '全列' } else { $X.Rows.Cell($t.Term.Field) }), $X.Rows.CellOf($t.Term.Field, $t.Term.Value), [Cwl.SearchTerm]::ModeLabel($t.Term.Mode), [double]$t.Records, [double]$t.Occurrences, "$(if ($t.Term.CaseSensitive) { '大文字・小文字を区別する' } else { '大文字・小文字を区別しない' })$(if ($t.Timeouts) { "。制限時間超過 $($t.Timeouts) 件" })")) }
        $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn '対象列'), (New-CwlColumn '検索文字列・正規表現' 'wrap'), (New-CwlColumn '一致方法' 'center'), (New-CwlColumn '一致レコード数' 'int'), (New-CwlColumn '出現回数' 'int'), (New-CwlColumn '備考')) $rows -NoFilter -MaxLines 3 -WrapWidths @(, 44)
        $row = $t.Next
    }
    $state = if (-not $f.Spec.ExcludesEnabled) { '除外条件は一時的に無効にされています。' } else { '該当件数は検索不一致も含みます。除外した件数は検索に一致したログだけを、最初に該当した規則で 1 回ずつ数えます。' }
    $row = Add-CwlSheetSection $X $ws $row '除外条件' $state
    if ($f.Spec.Excludes.Count -gt 0) {
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($e in $f.Spec.Excludes) {
            $st = $null; foreach ($q in $f.Rules) { if ([object]::ReferenceEquals($q.Rule, $e)) { $st = $q } }
            $rows.Add(@($(if ($e.Name) { $X.Rows.Cell($e.Name) } else { '-' }), $X.Rows.Cell($e.Describe($X.Masker)), $(if ($null -eq $st) { '無効' } else { '有効' }), $(if ($st) { [double]$st.Hits } else { $null }), $(if ($st) { [double]$st.Applied } else { $null }), $(if ($st -and $st.Hits -eq 0) { '該当するログなし' } else { $null })))
        }
        $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn '名称'), (New-CwlColumn '条件' 'wrap'), (New-CwlColumn '状態' 'center'), (New-CwlColumn '該当件数' 'int'), (New-CwlColumn '除外した件数' 'int'), (New-CwlColumn '備考')) $rows -NoFilter -MaxLines 3 -WrapWidths @(, 44)
        $row = $t.Next
    }
    else { $row = Add-CwlSheetNotice $X $ws $row '除外条件の指定はありません。' }

    $row = Add-CwlSheetSection $X $ws $row '件数の内訳' '適用順序: 重複の除外 → 日時範囲 → 検索 → 除外。末尾の検算は数式で計算しています。'
    $top = $row
    $lines = @(
        @('総レコード数', [double]$s.Load.TotalRecords, '有効 + 解析不能'), @('　解析不能', [double]$s.Load.ErrorRecords, 'CSV として解釈できない、または列数が一致しないもの'), @('　有効レコード', [double]$f.Valid, '以下の 6 区分のいずれか 1 つに必ず分類'),
        @('　　重複として除外', [double]$f.Duplicate, (Get-CwlDedupLabel $cfg.dedup)), @('　　日時範囲外', [double]$f.OutOfRange, '日時・時刻の条件に合わないもの'), @('　　日時不明のため対象外', [double]$f.NoTimestamp, '日時条件を指定した場合のみ'), @('　　検索不一致', [double]$f.Unmatched, '検索条件に一致しないもの'),
        @('　　除外', [double]$f.Excluded, '検索に一致し、除外条件に該当したもの'), @('　　最終表示 (表示対象)', [double]$f.Displayed, '検索一致 − 除外'),
        @('検索一致件数', [double]$f.Matched, '除外 + 最終表示'), @('検索一致率', $(if ($null -ne $f.MatchRate) { [double]$f.MatchRate } else { $null }), "検索一致件数 ÷ 日時範囲内 $(Format-CwlCount $f.InRange) 件"), @('集計対象件数', [double]$a.Total, $X.TargetLabel),
        @('検算: 総数 = 解析不能 + 有効', $null, ''), @('検算: 有効 = 6 区分の合計', $null, ''), @('検算: 検索一致 = 除外 + 最終表示', $null, '')
    )
    $m = New-Object 'object[,]' $lines.Count, 3
    for ($i = 0; $i -lt $lines.Count; $i++) { $m[$i, 0] = "'" + $lines[$i][0]; $m[$i, 1] = $lines[$i][1]; $m[$i, 2] = if ($lines[$i][2]) { "'  " + $lines[$i][2] } else { $null } }
    $end = $top + $lines.Count - 1
    Set-CwlRange $ws "B$($top):B$end" $null 'Label'
    Set-CwlRange $ws "C$($top):C$end" $null 'FactNumber'
    Set-CwlRange $ws "D$($top):G$end" $null 'FactMuted'
    Set-CwlRange $ws "B$($top):D$end" $m
    Set-CwlRange $ws "C$($top + 10)" $null 'FactPercent'
    Set-CwlRange $ws "C$($top + 12):C$end" $null 'Check'
    [Cwl.ExcelCom]::Set($ws.Range("C$($top + 12)"), 'Formula', "=IF(C$top=C$($top+1)+C$($top+2),""一致"",""不一致"")")
    [Cwl.ExcelCom]::Set($ws.Range("C$($top + 13)"), 'Formula', "=IF(C$($top+2)=SUM(C$($top+3):C$($top+8)),""一致"",""不一致"")")
    [Cwl.ExcelCom]::Set($ws.Range("C$($top + 14)"), 'Formula', "=IF(C$($top+9)=C$($top+7)+C$($top+8),""一致"",""不一致"")")
    [Cwl.ExcelCom]::Set($ws.Range("$($top):$end"), 'RowHeight', [double]$c.Design.row.body)
    $row = Add-CwlSheetSection $X $ws ($end + 2) '集計の条件'
    $o = $a.Options
    $interval = if ($null -eq $a.Series) { '時系列の集計なし' } else { $a.Series.IntervalLabel + $(if ($a.Series.Coarsened) { ' (指定の間隔では区間数が多すぎるため変更)' } elseif ($a.Series.AutoInterval) { ' (期間の長さから自動で決定)' } else { ' (利用者が指定)' }) }
    $pct = if ($o.Percentile -eq [Cwl.PercentileMethod]::Inclusive) { '線形補間 (Excel の PERCENTILE.INC と同じ)。全測定値から計算し、近似は使用しない' } else { '最近順位法 (実在する測定値を返す)。全測定値から計算し、近似は使用しない' }
    $row = Add-CwlSheetFacts $X $ws $row @(
        @('集計対象', $X.TargetLabel), @('集計間隔', $interval), @('パーセンタイル', $pct), @('標準偏差', '標本標準偏差 (n − 1 で割る。Excel の STDEV.S と同じ)'),
        @('重複の扱い', "$(Get-CwlDedupLabel $cfg.dedup)。候補: ID 一致 $(Format-CwlCount $s.Load.DuplicateById) 件、別ファイルと内容一致 $(Format-CwlCount $s.Load.DuplicateAcrossFiles) 件、同一ファイル内の繰り返し $(Format-CwlCount $s.Load.RepeatInFile) 件"),
        @('測定値の閾値 (指標ごとの単位)', $X.Rows.Mask((Get-CwlThresholdText $s))), @('途絶候補の閾値', "$(Format-CwlNumber $a.GapThresholdSeconds '#,##0.#') 秒"),
        @('マスキング', $(if ($null -ne $X.Masker) { '適用: ' + (($X.Masker.Rules | ForEach-Object { $_.Name }) -join '、') } else { '適用なし' }))) 34
    Complete-CwlReportSheet $X $ws ($row - 1)
    return $ws
}

# ======================================================================== 03 / 04 / 05 ログ一覧

function Get-CwlLogColumns {
    <# 一覧に出力する列。前半 (Print=$true) を印刷範囲とし、残りは画面での絞り込みに使う。 #>
    param($X, [string]$Key, [switch]$ForCsv)
    $list = New-Object 'System.Collections.Generic.List[object]'
    $add = { param($id, $name, $kind, $width, $print) $list.Add([pscustomobject]@{ Id = $id; Name = $name; Kind = $kind; Width = $width; Print = $print }) }
    & $add 'no' 'No.' 'id' 8 $true
    & $add 'time' '日時' 'date' 23 $true
    & $add 'level' 'レベル' 'center' 10 $true
    if ($Key -eq 'all') { & $add 'state' '区分' 'center' 11 $true }
    if ($Key -eq 'excluded') { & $add 'reason' '除外理由' 'text' 34 $true }
    & $add 'message' 'メッセージ' 'wrap' $(if ($Key -eq 'excluded') { 84 } else { 100 }) $true
    $hasStream = @($X.Load.Store.Sources | Where-Object { $_.Stream }).Count -gt 0
    # 印刷では右端の文字が隠れるため、実際に出力する最も長い値に合わせて幅を決める。
    $fit = { param([string[]]$Values, [double]$Min, [double]$Max) [double]$n = 0; foreach ($v in $Values) { $n = [Math]::Max($n, [Cwl.CellText]::DisplayWidth($v)) }; [Math]::Max($Min, [Math]::Min($Max, [Math]::Ceiling($n * 1.05 + 3))) }
    if ($hasStream) { & $add 'stream' 'ログストリーム' 'text' (& $fit @($X.Load.Store.Sources | ForEach-Object { $_.Stream }) 20 60) $true }
    & $add 'file' '元ファイル' 'text' (& $fit @($X.Load.Store.Files | ForEach-Object { $_.Name }) 16 40) $true
    & $add 'record' '元レコード番号' 'id' 10 $true
    & $add 'line' '元の行番号' 'id' 10 $false
    & $add 'timeText' '日時 (原文)' 'text' 26 $false
    if (@($X.Load.Store.Sources | Where-Object { $_.Group }).Count) { & $add 'group' 'ロググループ' 'text' 32 $false }
    if (@($X.Load.Store.Sources | Where-Object { $_.Container }).Count) { & $add 'container' 'コンテナ' 'text' 14 $false }
    if (@($X.Load.Store.Sources | Where-Object { $_.Task }).Count) { & $add 'task' 'タスク ID' 'text' 36 $false }
    if ($X.Load.Store.Threads.Count -gt 1) { & $add 'thread' 'スレッド' 'text' 20 $false }
    for ($i = 0; $i -lt $X.Load.Store.Rules.IdRules.Count; $i++) {
        $rule = $X.Load.Store.Rules.IdRules[$i]
        if ($X.Load.HasId[$i]) { & $add "id:$i" $rule.Name 'text' 28 $false }
    }
    if ($X.Load.HasHttpStatus) { & $add 'status' 'HTTP' 'id' 7 $false }
    if (@($X.Load.Store.Files | Where-Object { $_.ColEventId -ge 0 }).Count) { & $add 'event' 'イベント ID' 'text' 30 $false }
    if (@($X.Load.Store.Files | Where-Object { $_.ColIngestion -ge 0 }).Count) { & $add 'ingestion' 'ログ取り込み時刻 (原文)' 'text' 24 $false }
    if ($X.Load.DuplicateById + $X.Load.DuplicateAcrossFiles + $X.Load.RepeatInFile -gt 0) { & $add 'dup' '重複候補' 'center' 22 $false }
    # 役割のない列 (独自のフィールド) も落とさずに出力する。
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $extra = 0
    :files foreach ($f in $X.Load.Store.Files) {
        if ($f.IsAggregated) { continue }
        foreach ($cl in $f.Format.Columns) {
            if ($cl.Role -ne '' -or $seen.Contains($cl.Name)) { continue }
            if (-not $ForCsv -and $extra -ge 40) {
                $X.Notices.Add('独自の列は先頭の 40 列と設定で指定した列を掲載しました。すべての独自列は CSV 出力で確認できます。')
                break files
            }
            [void]$seen.Add($cl.Name)
            & $add "col:$($cl.Name)" $cl.Name 'text' 18 $false
            $extra++
        }
    }
    foreach ($e in @($X.Session.Config.excel.extraColumns)) { if ($e -and $seen.Add([string]$e)) { & $add "col:$e" ([string]$e) 'text' 18 $false } }
    return , $list.ToArray()
}

function Add-CwlLogSheets {
    <# ログ一覧を、1 シートの上限行数ごとに分けて出力する。From / Count は全体の中での範囲。 #>
    param($X, [string]$Key, [string]$Title, [int[]]$Seqs, [int]$From, [int]$Count, [string]$Note, [int]$PartOffset = 0)
    $c = $X.Ctx; $cfg = $X.Session.Config.excel
    $cols = Get-CwlLogColumns $X $Key
    $ids = [string[]]@($cols | ForEach-Object { $_.Id })
    $printLast = 1 + @($cols | Where-Object { $_.Print }).Count
    $messageAt = [Array]::IndexOf($ids, 'message')
    $per = [int]$cfg.maxRowsPerSheet
    $done = 0; $part = $PartOffset
    $names = New-Object 'System.Collections.Generic.List[string]'
    do {
        $take = [Math]::Min($per, $Count - $done)
        $part++
        $name = $script:SheetNames[$Key]; if ($part -gt 1) { $name += "_$part" }
        $range = if ($Seqs.Length -gt $take) { "全 $(Format-CwlCount $Seqs.Length) 件のうち $(Format-CwlCount ($From + $done + 1)) ～ $(Format-CwlCount ($From + $done + $take)) 件目。" } else { "全 $(Format-CwlCount $Seqs.Length) 件。" }
        $ws = Add-CwlReportSheet $X $Key $Title @($cols | ForEach-Object { [double]$_.Width }) ($range + $Note) $name -PrintColumns ($printLast - 1)
        $names.Add($name)
        $offset = $From + $done
        $fit = $take -le [int]$c.Design.row.detailLimit
        $provider = { param($at, $n) , $X.Rows.Rows($Seqs, $offset + $at, $n, $ids, $offset + $at + 1) }.GetNewClosure()
        $t = Add-CwlTable $c $ws 5 2 @($cols | ForEach-Object { @{ Name = $X.Rows.Mask($_.Name); Kind = $_.Kind } }) -RowProvider $provider -RowCount $take -Progress $X.Session.Progress -MaxLines $(if ($fit) { [int]$c.Design.row.maxLines } else { 1 }) -WrapWidths @(, [double]($cols[$messageAt].Width - 2))
        Complete-CwlReportSheet $X $ws $t.LastRow -FreezeRow 5 -FreezeColumn 4 -TitleFrom 1 -TitleTo 5
        $done += $take
    } while ($done -lt $Count)
    return , $names.ToArray()
}

function Add-CwlLogCategory {
    <# 一覧 1 種類分。1 ブックの上限を超える分は続きのブック、または CSV に出力する。 #>
    param($X, [string]$Key, [string]$Title, [int[]]$Seqs, [string]$Note)
    $cfg = $X.Session.Config.excel
    $limit = [int]$cfg.maxRowsPerWorkbook
    $take = [Math]::Min($limit, $Seqs.Length)
    if ($Seqs.Length -gt $limit) {
        if ($cfg.overflow -eq 'csv') { $Note += "1 冊の上限を超えるため、全件を CSV に出力しています。"; $X.CsvQueue.Add(@{ Key = $Key; Seqs = $Seqs }) }
        else { $Note += "続きは別ファイル (名前の末尾が _続き02 以降) に出力しています。"; $X.Continue.Add(@{ Key = $Key; Title = $Title; Seqs = $Seqs; From = $limit; Note = '' }) }
        $X.Notices.Add("「$Title」は $(Format-CwlCount $Seqs.Length) 件あり、1 冊の上限 ($(Format-CwlCount $limit) 件) を超えるため、$(if ($cfg.overflow -eq 'csv') { '全件を CSV に' } else { '続きを別のブックに' })分けて出力しました。")
    }
    $names = Add-CwlLogSheets $X $Key $Title $Seqs 0 $take $Note
    foreach ($n in $names) { Add-CwlToc $X $n $script:SheetNotes[$Key] }
    return $names[0]
}

# ======================================================================== 06 時系列

function Add-CwlSeriesSheet {
    param($X)
    $c = $X.Ctx; $a = $X.A; $s = $a.Series
    $w = @(24, 24, 10, 10, 10, 10, 10) + @(8, 9, 8, 9, 8, 8, 8, 8, 8, 10) + @(20)
    $ws = Add-CwlReportSheet $X 'timeseries' '時系列分析' $w $X.TargetNote
    $last = $X.Last
    if ($null -eq $s) { [void](Add-CwlSheetNotice $X $ws 5 '算出不可: 日時を持つログがないため、時系列の集計はできません。'); Complete-CwlReportSheet $X $ws 6; return $ws }
    $row = Add-CwlSheetSection $X $ws 5 '要点'
    $peak = $s.Peak; $pe = $s.PeakError
    $span = { param($b) if ($null -eq $b) { '該当なし' } else { $X.Clock.Format($b.Start, 'yyyy/MM/dd HH:mm:ss') + ' ～ ' + $X.Clock.Format($b.End, 'yyyy/MM/dd HH:mm:ss') } }
    $items = @(
        @('集計間隔', "$($s.IntervalLabel)$(if ($s.AutoInterval) { ' (自動)' })、$(Format-CwlCount $s.Buckets.Count) 区間"), @('最もログが多い時間帯', "$(& $span $peak)$(if ($peak) { " / $(Format-CwlCount $peak.Total) 件" })"), @('ERROR 系が最も多い時間帯', "$(& $span $pe)$(if ($pe) { " / $(Format-CwlCount $pe.Error) 件" })"),
        @('1 区間あたりの平均件数', "$(Format-CwlNumber $s.MeanPerBucket) 件"), @('ログのない区間', "$(Format-CwlCount $s.EmptyBuckets) 区間 (停止や障害とは限りません)"),
        @('最初 / 最後の ERROR 系', $(if ($a.Error -and $a.FirstError -ne [long]::MaxValue) { $X.Clock.Format($a.FirstError) + ' / ' + $X.Clock.Format($a.LastError) } else { '該当なし' })),
        @('ログの間隔', $(if ($null -ne $a.IntervalMedianSeconds) { "中央値 $(Format-CwlNumber $a.IntervalMedianSeconds '#,##0.000') 秒 / P95 $(Format-CwlNumber $a.IntervalP95Seconds '#,##0.000') 秒 / 最大 $(Format-CwlNumber $a.IntervalMaxSeconds '#,##0.0') 秒" } else { '算出不可' }))
    )
    if ($null -ne $a.Ingestion) {
        $d = $a.Ingestion.All
        $items += , @('ログ取り込み遅延', "平均 $(Format-CwlNumber $d.Mean '#,##0') ミリ秒 / 中央値 $(Format-CwlNumber $d.Median '#,##0') / P95 $(Format-CwlNumber $d.P95 '#,##0') / 最大 $(Format-CwlNumber $d.Max '#,##0') ミリ秒 ($(Format-CwlCount $d.Count) 件)")
    }
    $row = (Add-CwlSheetFacts $X $ws $row $items 24) + 1
    $src = Get-CwlSeriesSource $X
    $left = Get-CwlColumnLeft $ws 2; $total = (Get-CwlColumnLeft $ws ($last + 1)) - $left
    $band = Add-CwlChartBand $ws $row 235
    $h = ($total - 10) / 2
    $searched = $null -ne $X.Filter.Spec.Search
    $series1 = @(@{ Column = 1; Style = 2 }); if ($searched) { $series1 += @{ Column = 2; Style = 0; Type = 'line' } }
    [void](Add-CwlChart $c $ws $src -Title $(if ($searched) { '時系列ログ件数と検索一致件数' } else { '時系列ログ件数' }) -Subtitle $X.ChartNote -Type column -Series $series1 -Left $left -Top $band.Top -Width $h -Height 235 -CategoryTitle '時刻' -ValueTitle '件数 (件)' -NoLegend:(-not $searched))
    [void](Add-CwlChart $c $ws $src -Title 'ERROR・WARN 件数の推移' -Subtitle $X.ChartNote -Type column -Series @(@{ Column = 3; Style = 0 }, @{ Column = 4; Style = 1; Type = 'line' }) -Left ($left + $h + 10) -Top $band.Top -Width $h -Height 235 -CategoryTitle '時刻' -ValueTitle '件数 (件)')
    $band = Add-CwlChartBand $ws $band.Next 215
    [void](Add-CwlChart $c $ws $src -Title 'ログレベル別の推移' -Subtitle $X.ChartNote -Type stacked -Series @(@{ Column = 3; Style = 0 }, @{ Column = 4; Style = 1 }, @{ Column = 5; Style = 4 }) -Left $left -Top $band.Top -Width $total -Height 215 -CategoryTitle '時刻' -ValueTitle '件数 (件)' -MaxTicks 24)
    $row = Add-CwlSheetSection $X $ws $band.Next '時間帯別の件数' '各区間は開始時刻を含み、終了時刻を含みません。日時不明のログは集計から除いています。「検索一致」は、集計対象のうち検索条件に一致した件数です。'
    $cols = @((New-CwlColumn '区間の開始' 'datesec'), (New-CwlColumn '区間の終了' 'datesec'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '検索一致' 'int'), (New-CwlColumn 'ERROR 系' 'int'), (New-CwlColumn 'WARN 系' 'int'), (New-CwlColumn 'エラー率' 'pct'))
    foreach ($i in 9..0) { $cols += New-CwlColumn ([Cwl.Levels]::Name($i)) 'int' }
    $cols += New-CwlColumn '備考'
    $t = Add-CwlTable $c $ws $row 2 $cols ([Cwl.AnalysisTables]::Series($s, $X.Clock)) -Progress $X.Session.Progress
    Complete-CwlReportSheet $X $ws $t.LastRow -TitleFrom $row -TitleTo $row
    return $ws
}

# ======================================================================== 07 ログレベル

function Add-CwlLevelSheet {
    param($X)
    $c = $X.Ctx; $a = $X.A; $store = $X.Load.Store
    $ws = Add-CwlReportSheet $X 'levels' 'ログレベル分析' @(36, 12, 12, 12, 25, 25, 16) $X.TargetNote
    $last = $X.Last
    $row = Add-CwlSheetSection $X $ws 5 'ログレベル別の件数'
    $rows = New-Object 'System.Collections.Generic.List[object]'; $chart = New-Object 'System.Collections.Generic.List[object]'
    foreach ($i in 9..0) {
        $n = $a.LevelCounts[$i]
        $rows.Add(@([Cwl.Levels]::Name($i), [double]$n, $(if ($a.Total) { [double]($n / $a.Total) } else { $null }), [double]$a.LevelMatched[$i], (Get-CwlSerial $X $a.LevelFirst[$i]), (Get-CwlSerial $X $a.LevelLast[$i]), $(if ($i -ge 7) { 'ERROR 系' } elseif ($i -in 5, 6) { 'WARN 系' } elseif ($i -eq 0) { '判定不可' } else { '' })))
        if ($n -gt 0) { $chart.Add(@([Cwl.Levels]::Name($i), [double]$n)) }
    }
    $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn 'ログレベル'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '構成比' 'pct'), (New-CwlColumn '検索一致' 'int'), (New-CwlColumn '最初の時刻' 'date'), (New-CwlColumn '最後の時刻' 'date'), (New-CwlColumn '集計上の分類' 'center')) (New-CwlMatrix $rows 7)
    $row = $t.Next
    if ($chart.Count -gt 0) {
        $src = Add-CwlChartData $c 'ログレベル別件数' @('レベル', '件数') (New-CwlMatrix $chart 2)
        $height = [Math]::Max([int]150, 70 + 24 * $chart.Count)
        $band = Add-CwlChartBand $ws $row $height
        $left = Get-CwlColumnLeft $ws 2
        [void](Add-CwlChart $c $ws $src -Title 'ログレベル別の件数' -Subtitle $X.PeriodOnly -Type bar -Series @(@{ Column = 1; Style = 0 }) -Left $left -Top $band.Top -Width ((Get-CwlColumnLeft $ws ($last + 1)) - $left) -Height $height -CategoryTitle 'レベル' -ValueTitle '件数 (件)' -DataLabels -NoLegend)
        $row = $band.Next
    }
    $row = Add-CwlSheetSection $X $ws $row 'ログレベルの判定根拠' 'メッセージ中に「ERROR」という語があるだけでは ERROR と判定しません。列・JSON・既知のログ書式・利用者定義の規則から判定し、判定できないものは UNKNOWN とします。'
    $conf = [Cwl.LevelDetector]::BasisConfidence($store.Rules)
    $rows = New-Object 'System.Collections.Generic.List[object]'
    for ($i = 0; $i -lt $a.BasisCounts.Length; $i++) { if ($a.BasisCounts[$i] -gt 0) { $rows.Add(@($store.LevelBasis[$i], [double]$a.BasisCounts[$i], [double]($a.BasisCounts[$i] / $a.Total), $conf[$i])) } }
    if ($rows.Count) { $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn '判定根拠'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '構成比' 'pct'), (New-CwlColumn '確からしさ' 'center')) (New-CwlMatrix $rows 4) -NoFilter; $row = $t.Next }
    else { $row = Add-CwlSheetNotice $X $ws $row '集計対象のログがありません。' }
    Complete-CwlReportSheet $X $ws ($row - 2)
    return $ws
}

# ======================================================================== 08 エラー

function Add-CwlErrorSheet {
    param($X)
    $c = $X.Ctx; $a = $X.A
    $w = @(6, 62, 46, 12, 10, 10, 9, 9, 10, 23, 23, 13, 11, 11, 30, 90)
    $ws = Add-CwlReportSheet $X 'errors' 'エラー分析' $w '対象: ERROR 系のログ、スタックトレースを持つログ、例外クラス名を含む WARN・レベル不明のログ。出現回数の多さは原因を示すものではありません。' -PrintColumns 11
    if ($a.ErrorEvents -eq 0) { $row = Add-CwlSheetNotice $X $ws 5 '対象範囲に、エラー・例外に分類されるログはありません。' }
    else {
        $chart = New-Object 'System.Collections.Generic.List[object]'
        foreach ($e in ($a.Errors | Select-Object -First 10)) {
            $name = if ($e.ExceptionClass) { [Cwl.StackTrace]::ShortName($e.ExceptionClass) + $(if ($e.DeepestCause -and $e.DeepestCause -ne $e.ExceptionClass) { ' ← ' + [Cwl.StackTrace]::ShortName($e.DeepestCause) } else { '' }) } else { $X.Rows.MaskExcerpt($e.FirstSeq, $e.Normalized) }
            $label = [Cwl.Text]::Ellipsis([Cwl.CellText]::Normalize($name).Replace("`n", ' '), 44)
            $chart.Add(@("'$($e.Rank). $label", [double]$e.Count))
        }
        $src = Add-CwlChartData $c '頻出エラー' @('エラー', '件数') (New-CwlMatrix $chart 2)
        $height = 75 + 21 * $chart.Count
        $band = Add-CwlChartBand $ws 5 $height
        [void](Add-CwlChart $c $ws $src -Title '頻出エラーランキング (上位 10 種類)' -Subtitle $X.PeriodOnly -Type bar -Series @(@{ Column = 1; Style = 0 }) -Left (Get-CwlColumnLeft $ws 2) -Top $band.Top -Width 760 -Height $height -CategoryTitle '順位・種類' -ValueTitle '件数 (件)' -DataLabels -NoLegend)
        $note = "$(Format-CwlCount $a.ErrorKinds) 種類、$(Format-CwlCount $a.ErrorEvents) 件。ID や時間などの可変部分を置き換えて同じ種類とみなします。平均・最小間隔は同じ種類の発生時刻の差、最大連続回数は、同じストリームのエラー・例外だけを時刻順に並べたときに、同じ種類が続いた回数です。"
        if ($a.OtherErrorEvents -gt 0) { $note += "上位 $($a.Errors.Count) 種類以外の $(Format-CwlCount $a.OtherErrorEvents) 件は掲載していません (設定 analysis.topErrors で変更可能)。" }
        $row = Add-CwlSheetSection $X $ws $band.Next 'エラー・例外の種類別ランキング' $note
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($e in $a.Errors) {
            $cls = if ($e.ExceptionClass) { "$($e.ExceptionClass)$(if ($e.DeepestCause) { "`nCaused by: $($e.DeepestCause)" })" } else { '' }
            $rawSuffix = if ($e.SplitTraces -gt 0) { $conf = if ($X.A.SplitConfidence.ContainsKey($e.FirstSeq)) { $X.A.SplitConfidence[$e.FirstSeq] } else { '-' }; "`n［複数レコードに分かれたスタックトレースを関連付け: $(Format-CwlCount $e.SplitTraces) 件、最初の例の確度 $conf］" } else { $null }
            $rows.Add(@([double]$e.Rank, $X.Rows.CellExcerpt($e.FirstSeq, $e.Normalized), $X.Rows.Cell($cls), $X.Rows.Cell($e.Code), $e.LevelLabel, [double]$e.Count, [double]($e.Count / $a.ErrorEvents), [double]$e.Matched, [double]$e.Sources.Count, (Get-CwlSerial $X $e.First), (Get-CwlSerial $X $e.Last), $(if ($null -ne $e.MeanIntervalSeconds) { [double]$e.MeanIntervalSeconds } else { $null }), [double]$e.MaxRun, $(if ($e.MinInterval -ne [long]::MaxValue) { [double]($e.MinInterval / 1e7) } else { $null }), (Get-CwlSampleRef $X $e.FirstSeq), $X.Rows.CellExcerpt($e.FirstSeq, $e.Representative, 0, $false, $null, $rawSuffix)))
        }
        $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn '順位' 'int'), (New-CwlColumn 'メッセージ (正規化後)' 'wrap'), (New-CwlColumn '例外クラス / 最も下層の Caused by' 'wrap'), (New-CwlColumn 'コード' 'center'), (New-CwlColumn 'レベル' 'center'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '構成比' 'pct'), (New-CwlColumn '検索一致' 'int'), (New-CwlColumn 'ストリーム数' 'int'), (New-CwlColumn '最初の発生' 'date'), (New-CwlColumn '最後の発生' 'date'), (New-CwlColumn '平均間隔 (秒)' 'num1'), (New-CwlColumn '最大連続回数' 'int'), (New-CwlColumn '最小間隔 (秒)' 'num1'), (New-CwlColumn '最初の例 (ファイル #レコード)'), (New-CwlColumn '原文の例')) $rows -MaxLines 6 -WrapWidths @(60, 44) -HeaderLines 2
        $row = $t.Next
    }
    $row = Add-CwlSheetSection $X $ws $row '例外クラス別の件数' '1 件のログに複数の例外クラスが含まれる場合、それぞれに数えます。「最も下層」は Caused by の連鎖の末端で、根本原因とは限りません。「言及のみ」はスタックトレースを伴わない INFO などのログです。'
    if ($a.Exceptions.Count) {
        $rows = New-Object 'System.Collections.Generic.List[object]'; $n = 0
        foreach ($e in $a.Exceptions) { $n++; $rows.Add(@([double]$n, $X.Rows.Cell($e.ClassName), $X.Rows.CellExcerpt($e.SampleSeq, $e.SampleMessage), [double]$e.Deepest, [double]$e.Head, [double]$e.Records, [double]($e.Records / [Math]::Max([long]1, $a.Total)), [double]$e.CausedBy, [double]$e.Sources.Count, (Get-CwlSerial $X $e.First), (Get-CwlSerial $X $e.Last), [double]$e.Suppressed, [double]$e.Mention, (Get-CwlSampleRef $X $e.SampleSeq))) }
        $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn 'No.' 'int'), (New-CwlColumn '例外クラス'), (New-CwlColumn '例外メッセージの例' 'wrap'), (New-CwlColumn '最も下層' 'int'), (New-CwlColumn '先頭の例外' 'int'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '全体比' 'pct'), (New-CwlColumn 'Caused by' 'int'), (New-CwlColumn 'ストリーム数' 'int'), (New-CwlColumn '最初の発生' 'date'), (New-CwlColumn '最後の発生' 'date'), (New-CwlColumn 'Suppressed' 'int'), (New-CwlColumn '言及のみ' 'int'), (New-CwlColumn '例 (ファイル #レコード)')) $rows -MaxLines 3 -WrapWidths @(, 44) -HeaderLines 2
        $row = $t.Next
    }
    else { $row = Add-CwlSheetNotice $X $ws $row '例外クラス名を含むログはありません。' }
    $row = Add-CwlSheetSection $X $ws $row '事象の検出 (分析プリセット)' 'あらかじめ定義したキーワードや正規表現に一致したログを数えたものです。文字列の出現だけでは原因を確定できません。config/analysis-presets.json で追加・変更できます。'
    if ($a.Presets.Count) {
        $rows = New-Object 'System.Collections.Generic.List[object]'; $n = 0
        foreach ($p in ($a.Presets | Sort-Object -Property @{ Expression = { if ($_.Rule.Kind -eq 'error') { 0 } else { 1 } } }, @{ Expression = 'Count'; Descending = $true })) {
            $n++; $kind = switch ($p.Rule.Kind) { 'error' { '要確認' } 'start' { '起動' } 'stop' { '停止' } default { '参考' } }
            $rows.Add(@([double]$n, $X.Rows.Cell("$($p.Rule.Name)`n$($p.Rule.Note)"), $X.Rows.Cell("$($p.Rule.Category)`n例: $(Get-CwlSampleRefRaw $X $p.SampleSeq)"), $kind, [double]$p.ErrorLevel, [double]$p.Count, [double]($p.Count / [Math]::Max([long]1, $a.Total)), [double]$p.Matched, [double]$p.Sources.Count, (Get-CwlSerial $X $p.First), (Get-CwlSerial $X $p.Last)))
        }
        $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn 'No.' 'int'), (New-CwlColumn '事象と確認の観点' 'wrap'), (New-CwlColumn '分類・例 (ファイル #レコード)' 'wrap'), (New-CwlColumn '性質' 'center'), (New-CwlColumn 'ERROR 系' 'int'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '全体比' 'pct'), (New-CwlColumn '検索一致' 'int'), (New-CwlColumn 'ストリーム数' 'int'), (New-CwlColumn '最初の発生' 'date'), (New-CwlColumn '最後の発生' 'date')) $rows -MaxLines 6 -WrapWidths @(60, 44) -HeaderLines 2
        $row = $t.Next
    }
    else { $row = Add-CwlSheetNotice $X $ws $row 'プリセットに該当するログはありません。' }
    Complete-CwlReportSheet $X $ws ($row - 2)
    return $ws
}

# ======================================================================== 09 / 10 ストリーム・タスク

function Get-CwlEntityChartHeight {
    <# 棒の数に応じたグラフの高さ。題名・軸・凡例の分を確保し、棒が少なくてもつぶれないようにする。 #>
    param([int]$Bars, [string]$Mode)
    $n = [Math]::Min([int]15, $Bars)
    if ($Mode -eq 'error') { return [Math]::Max([int]150, 88 + 20 * $n) }
    return [Math]::Max([int]185, 112 + 20 * $n)
}

function Add-CwlEntityChart {
    param($X, $Sheet, [double]$Top, [object[]]$Items, [string]$Title, [string]$Mode, [double]$Left, [double]$Width, [string]$Category)
    $list = @($Items | Select-Object -First 15)
    if ($list.Count -eq 0) { return }
    $data = New-Object 'System.Collections.Generic.List[object]'
    foreach ($e in $list) {
        $n = if ($e.Name) { $e.Name } else { '(情報なし)' }
        if ($n.Length -gt 40) { $n = $n.Substring(0, 16) + '…' + $n.Substring($n.Length - 22) }
        if ($Mode -eq 'error') { $data.Add(@($X.Rows.Cell($n), [double]$e.Error)) } else { $data.Add(@($X.Rows.Cell($n), [double]$e.Error, [double]$e.Warn, [double]($e.Total - $e.Error - $e.Warn))) }
    }
    $height = Get-CwlEntityChartHeight $list.Count $Mode
    if ($Mode -eq 'error') {
        $src = Add-CwlChartData $X.Ctx $Title @($Category, 'ERROR 件数') (New-CwlMatrix $data 2)
        [void](Add-CwlChart $X.Ctx $Sheet $src -Title $Title -Subtitle $X.PeriodOnly -Type bar -Series @(@{ Column = 1; Style = 0 }) -Left $Left -Top $Top -Width $Width -Height $height -CategoryTitle $Category -ValueTitle '件数 (件)' -DataLabels -NoLegend)
    }
    else {
        $src = Add-CwlChartData $X.Ctx $Title @($Category, 'ERROR 系', 'WARN 系', 'その他') (New-CwlMatrix $data 4)
        [void](Add-CwlChart $X.Ctx $Sheet $src -Title $Title -Subtitle $X.PeriodOnly -Type stackedbar -Series @(@{ Column = 1; Style = 0 }, @{ Column = 2; Style = 1 }, @{ Column = 3; Style = 4 }) -Left $Left -Top $Top -Width $Width -Height $height -CategoryTitle $Category -ValueTitle '件数 (件)')
    }
}

function Get-CwlEntityRow {
    param($X, $E, [int]$No, [string]$Kind)
    $name = if ($E.Name) { $X.Rows.Cell($E.Name) } else { '(ストリーム情報なし)' }
    $second = switch ($Kind) { 'container' { $E.Role } default { $E.Container } }
    $extra = if ($Kind -eq 'stream') { $E.Group } else { "$($E.Streams) 本$(if ($E.Starts) { "、起動 $($E.Starts)" })$(if ($E.Stops) { "、停止 $($E.Stops)" })" }
    return @([double]$No, $name, $X.Rows.Cell($second), [double]$E.Total, [double]$E.LogShare, [double]$E.Matched, [double]$E.Error, [double]$E.Warn, $(if ($null -ne $E.ErrorRate) { [double]$E.ErrorRate } else { $null }), $(if ($null -ne $E.ErrorShare) { [double]$E.ErrorShare } else { $null }), $(if ($null -ne $E.Bias) { [double]$E.Bias } else { $null }), (Get-CwlSerial $X $E.First), (Get-CwlSerial $X $E.Last), $(if ($E.MaxGapTicks -gt 0) { [double]($E.MaxGapTicks / 1e7) } else { $null }), $X.Rows.Cell($extra))
}

$script:EntityColumns = @((New-CwlColumn '件数' 'int'), (New-CwlColumn '構成比' 'pct'), (New-CwlColumn '検索一致' 'int'), (New-CwlColumn 'ERROR 系' 'int'), (New-CwlColumn 'WARN 系' 'int'), (New-CwlColumn 'エラー率' 'pct'), (New-CwlColumn 'ERROR 構成比' 'pct'), (New-CwlColumn '偏り倍率' 'num'), (New-CwlColumn '最初のログ' 'date'), (New-CwlColumn '最後のログ' 'date'), (New-CwlColumn '最大間隔 (秒)' 'num1'))

function Add-CwlStreamSheet {
    param($X)
    $c = $X.Ctx; $a = $X.A
    $w = @(6, 56, 14, 10, 10, 10, 10, 10, 10, 11, 10, 23, 23, 12, 36)
    $ws = Add-CwlReportSheet $X 'streams' 'ログストリーム分析' $w "$($X.TargetNote) 偏り倍率 = ERROR 構成比 ÷ ログ件数の構成比 (1 を超えるほど、ログ量の割にエラーが多い)。" -PrintColumns 13
    if (@($a.Streams | Where-Object { $_.Name }).Count -eq 0) { [void](Add-CwlSheetNotice $X $ws 5 '算出不可: 集計対象のログからストリーム名を取得できませんでした。Logs Insights では「fields @timestamp, @message, @logStream, @log」のように列を指定して出力してください。'); Complete-CwlReportSheet $X $ws 6; return $ws }
    $byCount = @($a.Streams | Sort-Object -Property @{ Expression = 'Total'; Descending = $true }, Name)
    $band = Add-CwlChartBand $ws 5 (Get-CwlEntityChartHeight $byCount.Count 'stacked')
    Add-CwlEntityChart $X $ws $band.Top $byCount "ログストリーム別の件数$(if ($byCount.Count -gt 15) { ' (上位 15 本)' })" 'stacked' (Get-CwlColumnLeft $ws 2) 860 'ログストリーム'
    $row = Add-CwlSheetSection $X $ws $band.Next 'ログストリーム別の集計' 'ERROR 系の多い順。最大間隔は、同じストリームの中でログが途切れた最長の時間です。'
    $rows = New-Object 'System.Collections.Generic.List[object]'; $i = 0
    foreach ($e in $a.Streams) { $i++; $rows.Add((Get-CwlEntityRow $X $e $i 'stream')) }
    $cols = @((New-CwlColumn 'No.' 'int'), (New-CwlColumn 'ログストリーム'), (New-CwlColumn 'コンテナ')) + $script:EntityColumns + @(, (New-CwlColumn 'ロググループ'))
    $t = Add-CwlTable $c $ws $row 2 $cols (New-CwlMatrix $rows 15) -HeaderLines 2
    Complete-CwlReportSheet $X $ws $t.LastRow -TitleFrom $row -TitleTo $row
    return $ws
}

function Add-CwlTaskSheet {
    param($X)
    $c = $X.Ctx; $a = $X.A
    $w = @(6, 46, 30, 10, 10, 10, 10, 10, 10, 11, 10, 23, 23, 12, 26)
    $ws = Add-CwlReportSheet $X 'tasks' 'ECS タスク・コンテナ分析' $w "$($X.TargetNote) タスク ID はログストリーム名の書式などから識別しています。タスクの状態 (起動・停止・ヘルスチェックの結果) はログだけでは判定できません。" -PrintColumns 13
    if ($a.Tasks.Count -eq 0 -and $a.Containers.Count -eq 0) { [void](Add-CwlSheetNotice $X $ws 5 '算出不可: タスク ID・コンテナ名を識別できるログストリーム名または列がありません (ECS の awslogs ドライバーでは「プレフィックス/コンテナ名/タスクID」の形になります)。'); Complete-CwlReportSheet $X $ws 6; return $ws }
    $byErr = @($a.Tasks | Where-Object { $_.Error -gt 0 }); $byCon = @($a.Containers | Sort-Object -Property @{ Expression = 'Total'; Descending = $true }, Name)
    $h = [Math]::Max((Get-CwlEntityChartHeight $byErr.Count 'error'), (Get-CwlEntityChartHeight $byCon.Count 'stacked'))
    $band = Add-CwlChartBand $ws 5 $h
    $left = Get-CwlColumnLeft $ws 2
    if ($byErr.Count) { Add-CwlEntityChart $X $ws $band.Top $byErr 'ECS タスク別の ERROR 件数' 'error' $left 560 'タスク ID' }
    if ($byCon.Count) { Add-CwlEntityChart $X $ws $band.Top $byCon 'コンテナ別のログ件数' 'stacked' $(if ($byErr.Count) { $left + 575 } else { $left }) 560 'コンテナ' }
    $row = $band.Next
    if ($a.Tasks.Count) {
        $row = Add-CwlSheetSection $X $ws $row 'ECS タスク別の集計' 'ERROR 系の多い順。起動・停止はログの文言から数えた参考値です。'
        $rows = New-Object 'System.Collections.Generic.List[object]'; $i = 0
        foreach ($e in $a.Tasks) { $i++; $rows.Add((Get-CwlEntityRow $X $e $i 'task')) }
        $t = Add-CwlTable $c $ws $row 2 (@((New-CwlColumn 'No.' 'int'), (New-CwlColumn 'タスク ID'), (New-CwlColumn 'コンテナ')) + $script:EntityColumns + @(, (New-CwlColumn 'ストリーム・起動停止'))) (New-CwlMatrix $rows 15) -HeaderLines 2
        $row = $t.Next
    }
    if ($a.Containers.Count) {
        $row = Add-CwlSheetSection $X $ws $row 'コンテナ別の集計'
        $rows = New-Object 'System.Collections.Generic.List[object]'; $i = 0
        foreach ($e in $a.Containers) { $i++; $rows.Add((Get-CwlEntityRow $X $e $i 'container')) }
        $t = Add-CwlTable $c $ws $row 2 (@((New-CwlColumn 'No.' 'int'), (New-CwlColumn 'コンテナ名'), (New-CwlColumn '役割 (名前からの推定)')) + $script:EntityColumns + @(, (New-CwlColumn 'ストリーム・起動停止'))) (New-CwlMatrix $rows 15) -HeaderLines 2
        $row = $t.Next
    }
    Complete-CwlReportSheet $X $ws ($row - 2)
    return $ws
}

# ======================================================================== 11 性能

function Add-CwlPerformanceSheet {
    param($X)
    $c = $X.Ctx; $a = $X.A
    $w = @(34, 16, 8, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11)
    $ws = Add-CwlReportSheet $X 'performance' '性能分析' $w "$($X.TargetNote) ログ件数はリクエスト件数や TPS ではありません。"
    $last = $X.Last
    $row = Add-CwlSheetSection $X $ws 5 '測定値の統計' '時間はミリ秒に換算しています。「閾値超過」は設定した閾値より大きい測定値の件数です (閾値ちょうどは含みません)。標準偏差は測定値が 2 件以上ある場合に算出します。'
    if ($a.Metrics.Count -eq 0) {
        $why = if ($X.Load.HasAggregates) { '算出不可: 個々の測定値が含まれていません。集計済み CSV の値から P95 や P99 を正確に求めることはできません (CSV 内の値は集計結果のシートに記載)。' } else { '算出不可: 処理時間などの測定値がログから見つかりませんでした。列名や書式が独自の場合は、列マッピングで分析対象の数値列を指定してください。' }
        $row = Add-CwlSheetNotice $X $ws $row $why
    }
    else {
        $rows = New-Object 'System.Collections.Generic.List[object]'
        $v = { param($number) if ($null -eq $number) { $null } else { [double]$number } }
        foreach ($m in $a.Metrics) { $d = $m.All; $rows.Add(@($X.Rows.Cell($m.Rule.Name), $m.Rule.Category, $m.Rule.Unit, [double]$d.Count, (& $v $d.Min), (& $v $d.Mean), (& $v $d.Median), (& $v $d.P90), (& $v $d.P95), (& $v $d.P99), (& $v $d.Max), (& $v $d.StdDev), $(if ($d.Threshold -gt 0) { [double]$d.Threshold } else { $null }), $(if ($d.Threshold -gt 0) { [double]$d.OverThreshold } else { $null }), (& $v $d.OverRate), [double]$m.UnitAssumed)) }
        $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn '指標'), (New-CwlColumn '分類'), (New-CwlColumn '単位' 'center'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '最小' 'num1'), (New-CwlColumn '平均' 'num1'), (New-CwlColumn '中央値' 'num1'), (New-CwlColumn 'P90' 'num1'), (New-CwlColumn 'P95' 'num1'), (New-CwlColumn 'P99' 'num1'), (New-CwlColumn '最大' 'num1'), (New-CwlColumn '標準偏差' 'num1'), (New-CwlColumn '閾値' 'num1'), (New-CwlColumn '閾値超過' 'int'), (New-CwlColumn '超過率' 'pct'), (New-CwlColumn '単位を仮定' 'int')) (New-CwlMatrix $rows 16)
        $row = $t.Next
        $main = $X.Findings.MainMetric; if ($null -eq $main) { $main = $a.Metrics[0] }
        $left = Get-CwlColumnLeft $ws 2; $total = (Get-CwlColumnLeft $ws ($last + 1)) - $left; $half = ($total - 10) / 2
        $unit = $main.Rule.Unit; $mname = $X.Rows.Mask($main.Rule.Name)
        if ($null -ne $a.Series -and $main.Buckets.Count -gt 0) {
            $band = Add-CwlChartBand $ws $row 230
            $merged = $false
            $fmt = [Cwl.AnalysisTables]::LabelFormat($a.RangeEnd - $a.RangeStart, $a.Series.IntervalTicks)
            $data = [Cwl.AnalysisTables]::MetricChart($main, $X.Clock, $fmt, 200, [ref]$merged)
            $src = Add-CwlChartData $c "$($mname)の推移" @('時刻', '平均', 'P95', '最大') $data
            $sub = "$($X.PeriodOnly) / $($a.Series.IntervalLabel)ごと" + $(if ($merged) { ' (表示のため区間を結合。P95 は結合した区間の最大)' } else { '' })
            [void](Add-CwlChart $c $ws $src -Title "$($mname)の推移" -Subtitle $sub -Type line -Series @(@{ Column = 1; Style = 0 }, @{ Column = 2; Style = 1 }, @{ Column = 3; Style = 2 }) -Left $left -Top $band.Top -Width $total -Height 230 -CategoryTitle '時刻' -ValueTitle "時間 ($unit)" -MaxTicks 20)
            $row = $band.Next
        }
        $band = Add-CwlChartBand $ws $row 235
        $timed = @($a.Metrics | Where-Object { $_.Rule.IsTime -and $_.Rule.Id -ne 'timeoutElapsed' } | Select-Object -First 5)
        if ($timed.Count) {
            $pd = New-Object 'object[,]' 5, ($timed.Count + 1)
            $labels = @('中央値', 'P90', 'P95', 'P99', '最大'); $heads = @('指標') + @($timed | ForEach-Object { $X.Rows.Mask($_.Rule.Name) })
            for ($i = 0; $i -lt 5; $i++) { $pd[$i, 0] = $labels[$i]; for ($k = 0; $k -lt $timed.Count; $k++) { $d = $timed[$k].All; $pd[$i, ($k + 1)] = [double]@($d.Median, $d.P90, $d.P95, $d.P99, $d.Max)[$i] } }
            $src = Add-CwlChartData $c 'パーセンタイル比較' $heads $pd
            $ser = @(); for ($k = 0; $k -lt $timed.Count; $k++) { $ser += @{ Column = $k + 1; Style = $k } }
            [void](Add-CwlChart $c $ws $src -Title 'パーセンタイルの比較' -Subtitle $X.PeriodOnly -Type column -Series $ser -Left $left -Top $band.Top -Width $half -Height 235 -CategoryTitle '統計値' -ValueTitle '時間 (ms)')
        }
        $hd = New-Object 'System.Collections.Generic.List[object]'
        foreach ($b in $main.Histogram) { $hd.Add(@("'$($b.Label)", [double]$b.Count)) }
        $src = Add-CwlChartData $c "$($mname)の分布" @("区間 ($unit)", '件数') (New-CwlMatrix $hd 2)
        [void](Add-CwlChart $c $ws $src -Title "$($mname)の分布" -Subtitle "$($X.PeriodOnly) / $(Format-CwlCount $main.All.Count) 件" -Type column -Series @(@{ Column = 1; Style = 0 }) -Left $(if ($timed.Count) { $left + $half + 10 } else { $left }) -Top $band.Top -Width $half -Height 235 -CategoryTitle "区間 ($unit、下限以上・上限未満)" -ValueTitle '件数 (件)' -DataLabels -NoLegend -MaxTicks 30)
        $row = $band.Next

        if ($main.Slowest.Count) {
            $row = Add-CwlSheetSection $X $ws $row "$($mname)が大きいログ (上位 $($main.Slowest.Count) 件)"
            $rows = New-Object 'System.Collections.Generic.List[object]'; $i = 0
            foreach ($p in $main.Slowest) { $i++; $r = $X.Rows.Record($p.Key); $rows.Add(@((Get-CwlSampleRef $X $p.Key), $X.Rows.Cell($r.Source.Container), [double]$i, [double]$p.Value, $X.Rows.CellExcerpt($p.Key, $r.Message, 400, $true))) }
            # メッセージは右側の空いた列にはみ出して表示する (結合はしない)。
            $extend = $true
            $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn '元の位置 (ファイル #レコード)'), (New-CwlColumn 'コンテナ'), (New-CwlColumn '順位' 'int'), (New-CwlColumn "値 ($unit)" 'num1'), (New-CwlColumn 'メッセージ')) $rows -NoFilter -Extend:$extend
            $row = $t.Next
        }
        if ($main.Buckets.Count -gt 0) {
            $limit = 2000
            $row = Add-CwlSheetSection $X $ws $row "時間帯別の$mname" $(if ($main.Buckets.Count -gt $limit) { "先頭の $limit 区間を掲載 (全 $(Format-CwlCount $main.Buckets.Count) 区間)" } else { '測定値のない区間は省いています。' })
            $all = [Cwl.AnalysisTables]::MetricBuckets($main, $X.Clock, $null)
            $n = [Math]::Min($limit, $all.GetLength(0)); $m = New-Object 'object[,]' $n, 6
            for ($i = 0; $i -lt $n; $i++) { $m[$i, 0] = $all[$i, 0]; $m[$i, 1] = $all[$i, 1]; $m[$i, 2] = $unit; $m[$i, 3] = $all[$i, 2]; $m[$i, 4] = $all[$i, 3]; $m[$i, 5] = $all[$i, 4] }
            $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn '区間の開始' 'datesec'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '単位' 'center'), (New-CwlColumn '平均' 'num1'), (New-CwlColumn 'P95' 'num1'), (New-CwlColumn '最大' 'num1')) $m
            $row = $t.Next
        }
    }
    $row = Add-CwlSheetSection $X $ws $row 'HTTP ステータス' 'ログに記録されたステータスを数えたものです。同じリクエストがフロントとバックの両方に記録される場合は重複します。'
    if ($a.HttpRecords -gt 0) {
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($k in $a.HttpStatus.Keys) { $rows.Add(@("HTTP $k", $(if ($k -ge 500) { 'サーバーエラー' } elseif ($k -ge 400) { 'クライアントエラー' } elseif ($k -ge 300) { 'リダイレクト' } elseif ($k -ge 200) { '成功' } else { '情報' }), "$([Math]::Floor($k / 100))xx", [double]$a.HttpStatus[$k], [double]($a.HttpStatus[$k] / $a.HttpRecords))) }
        $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn 'ステータス'), (New-CwlColumn '分類'), (New-CwlColumn '区分' 'center'), (New-CwlColumn '件数' 'int'), (New-CwlColumn '構成比' 'pct')) $rows -NoFilter
        $row = $t.Next
    }
    else { $row = Add-CwlSheetNotice $X $ws $row '算出不可: HTTP ステータスを持つログがありません。' }
    $row = Add-CwlSheetSection $X $ws $row 'リクエスト件数を確認するための参考値'
    $rid = @($a.Ids | Where-Object { $_.Id -eq 'requestId' })
    $items = @(
        @('アクセスログ形式のレコード', $(if ($a.AccessLogRecords) { "$(Format-CwlCount $a.AccessLogRecords) 件 (メソッド・パス・ステータス、またはステータスの列を持つもの)" } else { '算出不可 (該当するログがありません)' })),
        @('重複を除いた Request ID (検索前・除外後)', $(if ($rid.Count) { "$(Format-CwlCount $rid[0].Distinct) 種類 (Request ID を持つログ $(Format-CwlCount $rid[0].Records) 件)" } else { '算出不可 (Request ID を持つログがありません)' })), @('TPS', '算出不可 (ログの件数はリクエスト件数と一致するとは限らないため)'))
    $row = Add-CwlSheetFacts $X $ws $row $items 34
    if ($a.GcRecords -gt 0) {
        $row = Add-CwlSheetSection $X $ws ($row + 1) 'GC ログの基本分析' 'ヒープ使用量の増加だけではメモリリークと判断できません。'
        $gp = @($a.Metrics | Where-Object { $_.Rule.Id -eq 'gcPause' })[0]; $gh = @($a.Metrics | Where-Object { $_.Rule.Id -eq 'gcHeapAfter' }); $fg = @($a.Presets | Where-Object { $_.Rule.Id -eq 'fullGc' })
        $sum = [double]$gp.All.Mean * $gp.All.Count
        $items = @(@('GC による停止', "$(Format-CwlCount $gp.All.Count) 回、合計 $(Format-CwlNumber ($sum / 1000) '#,##0.00') 秒、最大 $(Format-CwlNumber $gp.All.Max '#,##0.0') ms"), @('Full GC に関するログ', $(if ($fg.Count) { "$(Format-CwlCount $fg[0].Count) 件" } else { '0 件' })))
        if ($gh.Count) { $items += , @('GC 後のヒープ使用量', "最小 $(Format-CwlNumber $gh[0].All.Min '#,##0') MB / 最大 $(Format-CwlNumber $gh[0].All.Max '#,##0') MB。前半の平均 $(if ($null -ne $gh[0].FirstHalf.Mean) { Format-CwlNumber $gh[0].FirstHalf.Mean '#,##0' } else { '-' }) MB、後半の平均 $(if ($null -ne $gh[0].SecondHalf.Mean) { Format-CwlNumber $gh[0].SecondHalf.Mean '#,##0' } else { '-' }) MB") }
        $row = Add-CwlSheetFacts $X $ws $row $items 34
    }
    Complete-CwlReportSheet $X $ws ($row - 1)
    return $ws
}

# ======================================================================== 12 相関

function Add-CwlCorrelationSheet {
    param($X)
    $c = $X.Ctx; $a = $X.A
    $w = @(7, 14, 38, 11, 23, 10, 78, 20, 10, 42)
    $ws = Add-CwlReportSheet $X 'correlation' '相関分析' $w '同じ識別子を持つログ、または時刻の近いログを並べたものです。因果関係を示すものではありません。検索条件に関係なく、日時範囲内のログ (除外分を除く) から探しています。' -PrintColumns 9
    $row = Add-CwlSheetSection $X $ws 5 '識別子の記録状況'
    if ($a.Ids.Count) {
        $rows = New-Object 'System.Collections.Generic.List[object]'; $i = 0
        foreach ($d in $a.Ids) { $i++; $rows.Add(@([double]$i, $d.Name, [double]$d.Distinct, [double]$d.Records)) }
        $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn 'No.' 'int'), (New-CwlColumn '識別子'), (New-CwlColumn '重複を除いた種類数' 'int'), (New-CwlColumn 'レコード数' 'int')) (New-CwlMatrix $rows 4) -NoFilter
        $row = $t.Next
    }
    else { $row = Add-CwlSheetNotice $X $ws $row 'Request ID・Trace ID などの識別子を持つログが見つかりませんでした。' }
    $row = Add-CwlSheetSection $X $ws $row '関連付けの起点' '利用者が指定した識別子と、ERROR 系のログが持つ識別子 (エラー件数の多い順) です。'
    $found = @($a.Correlations)
    if ($found.Count) {
        $rows = New-Object 'System.Collections.Generic.List[object]'; $i = 0
        foreach ($g in $found) {
            $i++
            $note = if ($g.Total -eq 0) { '該当するログなし' } elseif ($g.Truncated) { "先頭の $($g.Seqs.Count) 件を下の一覧に掲載" } else { '' }
            $rows.Add(@([double]$i, $(if ($g.IdName) { $g.IdName } else { '-' }), $X.Rows.CellOf($g.IdType, $g.Value), [double]$g.Total, (Get-CwlSerial $X $g.First), [double]$g.Errors, "$($g.Origin)。ログストリーム $($g.Sources.Count) 本$(if ($null -ne $g.SpanSeconds) { "、最初から最後まで $(Format-CwlDuration $g.SpanSeconds)" })$(if ($note) { "。$note" })"))
        }
        $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn '組' 'int'), (New-CwlColumn '識別子'), (New-CwlColumn '値'), (New-CwlColumn '関連ログ' 'int'), (New-CwlColumn '最初の時刻' 'date'), (New-CwlColumn 'ERROR' 'int'), (New-CwlColumn '概要')) (New-CwlMatrix $rows 7) -NoFilter
        $row = $t.Next
        if (@($found | Where-Object { $_.Seqs.Count }).Count) {
            $row = Add-CwlSheetSection $X $ws $row '関連ログ (時刻順)' '「組」で絞り込むと、1 つの処理の流れを確認できます。'
            $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn '組' 'int'), (New-CwlColumn '識別子'), (New-CwlColumn '値'), (New-CwlColumn '経過 (ms)' 'int'), (New-CwlColumn '日時' 'date'), (New-CwlColumn 'レベル' 'center'), (New-CwlColumn 'メッセージ' 'wrap'), (New-CwlColumn '元ファイル'), (New-CwlColumn '元レコード番号' 'id'), (New-CwlColumn 'ログストリーム')) ([Cwl.AnalysisTables]::CorrelationRows($a, $X.Rows, $X.Clock)) -MaxLines 5 -WrapWidths @(, 76) -HeaderLines 2
            $row = $t.Next
        }
    }
    else { $row = Add-CwlSheetNotice $X $ws $row '起点となる識別子がありません (ERROR 系のログがないか、ERROR 系のログに識別子が含まれていません)。' }
    foreach ($fc in $a.Focuses) {
        $row = Add-CwlSheetSection $X $ws $row "基準時刻 $($X.Clock.Format($fc.Center)) の前後 $(Format-CwlDuration $fc.WindowSeconds)のログ" "$(Format-CwlCount $fc.Total) 件$(if ($fc.Total -gt $fc.Seqs.Count) { " (先頭の $($fc.Seqs.Count) 件を掲載)" })。時刻が近いことだけを条件に抽出しており、関連があるとは限りません。"
        if ($fc.Seqs.Count -eq 0) { $row = Add-CwlSheetNotice $X $ws $row '該当するログはありません。'; continue }
        $raw = $X.Rows.Rows($fc.Seqs, 0, $fc.Seqs.Count, [string[]]@('no', 'container', 'task', 'no', 'time', 'level', 'message', 'file', 'record', 'stream'), 1)
        for ($i = 0; $i -lt $fc.Seqs.Count; $i++) { $raw[$i, 3] = [double](($X.Load.Store.Index[$fc.Seqs[$i]].UtcTicks - $fc.Center) / 10000) }
        $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn 'No.' 'int'), (New-CwlColumn 'コンテナ'), (New-CwlColumn 'タスク ID'), (New-CwlColumn '基準との差 (ms)' 'int'), (New-CwlColumn '日時' 'date'), (New-CwlColumn 'レベル' 'center'), (New-CwlColumn 'メッセージ' 'wrap'), (New-CwlColumn '元ファイル'), (New-CwlColumn '元レコード番号' 'id'), (New-CwlColumn 'ログストリーム')) $raw -MaxLines 5 -WrapWidths @(, 76) -HeaderLines 2
        $row = $t.Next
    }
    Complete-CwlReportSheet $X $ws ($row - 2)
    return $ws
}

# ======================================================================== 13 異常検知

function Get-CwlPeriodNote {
    <# 期間や試験の比較表に載せる補足 (エラー率と主な性能指標)。 #>
    param($X, $ErrorRate, $Distribution)
    $t = "エラー率 $(Format-CwlPercent $ErrorRate)"
    if ($null -ne $Distribution -and $Distribution.Count) {
        $d = $Distribution
        $t += "、$($X.Rows.Mask($X.Findings.MainMetric.Rule.Name)) 平均 $(Format-CwlNumber $d.Mean) / 中央値 $(Format-CwlNumber $d.Median) / P95 $(Format-CwlNumber $d.P95) / P99 $(Format-CwlNumber $d.P99) / 最大 $(Format-CwlNumber $d.Max) ms ($(Format-CwlCount $d.Count) 件)"
    }
    return $t
}

function Add-CwlAnomalySheet {
    param($X)
    $c = $X.Ctx; $a = $X.A
    $w = @(24, 24, 23, 23, 13, 13, 13, 8, 74)
    $ws = Add-CwlReportSheet $X 'anomaly' '異常検知・傾向分析' $w '設定した閾値や統計的な基準に該当した箇所を示します。障害の有無や原因は、関連ログと照らし合わせて判断してください。'
    $row = Add-CwlSheetSection $X $ws 5 '異常候補' '連続して該当した区間はまとめて表示し、その中の最大値を示します。件数・エラー率の判定には閾値と同じ値も含めます。'
    if ($a.Anomalies.Count) {
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($an in $a.Anomalies) { $rows.Add(@("$($an.Kind): $($an.Metric)", $an.Method, (Get-CwlSerial $X $an.From), (Get-CwlSerial $X $an.To), [double]$an.Value, $(if ($null -ne $an.Baseline) { [double]$an.Baseline } else { $null }), $(if ($null -ne $an.Limit) { [double]$an.Limit } else { $null }), $an.Unit, $X.Rows.Cell($(if ($an.Subject) { "$($an.Subject): " } else { '' }) + $an.Note))) }
        $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn '種類'), (New-CwlColumn '判定方法'), (New-CwlColumn '開始' 'datesec'), (New-CwlColumn '終了' 'datesec'), (New-CwlColumn '値' 'num3'), (New-CwlColumn '通常の値' 'num3'), (New-CwlColumn '基準値' 'num3'), (New-CwlColumn '単位' 'center'), (New-CwlColumn '補足' 'wrap')) (New-CwlMatrix $rows 9) -MaxLines 3 -WrapWidths @(, 72)
        $row = $t.Next
    }
    else { $row = Add-CwlSheetNotice $X $ws $row $X.Findings.AnomalyNote }
    $row = Add-CwlSheetSection $X $ws $row '判定方法と実施状況' '標本数やばらつきが不足している場合は判定せず、その理由を示します。'
    $rows = New-Object 'System.Collections.Generic.List[object]'
    foreach ($m in $a.AnomalyMethods) { $rows.Add(@($m.Metric, $m.Method, $m.Status, [double]$m.Candidates, $(if ($m.Samples) { [double]$m.Samples } else { $null }), $(if ($null -ne $m.Baseline) { [double]$m.Baseline } else { $null }), $(if ($null -ne $m.Limit) { [double]$m.Limit } else { $null }), $m.Unit, $X.Rows.Cell($m.Detail))) }
    $t = Add-CwlSheetTable $X $ws $row @((New-CwlColumn '対象'), (New-CwlColumn '判定方法'), (New-CwlColumn '実施状況' 'center'), (New-CwlColumn '候補の期間数' 'int'), (New-CwlColumn '標本数' 'int'), (New-CwlColumn '通常の値' 'num3'), (New-CwlColumn '基準値' 'num3'), (New-CwlColumn '単位' 'center'), (New-CwlColumn '条件・理由' 'wrap')) $rows -NoFilter -MaxLines 2 -WrapWidths @(, 72)
    $row = $t.Next
    if ($null -ne $a.FirstHalf -and $a.RangeStart -lt $a.RangeEnd) {
        $row = Add-CwlSheetSection $X $ws $row '期間の前半と後半の比較' '分析対象期間を時間で 2 等分しました。中間時刻のログは後半に含め、日時不明のログは比較から除きます。'
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($h in $a.FirstHalf, $a.SecondHalf) { $rows.Add(@($h.Name, "$(Format-CwlCount $h.Total) 件", (Get-CwlSerial $X $h.From), (Get-CwlSerial $X $h.To), [double]$h.Error, [double]$h.Warn, $(if ($null -ne $h.PerMinute) { [double]$h.PerMinute } else { $null }), '件/分', (Get-CwlPeriodNote $X $h.ErrorRate $(if ($null -eq $X.Findings.MainMetric) { $null } elseif ($h.Name -eq '前半') { $X.Findings.MainMetric.FirstHalf } else { $X.Findings.MainMetric.SecondHalf })))) }
        $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn '期間'), (New-CwlColumn '件数'), (New-CwlColumn '開始' 'datesec'), (New-CwlColumn '終了' 'datesec'), (New-CwlColumn 'ERROR 系' 'int'), (New-CwlColumn 'WARN 系' 'int'), (New-CwlColumn '1 分あたり' 'num1'), (New-CwlColumn '単位' 'center'), (New-CwlColumn '補足' 'wrap')) (New-CwlMatrix $rows 9) -NoFilter -MaxLines 3 -WrapWidths @(, 72)
        $row = $t.Next
    }
    $row = Add-CwlSheetSection $X $ws $row 'ファイル・試験の比較' '試験ラベル (指定がなければファイル名) ごとに比較したものです。期間や負荷条件が異なる場合、件数の差をそのまま性能差とみなすことはできません。'
    if ($a.Labels.Count -ge 2) {
        $main = $X.Findings.MainMetric
        $rows = New-Object 'System.Collections.Generic.List[object]'; $cd = New-Object 'System.Collections.Generic.List[object]'
        foreach ($l in $a.Labels) {
            $d = $null; if ($null -ne $main -and $main.ByLabel.ContainsKey($l.Name)) { $d = $main.ByLabel[$l.Name] }
            $rows.Add(@($X.Rows.Cell($l.Name), "$(Format-CwlCount $l.Total) 件 ($($l.Files) ファイル)", (Get-CwlSerial $X $l.From), (Get-CwlSerial $X $l.To), [double]$l.Error, [double]$l.Warn, $(if ($null -ne $l.PerMinute) { [double]$l.PerMinute } else { $null }), '件/分', (Get-CwlPeriodNote $X $l.ErrorRate $d)))
            if ($cd.Count -lt 12) { $name = $X.Rows.Cell([Cwl.Text]::Ellipsis($l.Name, 24)); if ($null -ne $d -and $d.Count) { $cd.Add(@($name, [double]$d.Mean, [double]$d.P95, [double]$d.P99, [double]($l.Error))) } else { $cd.Add(@($name, $null, $null, $null, [double]$l.Error)) } }
        }
        $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn '試験ラベル'), (New-CwlColumn '件数'), (New-CwlColumn '開始' 'datesec'), (New-CwlColumn '終了' 'datesec'), (New-CwlColumn 'ERROR 系' 'int'), (New-CwlColumn 'WARN 系' 'int'), (New-CwlColumn '1 分あたり' 'num1'), (New-CwlColumn '単位' 'center'), (New-CwlColumn '補足' 'wrap')) (New-CwlMatrix $rows 9) -MaxLines 3 -WrapWidths @(, 72)
        $row = $t.Next
        $src = Add-CwlChartData $c 'ファイル・試験の比較' @('試験ラベル', '平均', 'P95', 'P99', 'ERROR 件数') (New-CwlMatrix $cd 5)
        $band = Add-CwlChartBand $ws $row 230
        $left = Get-CwlColumnLeft $ws 2
        if ($null -ne $main) { [void](Add-CwlChart $c $ws $src -Title "試験結果の比較: $($X.Rows.Mask($main.Rule.Name))" -Subtitle $X.PeriodOnly -Type column -Series @(@{ Column = 1; Style = 0 }, @{ Column = 2; Style = 1 }, @{ Column = 3; Style = 2 }) -Left $left -Top $band.Top -Width 560 -Height 230 -CategoryTitle '試験ラベル' -ValueTitle '時間 (ms)' -DataLabels) }
        [void](Add-CwlChart $c $ws $src -Title '試験結果の比較: ERROR 件数' -Subtitle $X.PeriodOnly -Type column -Series @(@{ Column = 4; Style = 3 }) -Left $(if ($null -ne $main) { $left + 575 } else { $left }) -Top $band.Top -Width 440 -Height 230 -CategoryTitle '試験ラベル' -ValueTitle '件数 (件)' -DataLabels -NoLegend)
        $row = $band.Next + 1
    }
    else { $row = Add-CwlSheetNotice $X $ws $row '比較対象が 1 つのため、ファイル・試験間の比較はありません。複数のファイルを読み込むか、試験ラベルを指定すると比較できます。' }
    Complete-CwlReportSheet $X $ws ($row - 2)
    return $ws
}

# ======================================================================== 14 / 15 / 16 ファイル・解析エラー・ガイド

function Add-CwlFileSheet {
    param($X)
    $c = $X.Ctx; $files = $X.Load.Store.Files
    $w = @(6, 34, 18, 15, 22, 40, 24, 30, 11, 11, 11, 11, 11)
    $ws = Add-CwlReportSheet $X 'files' '入力ファイル情報' $w 'SHA-256 は分析対象の原本を識別するための値です。ハッシュ値だけで証跡の真正性や改ざんの有無が保証されるものではありません。' -PrintColumns 11
    $row = Add-CwlSheetSection $X $ws 5 'ファイルの識別情報と件数' '総数 = 有効 + 解析不能。集計結果の CSV は、行数をログ件数に含めていません。'
    $rows = New-Object 'System.Collections.Generic.List[object]'
    foreach ($f in $files) {
        $p = $f.Probe
        $rows.Add(@([double]($f.Id + 1), $X.Rows.Cell($f.Name), $X.Rows.Cell($f.Label), $(if ($p) { [double]$p.Size } else { $null }), $(if ($p) { $p.LastWriteUtc.ToLocalTime().ToOADate() } else { $null }), $(if ($p) { $p.Sha256 } else { '-' }), $(if ($p) { $p.EncodingLabel } else { '-' }), $(if ($f.FatalError) { $X.Rows.Cell('読み込み失敗: ' + $f.FatalError) } else { $X.Rows.Cell($f.Format.Summary) }), [double]$f.TotalRecords, [double]$f.ValidRecords, [double]$f.ErrorRecords, [double]$f.ErrorLevelRecords, [double]$f.WarnLevelRecords))
    }
    $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn 'No.' 'int'), (New-CwlColumn 'ファイル名'), (New-CwlColumn '試験ラベル'), (New-CwlColumn 'サイズ (バイト)' 'int'), (New-CwlColumn '更新日時 (実行環境の時刻)' 'datesec'), (New-CwlColumn 'SHA-256' 'wrap'), (New-CwlColumn '文字コード'), (New-CwlColumn 'CSV 形式の判定' 'wrap'), (New-CwlColumn '総レコード' 'int'), (New-CwlColumn '有効' 'int'), (New-CwlColumn '解析不能' 'int'), (New-CwlColumn 'ERROR 系' 'int'), (New-CwlColumn 'WARN 系' 'int')) (New-CwlMatrix $rows 13) -HeaderLines 2 -MaxLines 3 -WrapWidths @(38, 28)
    $row = Add-CwlSheetSection $X $ws $t.Next '読み込みの詳細'
    $rows = New-Object 'System.Collections.Generic.List[object]'
    foreach ($f in $files) {
        if ($null -eq $f.Probe) { continue }
        $map = @($f.Format.Columns | Where-Object { $_.Role } | ForEach-Object { "$($_.Name) → $($_.Role)" }) -join ' / '
        $tz = @(); if ($f.TimestampWithZone) { $tz += "指定あり $(Format-CwlCount $f.TimestampWithZone)" }; if ($f.TimestampWithoutZone) { $tz += "指定なし $(Format-CwlCount $f.TimestampWithoutZone) ($([Cwl.DisplayClock]::Label($f.Spec.InputTimeZone))$(if ($f.Spec.InputTimeZoneAssumed) { ' と仮定' }))" }; if ($f.TimestampEpoch) { $tz += "Epoch $(Format-CwlCount $f.TimestampEpoch)" }; if ($f.TimestampFailures) { $tz += "解析失敗 $(Format-CwlCount $f.TimestampFailures)" }
        $rows.Add(@([double]($f.Id + 1), $X.Rows.Cell($f.Name), "$($f.Format.DelimiterLabel)区切り`n$(if ($f.Format.HasHeader) { 'ヘッダーあり' } else { 'ヘッダーなし' })", $f.Probe.NewlineLabel, $f.OrderLabel, $X.Rows.Cell("列の割り当て$(if ($f.MappingOverridden) { ' (利用者が変更)' }): $map`n判定の根拠: $($f.Format.Reasons -join '。')`n文字コードの根拠: $($f.Probe.EncodingBasis) (確度 $($f.Probe.EncodingConfidence))"), ($tz -join "`n"), $X.Rows.Cell("$(if ($f.MinTicks -ne [long]::MaxValue) { $X.Clock.Format($f.MinTicks) + "`n～ " + $X.Clock.Format($f.MaxTicks) } else { '-' })"), [double]$f.PhysicalLines, [double]$f.BlankLines, [double]$f.MultiLineRecords, [double]$f.JsonRecords, [Math]::Round($f.LoadSeconds, 2)))
    }
    if ($rows.Count) { $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn 'No.' 'int'), (New-CwlColumn 'ファイル名'), (New-CwlColumn '区切り・ヘッダー' 'wrap'), (New-CwlColumn '改行コード' 'wrap'), (New-CwlColumn '並び順' 'center'), (New-CwlColumn '列の割り当てと判定の根拠' 'wrap'), (New-CwlColumn '日時の種類 (件)' 'wrap'), (New-CwlColumn 'ログの期間' 'wrap'), (New-CwlColumn '物理行数' 'int'), (New-CwlColumn '空行' 'int'), (New-CwlColumn '複数行ログ' 'int'), (New-CwlColumn 'JSON' 'int'), (New-CwlColumn '読込 (秒)' 'num')) (New-CwlMatrix $rows 13) -MaxLines 14 -WrapWidths @(16, 13, 38, 22, 28) -HeaderLines 2 -NoFilter; $row = $t.Next }
    Complete-CwlReportSheet $X $ws ($row - 2)
    return $ws
}

function Add-CwlIssueSheet {
    param($X)
    $c = $X.Ctx; $store = $X.Load.Store
    $w = @(7, 11, 26, 11, 10, 10, 20, 50, 64)
    $ws = Add-CwlReportSheet $X 'issues' '解析エラー・警告' $w '「解析不能」の行は集計対象外です。「警告」の行の扱いは「理由」欄で確認してください。再分析する場合は原本を保管し、設定やファイルのコピーを修正してください。'
    $row = Add-CwlSheetSection $X $ws 5 '注意事項'
    $row = (Add-CwlSheetTexts $X $ws $row @(Get-CwlSessionWarnings $X.Session) -Empty '注意事項はありません。') + 1
    $total = $store.Issues.Count
    $limit = [Math]::Min($total, 100000)
    $note = "解析不能 $(Format-CwlCount $X.Load.ErrorRecords) 件、警告 $(Format-CwlCount ($total - $X.Load.ErrorRecords + $store.SuppressedWarnings)) 件。"
    if ($store.SuppressedWarnings -gt 0) { $note += "警告は先頭の $(Format-CwlCount ($total - $X.Load.ErrorRecords)) 件だけを掲載しています。" }
    if ($total -gt $limit) { $note += "一覧は先頭の $(Format-CwlCount $limit) 件です。" }
    $row = Add-CwlSheetSection $X $ws $row 'レコードごとの一覧' $note
    if ($total -gt 0) {
        # 解析不能を先に並べる。
        $sorted = New-Object 'System.Collections.Generic.List[Cwl.ParseIssue]'
        foreach ($i in $store.Issues) { if ($i.IsError) { $sorted.Add($i) } }; foreach ($i in $store.Issues) { if (-not $i.IsError) { $sorted.Add($i) } }
        $provider = { param($at, $n) , $X.Rows.Issues($sorted, $at, $n, $at + 1) }.GetNewClosure()
        $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn 'No.' 'id'), (New-CwlColumn '区分' 'center'), (New-CwlColumn 'ファイル名'), (New-CwlColumn 'レコード番号' 'id'), (New-CwlColumn '開始行' 'id'), (New-CwlColumn '終了行' 'id'), (New-CwlColumn '種類'), (New-CwlColumn '理由' 'wrap'), (New-CwlColumn '原文 (警告では該当の値)' 'wrap')) -RowProvider $provider -RowCount $limit -MaxLines 4 -WrapWidths @(48, 62) -FixedRows:($limit -gt 5000)
        Complete-CwlReportSheet $X $ws $t.LastRow
    }
    else { $row = Add-CwlSheetNotice $X $ws $row '解析できなかったレコードと、日時などの警告はありません。'; Complete-CwlReportSheet $X $ws ($row - 2) }
    return $ws
}

function Add-CwlGuideSheet {
    param($X)
    $ws = Add-CwlReportSheet $X 'guide' '利用ガイド' @(34, 130) '資料の見方と、指標の定義です。'
    $row = Add-CwlSheetSection $X $ws 5 '資料の見方'
    $row = Add-CwlSheetFacts $X $ws $row @(
        @('読む順番', '「01_サマリー」で全体を把握し、気になる時間帯・エラー・タスクを「06」「08」「10」で確認します。個々のログは「03」「04」で、元ファイル名と元レコード番号から原本をたどれます。'),
        @('絞り込み', '各表の見出しにあるボタンで絞り込みと並べ替えができます。グラフは「90_グラフデータ」(非表示のシート) を参照しているため、表を絞り込んでも変わりません。'),
        @('ログ一覧の列', '画面では右側にスレッド名・Request ID などの列が続きます。印刷範囲は主要な列だけに設定しています。')) 34
    $row++
    $row = Add-CwlSheetSection $X $ws $row '件数と指標の定義'
    $row = Add-CwlSheetFacts $X $ws $row @(
        @('検索一致件数', '日時範囲内のログのうち、検索条件に一致したレコード数。1 件のログに検索文字列が何回現れても 1 件と数えます。出現回数は「02_分析条件」に別の値として記載しています。'),
        @('除外件数', '検索に一致したログのうち、除外条件に該当して表示対象から外した件数。元のログは削除されません。除外ログのシートを出力した場合は、そのシートで確認できます。'),
        @('表示対象件数', '検索一致件数 − 除外件数'),
        @('集計対象', $X.TargetLabel),
        @('ERROR 系 / WARN 系', 'ERROR 系 = ERROR・CRITICAL・FATAL。WARN 系 = WARN・WARNING。レベルを判定できないログは UNKNOWN とし、どちらにも含めません。'),
        @('エラー率', '集計対象のログのうち、ERROR 系が占める割合です。1 回のリクエストで複数のログが出るため、リクエストの失敗率とは異なります。'),
        @('偏り倍率', 'ERROR 系の構成比 ÷ ログ件数の構成比。1 を超えるほど、ログ量の割にエラーが多いことを示します。'),
        @('P95 の読み方', '処理時間を短い順に並べたとき、全体の 95% の位置にある値です。平均値と併せて見ると、時間のかかる処理の傾向を把握できます。'),
        @('パーセンタイル', $(if ($X.A.Options.Percentile -eq [Cwl.PercentileMethod]::Inclusive) { '測定値を小さい順に並べ、順位 p × (n − 1) の位置を線形補間で求めた値です (Excel の PERCENTILE.INC と同じ)。' } else { '測定値を小さい順に並べ、ceil(p × n) 番目の値です (最近順位法)。' })),
        @('標準偏差', '標本標準偏差 (n − 1 で割る)。2 件未満の場合は算出できません。'),
        @('最も下層の Caused by', 'スタックトレースの Caused by の連鎖で最後に現れた例外。原因調査の手掛かりになりますが、根本原因とは限りません。'),
        @('異常候補', '設定した閾値や統計的な基準に該当した時間帯・偏りです。前後のログやサービスの稼働状況と照らし合わせて、影響の有無を確認してください。'),
        @('途絶候補', 'ログが一定時間観測されなかった期間。収集対象の範囲、出力頻度、転送遅延の影響も考えられます。')) 34
    $row++
    $row = Add-CwlSheetSection $X $ws $row '表示のための加工'
    $row = Add-CwlSheetFacts $X $ws $row @(
        @('数式の無効化', '「=」「+」「-」「@」「''」で始まるログや識別子は、数式として実行されないよう文字列として書き込んでいます。表示される内容は原文と同じです。'),
        @('改行・タブ・制御文字', '改行は LF に統一し、タブは空白 4 文字、その他の制御文字は対応する記号 (ESC は ␛ など) で表しています。'),
        @('長いログ', "1 セルに収まらないログは途中までを表示し、全文を「$($script:LongSheet)」に分割して掲載しています。"),
        @('数値の識別子', 'Request ID・Trace ID・Event ID などは、桁落ちや先頭のゼロの欠落を防ぐため文字列として保持しています。'),
        @('原本', '入力した CSV ファイルは変更していません。原本は「14_ファイル情報」の SHA-256 で識別できます。')) 34
    $row++
    $row = Add-CwlSheetSection $X $ws $row '注意事項'
    $row = Add-CwlSheetFacts $X $ws $row @(
        @('原因の特定について', '本資料はログの集計結果です。同じ時刻に発生したこと、同じ識別子を持つこと、特定の文字列を含むことは、因果関係を示しません。メトリクス・構成情報・変更履歴と合わせて判断してください。'),
        @('ログで確認できないこと', 'ECS タスクの状態、ALB ターゲットの状態、フェイルオーバーの有無などは、それぞれのサービスのイベントやメトリクスで確認してください。')) 34
    Complete-CwlReportSheet $X $ws ($row - 1)
    return $ws
}

function Add-CwlLongTextSheet {
    param($X)
    $c = $X.Ctx
    $ws = Add-CwlReportSheet $X '' '長文ログ' @(7, 8, 8, 14, 30, 13, 16, 12, 130) '1 セルに収まらないログの全文です。同じ No. の「分割」を順につなげると全文になります。元のファイルは変更していません。' $script:LongSheet
    $rows = New-Object 'System.Collections.Generic.List[object]'
    foreach ($t in $X.Rows.LongTexts.ToArray()) { foreach ($p in $X.Rows.LongTextParts($t)) { $rows.Add(@($p[0], $p[1], $p[2], $t.Origin, $X.Rows.Cell($t.FileName), [double]$t.RecordNo, $X.Rows.Cell($t.Column), [double]$t.Chars, $p[3])) } }
    $t = Add-CwlTable $c $ws 5 2 @((New-CwlColumn 'No.' 'int'), (New-CwlColumn '分割' 'int'), (New-CwlColumn '分割数' 'int'), (New-CwlColumn '出所' 'center'), (New-CwlColumn 'ファイル名'), (New-CwlColumn 'レコード番号' 'id'), (New-CwlColumn '列'), (New-CwlColumn '全体の文字数' 'int'), (New-CwlColumn '内容' 'wrap')) (New-CwlMatrix $rows 9) -ChunkSize 20 -RowHeight 80
    Complete-CwlReportSheet $X $ws $t.LastRow -FreezeRow 5 -TitleFrom 1 -TitleTo 5
    Add-CwlToc $X $script:LongSheet '1 セルに収まらないログの全文'
}

function Add-CwlAggregateSheets {
    param($X)
    $c = $X.Ctx; $no = 0
    $files = @($X.Load.Store.Files | Where-Object { $_.IsAggregated -and $null -ne $_.Aggregate })
    foreach ($f in ($files | Select-Object -First 20)) {
        $no++
        $ag = $f.Aggregate.ForOutput($X.Masker, $X.Session.Progress); $n = $ag.Columns.Length; $shown = [Math]::Min($n, 40)
        $name = '18_集計結果_{0}' -f $no
        $w = @(26, 18, 18, 18, 18, 18, 62) + @(for ($i = 7; $i -lt $shown; $i++) { 18 })   # 7 列目は「補足」の文章が入る
        $ws = Add-CwlReportSheet $X '' "集計結果 CSV: $($X.Rows.Mask($f.Name))" $w '各行は時間帯やグループごとの集計結果です。元の測定値がないため、全体の平均やパーセンタイルは算出しません。' $name -Subtitle "CSV の内容 ($(Format-CwlCount $ag.Rows.Count) 行)"
        $row = Add-CwlSheetSection $X $ws 5 '列ごとの集計方法と結果' '全体の値は、すべての行で数値を確認でき、再集計できる列だけに表示します。最小・最大の欄は読み取れた数値の範囲です。'
        $rows = New-Object 'System.Collections.Generic.List[object]'
        foreach ($s in $ag.Summary) { $rows.Add(@($X.Rows.Cell($s.Name), $s.KindLabel, $(if ($null -ne $s.Total) { [double]$s.Total } else { $null }), $s.TotalLabel, $(if ($null -ne $s.Min) { [double]$s.Min } else { $null }), $(if ($null -ne $s.Max) { [double]$s.Max } else { $null }), $s.Note)) }
        if ($rows.Count) { $t = Add-CwlTable $c $ws $row 2 @((New-CwlColumn '列名'), (New-CwlColumn '意味'), (New-CwlColumn '全体の値' 'num3'), (New-CwlColumn '全体の値の種類' 'center'), (New-CwlColumn '区間の最小' 'num3'), (New-CwlColumn '区間の最大' 'num3'), (New-CwlColumn '補足')) (New-CwlMatrix $rows 7) -NoFilter; $row = $t.Next }
        else { $row = Add-CwlSheetNotice $X $ws $row '数値の列がありません。' }
        $num = @($ag.Summary | Where-Object { $_.Numeric -gt 0 } | Select-Object -First 4)
        $idx = @()
        if ($ag.TimeColumn -ge 0 -and $num.Count) { $idx = $ag.TimeOrder() }
        if ($idx.Length -ge 2) {
            $step = [Math]::Max([int]1, [int][Math]::Ceiling($idx.Count / 300))
            $min = $ag.Ticks[$idx[0]]; $max = $ag.Ticks[$idx[$idx.Count - 1]]
            $fmt = [Cwl.AnalysisTables]::LabelFormat($max - $min, [Math]::Max([long]1, $ag.BinTicks))
            $take = @(for ($i = 0; $i -lt $idx.Count; $i += $step) { $idx[$i] })
            $d = New-Object 'object[,]' $take.Count, ($num.Count + 1)
            for ($i = 0; $i -lt $take.Count; $i++) { $d[$i, 0] = $X.Clock.Format($ag.Ticks[$take[$i]], $fmt); for ($k = 0; $k -lt $num.Count; $k++) { $v = 0.0; if ([Cwl.AggregateTable]::TryNumber($ag.Rows[$take[$i]][$num[$k].Column], [ref]$v)) { $d[$i, ($k + 1)] = $v } } }
            $src = Add-CwlChartData $c "集計結果 $no" (@('時刻') + @($num | ForEach-Object { $X.Rows.Mask($_.Name) })) $d
            $band = Add-CwlChartBand $ws $row 220
            $ser = @(); for ($k = 0; $k -lt $num.Count; $k++) { $ser += @{ Column = $k + 1; Style = $k } }
            [void](Add-CwlChart $c $ws $src -Title '集計値の推移 (CSV の値をそのまま表示)' -Subtitle ($X.Clock.Format($min, 'yyyy/MM/dd HH:mm:ss') + ' ～ ' + $X.Clock.Format($max, 'yyyy/MM/dd HH:mm:ss') + $(if ($step -gt 1) { " / $step 行ごとに間引いて表示" } else { '' })) -Type line -Series $ser -Left (Get-CwlColumnLeft $ws 2) -Top $band.Top -Width ([Math]::Min([double]980, (Get-CwlColumnLeft $ws ($X.Last + 1)) - (Get-CwlColumnLeft $ws 2))) -Height 220 -CategoryTitle '時刻' -ValueTitle '値' -ValueFormat $(if (@($num | Where-Object { $_.Max -ge 10 }).Count) { '#,##0' } else { '0.0##' }))
            $row = $band.Next
        }
        elseif ($ag.TimeColumn -ge 0 -and $num.Count) {
            $row = Add-CwlSheetNotice $X $ws $row '日時を読み取れた行が 2 行未満のため、推移グラフを作成できません。各行の値は下表で確認できます。'
        }
        $row = Add-CwlSheetSection $X $ws $row 'CSV の内容' $(if ($n -gt $shown) { "列が多いため、先頭の $shown 列を掲載しています (全 $n 列)。" } else { '' })
        $cols = @(); for ($i = 0; $i -lt $shown; $i++) { $cols += New-CwlColumn $X.Rows.Mask($ag.Columns[$i].Name) $(if ($i -eq $ag.TimeColumn) { 'datesec' } elseif ($ag.Columns[$i].AggKind -eq 'key') { 'text' } else { 'num3' }) }
        $provider = { param($at, $cnt) , $X.Rows.AggregateRows($ag, $at, $cnt, $shown) }.GetNewClosure()
        $rowsOut = [Math]::Min($ag.Rows.Count, 200000)
        $t = Add-CwlTable $c $ws $row 2 $cols -RowProvider $provider -RowCount $rowsOut -ChunkSize 2000
        if ($ag.Rows.Count -gt $rowsOut) { $X.Notices.Add("$($X.Rows.Mask($f.Name)): 集計結果の行数が多いため、先頭の $(Format-CwlCount $rowsOut) 行だけを掲載しました。") }
        Complete-CwlReportSheet $X $ws $t.LastRow -TitleFrom $row -TitleTo $row
        Add-CwlToc $X $name "集計済み CSV の内容 ($($X.Rows.Mask($f.Name)))"
    }
    if ($files.Count -gt 20) { $X.Notices.Add("集計結果の CSV が多いため、先頭の 20 ファイルだけをシートに掲載しました (全 $($files.Count) ファイル)。") }
}

# ======================================================================== 全体

function Add-CwlToc { param($X, [string]$Name, [string]$Note) $X.Toc.Add([pscustomobject]@{ Name = $Name; Note = $Note }) }

function Get-CwlOutputPath {
    <# 出力ファイルのパスを決める。上書きが許可されていなければ、既存ファイルと重ならない名前にする。 #>
    param([Parameter(Mandatory)]$Session, [Parameter(Mandatory)][string]$Directory)
    $name = [string]$Session.Config.excel.fileName
    if ([string]::IsNullOrWhiteSpace($name)) { $name = 'CloudWatchLogs分析_{0}.xlsx' -f $Session.StartedAt.ToString('yyyyMMdd_HHmmss') }
    elseif ($Session.Config.masking.enabled) {
        # CSV と実行記録にも使う名前なので、拡張子を除いたうえで本文と同じ規則を適用する。
        $stem = $name -replace '\.xlsx$', ''
        $masked = (Get-CwlSessionMasker $Session).Mask($stem)
        if ($masked -cne $stem) { $name = $masked.Replace('[', '(').Replace(']', ')') + '.xlsx' }
    }
    if (-not $name.EndsWith('.xlsx', [StringComparison]::OrdinalIgnoreCase)) { $name += '.xlsx' }
    foreach ($ch in [IO.Path]::GetInvalidFileNameChars()) { $name = $name.Replace([string]$ch, '_') }
    [void](New-Item -ItemType Directory -Path $Directory -Force -ErrorAction Stop)
    $dir = (Resolve-Path -LiteralPath $Directory).ProviderPath
    $path = Join-Path $dir $name
    if ((Test-Path -LiteralPath $path) -and -not $Session.Config.excel.overwrite) {
        $base = [IO.Path]::GetFileNameWithoutExtension($name)
        for ($i = 2; $i -lt 10000; $i++) { $path = Join-Path $dir ('{0} ({1}).xlsx' -f $base, $i); if (-not (Test-Path -LiteralPath $path)) { break } }
        if (Test-Path -LiteralPath $path) { throw (New-Object Cwl.CwlException 'EXCEL_PATH', "出力先に同名のファイルが多すぎるため、新しいファイル名を決められません: $dir") }
    }
    if ($path.Length -gt 200 -or $dir.Length -gt 190) { throw (New-Object Cwl.CwlException 'EXCEL_PATH', "出力先のパスが長すぎます ($($path.Length) 文字)。Excel で保存できる長さを超えるため、短いフォルダーを指定してください。") }
    return $path
}

function Edit-CwlPackagePart {
    <# XLSX (ZIP) の中の 1 つの部品を、文字列として書き換える。 #>
    param([IO.Compression.ZipArchive]$Archive, [string]$Name, [scriptblock]$Edit)
    $entry = $Archive.GetEntry($Name)
    if ($null -eq $entry) { return }
    $utf8 = New-Object Text.UTF8Encoding $false
    $reader = New-Object IO.StreamReader ($entry.Open()), $utf8
    try { $old = $reader.ReadToEnd() } finally { $reader.Dispose() }
    $new = & $Edit $old
    if ($new -ceq $old) { return }
    $entry.Delete()
    $writer = New-Object IO.StreamWriter ($Archive.CreateEntry($Name).Open()), $utf8
    try { $writer.Write($new) } finally { $writer.Dispose() }
}

function Clear-CwlPackageMetadata {
    <#
      Excel が保存時に自動で書き込む、保存先のフォルダー (Windows の利用者名を含むことが多い) と、Office の利用者名を取り除く。
      Excel の機能では消せない情報があるため、保存したファイルを直接編集する。
    #>
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Author)
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::Open($Path, 'Update')
    try {
        Edit-CwlPackagePart $zip 'xl/workbook.xml' { param($t) [regex]::Replace($t, '<mc:AlternateContent\b(?:(?!</mc:AlternateContent>).)*?absPath(?:(?!</mc:AlternateContent>).)*</mc:AlternateContent>', '', 'Singleline') }
        $name = [Security.SecurityElement]::Escape($Author)
        Edit-CwlPackagePart $zip 'docProps/core.xml' { param($t) [regex]::Replace($t, '(<cp:lastModifiedBy>)[^<]*(</cp:lastModifiedBy>)', { param($m) $m.Groups[1].Value + $name + $m.Groups[2].Value }) }.GetNewClosure()
    }
    finally { $zip.Dispose() }
}

function Save-CwlWorkbook {
    <# 一時的な名前で保存してから正式な名前に変更する。途中で失敗しても、不完全なファイルが正式な名前で残らない。 #>
    param($X, [string]$Path)
    $c = $X.Ctx
    $wb = $c.Workbook
    Remove-CwlTemplate $c
    $c.App.Calculation = -4105
    $wb.Title = $X.Rows.Mask($X.Title)
    $wb.Subject = 'CloudWatch Logs 分析資料'
    $author = [string]$X.Session.Config.report.author
    $author = if ($author) { $X.Rows.Mask($author) } else { Get-CwlToolName }
    $wb.Author = $author
    # 提出用の資料に、Excel の利用者名などの個人情報を残さない。
    if ($null -ne $X.Masker) { $wb.RemovePersonalInformation = $true }
    $tmp = Join-Path (Split-Path -Parent $Path) ('~cwl_{0}.xlsx' -f [Guid]::NewGuid().ToString('N').Substring(0, 12))
    try {
        $wb.SaveAs($tmp, 51)
        $wb.Close($false)
        $c.Workbook = $null
    }
    catch {
        if (Test-Path -LiteralPath $tmp) { try { [IO.File]::Delete($tmp) } catch { Write-Verbose $_.Exception.Message } }
        throw (New-Object Cwl.CwlException 'EXCEL_SAVE', "Excel ファイルを保存できませんでした。出力先への書き込み権限と空き容量を確認してください: $Path / 詳細: $($_.Exception.Message)")
    }
    try { Clear-CwlPackageMetadata $tmp $author }
    catch {
        # 提出用の資料では、利用者名などが残ったまま出力しない。
        if ($null -ne $X.Masker) { [IO.File]::Delete($tmp); throw (New-Object Cwl.CwlException 'EXCEL_SAVE', "資料から利用者名と保存先の情報を取り除けなかったため、出力を中止しました: $($_.Exception.Message)") }
        $X.Notices.Add("資料に含まれる Office の利用者名と保存先のフォルダーを取り除けませんでした: $($_.Exception.Message)")
    }
    return Move-CwlWorkbookFile $X $tmp $Path
}

function Move-CwlWorkbookFile {
    <# 保存中に同名ファイルが作られた場合と、続きのブックにも上書き設定を適用する。 #>
    param($X, [string]$Temporary, [string]$Path)
    try {
        if ($X.Session.Config.excel.overwrite -and [IO.File]::Exists($Path)) {
            # 先に削除すると、移動に失敗したときに旧版まで失われる。
            [IO.File]::Replace($Temporary, $Path, [System.Management.Automation.Language.NullString]::Value)
        }
        else { [IO.File]::Move($Temporary, $Path) }
        return $Path
    }
    catch [IO.IOException], [UnauthorizedAccessException] {
        if (-not [IO.File]::Exists($Path)) { throw }
        $alt = Join-Path (Split-Path -Parent $Path) ('{0}_{1}.xlsx' -f [IO.Path]::GetFileNameWithoutExtension($Path), (Get-Date -Format 'HHmmssfff'))
        [IO.File]::Move($Temporary, $alt)
        $reason = if ($X.Session.Config.excel.overwrite) { '使用中または権限不足のため上書きできません' } else { 'すでに存在します' }
        $X.Notices.Add("「$(Split-Path -Leaf $Path)」は$reason。「$(Split-Path -Leaf $alt)」という名前で保存しました。")
        return $alt
    }
    finally {
        if ([IO.File]::Exists($Temporary)) { [IO.File]::Delete($Temporary) }
    }
}

function Export-CwlExcel {
    <#
      分析結果を Excel に出力し、作成したファイルの一覧と注意事項を返す。STA スレッドで呼び出すこと。
    #>
    param([Parameter(Mandatory)]$Session, [Parameter(Mandatory)][string]$OutputDirectory)
    $started = [Diagnostics.Stopwatch]::StartNew()
    $a = $Session.Analysis; $cfg = $Session.Config
    $path = Get-CwlOutputPath $Session $OutputDirectory
    $clock = New-Object Cwl.DisplayClock $Session.DisplayZone
    $masker = Get-CwlSessionMasker $Session
    $zone = [Cwl.DisplayClock]::Label($Session.DisplayZone)
    $periodOnly = if ($a.HasTime) { "$($clock.Format($a.RangeStart, 'yyyy/MM/dd HH:mm:ss')) ～ $($clock.Format($a.RangeEnd, 'yyyy/MM/dd HH:mm:ss')) $zone" } else { '日時を持つログなし' }
    $x = [pscustomobject]@{
        Session = $Session; Load = $Session.Load; Filter = $Session.Filter; A = $a; Clock = $clock; Masker = $masker; Ctx = $null
        Rows = (New-Object Cwl.RowSource $Session.Load, $Session.Filter, $clock, $masker, ([int]$cfg.excel.cellLimit), $script:LongSheet)
        Title = [string]$cfg.report.title; PeriodOnly = $periodOnly; Period = "分析対象期間: $periodOnly"; ChartNote = ''; TargetNote = ''; TargetLabel = ''; FileName = (Split-Path -Leaf $path); HeaderText = ''; FooterText = "$(Get-CwlToolName) $(Get-CwlVersion)"
        Findings = (Get-CwlFindings $Session -Masker $masker); SeriesSource = $null; TocRow = 0; Last = 0; Width = 0.0; Timings = ([ordered]@{})
        Toc = (New-Object 'System.Collections.Generic.List[object]'); Omitted = (New-Object 'System.Collections.Generic.List[object]'); Notices = (New-Object 'System.Collections.Generic.List[string]')
        Continue = (New-Object 'System.Collections.Generic.List[object]'); CsvQueue = (New-Object 'System.Collections.Generic.List[object]')
    }
    $x.HeaderText = $x.Rows.Mask($x.Title)
    if ($null -ne $a.ChartSeries) { $x.ChartNote = "$periodOnly / $($a.ChartSeries.IntervalLabel)ごと" }
    $x.TargetLabel = if ($a.Options.Target -eq 'displayed') { "表示対象の $(Format-CwlCount $a.Total) 件 (検索一致件数から除外件数を引いた数)" }
    else { "日時範囲内の $(Format-CwlCount $Session.Filter.InRange) 件から除外条件に該当した $(Format-CwlCount $Session.Filter.ExcludeHits) 件を除いた $(Format-CwlCount $a.Total) 件 (検索条件にかかわらず集計)" }
    $x.TargetNote = "集計対象は $($x.TargetLabel) です。"
    $outputs = New-Object 'System.Collections.Generic.List[string]'; $excelPid = 0
    $progress = $Session.Progress
    $progress.Begin('Excel の起動', 0)
    try {
        $x.Ctx = Start-CwlExcel (Get-CwlExcelDesign) -HeaderText $x.HeaderText -FooterText $x.FooterText
        $c = $x.Ctx; $excelPid = $c.ProcessId; $x.Timings['起動'] = [Math]::Round($started.Elapsed.TotalSeconds, 2)
        $sheets = $cfg.excel.sheets
        $hidden = New-Object 'System.Collections.Generic.List[string]'
        $all = $Session.Load.Order
        $sameAsAll = $Session.Filter.Displayed -eq $all.Length
        $displayed = $all
        if (-not $sameAsAll -and $sheets['matched'] -ne 'omit') { $displayed = [Cwl.FilterEngine]::View($Session.Load, 'displayed') }
        $excluded = @()
        if ($Session.Filter.Excluded -gt 0 -and $sheets['excluded'] -ne 'omit') { $excluded = [Cwl.FilterEngine]::View($Session.Load, 'excluded') }
        $lim = [int]$cfg.excel.maxRowsPerWorkbook
        $rowsTotal = [Math]::Min($excluded.Length, $lim) + $(if ($sheets['matched'] -ne 'omit' -and -not ($sameAsAll -and $sheets['all'] -ne 'omit')) { [Math]::Min($displayed.Length, $lim) } else { 0 }) + $(if ($sheets['all'] -ne 'omit') { [Math]::Min($all.Length, $lim) } else { 0 })
        $progress.Begin('Excel 資料の作成', [Math]::Max([int]1, $rowsTotal))

        # グラフの元データのシートを先に作り、最後に末尾へ移動して非表示にする。
        $chartWs = Add-CwlSheet $c -Name $script:ChartSheetName -Title 'グラフデータ' -Subtitle 'グラフが参照している値です。本文の表を並べ替えてもグラフが変わらないよう、分けて保存しています。' -Widths @(24, 12, 12, 12, 12, 12)
        $c.ChartSheet = $chartWs
        $cover = $null
        foreach ($key in $script:SheetNames.Keys) {
            $progress.ThrowIfCancelled()
            $progress.Detail = $script:SheetNames[$key]
            $mode = [string]$sheets[$key]
            $name = $script:SheetNames[$key]
            if ($mode -eq 'omit') { $x.Omitted.Add([pscustomobject]@{ Name = $name; Reason = '設定により出力対象外' }); continue }
            $listed = $false
            $clockSheet = [Diagnostics.Stopwatch]::StartNew()
            switch ($key) {
                'cover' { $cover = Add-CwlCoverSheet $x; $listed = $true }
                'summary' { [void](Add-CwlSummarySheet $x) }
                'conditions' { [void](Add-CwlConditionSheet $x) }
                'matched' {
                    if ($all.Length -eq 0) { $x.Omitted.Add([pscustomobject]@{ Name = $name; Reason = '対象のログレコードがありません' }); $listed = $true }
                    elseif ($sameAsAll -and $sheets['all'] -ne 'omit') { $x.Omitted.Add([pscustomobject]@{ Name = $name; Reason = "検索・除外・日時の条件で絞り込まれていないため「$($script:SheetNames.all)」と同一内容" }); $listed = $true }
                    elseif ($displayed.Length -eq 0) { $ws = Add-CwlReportSheet $x 'matched' '検索結果' @(40, 40, 40); [void](Add-CwlSheetNotice $x $ws 5 (Get-CwlEmptyResultText $Session.Filter)); Complete-CwlReportSheet $x $ws 6 }
                    else { [void](Add-CwlLogCategory $x 'matched' '検索結果' $displayed '時刻順。検索に一致し、除外されなかったログです。'); $listed = $true }
                }
                'all' {
                    if ($all.Length -eq 0) { $x.Omitted.Add([pscustomobject]@{ Name = $name; Reason = '対象のログレコードがありません' }) }
                    else { [void](Add-CwlLogCategory $x 'all' '全ログ' $all '時刻順。「区分」は検索・除外・日時の条件を適用した結果です。') }
                    $listed = $true
                }
                'excluded' {
                    if ($excluded.Length -eq 0) { $x.Omitted.Add([pscustomobject]@{ Name = $name; Reason = '除外されたログがありません' }) }
                    else { [void](Add-CwlLogCategory $x 'excluded' '除外ログ' $excluded '時刻順。検索に一致したログのうち、除外条件に該当したものです。') }
                    $listed = $true
                }
                'timeseries' { [void](Add-CwlSeriesSheet $x) }
                'levels' { [void](Add-CwlLevelSheet $x) }
                'errors' { [void](Add-CwlErrorSheet $x) }
                'streams' { [void](Add-CwlStreamSheet $x) }
                'tasks' { [void](Add-CwlTaskSheet $x) }
                'performance' { [void](Add-CwlPerformanceSheet $x) }
                'correlation' { [void](Add-CwlCorrelationSheet $x) }
                'anomaly' { [void](Add-CwlAnomalySheet $x) }
                'files' { [void](Add-CwlFileSheet $x) }
                'issues' { [void](Add-CwlIssueSheet $x) }
                'guide' { [void](Add-CwlGuideSheet $x) }
            }
            $x.Timings[$name] = [Math]::Round($clockSheet.Elapsed.TotalSeconds, 2)
            if (-not $listed) { Add-CwlToc $x $name $script:SheetNotes[$key] }
            if ($mode -eq 'hide') { foreach ($n in $c.Sheets) { if ($n -eq $name -or $n -like "$($name)_*") { $hidden.Add($n) } } }
        }
        if ($x.Rows.LongTexts.Count -gt 0) { $progress.Detail = $script:LongSheet; Add-CwlLongTextSheet $x }
        if ($Session.Load.HasAggregates) { $progress.Detail = '集計結果 CSV'; Add-CwlAggregateSheets $x }

        $progress.Detail = '仕上げと保存'; $clockSheet = [Diagnostics.Stopwatch]::StartNew()
        if ($null -ne $cover) { Complete-CwlCoverSheet $x $cover }
        Complete-CwlSheet $c $chartWs -FreezeRow 6 -LastRow 8 -LastColumn 7
        [void]$chartWs.Move([Type]::Missing, $c.Workbook.Worksheets.Item($c.Workbook.Worksheets.Count))
        $visible = @($c.Sheets | Where-Object { $_ -ne $script:ChartSheetName -and $hidden -notcontains $_ })
        if ($visible.Count -eq 0) { $x.Notices.Add('すべてのシートを非表示にすることはできないため、非表示の設定を適用しませんでした。') } else { foreach ($n in $hidden) { $c.Workbook.Worksheets.Item($n).Visible = 0 } }
        if ($c.Sheets.Count -gt 1) { $c.Workbook.Worksheets.Item($script:ChartSheetName).Visible = 0 }
        if ($visible.Count) { $c.Workbook.Worksheets.Item($visible[0]).Activate() }
        $x.Timings['仕上げ'] = [Math]::Round($clockSheet.Elapsed.TotalSeconds, 2); $clockSheet.Restart()
        $outputs.Add((Save-CwlWorkbook $x $path))
        $x.Timings['保存'] = [Math]::Round($clockSheet.Elapsed.TotalSeconds, 2)

        # 1 冊に収まらない一覧は、続きのブックへ出力する。
        $part = 1
        $longCount = $x.Rows.LongTexts.Count
        foreach ($q in $x.Continue) {
            $at = [int]$q.From
            while ($at -lt $q.Seqs.Length) {
                $progress.ThrowIfCancelled()
                $part++
                $n = [Math]::Min($lim, $q.Seqs.Length - $at)
                $progress.Begin("続きのファイルを作成 ($part)", $n)
                $c.Workbook = $c.App.Workbooks.Add(-4167); $c.App.Calculation = -4135; $c.Sheets.Clear(); $c.TableNo = 0
                Initialize-CwlWorkbook $c
                $x.Rows.BeginWorkbook()
                [void](Add-CwlLogSheets $x $q.Key $q.Title $q.Seqs $at $n '続きのファイルです。')
                if ($x.Rows.LongTexts.Count) { Add-CwlLongTextSheet $x; $longCount += $x.Rows.LongTexts.Count }
                if ($c.Sheets.Count -gt 0) { $c.Workbook.Worksheets.Item($c.Sheets[0]).Activate() }
                $p2 = Join-Path (Split-Path -Parent $path) ('{0}_続き{1:00}_{2}.xlsx' -f [IO.Path]::GetFileNameWithoutExtension($path), $part, $script:SheetNames[$q.Key])
                $outputs.Add((Save-CwlWorkbook $x $p2))
                $at += $n
            }
        }
        foreach ($q in $x.CsvQueue) { $outputs.Add((Export-CwlCsv $Session $x.Rows $q.Key $q.Seqs $path)) }
        foreach ($w in $c.Warnings) { $x.Notices.Add($w) }
    }
    finally {
        $x.Rows.Dispose()
        $ctx = $x.Ctx
        $x.Ctx = $null
        # COM オブジェクトを参照する変数が残っていると Excel が終了しないため、すべて手放してから終了する。
        if ($null -ne $ctx) { $chartWs = $null; $cover = $null; $ws = $null; $c = $null; Stop-CwlExcel $ctx; foreach ($w in $ctx.Warnings) { if (-not $x.Notices.Contains($w)) { $x.Notices.Add($w) } } }
    }
    return [pscustomobject]@{ Files = $outputs.ToArray(); CsvKeys = @($x.CsvQueue | ForEach-Object { $_.Key }); Notices = $x.Notices.ToArray(); Seconds = $started.Elapsed.TotalSeconds; MaskRules = $(if ($null -ne $masker) { @($masker.Rules | ForEach-Object { "$($_.Name): $($_.Hits) 箇所" }) } else { @() }); ExcelProcessId = $excelPid; GuardedCells = $x.Rows.GuardedCells; LongTexts = $longCount; Timings = $x.Timings }
}

function Export-CwlCsv {
    <# ログ一覧を CSV に出力する。GUI / CLI からも単独で呼び出せる。 #>
    param([Parameter(Mandatory)]$Session, $Rows, [Parameter(Mandatory)][string]$Key, [Parameter(Mandatory)][AllowEmptyCollection()][int[]]$Seqs, [Parameter(Mandatory)][string]$BasePath)
    $own = $null
    if ($null -eq $Rows) {
        $clock = New-Object Cwl.DisplayClock $Session.DisplayZone
        $own = New-Object Cwl.RowSource $Session.Load, $Session.Filter, $clock, (Get-CwlSessionMasker $Session), 32000, $script:LongSheet
        $Rows = $own
    }
    try {
        $x = [pscustomobject]@{ Load = $Session.Load; A = $Session.Analysis; Session = $Session; Notices = (New-Object 'System.Collections.Generic.List[string]') }
        $cols = Get-CwlLogColumns $x $Key -ForCsv
        $dir = Split-Path -Parent $BasePath; $base = [IO.Path]::GetFileNameWithoutExtension($BasePath)
        $out = Join-Path $dir "$($base)_$($script:SheetNames[$Key]).csv"
        for ($i = 2; (Test-Path -LiteralPath $out) -and $i -lt 10000; $i++) { $out = Join-Path $dir "$($base)_$($script:SheetNames[$Key]) ($i).csv" }
        $Session.Progress.Begin('CSV の出力', $Seqs.Length)
        [void]$Rows.WriteCsv($out, $Seqs, [string[]]@($cols | ForEach-Object { $_.Id }), [string[]]@($cols | ForEach-Object { $_.Name }), $Session.Progress)
        return $out
    }
    finally { if ($null -ne $own) { $own.Dispose() } }
}

#endregion

#region Cli
# CLI モード。無人実行を前提とし、ダイアログや入力待ちを一切行わない。

# 終了コード。README の表と必ず一致させる。
$script:ExitCodes = [ordered]@{
    Success      = 0   # 正常終了
    Unexpected   = 1   # 想定外のエラー (実行ポリシーなどで起動できない場合も PowerShell が 1 を返す)
    InputError   = 2   # 入力ファイル・引数・条件式・設定の誤り
    Partial      = 3   # 部分成功 (読めないファイル、解析できないレコード、制限時間を超えた正規表現の照合がある)
    ExcelFailed  = 4   # 分析は完了したが Excel を出力できない
    Cancelled    = 5   # キャンセル
    Environment  = 6   # 実行環境が要件を満たさない
}

$script:InputCodes = @('INPUT', 'CONFIG', 'MAPPING', 'DELIMITER', 'ENCODING', 'TIME', 'TIMEZONE', 'SEARCH', 'REGEX', 'REGEX_TIMEOUT', 'FILTER')

function Get-CwlExitCodes { return $script:ExitCodes }

function Get-CwlErrorInfo {
    <# 例外から、利用者向けの説明と分類コードを取り出す。 #>
    param([Parameter(Mandatory)]$ErrorRecord)
    $ex = $ErrorRecord.Exception
    while ($null -ne $ex.InnerException -and $ex -isnot [Cwl.CwlException] -and $ex -isnot [OperationCanceledException]) { $ex = $ex.InnerException }
    $code = if ($ex -is [Cwl.CwlException]) { $ex.Code } elseif ($ex -is [OperationCanceledException]) { 'CANCELLED' } elseif ($ex -is [OutOfMemoryException]) { 'MEMORY' } else { 'UNEXPECTED' }
    $message = if ($code -eq 'MEMORY') { 'メモリが不足しました。対象のファイルや期間を分けて実行してください。' } else { $ex.Message }
    return [pscustomobject]@{ Code = $code; Message = $message; Detail = "$($ErrorRecord.Exception.GetType().FullName): $($ErrorRecord.InvocationInfo.PositionMessage)" }
}

function ConvertTo-CwlExitCode {
    param([Parameter(Mandatory)][string]$Code)
    if ($Code -eq 'CANCELLED') { return $script:ExitCodes.Cancelled }
    if ($Code -like 'EXCEL_*') { return $script:ExitCodes.ExcelFailed }
    if ($script:InputCodes -contains $Code) { return $script:ExitCodes.InputError }
    return $script:ExitCodes.Unexpected
}

function Invoke-CwlCli {
    <#
      CLI モードの本体。設定 (既定値 + 設定ファイル + 引数) に従って分析と出力を行い、終了コードを返す。
      標準出力には要約だけを、詳細は実行ログに書く。
    #>
    param([Parameter(Mandatory)]$Config, [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$InputPath, [Parameter(Mandatory)][string]$OutputPath, [Parameter(Mandatory)][string]$LogDirectory,
        [string[]]$ConfigWarnings = @(), [switch]$Quiet)
    $say = { param($t) if (-not $Quiet) { [Console]::Out.WriteLine($t) } }
    $log = $null; $session = $null
    try {
        $log = New-CwlRunLog -Directory $LogDirectory -KeepDays ([int]$Config.logging.keepDays)
        $log.Masker = New-CwlMasker $Config
        Write-CwlRunLog $log "$(Get-CwlToolName) $(Get-CwlVersion) を CLI モードで開始 (PowerShell $($PSVersionTable.PSVersion))"
        foreach ($w in $ConfigWarnings) { & $say "注意: $(if ($null -ne $log.Masker) { $log.Masker.Mask($w) } else { $w })"; Write-CwlRunLog $log $w 'WARN' }

        $session = New-CwlSession $Config
        $files = Resolve-CwlInputFiles -Path $InputPath -Pattern ([string[]]@($Config.input.patterns)) -Recurse:([bool]$Config.input.recurse)
        if ($files.Count -eq 0) { throw (New-Object Cwl.CwlException 'INPUT', "対象の CSV ファイルがありません。検索した場所: $($InputPath -join ', ') (対象: $(@($Config.input.patterns) -join ', '))") }
        Test-CwlConditions $session   # 条件の誤りは、時間のかかる読み込みの前に知らせる
        & $say "読み込み中: $($files.Count) ファイル"
        Invoke-CwlLoad $session $files
        & $say "検索・分析中: $(Format-CwlCount $session.Load.ValidRecords) 件"
        Invoke-CwlFilter $session
        Invoke-CwlAnalyze $session
        Write-CwlSessionLog $log $session

        $partial = Test-CwlPartial $session
        $code = if ($partial) { $script:ExitCodes.Partial } else { $script:ExitCodes.Success }
        $outputs = New-Object 'System.Collections.Generic.List[string]'
        [void](New-Item -ItemType Directory -Path $OutputPath -Force -ErrorAction Stop)
        $outDir = (Resolve-Path -LiteralPath $OutputPath).ProviderPath
        $base = Join-Path $outDir ('CloudWatchLogs分析_{0}' -f $session.StartedAt.ToString('yyyyMMdd_HHmmss'))
        $excelError = ''
        $csvKeys = @()
        if ([bool]$Config.excel.enabled) {
            & $say 'Excel 資料を作成中'
            try {
                $r = Export-CwlExcel $session $outDir
                $csvKeys = $r.CsvKeys
                foreach ($f in $r.Files) { $outputs.Add($f); & $say "出力: $f" }
                foreach ($n in $r.Notices) { & $say "注意: $n"; Write-CwlRunLog $log $n 'WARN' }
                foreach ($m in $r.MaskRules) { Write-CwlRunLog $log "マスキング: $m" }
                Write-CwlRunLog $log ('Excel 出力: {0:0.0} 秒、数式の無効化 {1} セル、長文ログ {2} 件' -f $r.Seconds, $r.GuardedCells, $r.LongTexts)
                $base = Join-Path $outDir ([IO.Path]::GetFileNameWithoutExtension($r.Files[0]))
            }
            catch {
                $e = Get-CwlErrorInfo $_
                if ($e.Code -eq 'CANCELLED') { throw }
                $excelError = $e.Message
                Write-CwlRunLog $log "Excel 出力に失敗: $($e.Message)" 'ERROR'
                Write-CwlRunLog $log $e.Detail 'ERROR'
                $code = $script:ExitCodes.ExcelFailed
            }
        }
        foreach ($pair in @(@('displayed', 'matched'), @('excluded', 'excluded'))) {
            # 上限を超えた一覧は、Excel 出力時に全件を CSV に保存済み。
            if (-not [bool]$Config.csv[$pair[0]] -or $csvKeys -contains $pair[1]) { continue }
            $f = Export-CwlCsv -Session $session -Rows $null -Key $pair[1] -Seqs ([Cwl.FilterEngine]::View($session.Load, $pair[0])) -BasePath "$base.xlsx"
            $outputs.Add($f); & $say "出力: $f"
        }
        $status = @($script:ExitCodes.Keys | Where-Object { $script:ExitCodes[$_] -eq $code })[0]
        $manifest = Write-CwlManifest $session $outputs.ToArray() $base $status
        & $say "出力: $manifest"

        $f = $session.Filter; $a = $session.Analysis
        & $say ''
        & $say "総レコード $(Format-CwlCount $session.Load.TotalRecords) / 解析不能 $(Format-CwlCount $session.Load.ErrorRecords) / 検索一致 $(Format-CwlCount $f.Matched) / 除外 $(Format-CwlCount $f.Excluded) / 表示対象 $(Format-CwlCount $f.Displayed)"
        & $say "集計対象 $(Format-CwlCount $a.Total) 件: ERROR 系 $(Format-CwlCount $a.Error) / WARN 系 $(Format-CwlCount $a.Warn) / エラー率 $(Format-CwlPercent $a.ErrorRate)"
        $mask = if ($null -ne $log.Masker) { $log.Masker } else { $null }
        foreach ($w in (Get-CwlSessionWarnings $session)) { & $say "注意: $(if ($mask) { $mask.Mask($w) } else { $w })" }
        if ($excelError) { [Console]::Error.WriteLine("Excel 資料を作成できませんでした: $excelError") }
        & $say "実行ログ: $($log.Path)"
        Write-CwlRunLog $log "終了: $status (終了コード $code)"
        return $code
    }
    catch {
        $e = Get-CwlErrorInfo $_
        $code = ConvertTo-CwlExitCode $e.Code
        [Console]::Error.WriteLine("エラー: $($e.Message)")
        if ($null -ne $log) {
            Write-CwlRunLog $log $e.Message 'ERROR'
            if ($e.Code -eq 'UNEXPECTED') { Write-CwlRunLog $log $e.Detail 'ERROR'; [Console]::Error.WriteLine("詳細は実行ログを確認してください: $($log.Path)") }
            Write-CwlRunLog $log "終了: エラー (終了コード $code)"
        }
        return $code
    }
    finally { Close-CwlSession $session }
}

#endregion

Export-ModuleMember -Function @(
    # CwlCore
    'Import-CwlCore', 'Test-CwlPlatform'
    # ConfigManager
    'Get-CwlToolRoot', 'Get-CwlVersion', 'Read-CwlJson', 'Write-CwlJson', 'Copy-CwlValue', 'Merge-CwlConfig', 'Get-CwlConfig', 'Assert-CwlConfig', 'Resolve-CwlTimeZone', 'ConvertTo-CwlTicks', 'ConvertTo-CwlTimeOfDay', 'Get-CwlField', 'New-CwlRuleSet', 'Get-CwlContainerRoles', 'New-CwlNormalizationRules', 'New-CwlMasker', 'Get-CwlExcelDesign'
    # AnalysisSession
    'New-CwlSession', 'Close-CwlSession', 'Resolve-CwlInputFiles', 'Get-CwlFileOverrides', 'New-CwlLoadOptions', 'Invoke-CwlLoad', 'New-CwlSearchExpression', 'New-CwlFilterSpec', 'Test-CwlConditions', 'Invoke-CwlFilter', 'New-CwlAnalysisOptions', 'Invoke-CwlAnalyze', 'Get-CwlSessionWarnings', 'Get-CwlDedupLabel', 'Get-CwlTempDirectory', 'Clear-CwlTempDirectory', 'ConvertTo-CwlMatchMode', 'Set-CwlFileSpec'
    # EvidenceManager
    'Get-CwlToolName', 'New-CwlRunLog', 'Write-CwlRunLog', 'Get-CwlFileHash', 'Get-CwlSessionMasker', 'Get-CwlConditionText', 'Get-CwlThresholdText', 'New-CwlManifest', 'Write-CwlManifest', 'Test-CwlPartial', 'Write-CwlSessionLog'
    # Findings
    'Get-CwlFindings', 'Format-CwlCount', 'Format-CwlNumber', 'Format-CwlPercent', 'Format-CwlDuration'
    # ExcelDesigner
    'ConvertTo-CwlColor', 'ConvertTo-CwlColumnName', 'Get-CwlAddress', 'Test-CwlExcelStartup', 'Start-CwlExcel', 'Stop-CwlExcel', 'Initialize-CwlWorkbook', 'Remove-CwlTemplate', 'Add-CwlSheet', 'Set-CwlRange', 'Set-CwlHeights', 'Add-CwlSection', 'Add-CwlParagraphs', 'Add-CwlFacts', 'Add-CwlNotice', 'Add-CwlTable', 'Add-CwlChartData', 'Add-CwlChart', 'Get-CwlPageBreaks', 'Complete-CwlSheet'
    # ExcelExporter
    'Export-CwlExcel', 'Export-CwlCsv', 'Get-CwlOutputPath'
    # Cli
    'Invoke-CwlCli', 'Get-CwlExitCodes', 'Get-CwlErrorInfo', 'ConvertTo-CwlExitCode'
)
