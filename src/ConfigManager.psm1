# 設定の読み込み・統合・検証と、分析エンジンの設定オブジェクトへの変換。
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'CwlCore.psm1')
Import-CwlCore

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
    $config = Copy-CwlValue (Read-CwlJson (Join-Path $script:ConfigDir 'default.json'))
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
    $key = $Id.Trim()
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
    if ($End -and $Text.Trim() -match '^(\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{8}|\d{4}年\d{1,2}月\d{1,2}日)$') {
        $clock = New-Object Cwl.DisplayClock $Zone
        $date = $clock.ToLocal($ticks).Date
        if ($date -lt [DateTime]::MaxValue.Date) {
            $local = $date.AddDays(1)
            [long]$next = 0
            if ($parser.TryParse($local.ToString('yyyy-MM-dd HH:mm:ss'), [ref]$next, [ref]$kind, [ref]$reason)) { return $next - 1 }
        }
    }
    return $ticks
}

function ConvertTo-CwlTimeOfDay {
    param([Parameter(Mandatory)][string]$Text, [string]$Name = '時刻')
    $m = [regex]::Match($Text.Trim(), '^(?<h>\d{1,2}):(?<m>\d{2})(?::(?<s>\d{2})(?:[.,](?<f>\d{1,7}))?)?$')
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

Export-ModuleMember -Function Get-CwlToolRoot, Get-CwlVersion, Read-CwlJson, Write-CwlJson, Copy-CwlValue, Merge-CwlConfig, Get-CwlConfig, Assert-CwlConfig, Resolve-CwlTimeZone,
ConvertTo-CwlTicks, ConvertTo-CwlTimeOfDay, Get-CwlField, New-CwlRuleSet, Get-CwlContainerRoles, New-CwlNormalizationRules, New-CwlMasker, Get-CwlExcelDesign
