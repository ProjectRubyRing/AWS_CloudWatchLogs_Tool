# 読み込み → フィルタ → 分析の流れを、GUI と CLI の両方から同じ手順で実行するための層。
# 設定 (辞書) を分析エンジンの設定オブジェクトへ変換し、結果を 1 つの「セッション」にまとめる。
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'ConfigManager.psm1')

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
    <# 過去の異常終了で残った一時ファイルや古いキャッシュを消す。使用中のファイルは削除できないため残る。 #>
    param([Parameter(Mandatory)]$Config)
    $dir = Get-CwlTempDirectory $Config
    if (-not (Test-Path -LiteralPath $dir -PathType Container)) { return }
    foreach ($f in @(Get-ChildItem -LiteralPath $dir -Filter 'cwl_*.tmp' -File -ErrorAction SilentlyContinue)) {
        if ($f.LastWriteTime -lt (Get-Date).AddDays(-1)) { try { [IO.File]::Delete($f.FullName) } catch { Write-Verbose "一時ファイルを削除できません: $($f.Name)" } }
    }
    $cache = Join-Path $dir 'cache'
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

    $byPath = @{}
    foreach ($f in @($c.input.files)) {
        if ($f -isnot [Collections.IDictionary]) { continue }
        $fp = [string](Get-CwlField $f 'path' '')
        if ($fp) { $byPath[$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($fp).ToLowerInvariant()] = $f }
    }
    foreach ($p in $Path) {
        $s = New-Object Cwl.InputFileSpec
        $s.Path = $p
        Set-CwlFileSpec $s $c.input
        if ($c.input.labelBy -eq 'folder') { $s.Label = Split-Path -Leaf (Split-Path -Parent $p) }
        $key = $p.ToLowerInvariant()
        if ($byPath.ContainsKey($key)) { Set-CwlFileSpec $s $byPath[$key] }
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
    $f.EndInclusive = [bool]$c.time.endInclusive -or ([string]$c.time.end).Trim() -match '^(\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{8}|\d{4}年\d{1,2}月\d{1,2}日)$'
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
        [Cwl.FilterEngine]::CheckRules($spec.Excludes, (Get-CwlSessionColumns $Session), $Session.Rules)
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
    if ($load.ErrorRecords -gt 0) { $w.Add("解析できなかったレコードが $($load.ErrorRecords.ToString('#,##0')) 件あります (分析対象外。原文は解析エラー一覧「15_解析エラー」に記録)。") }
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

Export-ModuleMember -Function New-CwlSession, Close-CwlSession, Resolve-CwlInputFiles, New-CwlLoadOptions, Invoke-CwlLoad, New-CwlSearchExpression, New-CwlFilterSpec, Test-CwlConditions, Invoke-CwlFilter,
New-CwlAnalysisOptions, Invoke-CwlAnalyze, Get-CwlSessionWarnings, Get-CwlDedupLabel, Get-CwlTempDirectory, Clear-CwlTempDirectory, ConvertTo-CwlMatchMode, Set-CwlFileSpec
