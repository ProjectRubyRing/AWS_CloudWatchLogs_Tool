# 証跡の管理: 実行ログ、実行記録 (JSON)、出力ファイルのハッシュ。
# 実行ログにはログ本文を書かない。該当箇所はファイル名とレコード番号で示す。
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'AnalysisSession.psm1')
Import-Module (Join-Path $PSScriptRoot 'ConfigManager.psm1')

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
    if ($null -ne $Session.Masker -and $Session.MaskerKey -eq $key) { return $Session.Masker }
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
    # 出力ファイルには CSV の文字コード判定・改行の集計は不要。
    return (Get-FileHash -LiteralPath $Path -Algorithm SHA256 -ErrorAction Stop).Hash.ToLowerInvariant()
}

function Get-CwlConditionText {
    <# 検索・除外・日時の条件を、資料と実行記録で共通に使う文にする。 #>
    param([Parameter(Mandatory)]$Session)
    $spec = $Session.Filter.Spec; $masker = Get-CwlSessionMasker $Session
    $clock = New-Object Cwl.DisplayClock $Session.DisplayZone
    $search = if ($null -eq $spec.Search) { '指定なし' } else { $spec.Search.Describe($masker) }
    $end = if ($spec.EndInclusive) { '以前' } else { 'より前' }
    $range = New-Object 'System.Collections.Generic.List[string]'
    if ($null -ne $spec.StartUtc) { $range.Add($clock.Format([long]$spec.StartUtc) + ' 以降') }
    if ($null -ne $spec.EndUtc) { $range.Add($clock.Format([long]$spec.EndUtc) + " $end") }
    $tod = ''
    if ($null -ne $spec.TimeOfDayStart -or $null -ne $spec.TimeOfDayEnd) {
        $a = if ($null -ne $spec.TimeOfDayStart) { ([TimeSpan][long]$spec.TimeOfDayStart).ToString('hh\:mm\:ss\.fff') } else { '00:00:00.000' }
        $b = if ($null -ne $spec.TimeOfDayEnd) { if ([long]$spec.TimeOfDayEnd -ge [TimeSpan]::TicksPerDay) { '24:00:00.000' } else { ([TimeSpan][long]$spec.TimeOfDayEnd).ToString('hh\:mm\:ss\.fff') } } else { '24:00:00.000' }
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
        warnings   = @(Get-CwlSessionWarnings $Session | ForEach-Object { & $mask $_ })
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

Export-ModuleMember -Function Get-CwlToolName, New-CwlRunLog, Write-CwlRunLog, Get-CwlFileHash, Get-CwlSessionMasker, Get-CwlConditionText, Get-CwlThresholdText, New-CwlManifest, Write-CwlManifest, Test-CwlPartial, Write-CwlSessionLog
