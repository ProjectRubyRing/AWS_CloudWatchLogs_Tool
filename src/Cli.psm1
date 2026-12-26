# CLI モード。無人実行を前提とし、ダイアログや入力待ちを一切行わない。
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'ConfigManager.psm1')
Import-Module (Join-Path $PSScriptRoot 'AnalysisSession.psm1')
Import-Module (Join-Path $PSScriptRoot 'EvidenceManager.psm1')
Import-Module (Join-Path $PSScriptRoot 'Findings.psm1')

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
        foreach ($w in $ConfigWarnings) { & $say "注意: $w"; Write-CwlRunLog $log $w 'WARN' }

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

        $partial = $session.Load.FailedFiles -gt 0 -or $session.Load.ErrorRecords -gt 0 -or $session.Filter.RegexTimeouts -gt 0
        $code = if ($partial) { $script:ExitCodes.Partial } else { $script:ExitCodes.Success }
        $outputs = New-Object 'System.Collections.Generic.List[string]'
        [void](New-Item -ItemType Directory -Path $OutputPath -Force -ErrorAction Stop)
        $outDir = (Resolve-Path -LiteralPath $OutputPath).ProviderPath
        $base = Join-Path $outDir ('CloudWatchLogs分析_{0}' -f $session.StartedAt.ToString('yyyyMMdd_HHmmss'))
        $excelError = ''
        if ([bool]$Config.excel.enabled) {
            & $say 'Excel 資料を作成中'
            try {
                Import-Module (Join-Path $PSScriptRoot 'ExcelExporter.psm1')
                $r = Export-CwlExcel $session $outDir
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
        if (([bool]$Config.csv.displayed -or [bool]$Config.csv.excluded) -and -not (Get-Command Export-CwlCsv -ErrorAction SilentlyContinue)) { Import-Module (Join-Path $PSScriptRoot 'ExcelExporter.psm1') }
        foreach ($pair in @(@('displayed', 'matched'), @('excluded', 'excluded'))) {
            if (-not [bool]$Config.csv[$pair[0]]) { continue }
            $f = Export-CwlCsv -Session $session -Rows $null -Key $pair[1] -Seqs ([Cwl.FilterEngine]::View($session.Load, $pair[0])) -BasePath "$base.xlsx"
            $outputs.Add($f); & $say "出力: $f"
        }
        $status = @($script:ExitCodes.Keys | Where-Object { $script:ExitCodes[$_] -eq $code })[0]
        $manifest = "$base.run.json"
        for ($i = 2; (Test-Path -LiteralPath $manifest) -and $i -lt 10000; $i++) { $manifest = "$base ($i).run.json" }
        Write-CwlJson $manifest (New-CwlManifest $session $outputs.ToArray() $status)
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

Export-ModuleMember -Function Invoke-CwlCli, Get-CwlExitCodes, Get-CwlErrorInfo, ConvertTo-CwlExitCode
