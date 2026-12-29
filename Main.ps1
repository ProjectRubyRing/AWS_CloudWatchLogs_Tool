<#
.SYNOPSIS
  AWS CloudWatch Logs Analysis Tool の起動スクリプト。
.DESCRIPTION
  CloudWatch Logs からダウンロードした CSV をオフラインで分析し、Excel の証跡資料を作成します。
  引数なし、または -Mode GUI で画面を起動します。-Mode CLI では画面やダイアログを表示せずに実行します。
  指定の優先順位は「引数 > 設定ファイル (-ConfigPath) > 既定値 (config/default.json)」です。
.EXAMPLE
  .\Main.ps1 -Mode CLI -InputPath .\input -OutputPath .\output -SearchPattern "ERROR|Exception|Timeout" -Regex -ExcludePattern "HealthCheck"
.EXAMPLE
  .\Main.ps1 -Mode CLI -ConfigPath .\config\job.json
#>
# 引数名のない値を別の引数と取り違えないように、位置による指定を受け付けない。
[CmdletBinding(PositionalBinding = $false)]
param(
    [ValidateSet('GUI', 'CLI')][string]$Mode = 'GUI',
    # 入力
    [string[]]$InputPath,
    [string]$OutputPath,
    [string]$ConfigPath,
    [switch]$Recurse,
    [string]$Encoding,
    [string]$InputTimeZone,
    [string]$TimestampFormat,
    # 検索
    [string]$SearchExpression,
    [string]$SearchPattern,
    [switch]$Regex,
    [switch]$CaseSensitive,
    [string]$SearchField,
    # 除外
    [string[]]$ExcludePattern,
    [switch]$ExcludeRegex,
    [string[]]$ExcludeLevel,
    [string[]]$ExcludeStream,
    # 日時
    [string]$StartTime,
    [string]$EndTime,
    [string]$TimeOfDayStart,
    [string]$TimeOfDayEnd,
    [string]$TimeZone,
    [double]$IntervalMinutes,
    [double]$IntervalSeconds,
    [double]$ThresholdMs,
    # 集計・関連付け
    [ValidateSet('population', 'displayed')][string]$Target,
    [ValidateSet('none', 'byId', 'acrossFiles', 'all')][string]$Dedup,
    [string[]]$CorrelationId,
    [string[]]$AroundTime,
    [double]$WindowSeconds,
    # 出力
    [string]$Title,
    [string]$FileName,
    [switch]$Mask,
    [switch]$NoExcel,
    [switch]$CheckExcel,
    [switch]$Csv,
    [switch]$Overwrite,
    [switch]$Quiet,
    [switch]$Version
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot

function Show-CwlStartError {
    param([string]$Message)
    if ($ExecutionContext.SessionState.LanguageMode -ne 'FullLanguage') {
        # 制限付きの言語モードでは、メッセージ ボックスも [Console] も使えない。画面の起動では Start.bat のコンソールに、CLI では標準エラーに書く。
        if ($Mode -eq 'GUI') { Write-Host $Message }
        else {
            # エラーの表示に、この関数を呼び出した箇所のコードが並ばないようにする。
            $MyInvocation = $script:MyInvocation
            Write-Error $Message -Category PermissionDenied -ErrorAction Continue
        }
    }
    elseif ($Mode -eq 'GUI') {
        try {
            Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
            [void][Windows.Forms.MessageBox]::Show($Message, 'AWS CloudWatch Logs Analysis Tool', 'OK', 'Error')
        }
        catch { [Console]::Error.WriteLine($Message) }
    }
    else { [Console]::Error.WriteLine($Message) }
}

try {
    Import-Module (Join-Path $root 'src\CwlAnalysis.psm1') -DisableNameChecking
    $problems = Test-CwlPlatform -CallerLanguageMode $ExecutionContext.SessionState.LanguageMode
    if ($problems.Count -gt 0) { Show-CwlStartError ($problems -join "`r`n"); exit 6 }
}
catch {
    Show-CwlStartError "起動に失敗しました。`r`n$($_.Exception.Message)"
    exit 6
}

if ($Version) { [Console]::Out.WriteLine("AWS CloudWatch Logs Analysis Tool $(Get-CwlVersion)"); exit 0 }

if ($Mode -eq 'CLI' -or $CheckExcel) {
    # 日本語 Windows では既定の文字コード (CP932) を、それ以外では日本語を表せる UTF-8 を使う。
    try { [Console]::OutputEncoding = if ([Text.Encoding]::Default.CodePage -in 932, 65001) { [Text.Encoding]::Default } else { New-Object Text.UTF8Encoding $false } } catch { Write-Verbose $_.Exception.Message }
}
if ($CheckExcel) {
    if ($NoExcel) { [Console]::Error.WriteLine('-CheckExcel と -NoExcel は同時に指定できません。'); exit 2 }
    try {
        Test-CwlExcelStartup -Quiet:$Quiet
        exit 0
    }
    catch { [Console]::Error.WriteLine("Excel の起動診断に失敗しました。$($_.Exception.Message)"); exit 4 }
}

# 出力先とログのフォルダーは、なければ作成する。
foreach ($d in 'input', 'output', 'logs') { [void](New-Item -ItemType Directory -Path (Join-Path $root $d) -Force -ErrorAction SilentlyContinue) }
if (-not $OutputPath) { $OutputPath = Join-Path $root 'output' }
$logs = Join-Path $root 'logs'

# powershell.exe -File (BAT からの起動) では「a,b」が配列にならず、1 つの文字列として渡される。
# 除外する文字列は「,」を含むことがあるため、分割するのは区切りと判断できる引数だけとする。
function Split-CwlArgument { param([string[]]$Value, [string]$Separator = '\s*[,;]\s*') return [string[]]@($Value | ForEach-Object { $_ -split $Separator } | Where-Object { $_ }) }
# Start.bat にファイルをドロップした場合は、パスの一覧を環境変数で受け取る。空白を含むパスだけが引用符で囲まれている。
if (-not $InputPath -and $env:CWL_DROP) { $InputPath = [string[]]@([regex]::Matches($env:CWL_DROP, '"([^"]+)"|(\S+)') | ForEach-Object { $_.Groups[1].Value + $_.Groups[2].Value }) }
if ($InputPath) { $InputPath = [string[]]@($InputPath | ForEach-Object { if ($_ -match '[,;]' -and -not (Test-Path -LiteralPath $_)) { Split-CwlArgument $_ } else { $_ } }) }

# --- 引数を設定の形に変換する。指定された引数だけを上書きする。
$o = @{ input = @{}; display = @{}; search = @{}; time = @{}; exclude = @{}; analysis = @{}; correlation = @{}; report = @{}; masking = @{}; excel = @{}; csv = @{} }
$given = $PSBoundParameters
if ($given.ContainsKey('Recurse')) { $o.input.recurse = [bool]$Recurse }
if ($given.ContainsKey('Encoding')) { $o.input.encoding = $Encoding }
if ($given.ContainsKey('InputTimeZone')) { $o.input.timeZone = $InputTimeZone }
if ($given.ContainsKey('TimestampFormat')) { $o.input.timestampFormat = $TimestampFormat }
if ($given.ContainsKey('SearchExpression')) { $o.search.expression = $SearchExpression }
if ($given.ContainsKey('SearchPattern')) { $o.search.pattern = $SearchPattern }
if ($given.ContainsKey('Regex')) { $o.search.regex = [bool]$Regex }
if ($given.ContainsKey('CaseSensitive')) { $o.search.caseSensitive = [bool]$CaseSensitive }
if ($given.ContainsKey('SearchField')) { $o.search.field = $SearchField }
if ($given.ContainsKey('ExcludePattern')) { $o.exclude.rules = @($ExcludePattern | ForEach-Object { @{ type = $(if ($ExcludeRegex) { 'regex' } else { 'contains' }); value = $_; caseSensitive = [bool]$CaseSensitive } }) }
if ($given.ContainsKey('ExcludeLevel')) { $o.exclude.levels = @(Split-CwlArgument $ExcludeLevel) }
if ($given.ContainsKey('ExcludeStream')) { $o.exclude.streams = @(Split-CwlArgument $ExcludeStream) }
if ($given.ContainsKey('StartTime')) { $o.time.start = $StartTime }
if ($given.ContainsKey('EndTime')) { $o.time.end = $EndTime }
if ($given.ContainsKey('TimeOfDayStart')) { $o.time.timeOfDayStart = $TimeOfDayStart }
if ($given.ContainsKey('TimeOfDayEnd')) { $o.time.timeOfDayEnd = $TimeOfDayEnd }
if ($given.ContainsKey('TimeZone')) { $o.display.timeZone = $TimeZone }
if ($given.ContainsKey('IntervalMinutes')) { $o.analysis.intervalSeconds = $IntervalMinutes * 60 }
if ($given.ContainsKey('IntervalSeconds')) { $o.analysis.intervalSeconds = $IntervalSeconds }
if ($given.ContainsKey('ThresholdMs')) { $o.metricThresholds = @{ '*' = $ThresholdMs } }
if ($given.ContainsKey('Target')) { $o.analysis.target = $Target }
if ($given.ContainsKey('Dedup')) { $o.dedup = $Dedup }
if ($given.ContainsKey('CorrelationId')) { $o.correlation.ids = @(Split-CwlArgument $CorrelationId) }
if ($given.ContainsKey('AroundTime')) { $o.correlation.times = @(Split-CwlArgument $AroundTime '\s*;\s*|\s*,\s*(?=\d{4}[-/])') }
if ($given.ContainsKey('WindowSeconds')) { $o.correlation.windowSeconds = $WindowSeconds }
if ($given.ContainsKey('Title')) { $o.report.title = $Title }
if ($given.ContainsKey('FileName')) { $o.excel.fileName = $FileName }
if ($given.ContainsKey('Mask')) { $o.masking.enabled = [bool]$Mask }
if ($given.ContainsKey('NoExcel')) { $o.excel.enabled = -not [bool]$NoExcel }
if ($given.ContainsKey('Csv')) { $o.csv.displayed = [bool]$Csv }
if ($given.ContainsKey('Overwrite')) { $o.excel.overwrite = [bool]$Overwrite }

$warnings = New-Object 'System.Collections.Generic.List[string]'
try {
    # 設定ファイル内の相対パスは、設定ファイルのあるフォルダーではなく現在のフォルダーを基準とする。
    $config = Get-CwlConfig -Path $ConfigPath -Override $o -Warnings $warnings
}
catch {
    $ex = $_.Exception; while ($null -ne $ex.InnerException) { $ex = $ex.InnerException }
    Show-CwlStartError "設定を読み込めません。`r`n$($ex.Message)"
    exit 2
}
if (-not $InputPath) { $InputPath = [string[]]@($config.input.paths | Where-Object { $_ }) }

if ($Mode -eq 'CLI') {
    if (-not $InputPath) { $InputPath = @(Join-Path $root 'input') }
    $code = Invoke-CwlCli -Config $config -InputPath $InputPath -OutputPath $OutputPath -LogDirectory $logs -ConfigWarnings $warnings.ToArray() -Quiet:$Quiet
    exit ([int]$code)
}

try {
    if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { throw 'GUI モードは STA スレッドで起動する必要があります。Start.bat から起動するか、powershell.exe に -STA を指定してください。' }
    Import-Module (Join-Path $root 'src\Gui.psm1') -DisableNameChecking
    Show-CwlGui -Config $config -InputPath $InputPath -OutputPath $OutputPath -LogDirectory $logs -Warnings $warnings.ToArray()
    exit 0
}
catch {
    $ex = $_.Exception; while ($null -ne $ex.InnerException) { $ex = $ex.InnerException }
    Show-CwlStartError "予期しないエラーが発生したため終了します。`r`n$($ex.Message)`r`n`r`n$($_.InvocationInfo.PositionMessage)"
    exit 1
}
