# Excel の起動・終了と、書式・表・グラフ・印刷設定の共通部品。
# 色・フォント・大きさは config/excel-design.json で定義し、全シートで共通に使う。
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'ConfigManager.psm1')

$script:Xl = @{
    WorkbookSingle = -4167; OpenXml = 51; CalcManual = -4135; CalcAutomatic = -4105
    Left = -4131; Center = -4108; Right = -4152; Top = -4160; CenterAcross = 7; Bottom = -4107
    Continuous = 1; Thin = 2; Medium = -4138; Hairline = 1
    EdgeLeft = 7; EdgeTop = 8; EdgeBottom = 9; EdgeRight = 10; InsideV = 11; InsideH = 12
    ColumnClustered = 51; ColumnStacked = 52; BarClustered = 57; BarStacked = 58; Line = 4; LineMarkers = 65
    AxisCategory = 1; AxisValue = 2; LegendBottom = -4107; Hidden = 0; Visible = -1
    Landscape = 2; Portrait = 1; PaperA4 = 9; SrcRange = 1; Yes = 1; CategoryScale = 2; TickLow = -4134
}

if (-not ('CwlNative.Window' -as [type])) {
    Add-Type -Namespace CwlNative -Name Window -MemberDefinition @'
[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
[DllImport("advapi32.dll")] public static extern bool IsTokenRestricted(IntPtr token);
'@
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

Export-ModuleMember -Function ConvertTo-CwlColor, ConvertTo-CwlColumnName, Get-CwlAddress, Test-CwlExcelStartup, Start-CwlExcel, Stop-CwlExcel, Initialize-CwlWorkbook, Remove-CwlTemplate, Add-CwlSheet, Set-CwlRange, Set-CwlHeights, Add-CwlSection, Add-CwlParagraphs,
Add-CwlFacts, Add-CwlNotice, Add-CwlTable, Add-CwlChartData, Add-CwlChart, Get-CwlPageBreaks, Complete-CwlSheet
