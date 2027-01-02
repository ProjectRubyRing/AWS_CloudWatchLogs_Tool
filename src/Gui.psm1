# Windows Forms の画面。
# 読み込み・検索・分析・Excel 出力は、STA の専用 Runspace (ワーカー) で実行し、画面はタイマーで進捗と完了を確認する。
# ワーカーの実行中は条件の変更と新しい処理の開始を受け付けないため、分析結果を同時に書き換えることはない。
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'CwlAnalysis.psm1')
Add-Type -AssemblyName System.Windows.Forms, System.Drawing

$script:ui = $null
$script:ModeNames = @('部分一致', '完全一致', '前方一致', '後方一致', '正規表現', 'より大きい', '以上', 'より小さい', '以下')
$script:ModeKeys = @('contains', 'equals', 'startsWith', 'endsWith', 'regex', 'greater', 'greaterOrEqual', 'less', 'lessOrEqual')
$script:RoleNames = [ordered]@{ timestamp = 'タイムスタンプ'; message = 'メッセージ'; level = 'ログレベル'; logGroup = 'ロググループ'; logStream = 'ログストリーム'; ingestionTime = 'ログ取り込み時刻'; eventId = 'イベント ID'; container = 'コンテナ名'; task = 'タスク ID'; thread = 'スレッド名'; httpStatus = 'HTTP ステータス'; requestId = 'Request ID'; traceId = 'Trace ID'; spanId = 'Span ID'; correlationId = 'Correlation ID'; sessionId = 'Session ID' }
$script:Views = [ordered]@{ '表示対象 (検索一致 − 除外)' = 'displayed'; 'ERROR 系' = 'errors'; '除外したログ' = 'excluded'; '検索に一致しないログ' = 'unmatched'; '日時範囲外のログ' = 'outofrange'; '日時不明のログ' = 'notime'; '重複候補' = 'dupcandidate'; '集計対象' = 'population'; '全件' = 'all' }
$script:SheetLabels = [ordered]@{ cover = '00 表紙'; summary = '01 サマリー'; conditions = '02 分析条件'; matched = '03 検索結果'; all = '04 全ログ'; excluded = '05 除外ログ'; timeseries = '06 時系列分析'; levels = '07 ログレベル分析'; errors = '08 エラー分析'; streams = '09 ストリーム分析'; tasks = '10 タスク分析'; performance = '11 性能分析'; correlation = '12 相関分析'; anomaly = '13 異常検知'; files = '14 ファイル情報'; issues = '15 解析エラー'; guide = '16 利用ガイド' }
$script:Intervals = [ordered]@{ '自動' = 0; '1 秒' = 1; '10 秒' = 10; '30 秒' = 30; '1 分' = 60; '5 分' = 300; '10 分' = 600; '15 分' = 900; '30 分' = 1800; '1 時間' = 3600; '1 日' = 86400 }

# ======================================================================== 部品の作成

function New-Ui {
    <# コントロールを作り、プロパティと子要素を設定する。 #>
    param([string]$Type, [hashtable]$Set = @{}, [object[]]$Children = @())
    $c = New-Object "System.Windows.Forms.$Type"
    foreach ($k in $Set.Keys) { $c.$k = $Set[$k] }
    foreach ($x in $Children) { if ($null -ne $x) { $c.Controls.Add($x) } }
    return $c
}

function New-UiButton {
    param([string]$Text, [scriptblock]$Click, [switch]$Primary, [string]$Tip = '', [int]$Width = 0)
    $b = New-Object Windows.Forms.Button
    $b.Text = $Text; $b.FlatStyle = 'Flat'; $b.AutoSize = $true; $b.AutoSizeMode = 'GrowAndShrink'; $b.Margin = '3,3,3,3'; $b.Padding = '6,2,6,2'; $b.UseVisualStyleBackColor = $false
    if ($Width) { $b.AutoSize = $false; $b.Width = $Width; $b.Height = 28; $b.Padding = '0,0,0,0' }
    if ($Primary) { $b.BackColor = [Cwl.MonoTheme]::Dark; $b.ForeColor = 'White'; $b.FlatAppearance.BorderColor = [Cwl.MonoTheme]::Dark }
    else { $b.BackColor = 'White'; $b.ForeColor = [Cwl.MonoTheme]::Text; $b.FlatAppearance.BorderColor = [Cwl.MonoTheme]::Border }
    if ($Click) { $b.Add_Click($Click) }
    if ($Tip) { $script:ui.Tip.SetToolTip($b, $Tip) }
    return $b
}

function New-UiLabel { param([string]$Text, [switch]$Bold, [switch]$Muted) $l = New-Ui Label @{ Text = $Text; AutoSize = $true; Margin = '3,7,3,3' }; if ($Bold) { $l.Font = $script:ui.BoldFont }; if ($Muted) { $l.ForeColor = [Cwl.MonoTheme]::Muted }; return $l }

function New-UiTable {
    <# 縦に並べる入れ物。Rows は @(種類, 大きさ) の一覧。 #>
    param([object[]]$Rows, [object[]]$Children, [string]$Padding = '6,6,6,6')
    $t = New-Ui TableLayoutPanel @{ Dock = 'Fill'; ColumnCount = 1; RowCount = $Rows.Count; Padding = $Padding }
    [void]$t.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle 'Percent', 100))
    foreach ($r in $Rows) { [void]$t.RowStyles.Add((New-Object Windows.Forms.RowStyle $r[0], $r[1])) }
    for ($i = 0; $i -lt $Children.Count; $i++) { $t.Controls.Add($Children[$i], 0, $i) }
    return $t
}

function Get-UiTableHeight {
    <# 縦に並べた部品をすべて表示するために必要な高さ。残りの高さを使う行 (Percent) は、少なくとも MinFill とする。 #>
    param([Windows.Forms.TableLayoutPanel]$Panel, [int]$Width, [int]$MinFill)
    $h = $Panel.Padding.Vertical
    for ($i = 0; $i -lt $Panel.RowStyles.Count; $i++) {
        $c = $Panel.GetControlFromPosition(0, $i)
        if ($null -eq $c) { continue }
        $style = $Panel.RowStyles[$i]
        if ($style.SizeType -eq 'AutoSize') { $h += $c.GetPreferredSize((New-Object Drawing.Size $Width, 0)).Height + $c.Margin.Vertical }
        elseif ($style.SizeType -eq 'Absolute') { $h += [int]$style.Height }
        else { $h += [Math]::Max((Get-UiScaled $MinFill), $c.MinimumSize.Height + $c.Margin.Vertical) }
    }
    return $h
}

function Set-UiScrollRange {
    <# 画面が低い場合や表示倍率が高い場合にも、すべての項目に到達できるようにする。必要な高さに足りなければスクロールバーが現れる。 #>
    param([Windows.Forms.TableLayoutPanel]$Panel, [int]$Width)
    $Panel.AutoScroll = $true
    $Panel.AutoScrollMinSize = New-Object Drawing.Size 0, (Get-UiTableHeight $Panel $Width 110)
}

function New-UiFlow { param([object[]]$Children, [string]$Dock = 'Top') $p = New-Ui FlowLayoutPanel @{ AutoSize = $true; AutoSizeMode = 'GrowAndShrink'; WrapContents = $true; Dock = $Dock; Margin = '0,0,0,0' } $Children; return $p }

function New-UiGrid {
    <# 条件入力用の表。Columns は @(名前, 見出し, 種類, 幅, 選択肢)。 #>
    param([object[]]$Columns)
    $g = New-Object Windows.Forms.DataGridView
    $g.BackgroundColor = 'White'; $g.BorderStyle = 'FixedSingle'; $g.RowHeadersVisible = $false; $g.AllowUserToResizeRows = $false; $g.AllowUserToAddRows = $false; $g.EnableHeadersVisualStyles = $false
    $g.ColumnHeadersDefaultCellStyle.BackColor = [Cwl.MonoTheme]::Dark; $g.ColumnHeadersDefaultCellStyle.ForeColor = 'White'; $g.ColumnHeadersDefaultCellStyle.SelectionBackColor = [Cwl.MonoTheme]::Dark
    $g.DefaultCellStyle.SelectionBackColor = [Cwl.MonoTheme]::Selection; $g.DefaultCellStyle.SelectionForeColor = 'Black'; $g.GridColor = [Cwl.MonoTheme]::Sub; $g.EditMode = 'EditOnEnter'
    $g.ColumnHeadersHeightSizeMode = 'DisableResizing'; $g.ColumnHeadersHeight = Get-UiScaled 26; $g.RowTemplate.Height = Get-UiScaled 24; $g.MultiSelect = $false
    foreach ($c in $Columns) {
        $col = switch ($c[2]) { 'check' { New-Object Windows.Forms.DataGridViewCheckBoxColumn } 'combo' { $x = New-Object Windows.Forms.DataGridViewComboBoxColumn; $x.FlatStyle = 'Flat'; [void]$x.Items.AddRange([object[]]$c[4]); $x } default { New-Object Windows.Forms.DataGridViewTextBoxColumn } }
        $col.Name = $c[0]; $col.HeaderText = $c[1]; $col.SortMode = 'NotSortable'
        if ($c[3] -gt 0) { $col.Width = Get-UiScaled $c[3] } else { $col.AutoSizeMode = 'Fill'; $col.MinimumWidth = Get-UiScaled 80 }
        [void]$g.Columns.Add($col)
    }
    # 選択肢にない値 (別のファイルの列名など) が残っていても、エラー画面を出さない。
    $g.Add_DataError({ param($s, $e) $e.ThrowException = $false; $e.Cancel = $false })
    return $g
}

function Get-UiScaled { param([int]$Pixels) return [int][Math]::Round($Pixels * $script:ui.Scale) }

function Add-UiLog {
    param([string]$Message, [string]$Level = 'INFO')
    $u = $script:ui
    if ($null -ne $u.LogBox) {
        $u.LogBox.AppendText(('{0}  {1}{2}{3}' -f (Get-Date -Format 'HH:mm:ss'), $(if ($Level -eq 'ERROR') { '[エラー] ' } elseif ($Level -eq 'WARN') { '[注意] ' } else { '' }), $Message, "`r`n"))
    }
    Write-CwlRunLog $u.Log $Message $Level
}

function Show-UiMessage {
    param([string]$Text, [string]$Icon = 'Information', [string]$Buttons = 'OK')
    if ($script:ui.TestMode) { $script:ui.Messages.Add($Text); return 'Yes' }
    return [string][Windows.Forms.MessageBox]::Show($script:ui.Form, $Text, 'AWS CloudWatch Logs Analysis Tool', $Buttons, $Icon)
}

# ======================================================================== ワーカー

function Initialize-UiWorker {
    <# 処理用の Runspace を 1 つ作り、使い回す。Excel の COM オブジェクトも、このスレッドの中だけで生成・解放する。 #>
    $rs = [Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace()
    $rs.ApartmentState = 'STA'; $rs.ThreadOptions = 'ReuseThread'
    $rs.Open()
    $script:ui.Worker = $rs
    [void](Start-UiJob '準備' 'param($Dir) Set-StrictMode -Version 2.0; $ErrorActionPreference = "Stop"; Import-Module (Join-Path $Dir "CwlAnalysis.psm1")' @{ Dir = $PSScriptRoot } { } -Silent)
}

function Start-UiJob {
    param([string]$Name, [string]$Script, [hashtable]$Arguments, [scriptblock]$OnDone, [scriptblock]$OnFail, [switch]$Silent)
    $u = $script:ui
    if ($null -ne $u.Job) { [Media.SystemSounds]::Beep.Play(); return $false }
    $u.Progress.Reset()
    $ps = [PowerShell]::Create()
    $ps.Runspace = $u.Worker
    [void]$ps.AddScript($Script)
    foreach ($k in $Arguments.Keys) { [void]$ps.AddParameter($k, $Arguments[$k]) }
    $u.Job = @{ Name = $Name; PowerShell = $ps; Handle = $ps.BeginInvoke(); OnDone = $OnDone; OnFail = $OnFail; Started = [Diagnostics.Stopwatch]::StartNew(); Silent = [bool]$Silent }
    Set-UiBusy $true
    return $true
}

function Set-UiBusy {
    param([bool]$Busy)
    $u = $script:ui
    foreach ($c in $u.LockControls) { $c.Enabled = -not $Busy }
    $u.CancelButton.Enabled = $Busy
    $u.Bar.Visible = $Busy
    if (-not $Busy) { $u.StatusLabel.Text = '準備完了' }
    $u.Form.UseWaitCursor = $false
}

function Update-UiJob {
    <# タイマーから呼ばれ、進捗の表示と完了の処理を行う。 #>
    $u = $script:ui
    if ($null -eq $u.Job) { return }
    $p = $u.Progress; $job = $u.Job
    if ($p.Total -gt 0) { $u.Bar.Style = 'Continuous'; $u.Bar.Value = [Math]::Min([int]100, $p.Percent); $count = " $($p.Percent)%" } else { $u.Bar.Style = 'Marquee'; $count = '' }
    $detail = if ($p.Detail) { " - $($p.Detail)" } else { '' }
    $u.StatusLabel.Text = "$(if ($p.Stage) { $p.Stage } else { $job.Name })$detail$count  ($([int]$job.Started.Elapsed.TotalSeconds) 秒)$(if ($p.CancelRequested) { '  キャンセル中…' })"
    if (-not $job.Handle.IsCompleted) { return }
    $u.Job = $null
    $result = $null; $failure = $null
    try { $result = $job.PowerShell.EndInvoke($job.Handle) }
    catch { $failure = Get-CwlErrorInfo $_ }
    finally { $job.PowerShell.Dispose() }
    Set-UiBusy $false
    $u.LastError = $failure
    if ($null -ne $failure) {
        if ($null -ne $job.OnFail) { & $job.OnFail }
        if ($failure.Code -eq 'CANCELLED') { Add-UiLog "$($job.Name)をキャンセルしました。" 'WARN'; $u.StatusLabel.Text = 'キャンセルしました' }
        else {
            Add-UiLog "$($job.Name)に失敗しました: $($failure.Message)" 'ERROR'
            if ($failure.Code -eq 'UNEXPECTED') { Write-CwlRunLog $u.Log $failure.Detail 'ERROR' }
            $u.StatusLabel.Text = "$($job.Name)に失敗しました"
            [void](Show-UiMessage "$($job.Name)に失敗しました。`r`n`r`n$($failure.Message)" 'Warning')
        }
        Update-UiAll
        return
    }
    if (-not $job.Silent) { Add-UiLog ('{0}が完了しました ({1:0.0} 秒)' -f $job.Name, $job.Started.Elapsed.TotalSeconds) }
    & $job.OnDone $result
}

# ======================================================================== ファイル

function Add-UiFiles {
    param([string[]]$Path)
    $u = $script:ui
    try { $files = Resolve-CwlInputFiles -Path $Path -Pattern ([string[]]@($u.Config.input.patterns)) -Recurse:$u.RecurseBox.Checked }
    catch { [void](Show-UiMessage (Get-CwlErrorInfo $_).Message 'Warning'); return }
    $known = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($f in $u.Files) { [void]$known.Add($f.Path) }
    $new = @($files | Where-Object { $known.Add($_) })
    if ($new.Count -eq 0) { Add-UiLog '追加できる新しい CSV ファイルはありませんでした。' 'WARN'; return }
    $overrides = Get-CwlFileOverrides $u.Config
    foreach ($f in $new) { $u.Files.Add(@{ Path = $f; Settings = (New-UiFileSettings $overrides[$f]); Info = $null }) }
    Add-UiLog "$($new.Count) ファイルを追加しました。"
    Start-UiInspect
}

function New-UiFileSettings {
    param($Override)
    $s = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([StringComparer]::OrdinalIgnoreCase)
    $s['mapping'] = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([StringComparer]::OrdinalIgnoreCase)
    $s['metricColumns'] = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([StringComparer]::OrdinalIgnoreCase)
    if ($null -ne $Override) {
        foreach ($k in $Override.Keys) { if ($k -ne 'path') { $s[$k] = Copy-CwlValue $Override[$k] } }
    }
    return $s
}

function Set-UiFileInfo {
    param($Files)
    $byPath = @{}
    foreach ($f in $script:ui.Files) { $byPath[$f.Path] = $f }
    foreach ($info in $Files) { if ($byPath.ContainsKey($info.Path)) { $byPath[$info.Path].Info = $info } }
}

function Start-UiInspect {
    <# 未判定のファイルの形式を調べる。 #>
    $u = $script:ui
    $u.NeedLoad = $true
    $todo = @($u.Files | Where-Object { $null -eq $_.Info })
    if ($todo.Count -eq 0) { Update-UiFiles; return }
    $config = Read-UiConfig
    if ($null -eq $config) { return }
    $session = New-CwlSession $config $u.Progress
    [void](Start-UiJob '形式の判定' 'param($Session, $Paths) $Session.Rules = New-Object Cwl.RuleSet; $o = New-CwlLoadOptions $Session $Paths; foreach ($f in $o.Files) { [Cwl.Loader]::Inspect($f, $o) }' @{ Session = $session; Paths = [string[]]@($todo | ForEach-Object { $_.Path }) } {
            param($r)
            Set-UiFileInfo $r
            Update-UiFiles
        } -Silent)
}

function Update-UiFiles {
    $u = $script:ui
    $keep = if ($u.FileList.SelectedIndices.Count) { $u.FileList.SelectedIndices[0] } else { 0 }
    $u.Updating = $true
    $u.FileList.BeginUpdate(); $u.FileList.Items.Clear(); $u.MapFileBox.Items.Clear()
    foreach ($f in $u.Files) {
        $i = $f.Info
        $item = New-Object Windows.Forms.ListViewItem ([IO.Path]::GetFileName($f.Path))
        $item.ToolTipText = $f.Path
        $format = if ($null -eq $i) { '判定中' } elseif ($i.FatalError) { '読み込み不可' } else { $i.Format.Pattern + $(if ($i.Format.NeedsReview) { ' (要確認)' } else { '' }) }
        foreach ($t in $format, $(if ($i -and $i.Probe) { '{0:#,##0} KB' -f [Math]::Ceiling($i.Probe.Size / 1KB) } else { '' }), [string](Get-CwlField $f.Settings 'label' '')) { [void]$item.SubItems.Add($t) }
        [void]$u.FileList.Items.Add($item); [void]$u.MapFileBox.Items.Add($item.Text)
    }
    $u.FileList.EndUpdate()
    if ($u.Files.Count) { $u.FileList.Items[[Math]::Min($keep, $u.Files.Count - 1)].Selected = $true }
    $u.Updating = $false
    Show-UiFileDetail
    Update-UiFieldLists
}

function Get-UiSelectedFile { $u = $script:ui; if ($u.FileList.SelectedIndices.Count -eq 0) { return $null }; $i = $u.FileList.SelectedIndices[0]; if ($i -lt $u.Files.Count) { return $u.Files[$i] }; return $null }

function Show-UiFileDetail {
    <# 選択したファイルの判定結果と、列の割り当てを表示する。 #>
    $u = $script:ui
    $f = Get-UiSelectedFile
    $u.Updating = $true
    try {
        $u.MapGrid.Rows.Clear()
        if ($null -eq $f -or $null -eq $f.Info) { $u.FormatBox.Text = if ($null -eq $f) { 'CSV ファイルを追加すると、形式の判定結果を表示します。ファイルやフォルダーをこの画面にドロップしても追加できます。' } else { '判定中です…' }; return }
        $i = $f.Info; $t = New-Object Text.StringBuilder
        if ($i.FatalError) { [void]$t.AppendLine("読み込めません: $($i.FatalError)") }
        else {
            [void]$t.AppendLine("形式: $($i.Format.Summary)")
            [void]$t.AppendLine("確からしさ: $($i.Format.Confidence)$(if ($i.Format.NeedsReview) { ' — 列の割り当てを確認してください' })")
            [void]$t.AppendLine("種別: $(if ($i.IsAggregated) { '集計済みの結果 (ログ件数には数えません)' } else { 'ログ' })")
            [void]$t.AppendLine("文字コード: $($i.Probe.EncodingLabel) (確度 $($i.Probe.EncodingConfidence)。$($i.Probe.EncodingBasis))")
            [void]$t.AppendLine("区切り: $($i.Format.DelimiterLabel) / $(if ($i.Format.HasHeader) { 'ヘッダーあり' } else { 'ヘッダーなし' }) / $($i.ColumnNames.Count) 列")
            if ($i.Format.TimestampSample) { [void]$t.AppendLine("日時の例: $($i.Format.TimestampSample) ($($i.Format.TimestampKind))") }
            foreach ($r in $i.Format.Reasons) { [void]$t.AppendLine("・$r") }
        }
        foreach ($w in $i.Warnings) { [void]$t.AppendLine("注意: $w") }
        $u.FormatBox.Text = $t.ToString()
        $u.MapFileBox.SelectedIndex = $u.FileList.SelectedIndices[0]
        foreach ($k in 'encoding', 'delimiter', 'hasHeader', 'kind', 'epochUnit') { $u.MapCombos[$k].SelectedItem = $u.MapChoices[$k].Keys | Where-Object { $u.MapChoices[$k][$_] -eq [string](Get-CwlField $f.Settings $k 'auto') } | Select-Object -First 1 }
        $u.LabelBox.Text = [string](Get-CwlField $f.Settings 'label' ''); $u.TsFormatBox.Text = [string](Get-CwlField $f.Settings 'timestampFormat' '')
        $choices = @('(なし)') + @($i.ColumnNames)
        foreach ($role in $script:RoleNames.Keys) {
            $row = $u.MapGrid.Rows[$u.MapGrid.Rows.Add()]
            $row.Cells['role'].Value = $script:RoleNames[$role]; $row.Tag = $role
            $cell = $row.Cells['column']; [void]$cell.Items.Clear(); [void]$cell.Items.AddRange([object[]]$choices)
            $at = $i.Format.RoleIndex($role)
            $cell.Value = if ($at -ge 0) { $i.ColumnNames[$at] } else { '(なし)' }
            $row.Cells['sample'].Value = if ($at -ge 0) { [Cwl.LogGridView]::OneLine($i.Format.Columns[$at].Sample, 80) } else { '' }
        }
        $u.MetricGrid.Rows.Clear()
        for ($c = 0; $c -lt $i.ColumnNames.Count; $c++) {
            $col = $i.Format.Columns[$c]
            if ($col.Role -or $col.NonEmpty -eq 0 -or $col.Numeric * 2 -lt $col.NonEmpty) { continue }
            $row = $u.MetricGrid.Rows[$u.MetricGrid.Rows.Add()]
            $row.Cells['name'].Value = $i.ColumnNames[$c]
            $on = $f.Settings['metricColumns'].ContainsKey($i.ColumnNames[$c])
            $row.Cells['use'].Value = $on
            $row.Cells['unit'].Value = if ($on) { $unit = [string]$f.Settings['metricColumns'][$i.ColumnNames[$c]]; if ($unit) { $unit } else { '換算しない' } } else { 'ms' }
        }
    }
    finally { $u.Updating = $false }
}

function Save-UiMapping {
    <# 画面の割り当てを選択中のファイルの設定に反映し、判定し直す。 #>
    $u = $script:ui
    $f = Get-UiSelectedFile
    if ($null -eq $f -or $null -eq $f.Info -or $null -ne $u.Job) { return }
    [void]$u.MapGrid.EndEdit(); [void]$u.MetricGrid.EndEdit()
    $targets = @($f); if ($u.ApplyAllBox.Checked) { $targets = @($f) + @($u.Files | Where-Object { -not [object]::ReferenceEquals($_, $f) -and $null -ne $_.Info -and ($_.Info.ColumnNames -join "`t") -eq ($f.Info.ColumnNames -join "`t") }) }
    $info = $f.Info   # 判定し直すために、ループの中で $f.Info を消す。2 つ目以降のファイルでも使えるように控えておく。
    foreach ($t in $targets) {
        foreach ($k in 'encoding', 'delimiter', 'hasHeader', 'kind', 'epochUnit') { $t.Settings[$k] = $u.MapChoices[$k][[string]$u.MapCombos[$k].SelectedItem] }
        $t.Settings['timestampFormat'] = $u.TsFormatBox.Text.Trim()
        if ([object]::ReferenceEquals($t, $f)) { $t.Settings['label'] = $u.LabelBox.Text.Trim() }
        $map = $t.Settings['mapping']
        foreach ($row in $u.MapGrid.Rows) {
            $value = [string]$row.Cells['column'].Value; $at = $info.Format.RoleIndex([string]$row.Tag)
            $auto = if ($at -ge 0) { $info.ColumnNames[$at] } else { '(なし)' }
            if ($value -ne $auto) { $map[[string]$row.Tag] = if ($value -eq '(なし)') { '' } else { $value } }
        }
        if (-not [object]::ReferenceEquals($t, $f)) {
            foreach ($mk in @($f.Settings['mapping'].Keys)) {
                # ヘッダーのないファイルでは、1 行目の値で列を割り当てていることがある。その値は他のファイルにはないため、同じ列の今の名前で渡す。
                $value = $f.Settings['mapping'][$mk]; $at = $info.Format.RoleIndex($mk)
                $map[$mk] = if ($value -and $at -ge 0 -and $info.ColumnNames -notcontains $value) { $info.ColumnNames[$at] } else { $value }
            }
        }
        $m = $t.Settings['metricColumns']; $m.Clear()
        foreach ($row in $u.MetricGrid.Rows) { if ($row.Cells['use'].Value) { $m[[string]$row.Cells['name'].Value] = if ($row.Cells['unit'].Value -eq '換算しない') { '' } else { [string]$row.Cells['unit'].Value } } }
        $t.Info = $null
    }
    Add-UiLog "列の割り当てと読み込み設定を変更しました ($($targets.Count) ファイル)。"
    Start-UiInspect
}

function Reset-UiMapping {
    $f = Get-UiSelectedFile; if ($null -eq $f) { return }
    foreach ($k in 'encoding', 'delimiter', 'hasHeader', 'kind', 'epochUnit') { $f.Settings[$k] = 'auto' }
    $f.Settings['timestampFormat'] = ''; $f.Settings['mapping'].Clear(); $f.Settings['metricColumns'].Clear(); $f.Info = $null
    Start-UiInspect
}

function Update-UiFieldLists {
    <# 検索・除外の対象列の選択肢を、読み込むファイルの列名に合わせる。 #>
    $u = $script:ui
    $names = New-Object 'System.Collections.Generic.List[string]'
    foreach ($n in '全列', 'message', 'level', 'stream', 'group', 'container', 'task', 'thread', 'file', 'requestId', 'traceId', 'sessionId', 'httpStatus') { $names.Add($n) }
    foreach ($f in $u.Files) { if ($f.Info) { foreach ($c in $f.Info.ColumnNames) { if (-not $names.Contains($c)) { $names.Add($c) } } } }
    foreach ($g in $u.SearchGrid, $u.ExcludeGrid) {
        $col = $g.Columns['field']
        $used = @($g.Rows | ForEach-Object { [string]$_.Cells['field'].Value } | Where-Object { $_ })
        $col.Items.Clear(); [void]$col.Items.AddRange([object[]]$names.ToArray())
        foreach ($x in $used) { if (-not $col.Items.Contains($x)) { [void]$col.Items.Add($x) } }
    }
}

# ======================================================================== 設定と画面の相互変換

function Add-UiCondition {
    param([int]$Group = 1, [bool]$Not = $false, [string]$Field = '全列', [string]$Mode = '部分一致', [string]$Value = '', [bool]$Case = $false, [bool]$Enabled = $true)
    $g = $script:ui.SearchGrid; $r = $g.Rows[$g.Rows.Add()]
    if (-not $g.Columns['field'].Items.Contains($Field)) { [void]$g.Columns['field'].Items.Add($Field) }
    $r.Cells['on'].Value = $Enabled; $r.Cells['group'].Value = "$Group"; $r.Cells['not'].Value = $Not; $r.Cells['field'].Value = $Field; $r.Cells['mode'].Value = $Mode; $r.Cells['value'].Value = $Value; $r.Cells['case'].Value = $Case
}

function Add-UiExclude {
    param([string]$Name = '', [string]$Field = '全列', [string]$Mode = '部分一致', [string]$Value = '', [bool]$Case = $false, [bool]$Enabled = $true)
    $g = $script:ui.ExcludeGrid
    foreach ($r in $g.Rows) { if ($r.Cells['value'].Value -eq $Value -and $r.Cells['mode'].Value -eq $Mode -and $r.Cells['field'].Value -eq $Field) { $r.Cells['on'].Value = $true; return } }
    $r = $g.Rows[$g.Rows.Add()]
    if (-not $g.Columns['field'].Items.Contains($Field)) { [void]$g.Columns['field'].Items.Add($Field) }
    $r.Cells['on'].Value = $Enabled; $r.Cells['name'].Value = $Name; $r.Cells['field'].Value = $Field; $r.Cells['mode'].Value = $Mode; $r.Cells['value'].Value = $Value; $r.Cells['case'].Value = $Case
}

function ConvertFrom-UiMode {
    <# 画面の一致方法の名称を設定値に変換する。未知の値を黙って別の方法に読み替えない。 #>
    param([string]$Name)
    $i = [Array]::IndexOf($script:ModeNames, $Name)
    if ($i -lt 0) { throw (New-Object Cwl.CwlException 'SEARCH', "一致方法「$Name」は使用できません。一覧から選択してください。") }
    return $script:ModeKeys[$i]
}

function Read-UiConfig {
    <# 画面の入力を設定に変換する。誤りがあれば説明を表示して $null を返す。 #>
    $u = $script:ui
    foreach ($g in $u.SearchGrid, $u.ExcludeGrid, $u.SheetGrid) { [void]$g.EndEdit() }
    $c = Copy-CwlValue $u.Config
    $field = { param($v) if ($v -eq '全列' -or -not $v) { '*' } else { [string]$v } }
    try {
        $c.input.recurse = $u.RecurseBox.Checked
        $c.input.timeZone = $u.InputZones[[string]$u.InputZoneBox.SelectedItem]
        $c.input.files = @(foreach ($f in $u.Files) { $x = Copy-CwlValue $f.Settings; $x['path'] = $f.Path; $x })
        $c.input.paths = @($u.Files | ForEach-Object { $_.Path })
        $c.display.timeZone = [string]$u.DisplayZoneBox.SelectedItem.Id
        $c.search.pattern = ''
        $c.search.expression = $u.ExpressionBox.Text.Trim()
        $c.search.caseSensitive = $u.ExprCaseBox.Checked
        $c.search.multiline = $u.MultilineBox.Checked; $c.search.singleline = $u.SinglelineBox.Checked
        $c.search.regexTimeoutMs = [long]$u.TimeoutBox.Value
        $c.search.withinGroup = if ($u.WithinBox.SelectedIndex -eq 0) { 'or' } else { 'and' }
        $c.search.betweenGroups = if ($u.BetweenBox.SelectedIndex -eq 0) { 'and' } else { 'or' }
        $c.search.conditions = @(foreach ($r in $u.SearchGrid.Rows) {
                if ([string]::IsNullOrEmpty([string]$r.Cells['value'].Value)) { continue }
                $d = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([StringComparer]::OrdinalIgnoreCase)
                $group = 1; [void][int]::TryParse([string]$r.Cells['group'].Value, [ref]$group)
                $d['enabled'] = [bool]$r.Cells['on'].Value; $d['group'] = $group; $d['not'] = [bool]$r.Cells['not'].Value; $d['field'] = (& $field $r.Cells['field'].Value)
                $d['mode'] = ConvertFrom-UiMode ([string]$r.Cells['mode'].Value); $d['value'] = [string]$r.Cells['value'].Value; $d['caseSensitive'] = [bool]$r.Cells['case'].Value
                $d
            })
        $c.exclude.enabled = -not $u.ExcludeOffBox.Checked
        $c.exclude.rules = @(foreach ($r in $u.ExcludeGrid.Rows) {
                if ([string]::IsNullOrEmpty([string]$r.Cells['value'].Value)) { continue }
                $d = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([StringComparer]::OrdinalIgnoreCase)
                $d['enabled'] = [bool]$r.Cells['on'].Value; $d['name'] = [string]$r.Cells['name'].Value; $d['field'] = (& $field $r.Cells['field'].Value)
                $mode = [string]$r.Cells['mode'].Value
                $d['type'] = if ($mode -eq '条件式') { 'expression' } else { ConvertFrom-UiMode $mode }; $d['value'] = [string]$r.Cells['value'].Value; $d['caseSensitive'] = [bool]$r.Cells['case'].Value
                $d
            })
        $c.exclude.levels = @(for ($i = 0; $i -lt $u.LevelList.Items.Count; $i++) { if (-not $u.LevelList.GetItemChecked($i)) { [string]$u.LevelList.Items[$i] } })
        $c.exclude.streams = @($u.HiddenStreams)
        $c.time.start = $u.StartBox.Text.Trim(); $c.time.end = $u.EndBox.Text.Trim(); $c.time.endInclusive = $u.EndInclusiveBox.Checked
        $c.time.timeOfDayStart = $u.TodStartBox.Text.Trim(); $c.time.timeOfDayEnd = $u.TodEndBox.Text.Trim(); $c.time.includeUnknown = $u.UnknownBox.Checked
        $c.dedup = @('none', 'byId', 'acrossFiles', 'all')[$u.DedupBox.SelectedIndex]
        $c.analysis.target = if ($u.TargetBox.SelectedIndex -eq 0) { 'population' } else { 'displayed' }
        $text = ([string]$u.IntervalBox.Text).Trim()
        if ($script:Intervals.Contains($text)) { $c.analysis.intervalSeconds = [long]$script:Intervals[$text] }
        else { $sec = 0.0; if ([double]::TryParse(($text -replace '\s*秒$', ''), [ref]$sec) -and $sec -gt 0) { $c.analysis.intervalSeconds = $sec } else { throw (New-Object Cwl.CwlException 'CONFIG', "集計間隔「$text」を解釈できません。一覧から選ぶか、秒数を入力してください。") } }
        if ($u.ThresholdBox.Value -gt 0) { $c.metricThresholds['*'] = [double]$u.ThresholdBox.Value } else { [void]$c.metricThresholds.Remove('*') }
        $c.correlation.ids = @($u.CorrBox.Text -split '[,\s]+' | Where-Object { $_ }); $c.correlation.times = @($u.CorrTimeBox.Text -split '\s*;\s*|\s*,\s*(?=\d{4}[-/])' | Where-Object { $_ })
        $c.correlation.windowSeconds = [double]$u.WindowBox.Value
        $c.report.title = if ($u.TitleBox.Text.Trim()) { $u.TitleBox.Text.Trim() } else { 'CloudWatch Logs 分析報告' }
        $c.report.author = $u.AuthorBox.Text.Trim(); $c.report.organization = $u.OrgBox.Text.Trim(); $c.report.classification = $u.ClassBox.Text.Trim()
        $c.excel.fileName = $u.FileNameBox.Text.Trim(); $c.masking.enabled = $u.MaskBox.Checked; $c.masking.numbered = $u.MaskNumberBox.Checked
        $c.masking.customPatterns = @($u.MaskCustomBox.Lines | Where-Object { $_.Trim() })
        $c.csv.displayed = $u.CsvBox.Checked
        foreach ($r in $u.SheetGrid.Rows) { $c.excel.sheets[[string]$r.Tag] = switch ([string]$r.Cells['mode'].Value) { '非表示' { 'hide' } '出力しない' { 'omit' } default { 'show' } } }
        Assert-CwlConfig $c
    }
    catch { [void](Show-UiMessage (Get-CwlErrorInfo $_).Message 'Warning'); return $null }
    $u.OutputPath = $u.FolderBox.Text.Trim()
    return $c
}

function Write-UiConfig {
    <# 設定の内容を画面に反映する。 #>
    param($Config)
    $u = $script:ui; $c = $Config; $u.Config = $c; $u.Updating = $true
    $name = { param($v) if (-not $v -or $v -eq '*') { '全列' } else { [string]$v } }
    $modeName = { param($k) $i = [Array]::IndexOf([string[]]@($script:ModeKeys | ForEach-Object { $_.ToLowerInvariant() }), ([string]$k).ToLowerInvariant()); if ($i -ge 0) { $script:ModeNames[$i] } else { '部分一致' } }
    try {
        $u.RecurseBox.Checked = [bool]$c.input.recurse
        $zone = [string]$c.input.timeZone
        $label = $u.InputZones.Keys | Where-Object { $u.InputZones[$_] -eq $zone } | Select-Object -First 1
        if (-not $label) { $label = $zone; $u.InputZones[$label] = $zone; [void]$u.InputZoneBox.Items.Add($label) }
        $u.InputZoneBox.SelectedItem = $label
        $dz = Resolve-CwlTimeZone $c.display.timeZone
        $choice = $u.DisplayZoneBox.Items | Where-Object { $_.Id -eq $dz.Id } | Select-Object -First 1
        if ($null -eq $choice) { [void]$u.DisplayZoneBox.Items.Add($dz); $choice = $dz }
        $u.DisplayZoneBox.SelectedItem = $choice
        $u.ExpressionBox.Text = [string]$c.search.expression; $u.ExprCaseBox.Checked = [bool]$c.search.caseSensitive; $u.MultilineBox.Checked = [bool]$c.search.multiline; $u.SinglelineBox.Checked = [bool]$c.search.singleline
        $u.TimeoutBox.Value = [Math]::Max($u.TimeoutBox.Minimum, [Math]::Min($u.TimeoutBox.Maximum, [decimal]$c.search.regexTimeoutMs))
        $u.WithinBox.SelectedIndex = if ($c.search.withinGroup -eq 'or') { 0 } else { 1 }; $u.BetweenBox.SelectedIndex = if ($c.search.betweenGroups -eq 'and') { 0 } else { 1 }
        $u.SearchGrid.Rows.Clear(); $u.ExcludeGrid.Rows.Clear()
        if ($c.search.pattern) { Add-UiCondition -Field (& $name $c.search.field) -Mode $(if ($c.search.regex) { '正規表現' } else { '部分一致' }) -Value $c.search.pattern -Case ([bool]$c.search.caseSensitive); $c.search.pattern = '' }
        foreach ($x in @($c.search.conditions)) { Add-UiCondition -Group ([int](Get-CwlField $x 'group' 1)) -Not ([bool](Get-CwlField $x 'not' $false)) -Field (& $name (Get-CwlField $x 'field' '*')) -Mode (& $modeName (Get-CwlField $x 'mode' 'contains')) -Value ([string](Get-CwlField $x 'value' '')) -Case ([bool](Get-CwlField $x 'caseSensitive' $false)) -Enabled ([bool](Get-CwlField $x 'enabled' $true)) }
        if ($u.SearchGrid.Rows.Count -eq 0) { Add-UiCondition }
        $u.ExcludeOffBox.Checked = -not [bool]$c.exclude.enabled
        foreach ($x in @($c.exclude.rules)) {
            if ($x -is [string]) { Add-UiExclude -Value $x; continue }
            $type = [string](Get-CwlField $x 'type' 'contains')
            Add-UiExclude -Name ([string](Get-CwlField $x 'name' '')) -Field (& $name (Get-CwlField $x 'field' '*')) -Mode $(if ($type -eq 'expression') { '条件式' } else { & $modeName $type }) -Value ([string](Get-CwlField $x 'value' '')) -Case ([bool](Get-CwlField $x 'caseSensitive' $false)) -Enabled ([bool](Get-CwlField $x 'enabled' $true))
        }
        for ($i = 0; $i -lt $u.LevelList.Items.Count; $i++) { $u.LevelList.SetItemChecked($i, (@($c.exclude.levels) -notcontains [string]$u.LevelList.Items[$i])) }
        $u.HiddenStreams.Clear(); foreach ($s in @($c.exclude.streams)) { if ($s) { [void]$u.HiddenStreams.Add([string]$s) } }
        $u.StartBox.Text = [string]$c.time.start; $u.EndBox.Text = [string]$c.time.end; $u.EndInclusiveBox.Checked = [bool]$c.time.endInclusive; $u.TodStartBox.Text = [string]$c.time.timeOfDayStart; $u.TodEndBox.Text = [string]$c.time.timeOfDayEnd; $u.UnknownBox.Checked = [bool]$c.time.includeUnknown
        $u.DedupBox.SelectedIndex = [Math]::Max([int]0, [Array]::IndexOf(@('none', 'byid', 'acrossfiles', 'all'), ([string]$c.dedup).ToLowerInvariant()))
        $u.TargetBox.SelectedIndex = if ($c.analysis.target -eq 'population') { 0 } else { 1 }
        $label = $script:Intervals.Keys | Where-Object { $script:Intervals[$_] -eq [double]$c.analysis.intervalSeconds } | Select-Object -First 1
        $u.IntervalBox.Text = if ($label) { $label } else { "$($c.analysis.intervalSeconds) 秒" }
        $u.ThresholdBox.Value = if ($c.metricThresholds.ContainsKey('*')) { [decimal]$c.metricThresholds['*'] } else { 0 }
        $u.CorrBox.Text = @($c.correlation.ids) -join ', '; $u.CorrTimeBox.Text = @($c.correlation.times) -join ', '; $u.WindowBox.Value = [decimal]$c.correlation.windowSeconds
        $u.TitleBox.Text = [string]$c.report.title; $u.AuthorBox.Text = [string]$c.report.author; $u.OrgBox.Text = [string]$c.report.organization; $u.ClassBox.Text = [string]$c.report.classification
        $u.FileNameBox.Text = [string]$c.excel.fileName; $u.MaskBox.Checked = [bool]$c.masking.enabled; $u.MaskNumberBox.Checked = [bool]$c.masking.numbered; $u.MaskCustomBox.Lines = [string[]]@($c.masking.customPatterns); $u.CsvBox.Checked = [bool]$c.csv.displayed
        foreach ($r in $u.SheetGrid.Rows) { $r.Cells['mode'].Value = switch ([string]$c.excel.sheets[[string]$r.Tag]) { 'hide' { '非表示' } 'omit' { '出力しない' } default { '表示' } } }
        $u.FolderBox.Text = $u.OutputPath
    }
    finally { $u.Updating = $false }
    Update-UiStreams
}

function Save-UiConditions {
    $c = Read-UiConfig; if ($null -eq $c) { return }
    $d = New-Object Windows.Forms.SaveFileDialog; $d.Filter = '分析条件 (*.json)|*.json'; $d.FileName = '分析条件.json'; $d.InitialDirectory = $script:ui.OutputPath
    if ($d.ShowDialog($script:ui.Form) -ne 'OK') { return }
    Write-CwlJson $d.FileName $c
    Add-UiLog "条件を保存しました: $($d.FileName) (CLI では -ConfigPath に指定できます)"
}

function Open-UiConditions {
    param([string]$Path)
    if (-not $Path) {
        $d = New-Object Windows.Forms.OpenFileDialog; $d.Filter = '分析条件 (*.json)|*.json'; $d.InitialDirectory = $script:ui.OutputPath
        if ($d.ShowDialog($script:ui.Form) -ne 'OK') { return }
        $Path = $d.FileName
    }
    $w = New-Object 'System.Collections.Generic.List[string]'
    try { $c = Get-CwlConfig -Path $Path -Warnings $w } catch { [void](Show-UiMessage (Get-CwlErrorInfo $_).Message 'Warning'); return }
    foreach ($x in $w) { Add-UiLog $x 'WARN' }
    $script:ui.Config = $c
    Write-UiConfig $c
    Add-UiLog "条件を読み込みました: $Path"
    $files = @($c.input.paths | Where-Object { $_ -and (Test-Path -LiteralPath $_) })
    if ($files.Count) { $script:ui.Files.Clear(); Add-UiFiles $files }
    elseif ($script:ui.Files.Count) {
        # 一覧を保持しても、列の割り当てや数値列の設定が変わると再判定が必要。
        $overrides = Get-CwlFileOverrides $c
        foreach ($f in $script:ui.Files) {
            if ($overrides.ContainsKey($f.Path)) { $f.Settings = New-UiFileSettings $overrides[$f.Path] }
            $f.Info = $null
        }
        Start-UiInspect
    }
}

# ======================================================================== 分析と結果の表示

function Start-UiAnalysis {
    $u = $script:ui
    if ($null -ne $u.Job) { return }
    if ($u.Files.Count -eq 0) { [void](Show-UiMessage '分析する CSV ファイルを追加してください。'); return }
    $c = Read-UiConfig; if ($null -eq $c) { return }
    $zoneKey = "$($c.input.timeZone)|$($c.input.fieldCountPolicy)|$($c.input.encoding)|$($c.input.delimiter)|$($c.input.hasHeader)|$($c.input.kind)|$($c.input.epochUnit)|$($c.input.timestampFormat)|$($c.input.maxRecordChars)|$($c.input.labelBy)"
    $needLoad = $u.NeedLoad -or $null -eq $u.Session -or $null -eq $u.Session.Load -or $u.LoadedZone -cne $zoneKey
    $old = $u.Session
    $s = New-CwlSession $c $u.Progress
    if (-not $needLoad) { $s.Rules = $old.Rules; $s.Load = $old.Load; $s.LoadSeconds = $old.LoadSeconds; $s.InputZone = $old.InputZone; $s.InputZoneAssumed = $old.InputZoneAssumed; $old = $null }
    # 条件の誤りは、表示中の結果を消したり、時間のかかる読み込みを始めたりする前に知らせる。
    try { Test-CwlConditions $s } catch { $script:ui.LastError = Get-CwlErrorInfo $_; Add-UiLog "条件に誤りがあります: $($u.LastError.Message)" 'ERROR'; [void](Show-UiMessage $u.LastError.Message 'Warning'); return }
    $u.Config = $c
    $u.Grid.Bind($null, $null, $null, [TimeZoneInfo]::Utc)
    $u.Pending = $s; $u.PendingZone = $zoneKey
    Add-UiLog $(if ($needLoad) { "分析を開始しました ($($u.Files.Count) ファイル)。" } else { '条件を変更して再検索します。' })
    $started = Start-UiJob '分析' 'param($Session, $Old, $Paths, $NeedLoad) if ($null -ne $Old) { Close-CwlSession $Old }; if ($NeedLoad) { Invoke-CwlLoad $Session $Paths }; Invoke-CwlFilter $Session; Invoke-CwlAnalyze $Session' @{ Session = $s; Old = $old; Paths = [string[]]@($u.Files | ForEach-Object { $_.Path }); NeedLoad = $needLoad } {
            param($r)
            $u = $script:ui
            Complete-UiLoad
            Write-CwlSessionLog $u.Log $u.Session
            foreach ($w in (Get-CwlSessionWarnings $u.Session)) { Add-UiLog $w 'WARN' }
            Update-UiFiles; Update-UiStreams; Update-UiAll
        } -OnFail {
            # 読み込みまで終わっていれば、データを残して条件の変更だけで再実行できるようにする。途中の検索結果は表示しない。
            $u = $script:ui
            $u.Pending.Filter = $null; $u.Pending.Analysis = $null
            if ($null -ne $u.Pending.Load) { Complete-UiLoad } else { $u.Session = $null; $u.NeedLoad = $true }
        }
    if ($started) { $u.Session = $null }
}

function Complete-UiLoad {
    <# 読み込んだデータを、画面で使うセッションとして確定する。 #>
    $u = $script:ui
    $u.NeedLoad = $false; $u.LoadedZone = $u.PendingZone; $u.Session = $u.Pending
    Set-UiFileInfo $u.Session.Load.Store.Files
}

function Update-UiAll { Update-UiSummary; Update-UiView; Update-UiAnalysis }

function Update-UiSummary {
    $u = $script:ui; $s = $u.Session
    $v = @{}
    if ($null -ne $s -and $null -ne $s.Load -and $null -ne $s.Filter) {
        $f = $s.Filter; $a = $s.Analysis
        $v = @{ total = (Format-CwlCount $s.Load.TotalRecords); valid = (Format-CwlCount $s.Load.ValidRecords); bad = (Format-CwlCount $s.Load.ErrorRecords); matched = (Format-CwlCount $f.Matched); unmatched = (Format-CwlCount $f.Unmatched); out = (Format-CwlCount ($f.OutOfRange + $f.NoTimestamp)); excluded = (Format-CwlCount $f.Excluded); dup = (Format-CwlCount $f.Duplicate); shown = (Format-CwlCount $f.Displayed); rate = (Format-CwlPercent $f.MatchRate)
            error = $(if ($a) { Format-CwlCount $a.Error } else { '-' }); time = ('{0:0.0}秒' -f ($s.LoadSeconds + $s.FilterSeconds + $s.AnalyzeSeconds)) }
    }
    $u.Arranging = $true   # 配置は、すべての件数を書き換えた後に 1 回だけ見直す
    foreach ($k in $u.Kpi.Keys) { $u.Kpi[$k].Text = if ($v.ContainsKey($k)) { $v[$k] } else { '-' }; $u.Tip.SetToolTip($u.Kpi[$k], "$($u.Kpi[$k].Text)`r`n$($u.KpiNotes[$k])") }
    $u.Arranging = $false
    Update-UiResultLayout
}

function Set-UiKpiLayout {
    <# 件数サマリーの列数を、幅に合わせて変える。数値が途中で切れると誤読につながるため、狭い場合は行を増やす。 #>
    param([int]$Width)
    $u = $script:ui; $p = $u.KpiPanel
    $cols = if ($Width -ge (Get-UiScaled 1000)) { 6 } elseif ($Width -ge (Get-UiScaled 665)) { 4 } else { 3 }
    # 画面が狭く表示倍率が高い場合は、3 列でも項目名と件数が並ばないことがある。今の文字の幅を測り、すべて収まる列数まで減らす。
    $need = 0
    foreach ($c in $u.KpiCells) { $l = $c.Controls[0]; $v = $c.Controls[1]; $need = [Math]::Max($need, $c.Margin.Horizontal + $l.PreferredSize.Width + $l.Margin.Horizontal + [Windows.Forms.TextRenderer]::MeasureText($v.Text, $v.Font).Width) }
    while ($cols -gt 1 -and [Math]::Floor(($Width - $p.Padding.Horizontal) / $cols) -lt $need) { $cols = if ($cols -eq 6) { 4 } else { $cols - 1 } }
    if ($p.ColumnCount -eq $cols) { return }
    $rows = [int](12 / $cols)
    $p.SuspendLayout()
    $p.ColumnStyles.Clear(); $p.RowStyles.Clear()
    for ($i = 0; $i -lt $cols; $i++) { [void]$p.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle 'Percent', (100 / $cols))) }
    for ($i = 0; $i -lt $rows; $i++) { [void]$p.RowStyles.Add((New-Object Windows.Forms.RowStyle 'Percent', (100 / $rows))) }
    $p.ColumnCount = $cols; $p.RowCount = $rows
    for ($i = 0; $i -lt $u.KpiCells.Count; $i++) { $p.SetCellPosition($u.KpiCells[$i], (New-Object Windows.Forms.TableLayoutPanelCellPosition ($i % $cols), ([int][Math]::Floor($i / $cols)))) }
    $p.ResumeLayout($true)
    $u.ResultTop.RowStyles[0].Height = Get-UiScaled (6 + 26 * $rows)
}

function Update-UiResultLayout {
    <# 右上の件数サマリー・表示の切り替え・一覧を、今の幅と高さに合わせる。高さが足りなければスクロールバーを出し、一覧が隠れないようにする。 #>
    $u = $script:ui; $view = $u.ResultView
    if ($u.Arranging -or -not $u.ViewBoxWidth) { return }   # スクロールバーの表示で幅が変わると、もう一度呼び出される
    $u.Arranging = $true
    try {
        foreach ($width in $view.Width, ($view.Width - [Windows.Forms.SystemInformation]::VerticalScrollBarWidth)) {
            # 2 回目は、スクロールバーの分だけ狭くして計算し直す。
            Set-UiKpiLayout $width
            $u.ViewBox.Width = [Math]::Max([int]1, [Math]::Min($u.ViewBoxWidth, $width - $u.ViewBox.Margin.Horizontal))
            $height = Get-UiTableHeight $u.ResultTop $width 60   # 一覧は、見出しと 1 行と横スクロールバーが見える高さを確保する
            if ($height -le $view.Height) { $height = $view.Height; break }
        }
        $u.ResultTop.Size = New-Object Drawing.Size ([Math]::Max([int]1, $width)), $height
        $view.PerformLayout()   # 大きさが前と同じでも、スクロールバーの要否を判定し直す
    }
    finally { $u.Arranging = $false }
}

function Update-UiView {
    <# 一覧に表示するログを切り替える。 #>
    $u = $script:ui; $s = $u.Session
    if ($null -eq $s -or $null -eq $s.Load -or $null -eq $s.Filter) { $u.Grid.Bind($null, $null, $null, [TimeZoneInfo]::Utc); $u.CountLabel.Text = ''; Show-UiDetail; return }
    $kind = $script:Views[[string]$u.ViewBox.SelectedItem]
    if ($kind -eq 'population' -and $null -ne $s.Analysis) { $view = $s.Analysis.Target }
    elseif ($kind -eq 'errors' -and $null -ne $s.Analysis) { $view = $s.Analysis.ErrorRows() }
    else { $view = [Cwl.FilterEngine]::View($s.Load, $kind) }
    $u.RelatedLabel.Text = ''; $u.BackButton.Visible = $false
    Set-UiGrid $view
}

function Set-UiGrid {
    param([int[]]$View, [string]$Note = '', [int]$SelectSeq = -1)
    $u = $script:ui
    $u.Grid.Bind($u.Session.Load, $u.Session.Filter, $View, $u.Session.DisplayZone)
    $u.CountLabel.Text = "$(Format-CwlCount $View.Length) 件"
    if ($Note) { $u.RelatedLabel.Text = $Note; $u.BackButton.Visible = $true }
    Update-UiResultLayout
    if ($View.Length -gt 0) {
        $at = if ($SelectSeq -ge 0) { [Math]::Max([int]0, [Array]::IndexOf($View, $SelectSeq)) } else { 0 }
        $first = @($u.Grid.Columns | Where-Object { $_.Visible } | Sort-Object DisplayIndex)[0]
        $u.Grid.CurrentCell = $u.Grid.Rows[$at].Cells[$first.Index]
        if ($at -gt 5) { $u.Grid.FirstDisplayedScrollingRowIndex = $at - 5 }
    }
    Show-UiDetail
}

function Show-UiDetail {
    <# 選択行の全文と属性。検索に一致した箇所を反転表示する。 #>
    $u = $script:ui
    $r = if ($null -ne $u.Grid.CurrentRow) { $u.Grid.RecordAt($u.Grid.CurrentRow.Index) } else { $null }
    $u.AttrGrid.Rows.Clear()
    if ($null -eq $r) { $u.DetailBox.Clear(); return }
    $text = $r.Message -replace "`r`n", "`n"
    $cut = $text.Length -gt 200000
    if ($cut) { $text = [Cwl.Text]::Left($text, 200000) }
    $u.DetailBox.SuspendLayout()
    $u.DetailBox.Text = $text
    foreach ($m in $u.Grid.FindMatches($text, 200)) { $u.DetailBox.Select($m.Key, $m.Value); $u.DetailBox.SelectionBackColor = [Cwl.MonoTheme]::Dark; $u.DetailBox.SelectionColor = [Drawing.Color]::White }
    $u.DetailBox.Select(0, 0); $u.DetailBox.ScrollToCaret(); $u.DetailBox.ResumeLayout()
    $s = $u.Session; $clock = New-Object Cwl.DisplayClock $s.DisplayZone; $store = $s.Load.Store
    $rows = New-Object 'System.Collections.Generic.List[object]'
    $rows.Add(@('日時', $(if ($r.HasTime) { "$($clock.Format($r.Index.UtcTicks)) ($([Cwl.DisplayClock]::Label($s.DisplayZone)))" } else { '(解析できません)' })))
    $rows.Add(@('ログレベル', "$($r.Level) — 判定根拠: $($store.LevelBasis[$r.Index.LevelBasis])")); $rows.Add(@('区分', [Cwl.RowSource]::DispositionLabel($r.Index.Disposition)))
    $rows.Add(@('元の位置', "$($r.File.Name) レコード $($r.Index.RecordNo) (行 $($r.LineNo))"))
    foreach ($p in @('ロググループ', $r.Source.Group), @('ログストリーム', $r.Source.Stream), @('コンテナ', $r.Source.Container), @('タスク ID', $r.Source.Task), @('スレッド', $r.Thread)) { if ($p[1]) { $rows.Add($p) } }
    for ($i = 0; $i -lt $store.Rules.IdRules.Count; $i++) { if ($r.Ids[$i]) { $rows.Add(@($store.Rules.IdRules[$i].Name, $r.Ids[$i])) } }
    if ($r.Index.HttpStatus) { $rows.Add(@('HTTP ステータス', "$($r.Index.HttpStatus)")) }
    if ($r.Index.DupKind) { $rows.Add(@('重複候補', [Cwl.RowSource]::DuplicateLabel($r.Index.DupKind))) }
    for ($i = 0; $i -lt $r.Fields.Length; $i++) { if ($i -ne $r.File.ColMessage -and $r.Fields[$i]) { $rows.Add(@("列: $($r.File.ColumnNames[$i])", [Cwl.LogGridView]::OneLine($r.Fields[$i], 2000))) } }
    $json = New-Object Cwl.JsonDocument
    $parsedJson = $false
    $msg = $r.Message
    if (-not [string]::IsNullOrEmpty($msg)) {
        $st = 0; while ($st -lt $msg.Length -and [char]::IsWhiteSpace($msg[$st])) { $st++ }
        if ($st -lt $msg.Length -and $msg[$st] -eq '{' -and $json.TryParseWhole($msg, $st)) { $parsedJson = $true }
        else {
            $b = $msg.IndexOf('{"', [StringComparison]::Ordinal)
            if ($b -ge 0 -and $json.TryParse($msg, $b)) { $parsedJson = $true }
            else {
                $b = $msg.IndexOf('{')
                if ($b -ge 0 -and $json.TryParse($msg, $b)) { $parsedJson = $true }
            }
        }
    }
    if ($parsedJson) { $json.ExpandNested(); foreach ($j in ($json.Fields | Select-Object -First 200)) { $rows.Add(@("JSON: $($j.Key)", [Cwl.LogGridView]::OneLine($j.Value, 2000))) } }
    foreach ($x in $rows) { [void]$u.AttrGrid.Rows.Add([object[]]$x) }
    if ($cut) { Add-UiLog '選択したログが長いため、画面には先頭の 200,000 文字だけを表示しています。' 'WARN' }
}

function Update-UiAnalysis {
    <# 分析結果の要点とエラーの種類別ランキング。 #>
    $u = $script:ui; $s = $u.Session
    $u.ErrorGrid.Rows.Clear()
    if ($null -eq $s -or $null -eq $s.Analysis) { $u.FindingBox.Text = '分析を実行すると、要点を表示します。'; return }
    $fd = Get-CwlFindings $s
    $lines = @('【概要】') + @($fd.Overview) + @('', '【観測事項】') + @($fd.Observations | ForEach-Object { "・$_" }) + @('', '【次に確認すること】') + @($fd.FollowUps | ForEach-Object { "・$_" }) + @('', '【分析上の制約】') + @($fd.Limits | ForEach-Object { "・$_" })
    $u.FindingBox.Lines = [string[]]$lines
    $u.FindingBox.Select(0, 0)
    $clock = New-Object Cwl.DisplayClock $s.DisplayZone
    foreach ($e in $s.Analysis.Errors) { $i = $u.ErrorGrid.Rows.Add([object[]]@("$($e.Rank)", (Format-CwlCount $e.Count), $e.LevelLabel, $e.Normalized, $e.ExceptionClass, $e.DeepestCause, $(if ($e.First -ne [long]::MaxValue) { $clock.Format($e.First) } else { '' }), $(if ($e.First -ne [long]::MaxValue) { $clock.Format($e.Last) } else { '' }))); $u.ErrorGrid.Rows[$i].Tag = $e.FirstSeq }
}

function Update-UiStreams {
    <# ログストリームの一覧。チェックを外したストリームは除外する。 #>
    $u = $script:ui
    $names = New-Object 'System.Collections.Generic.SortedDictionary[string,long]' ([StringComparer]::Ordinal)
    if ($null -ne $u.Session -and $null -ne $u.Session.Load) { foreach ($x in $u.Session.Load.Store.Sources) { if ($x.Stream) { $names[$x.Stream] = 0 } } }
    foreach ($h in $u.HiddenStreams) { $names[$h] = 0 }
    if ($null -ne $u.Session -and $null -ne $u.Session.Analysis) { foreach ($e in $u.Session.Analysis.Streams) { if ($e.Name) { $names[$e.Name] = $e.Total } } }
    $filter = $u.StreamFilterBox.Text.Trim()
    $u.Updating = $true
    $u.StreamList.BeginUpdate(); $u.StreamList.Items.Clear()
    $total = 0
    foreach ($n in $names.Keys) {
        if ($filter -and $n.IndexOf($filter, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
        $total++; if ($total -gt 5000) { break }
        $item = New-Object Windows.Forms.ListViewItem $n; [void]$item.SubItems.Add((Format-CwlCount $names[$n])); $item.Checked = -not $u.HiddenStreams.Contains($n)
        [void]$u.StreamList.Items.Add($item)
    }
    $u.StreamList.EndUpdate(); $u.Updating = $false
    $u.StreamLabel.Text = "$(Format-CwlCount $names.Count) 本$(if ($u.HiddenStreams.Count) { " / 非表示 $($u.HiddenStreams.Count) 本" })$(if ($total -gt 5000) { ' (先頭の 5,000 本を表示)' })"
}

function Start-UiSort {
    param([int]$ColumnIndex)
    $u = $script:ui
    if ($null -ne $u.Job -or $u.Grid.View.Length -lt 2) { return }
    $col = $u.Grid.Columns[$ColumnIndex]
    $u.SortDescending = $col.HeaderCell.SortGlyphDirection -eq 'Ascending'
    $u.SortColumn = $ColumnIndex
    [void](Start-UiJob '並べ替え' 'param($Load, $View, $Key, $Desc, $Zone, $Progress) , [Cwl.LogGridView]::SortView($Load, $View, $Key, $Desc, $Zone, $Progress)' @{ Load = $u.Session.Load; View = $u.Grid.View; Key = $col.Name; Desc = $u.SortDescending; Zone = $u.Session.DisplayZone; Progress = $u.Progress } {
            param($r)
            $u = $script:ui
            $u.Grid.Reorder([int[]]$r[0])
            foreach ($c in $u.Grid.Columns) { $c.HeaderCell.SortGlyphDirection = 'None' }
            $u.Grid.Columns[$u.SortColumn].HeaderCell.SortGlyphDirection = if ($u.SortDescending) { 'Descending' } else { 'Ascending' }
            Show-UiDetail
        } -Silent)
}

function Show-UiRelated {
    <# 選択行と同じ識別子を持つログ。 #>
    param([int]$IdIndex)
    $u = $script:ui
    if ($null -eq $u.Grid.CurrentRow -or $null -ne $u.Job) { return }
    $r = $u.Grid.RecordAt($u.Grid.CurrentRow.Index); $value = $r.Ids[$IdIndex]; $name = $u.Session.Load.Store.Rules.IdRules[$IdIndex].Name
    if (-not $value) { [void](Show-UiMessage "選択したログには $name がありません。"); return }
    $u.RelatedSeq = $r.Seq; $u.RelatedText = "関連ログ: $name = $value"
    [void](Start-UiJob '関連ログの抽出' 'param($Load, $Index, $Value, $Progress) , [Cwl.CorrelationAnalyzer]::Related($Load, $Index, $Value, $Progress)' @{ Load = $u.Session.Load; Index = $IdIndex; Value = $value; Progress = $u.Progress } { param($x) Set-UiGrid ([int[]]$x[0]) $script:ui.RelatedText $script:ui.RelatedSeq })
}

function Show-UiAround {
    <# 選択行の前後の時刻のログ。因果関係を示すものではない。 #>
    param([double]$Seconds)
    $u = $script:ui
    if ($null -eq $u.Grid.CurrentRow) { return }
    $r = $u.Grid.RecordAt($u.Grid.CurrentRow.Index)
    if (-not $r.HasTime) { [void](Show-UiMessage '選択したログの日時を解析できないため、前後のログを抽出できません。'); return }
    $view = [Cwl.CorrelationAnalyzer]::Around($u.Session.Load.Store, [Cwl.FilterEngine]::View($u.Session.Load, 'population'), $r.Index.UtcTicks, $Seconds)
    Set-UiGrid $view "選択したログの前後 $(Format-CwlDuration $Seconds)のログ (時刻の近さだけで抽出)" $r.Seq
}

function Copy-UiRows {
    param([switch]$MessageOnly)
    $u = $script:ui
    $rows = @($u.Grid.SelectedRows | ForEach-Object { $_.Index } | Sort-Object | Select-Object -First 5000)
    if ($rows.Count -eq 0) { return }
    $clock = New-Object Cwl.DisplayClock $u.Session.DisplayZone; $sb = New-Object Text.StringBuilder
    foreach ($i in $rows) { $r = $u.Grid.RecordAt($i); if ($MessageOnly) { [void]$sb.AppendLine($r.Message.TrimEnd()) } else { [void]$sb.AppendLine((@($clock.Format($r.Index.UtcTicks), "$($r.Level)", $r.Source.Stream, $r.File.Name, "$($r.Index.RecordNo)", $r.Message.TrimEnd()) -join "`t")) } }
    try { [Windows.Forms.Clipboard]::SetText($sb.ToString()); Add-UiLog "$($rows.Count) 行をコピーしました。" } catch { Add-UiLog 'クリップボードを使用できませんでした。' 'WARN' }
}

function Start-UiExport {
    <# CsvOnly は、Excel がない環境や、一覧だけが必要な場合に使う。 #>
    param([switch]$CsvOnly)
    $u = $script:ui
    if ($null -ne $u.Job) { return }
    if ($null -eq $u.Session -or $null -eq $u.Session.Analysis) { [void](Show-UiMessage '先に分析を実行してください。'); return }
    $c = Read-UiConfig; if ($null -eq $c) { return }
    if (-not $u.OutputPath) { [void](Show-UiMessage '出力先のフォルダーを指定してください。'); return }
    # 出力に関する設定だけを反映する。検索条件などを変更した場合は、分析をやり直すまで資料には反映しない。
    foreach ($k in 'report', 'masking', 'excel', 'csv') { $u.Session.Config[$k] = $c[$k] }
    $u.Log.Masker = Get-CwlSessionMasker $u.Session
    $u.Session.StartedAt = Get-Date
    Add-UiLog $(if ($CsvOnly) { 'CSV の出力を開始しました。' } else { 'Excel 資料の作成を開始しました。' })
    $csvJob = 'param($Session, $Dir) $base = Get-CwlOutputPath $Session $Dir; $f = Export-CwlCsv -Session $Session -Rows $null -Key "matched" -Seqs ([Cwl.FilterEngine]::View($Session.Load, "displayed")) -BasePath $base; $m = Write-CwlManifest $Session @($f) ([IO.Path]::ChangeExtension($f, $null).TrimEnd(".")); [pscustomobject]@{ Files = @($f); Notices = @(); Manifest = $m }'
    $excelJob = 'param($Session, $Dir) $r = Export-CwlExcel $Session $Dir; $files = New-Object "System.Collections.Generic.List[string]"; $files.AddRange([string[]]$r.Files); if ($Session.Config.csv.displayed -and $r.CsvKeys -notcontains "matched") { $files.Add((Export-CwlCsv -Session $Session -Rows $null -Key "matched" -Seqs ([Cwl.FilterEngine]::View($Session.Load, "displayed")) -BasePath $r.Files[0])) }; $m = Write-CwlManifest $Session $files.ToArray() ([IO.Path]::ChangeExtension($r.Files[0], $null).TrimEnd(".")); [pscustomobject]@{ Files = $files.ToArray(); Notices = $r.Notices; Manifest = $m }'
    [void](Start-UiJob $(if ($CsvOnly) { 'CSV 出力' } else { 'Excel 出力' }) $(if ($CsvOnly) { $csvJob } else { $excelJob }) @{ Session = $u.Session; Dir = $u.OutputPath } {
            param($r)
            $u = $script:ui; $x = $r[$r.Count - 1]
            $u.LastFiles = $x.Files
            foreach ($f in $x.Files) { Add-UiLog "出力: $f" }
            foreach ($n in $x.Notices) { Add-UiLog $n 'WARN' }
            if ((Show-UiMessage "ファイルを作成しました。`r`n`r`n$($x.Files -join "`r`n")`r`n`r`n出力先のフォルダーを開きますか?" 'Question' 'YesNo') -eq 'Yes' -and -not $u.TestMode) { Open-UiFolder }
        })
}

function Open-UiFolder { $p = $script:ui.FolderBox.Text.Trim(); if ($p -and (Test-Path -LiteralPath $p -PathType Container)) { Start-Process -FilePath explorer.exe -ArgumentList ('"{0}"' -f $p) } else { [void](Show-UiMessage '出力先のフォルダーがまだありません。') } }

function Test-UiRegex {
    <# 選択中の条件の正規表現を、選択行のログで試す。 #>
    $u = $script:ui
    $row = $u.SearchGrid.CurrentRow
    if ($null -eq $row -or $row.Cells['mode'].Value -ne '正規表現' -or -not $row.Cells['value'].Value) { [void](Show-UiMessage '一致方法が「正規表現」の条件を選択してください。'); return }
    [void]$u.SearchGrid.EndEdit()
    $pattern = [string]$row.Cells['value'].Value
    try {
        [Cwl.SearchExpression]::CheckRegex($pattern)
        $o = [Text.RegularExpressions.RegexOptions]::CultureInvariant
        if (-not $row.Cells['case'].Value) { $o = $o -bor [Text.RegularExpressions.RegexOptions]::IgnoreCase }
        if ($u.MultilineBox.Checked) { $o = $o -bor [Text.RegularExpressions.RegexOptions]::Multiline }
        if ($u.SinglelineBox.Checked) { $o = $o -bor [Text.RegularExpressions.RegexOptions]::Singleline }
        $re = New-Object Text.RegularExpressions.Regex $pattern, $o, ([TimeSpan]::FromMilliseconds([int]$u.TimeoutBox.Value))
        $r = if ($null -ne $u.Grid.CurrentRow) { $u.Grid.RecordAt($u.Grid.CurrentRow.Index) } else { $null }
        if ($null -eq $r) { [void](Show-UiMessage '正規表現は正しい書式です。ログを選択すると、そのログで一致するかを確認できます。'); return }
        $m = $re.Match($r.Message)
        if (-not $m.Success) { [void](Show-UiMessage '正規表現は正しい書式ですが、選択中のログには一致しません。'); return }
        $t = "一致しました ($($re.Matches($r.Message).Count) か所)。`r`n最初の一致: $([Cwl.Text]::Ellipsis($m.Value, 300))"
        foreach ($n in $re.GetGroupNames()) { if ($n -ne '0' -and $m.Groups[$n].Success) { $t += "`r`nグループ $n = $([Cwl.Text]::Ellipsis($m.Groups[$n].Value, 200))" } }
        [void](Show-UiMessage $t)
    }
    catch [Text.RegularExpressions.RegexMatchTimeoutException] { [void](Show-UiMessage '制限時間内に照合が終わりませんでした。「(a+)+」のような入れ子の繰り返しを避けてください。' 'Warning') }
    catch { [void](Show-UiMessage (Get-CwlErrorInfo $_).Message 'Warning') }
}

# ======================================================================== 画面の組み立て

function New-UiFileTab {
    $u = $script:ui
    $u.FileList = New-Ui ListView @{ View = 'Details'; FullRowSelect = $true; HideSelection = $false; MultiSelect = $true; Dock = 'Fill'; ShowItemToolTips = $true; BorderStyle = 'FixedSingle' }
    foreach ($c in @('ファイル名', 190), @('形式', 80), @('サイズ', 75), @('試験ラベル', 90)) { [void]$u.FileList.Columns.Add($c[0], (Get-UiScaled $c[1])) }
    $u.FileList.Add_SelectedIndexChanged({ if (-not $script:ui.Updating) { Show-UiFileDetail } })
    $u.RecurseBox = New-Ui CheckBox @{ Text = 'サブフォルダーも対象'; AutoSize = $true; Margin = '6,7,3,3' }
    $add = New-UiButton 'CSV を追加…' { $d = New-Object Windows.Forms.OpenFileDialog; $d.Multiselect = $true; $d.Filter = 'CSV / TSV (*.csv;*.tsv;*.txt)|*.csv;*.tsv;*.txt|すべてのファイル (*.*)|*.*'; if ($d.ShowDialog($script:ui.Form) -eq 'OK') { Add-UiFiles $d.FileNames } } -Tip '分析する CSV ファイルを選びます (Ctrl+O)'
    $u.AddButton = $add
    $folder = New-UiButton 'フォルダーを追加…' { $d = New-Object Windows.Forms.FolderBrowserDialog; $d.Description = 'CSV を含むフォルダーを選択してください'; if ($d.ShowDialog($script:ui.Form) -eq 'OK') { Add-UiFiles @($d.SelectedPath) } }
    $del = New-UiButton '選択を外す' { $u = $script:ui; $idx = @($u.FileList.SelectedIndices | Sort-Object -Descending); foreach ($i in $idx) { $u.Files.RemoveAt($i) }; if ($idx.Count) { $u.NeedLoad = $true; Update-UiFiles } } -Tip '一覧から外します。元のファイルは削除しません'
    $clr = New-UiButton 'すべて外す' { $script:ui.Files.Clear(); $script:ui.NeedLoad = $true; Update-UiFiles }
    $u.FormatBox = New-Ui TextBox @{ Multiline = $true; ReadOnly = $true; ScrollBars = 'Vertical'; Dock = 'Fill'; BackColor = 'White'; BorderStyle = 'FixedSingle' }
    return New-UiTable @(@('AutoSize', 0), @('Percent', 48), @('AutoSize', 0), @('Percent', 52)) @((New-UiFlow @($add, $folder, $del, $clr, $u.RecurseBox) 'Fill'), $u.FileList, (New-UiLabel 'CSV 形式の判定結果' -Bold), $u.FormatBox)
}

function New-UiMapTab {
    $u = $script:ui
    $u.MapFileBox = New-Ui ComboBox @{ DropDownStyle = 'DropDownList'; Width = 330 }
    $u.MapFileBox.Add_SelectedIndexChanged({ $u = $script:ui; if ($u.Updating -or $u.MapFileBox.SelectedIndex -lt 0) { return }; $u.FileList.SelectedIndices.Clear(); $u.FileList.Items[$u.MapFileBox.SelectedIndex].Selected = $true })
    $u.MapChoices = @{
        encoding = [ordered]@{ '自動判定' = 'auto'; 'UTF-8' = 'utf-8'; 'Shift_JIS / CP932' = 'cp932'; 'UTF-16 LE' = 'utf-16le'; 'UTF-16 BE' = 'utf-16be' }; delimiter = [ordered]@{ '自動判定' = 'auto'; 'カンマ' = 'comma'; 'タブ' = 'tab'; 'セミコロン' = 'semicolon'; 'パイプ' = 'pipe' }
        hasHeader = [ordered]@{ '自動判定' = 'auto'; 'あり' = 'true'; 'なし' = 'false' }; kind = [ordered]@{ '自動判定' = 'auto'; 'ログ' = 'log'; '集計済みの結果' = 'aggregate' }; epochUnit = [ordered]@{ '自動判定' = 'auto'; '秒' = 'Seconds'; 'ミリ秒' = 'Milliseconds'; 'マイクロ秒' = 'Microseconds'; 'ナノ秒' = 'Nanoseconds' }
    }
    $u.MapCombos = @{}
    $grid = New-Ui TableLayoutPanel @{ ColumnCount = 4; AutoSize = $true; Dock = 'Fill'; Margin = '0,0,0,0' }
    $i = 0
    foreach ($p in @('文字コード', 'encoding'), @('区切り文字', 'delimiter'), @('ヘッダー行', 'hasHeader'), @('データの種別', 'kind'), @('Epoch の単位', 'epochUnit')) {
        $cb = New-Ui ComboBox @{ DropDownStyle = 'DropDownList'; Width = 130 }; [void]$cb.Items.AddRange([object[]]@($u.MapChoices[$p[1]].Keys)); $cb.SelectedIndex = 0; $u.MapCombos[$p[1]] = $cb
        $grid.Controls.Add((New-UiLabel $p[0]), ($i % 2) * 2, [Math]::Floor($i / 2)); $grid.Controls.Add($cb, ($i % 2) * 2 + 1, [Math]::Floor($i / 2)); $i++
    }
    $u.LabelBox = New-Ui TextBox @{ Width = 130 }; $grid.Controls.Add((New-UiLabel '試験ラベル'), 2, 2); $grid.Controls.Add($u.LabelBox, 3, 2)
    $u.TsFormatBox = New-Ui TextBox @{ Width = 130 }; $grid.Controls.Add((New-UiLabel '日時の書式'), 0, 3); $grid.Controls.Add($u.TsFormatBox, 1, 3)
    $u.Tip.SetToolTip($u.TsFormatBox, '自動で解析できない日時の書式を指定します (例: MM/dd/yyyy HH:mm:ss)')
    $u.Tip.SetToolTip($u.LabelBox, '同じラベルのファイルをまとめて、試験ごとに比較します')
    $u.MapGrid = New-UiGrid @(@('role', '項目', 'text', 120), @('column', 'CSV の列', 'combo', 140, @('(なし)')), @('sample', '値の例', 'text', 0)); $u.MapGrid.Dock = 'Fill'
    $u.MapGrid.Columns['role'].ReadOnly = $true; $u.MapGrid.Columns['sample'].ReadOnly = $true
    $u.MetricGrid = New-UiGrid @(@('use', '分析', 'check', 45), @('name', '数値の列', 'text', 0), @('unit', '単位', 'combo', 100, @('ms', 's', 'us', 'ns', '換算しない'))); $u.MetricGrid.Dock = 'Fill'; $u.MetricGrid.Columns['name'].ReadOnly = $true
    $u.ApplyAllBox = New-Ui CheckBox @{ Text = '列構成が同じ他のファイルにも適用'; AutoSize = $true; Margin = '6,7,3,3'; Checked = $true }
    $buttons = New-UiFlow @((New-UiButton '変更を適用' { Save-UiMapping } -Primary), (New-UiButton '自動判定に戻す' { Reset-UiMapping }), $u.ApplyAllBox) 'Fill'
    return New-UiTable @(@('AutoSize', 0), @('AutoSize', 0), @('Percent', 66), @('AutoSize', 0), @('Percent', 34), @('AutoSize', 0)) @((New-UiFlow @((New-UiLabel '対象ファイル' -Bold), $u.MapFileBox) 'Fill'), $grid, $u.MapGrid, (New-UiLabel '性能分析の対象にする数値の列' -Bold), $u.MetricGrid, $buttons)
}

function New-UiSearchTab {
    $u = $script:ui
    $u.SearchGrid = New-UiGrid @(@('on', '有効', 'check', 38), @('group', '組', 'combo', 42, @('1', '2', '3', '4', '5', '6', '7', '8', '9')), @('not', 'NOT', 'check', 38), @('field', '対象列', 'combo', 88, @('全列')), @('mode', '一致方法', 'combo', 82, $script:ModeNames), @('value', '検索文字列', 'text', 0), @('case', 'Aa', 'check', 32)); $u.SearchGrid.Dock = 'Fill'
    $u.SearchGrid.Columns['case'].ToolTipText = '大文字・小文字を区別する'; $u.SearchGrid.Columns['group'].ToolTipText = '同じ組の条件を 1 つのまとまりとして扱います'
    $u.WithinBox = New-Ui ComboBox @{ DropDownStyle = 'DropDownList'; Width = 150 }; [void]$u.WithinBox.Items.AddRange([object[]]@('いずれか (OR)', 'すべて (AND)'))
    $u.BetweenBox = New-Ui ComboBox @{ DropDownStyle = 'DropDownList'; Width = 150 }; [void]$u.BetweenBox.Items.AddRange([object[]]@('すべての組 (AND)', 'いずれかの組 (OR)'))
    $u.ExpressionBox = New-Ui TextBox @{ Multiline = $true; Height = 62; Dock = 'Fill'; ScrollBars = 'Vertical'; AcceptsReturn = $true }
    $u.ExprCaseBox = New-Ui CheckBox @{ Text = '条件式で大文字・小文字を区別'; AutoSize = $true; Margin = '3,5,3,3' }
    $u.MultilineBox = New-Ui CheckBox @{ Text = '複数行モード (^ $ が各行に一致)'; AutoSize = $true; Margin = '3,5,3,3' }; $u.SinglelineBox = New-Ui CheckBox @{ Text = '単一行モード (. が改行にも一致)'; AutoSize = $true; Margin = '3,5,3,3' }
    $u.TimeoutBox = New-Ui NumericUpDown @{ Minimum = 10; Maximum = 60000; Value = 1000; Increment = 100; Width = 75 }
    $buttons = New-UiFlow @((New-UiButton '条件を追加' { Add-UiCondition; $g = $script:ui.SearchGrid; $g.CurrentCell = $g.Rows[$g.Rows.Count - 1].Cells['value'] }), (New-UiButton '選択した条件を削除' { $g = $script:ui.SearchGrid; if ($null -ne $g.CurrentRow) { $g.Rows.Remove($g.CurrentRow) } }), (New-UiButton 'すべて削除' { $script:ui.SearchGrid.Rows.Clear(); Add-UiCondition; $script:ui.ExpressionBox.Clear() }), (New-UiButton '正規表現を試す' { Test-UiRegex } -Tip '選択中の条件を、一覧で選択しているログに当てはめて確認します')) 'Fill'
    $join = New-UiFlow @((New-UiLabel '組の中:'), $u.WithinBox, (New-UiLabel '組と組:'), $u.BetweenBox) 'Fill'
    $rows = @(@('AutoSize', 0), @('Percent', 100), @('AutoSize', 0), @('AutoSize', 0), @('AutoSize', 0), @('Absolute', 66), @('AutoSize', 0), @('AutoSize', 0), @('AutoSize', 0))
    return New-UiTable $rows @((New-UiLabel '検索条件' -Bold), $u.SearchGrid, $buttons, $join, (New-UiLabel "条件式 (上の条件と併用した場合は、両方を満たすもの)`n例: (ERROR OR FATAL) AND (Timeout OR Exception) NOT HealthCheck"), $u.ExpressionBox, $u.ExprCaseBox, (New-UiLabel '正規表現' -Bold),
        (New-UiFlow @($u.MultilineBox, $u.SinglelineBox, (New-UiLabel '制限時間 (ミリ秒)'), $u.TimeoutBox) 'Fill'))
}

function New-UiExcludeTab {
    $u = $script:ui
    $u.ExcludeGrid = New-UiGrid @(@('on', '有効', 'check', 38), @('name', '名称', 'text', 90), @('field', '対象列', 'combo', 85, @('全列')), @('mode', '一致方法', 'combo', 82, (@($script:ModeNames[0..4]) + '条件式')), @('value', '除外する文字列', 'text', 0), @('case', 'Aa', 'check', 32)); $u.ExcludeGrid.Dock = 'Fill'
    $u.ExcludeOffBox = New-Ui CheckBox @{ Text = '除外条件を一時的に無効にする'; AutoSize = $true; Margin = '3,6,3,3' }
    $edit = New-UiFlow @((New-UiButton '条件を追加' { Add-UiExclude -Value ''; $g = $script:ui.ExcludeGrid; if ($g.Rows.Count) { $g.CurrentCell = $g.Rows[$g.Rows.Count - 1].Cells['value'] } }), (New-UiButton '選択した条件を削除' { $g = $script:ui.ExcludeGrid; if ($null -ne $g.CurrentRow) { $g.Rows.Remove($g.CurrentRow) } }), (New-UiButton 'すべて削除' { $script:ui.ExcludeGrid.Rows.Clear() })) 'Fill'
    $presets = New-UiFlow @((New-UiButton 'ヘルスチェックを除外' { Add-UiExclude -Name 'ヘルスチェック' -Mode '正規表現' -Value 'ELB-HealthChecker|health[ _-]?check|/healthz?\b' }), (New-UiButton '監視のアクセスを除外' { Add-UiExclude -Name '監視' -Mode '正規表現' -Value 'Amazon-Route53-Health-Check|CloudWatchSynthetics|Zabbix|Datadog|Prometheus|Mackerel|New ?Relic|UptimeRobot|Pingdom|/actuator/|/metrics\b' }), (New-UiButton 'サイドカーのログを除外' { Add-UiExclude -Name 'サイドカー' -Field 'container' -Mode '正規表現' -Value 'cwagent|cloudwatch|adot|otel|xray|log[-_]?router' }), (New-UiButton 'GC ログを除外' { Add-UiExclude -Name 'GC ログ' -Mode '正規表現' -Value '\bGC\(\d+\)' })) 'Fill'
    return New-UiTable @(@('AutoSize', 0), @('Percent', 100), @('AutoSize', 0), @('AutoSize', 0), @('AutoSize', 0)) @((New-UiLabel '除外条件 (表示対象から外すだけで、元のデータは変更しません)' -Bold), $u.ExcludeGrid, $edit, $presets, $u.ExcludeOffBox)
}

function New-UiTimeTab {
    $u = $script:ui
    $u.StartBox = New-Ui TextBox @{ Width = 210 }; $u.EndBox = New-Ui TextBox @{ Width = 210 }; $u.TodStartBox = New-Ui TextBox @{ Width = 90 }; $u.TodEndBox = New-Ui TextBox @{ Width = 90 }
    $u.EndInclusiveBox = New-Ui CheckBox @{ Text = '終了の時刻ちょうどのログを含める'; AutoSize = $true; Checked = $true; Margin = '3,4,3,3' }; $u.UnknownBox = New-Ui CheckBox @{ Text = '日時を解析できないログも対象に含める'; AutoSize = $true; Margin = '3,4,3,3' }
    $u.InputZones = [ordered]@{ '指定しない (情報がない日時は UTC と仮定)' = ''; 'UTC' = 'UTC'; 'JST (日本標準時)' = 'Tokyo Standard Time' }
    foreach ($z in [TimeZoneInfo]::GetSystemTimeZones()) { if ($z.Id -notin 'UTC', 'Tokyo Standard Time') { $u.InputZones[$z.DisplayName] = $z.Id } }
    $u.InputZoneBox = New-Ui ComboBox @{ DropDownStyle = 'DropDownList'; Width = 300 }; [void]$u.InputZoneBox.Items.AddRange([object[]]@($u.InputZones.Keys)); $u.InputZoneBox.SelectedIndex = 0
    $u.DisplayZoneBox = New-Ui ComboBox @{ DropDownStyle = 'DropDownList'; Width = 300; DisplayMember = 'DisplayName' }
    [void]$u.DisplayZoneBox.Items.Add([TimeZoneInfo]::FindSystemTimeZoneById('Tokyo Standard Time')); [void]$u.DisplayZoneBox.Items.Add([TimeZoneInfo]::Utc); foreach ($z in [TimeZoneInfo]::GetSystemTimeZones()) { if ($z.Id -notin 'UTC', 'Tokyo Standard Time') { [void]$u.DisplayZoneBox.Items.Add($z) } }
    $u.DisplayZoneBox.SelectedIndex = 0
    $u.LevelList = New-Ui CheckedListBox @{ CheckOnClick = $true; MultiColumn = $true; ColumnWidth = (Get-UiScaled 105); Height = 96; Dock = 'Fill'; BorderStyle = 'FixedSingle' }
    foreach ($i in 9..0) { [void]$u.LevelList.Items.Add([Cwl.Levels]::Name($i), $true) }
    $u.StreamList = New-Ui ListView @{ View = 'Details'; CheckBoxes = $true; FullRowSelect = $true; Dock = 'Fill'; BorderStyle = 'FixedSingle' }; [void]$u.StreamList.Columns.Add('ログストリーム (チェックを外すと非表示)', (Get-UiScaled 330)); [void]$u.StreamList.Columns.Add('件数', (Get-UiScaled 75), 'Right')
    $u.StreamList.Add_ItemChecked({ param($s, $e) $u = $script:ui; if ($u.Updating) { return }; if ($e.Item.Checked) { [void]$u.HiddenStreams.Remove($e.Item.Text) } else { [void]$u.HiddenStreams.Add($e.Item.Text) } })
    $u.StreamFilterBox = New-Ui TextBox @{ Width = 160 }; $u.StreamFilterBox.Add_TextChanged({ if (-not $script:ui.Updating) { Update-UiStreams } }); $u.StreamLabel = New-UiLabel '' -Muted
    $check = { param($on) foreach ($i in $script:ui.StreamList.Items) { $i.Checked = $on } }
    $g = New-Ui TableLayoutPanel @{ ColumnCount = 2; AutoSize = $true; Dock = 'Fill'; Margin = '0,0,0,0' }
    $r = 0
    foreach ($p in @('開始日時', $u.StartBox), @('終了日時', $u.EndBox), @('', (New-UiLabel '例: 2026-12-26 10:00:00 (日付だけなら終日)' -Muted)), @('', $u.EndInclusiveBox), @('時刻の範囲', (New-UiFlow @($u.TodStartBox, (New-UiLabel '～'), $u.TodEndBox, (New-UiLabel '22:00～06:00 も可' -Muted)) 'Fill')), @('', $u.UnknownBox), @('入力のタイムゾーン', $u.InputZoneBox), @('表示のタイムゾーン', $u.DisplayZoneBox)) { if ($p[0]) { $g.Controls.Add((New-UiLabel $p[0]), 0, $r) }; $g.Controls.Add($p[1], 1, $r); $r++ }
    $u.CheckAll = $check
    $rows = @(@('AutoSize', 0), @('AutoSize', 0), @('AutoSize', 0), @('Absolute', 100), @('AutoSize', 0), @('AutoSize', 0), @('Percent', 100))
    return New-UiTable $rows @((New-UiLabel '日時の範囲' -Bold), $g, (New-UiLabel 'ログレベル (チェックを外すと非表示)' -Bold), $u.LevelList, (New-UiLabel 'ログストリーム' -Bold),
        (New-UiFlow @((New-UiLabel '絞り込み'), $u.StreamFilterBox, (New-UiButton 'すべて表示' { & $script:ui.CheckAll $true }), (New-UiButton 'すべて非表示' { & $script:ui.CheckAll $false }), $u.StreamLabel) 'Fill'), $u.StreamList)
}

function New-UiOutputTab {
    $u = $script:ui
    $u.IntervalBox = New-Ui ComboBox @{ DropDownStyle = 'DropDown'; Width = 110 }; [void]$u.IntervalBox.Items.AddRange([object[]]@($script:Intervals.Keys)); $u.IntervalBox.Text = '自動'
    $u.TargetBox = New-Ui ComboBox @{ DropDownStyle = 'DropDownList'; Width = 330 }; [void]$u.TargetBox.Items.AddRange([object[]]@('日時範囲内の全ログ (検索条件に関係なく集計)', '検索に一致したログだけ')); $u.TargetBox.SelectedIndex = 0
    $u.ThresholdBox = New-Ui NumericUpDown @{ Minimum = 0; Maximum = 1e12; Value = 0; Increment = 100; Width = 90; ThousandsSeparator = $true }; $u.Tip.SetToolTip($u.ThresholdBox, '処理時間などがこの値を超えた件数と割合を算出します。0 の場合は算出しません')
    $u.DedupBox = New-Ui ComboBox @{ DropDownStyle = 'DropDownList'; Width = 330 }; [void]$u.DedupBox.Items.AddRange([object[]]@('検出のみ (除外しない)', 'イベント ID が一致するものを除外', '別ファイル間で内容が一致するものも除外', '同一ファイル内の繰り返しも含めて除外')); $u.DedupBox.SelectedIndex = 0
    $u.CorrBox = New-Ui TextBox @{ Width = 330 }; $u.CorrTimeBox = New-Ui TextBox @{ Width = 200 }; $u.WindowBox = New-Ui NumericUpDown @{ Minimum = 0; Maximum = ([DateTime]::MaxValue.Ticks / [TimeSpan]::TicksPerSecond); Value = 60; Width = 70 }
    foreach ($k in 'TitleBox', 'AuthorBox', 'OrgBox', 'ClassBox', 'FileNameBox', 'FolderBox') { $u[$k] = New-Ui TextBox @{ Width = 330 } }
    $u.FolderBox.Width = 250; $u.Tip.SetToolTip($u.FileNameBox, '空欄の場合は日時から自動で付けます。同じ名前のファイルがあれば番号を付け、上書きしません'); $u.Tip.SetToolTip($u.ClassBox, '表紙に表示する区分 (例: 社外秘)')
    $u.MaskBox = New-Ui CheckBox @{ Text = 'マスキングを適用 (IP アドレス・メール・認証情報など)'; AutoSize = $true; Margin = '3,4,3,3' }; $u.MaskNumberBox = New-Ui CheckBox @{ Text = '同じ値に同じ番号を付ける ([IP-1] など)'; AutoSize = $true; Margin = '3,4,3,3' }
    $u.MaskCustomBox = New-Ui TextBox @{ Multiline = $true; Width = 330; Height = 44; ScrollBars = 'Vertical' }; $u.Tip.SetToolTip($u.MaskCustomBox, '追加で伏せる内容を、正規表現で 1 行に 1 つ指定します')
    $u.CsvBox = New-Ui CheckBox @{ Text = '検索結果を CSV でも出力'; AutoSize = $true; Margin = '3,4,3,3' }
    $u.SheetGrid = New-UiGrid @(@('name', 'シート', 'text', 0), @('mode', '出力', 'combo', 100, @('表示', '非表示', '出力しない'))); $u.SheetGrid.Dock = 'Fill'; $u.SheetGrid.Columns['name'].ReadOnly = $true
    foreach ($k in $script:SheetLabels.Keys) { $r = $u.SheetGrid.Rows[$u.SheetGrid.Rows.Add()]; $r.Tag = $k; $r.Cells['name'].Value = $script:SheetLabels[$k]; $r.Cells['mode'].Value = '表示' }
    $g = New-Ui TableLayoutPanel @{ ColumnCount = 2; AutoSize = $true; Dock = 'Fill'; Margin = '0,0,0,0' }
    $r = 0
    foreach ($p in @('集計間隔', (New-UiFlow @($u.IntervalBox, (New-UiLabel '  時間の閾値 (ミリ秒)'), $u.ThresholdBox) 'Fill')), @('集計対象', $u.TargetBox), @('重複の扱い', $u.DedupBox), @('関連付ける ID', $u.CorrBox), @('基準時刻', (New-UiFlow @($u.CorrTimeBox, (New-UiLabel '前後 (秒)'), $u.WindowBox) 'Fill')), @('資料の名称', $u.TitleBox), @('作成者', $u.AuthorBox), @('所属', $u.OrgBox), @('資料の区分', $u.ClassBox), @('ファイル名', $u.FileNameBox), @('出力先', (New-UiFlow @($u.FolderBox, (New-UiButton '参照…' { $d = New-Object Windows.Forms.FolderBrowserDialog; $d.SelectedPath = $script:ui.FolderBox.Text; if ($d.ShowDialog($script:ui.Form) -eq 'OK') { $script:ui.FolderBox.Text = $d.SelectedPath } })) 'Fill')), @('提出用', $u.MaskBox), @('', $u.MaskNumberBox), @('追加で伏せる', $u.MaskCustomBox), @('CSV', $u.CsvBox)) { if ($p[0]) { $g.Controls.Add((New-UiLabel $p[0]), 0, $r) }; $g.Controls.Add($p[1], 1, $r); $r++ }
    $u.SheetGrid.MinimumSize = New-Object Drawing.Size 0, 150
    return New-UiTable @(@('AutoSize', 0), @('AutoSize', 0), @('Percent', 100)) @($g, (New-UiLabel 'Excel のシート' -Bold), $u.SheetGrid)
}

function New-UiResultPanel {
    $u = $script:ui
    # ---- 件数サマリー
    $u.Kpi = [ordered]@{}
    $kpi = New-Ui TableLayoutPanel @{ Dock = 'Fill'; ColumnCount = 1; RowCount = 12; BackColor = [Cwl.MonoTheme]::Light; Margin = '0,0,0,4'; Padding = '4,3,4,3' }
    $u.KpiPanel = $kpi; $u.KpiCells = New-Object 'System.Collections.Generic.List[object]'; $u.KpiNotes = @{}
    $i = 0
    foreach ($p in @('total', '総件数', '読み込んだレコードの総数'), @('valid', '有効', '解析できたレコード'), @('bad', '解析不能', 'CSV として解釈できない、または列数が一致しないレコード'), @('matched', '検索一致', '日時範囲内で検索条件に一致した件数'), @('unmatched', '検索不一致', '日時範囲内で検索条件に一致しなかった件数'), @('rate', '検索一致率', '検索一致 ÷ 日時範囲内の件数'),
        @('out', '日時範囲外', '日時の条件に合わない件数 (日時不明による対象外を含む)'), @('dup', '重複除外', '重複として対象から外した件数'), @('excluded', '除外', '検索に一致し、除外条件に該当した件数'), @('shown', '最終表示', '検索一致 − 除外'), @('error', 'ERROR 系', '集計対象のうち ERROR / CRITICAL / FATAL の件数'), @('time', '処理時間', '読み込み・検索・分析の合計')) {
        $cell = New-Ui TableLayoutPanel @{ Dock = 'Fill'; ColumnCount = 2; RowCount = 1; Margin = '2,0,8,0' }
        [void]$cell.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle 'AutoSize')); [void]$cell.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle 'Percent', 100)); [void]$cell.RowStyles.Add((New-Object Windows.Forms.RowStyle 'Percent', 100))
        $l = New-Ui Label @{ Text = $p[1]; AutoSize = $true; Anchor = 'Left'; ForeColor = [Cwl.MonoTheme]::Muted; Font = $u.SmallFont; Margin = '0,0,2,0' }
        $v = New-Ui Label @{ Text = '-'; Dock = 'Fill'; TextAlign = 'MiddleRight'; Font = $u.KpiFont; Margin = '0,0,0,0'; AutoEllipsis = $true }
        $v.Add_TextChanged({ Update-UiResultLayout })
        $u.Tip.SetToolTip($l, $p[2]); $u.KpiNotes[$p[0]] = $p[2]; $u.KpiCells.Add($cell)
        $cell.Controls.Add($l, 0, 0); $cell.Controls.Add($v, 1, 0); $u.Kpi[$p[0]] = $v; $kpi.Controls.Add($cell, 0, $i); $i++
    }
    # ---- 表示の切り替え
    $u.ViewBox = New-Ui ComboBox @{ DropDownStyle = 'DropDownList'; Width = 215 }; [void]$u.ViewBox.Items.AddRange([object[]]@($script:Views.Keys)); $u.ViewBox.SelectedIndex = 0
    $u.ViewBox.Add_SelectedIndexChanged({ if (-not $script:ui.Updating) { Update-UiView } })
    $u.CountLabel = New-UiLabel ''; $u.RelatedLabel = New-UiLabel '' -Bold; $u.BackButton = New-UiButton '元の一覧に戻る' { Update-UiView }; $u.BackButton.Visible = $false
    $bar = New-UiFlow @((New-UiLabel '表示:'), $u.ViewBox, $u.CountLabel, (New-UiButton '列…' { $script:ui.ColumnMenu.Show($script:ui.ColumnButton, 0, $script:ui.ColumnButton.Height) }), $u.BackButton, $u.RelatedLabel) 'Fill'
    $u.ColumnButton = $bar.Controls[3]
    # ---- 一覧
    $grid = New-Object Cwl.LogGridView; $grid.Dock = 'Fill'; $grid.ColumnHeadersHeight = Get-UiScaled 26; $grid.RowTemplate.Height = Get-UiScaled 21; $u.Grid = $grid
    $defs = @(@('no', 'No.', 60, 1), @('time', '日時', 190, 1), @('level', 'レベル', 90, 1), @('message', 'メッセージ', 620, 1), @('container', 'コンテナ', 80, 1), @('stream', 'ログストリーム', 260, 1), @('task', 'タスク ID', 240, 0), @('thread', 'スレッド', 120, 0), @('id:0', 'Request ID', 150, 0), @('id:1', 'Trace ID', 260, 0), @('id:4', 'Session ID', 160, 0), @('status', 'HTTP', 50, 0), @('state', '区分', 90, 0), @('reason', '除外理由', 200, 0), @('dup', '重複候補', 130, 0), @('group', 'ロググループ', 220, 0), @('timeText', '日時 (原文)', 170, 0), @('file', '元ファイル', 170, 1), @('record', '元レコード', 75, 1))
    foreach ($d in $defs) { $grid.AddLogColumn($d[0], $d[1], (Get-UiScaled $d[2]), [bool]$d[3]) }
    $grid.Add_CurrentCellChanged({ if (-not $script:ui.Updating) { Show-UiDetail } })
    $grid.Add_ColumnHeaderMouseClick({ param($s, $e) if ($e.Button -eq 'Left') { Start-UiSort $e.ColumnIndex } else { $script:ui.ColumnMenu.Show([Windows.Forms.Cursor]::Position) } })
    $u.ColumnMenu = New-Object Windows.Forms.ContextMenuStrip; $u.ColumnMenu.ShowCheckMargin = $true
    foreach ($c in $grid.Columns) { $m = New-Object Windows.Forms.ToolStripMenuItem $c.HeaderText; $m.CheckOnClick = $true; $m.Checked = $c.Visible; $m.Tag = $c.Name; $m.Add_CheckedChanged({ param($s, $e) $script:ui.Grid.Columns[[string]$s.Tag].Visible = $s.Checked }); [void]$u.ColumnMenu.Items.Add($m) }
    # ---- 右クリックメニュー
    $menu = New-Object Windows.Forms.ContextMenuStrip
    $item = { param($text, $action, $parent) $m = New-Object Windows.Forms.ToolStripMenuItem $text; if ($action) { $m.Add_Click($action) }; if ($parent) { [void]$parent.DropDownItems.Add($m) } else { [void]$menu.Items.Add($m) }; $m }
    [void](& $item '選択行をコピー (Ctrl+C)' { Copy-UiRows }); [void](& $item 'メッセージだけをコピー' { Copy-UiRows -MessageOnly }); [void]$menu.Items.Add('-')
    $rel = & $item '同じ識別子のログを表示'
    foreach ($p in @(1, 'Trace ID'), @(0, 'Request ID'), @(3, 'Correlation ID'), @(4, 'Session ID')) { $m = & $item $p[1] { param($s, $e) Show-UiRelated ([int]$s.Tag) } $rel; $m.Tag = $p[0] }
    $near = & $item '前後の時刻のログを表示'
    foreach ($p in @(10, '前後 10 秒'), @(30, '前後 30 秒'), @(60, '前後 1 分'), @(300, '前後 5 分'), @(600, '前後 10 分')) { $m = & $item $p[1] { param($s, $e) Show-UiAround ([double]$s.Tag) } $near; $m.Tag = $p[0] }
    [void](& $item '指定した秒数 (「集計・出力」の前後の秒数)' { Show-UiAround ([double]$script:ui.WindowBox.Value) } $near)
    [void]$menu.Items.Add('-')
    [void](& $item '同じログストリームを除外' { $u = $script:ui; if ($null -eq $u.Grid.CurrentRow -or $null -ne $u.Job) { return }; $r = $u.Grid.RecordAt($u.Grid.CurrentRow.Index); if ($null -ne $r -and $r.Source.Stream) { [void]$u.HiddenStreams.Add($r.Source.Stream); Update-UiStreams; Start-UiAnalysis } })
    [void](& $item '選択した文字列を除外条件に追加' { $u = $script:ui; if ($null -ne $u.Job) { return }; $t = $u.DetailBox.SelectedText.Trim(); if ($t) { Add-UiExclude -Value $t; Start-UiAnalysis } else { [void](Show-UiMessage '下の「ログ全文」で、除外したい文字列を選択してから実行してください。') } })
    $grid.ContextMenuStrip = $menu
    # ---- 詳細
    $u.DetailBox = New-Ui RichTextBox @{ Dock = 'Fill'; ReadOnly = $true; BackColor = 'White'; BorderStyle = 'None'; WordWrap = $true; DetectUrls = $false; Font = $u.MonoFont }
    $u.AttrGrid = New-UiGrid @(@('k', '項目', 'text', 170), @('v', '値', 'text', 0)); $u.AttrGrid.Dock = 'Fill'; $u.AttrGrid.ReadOnly = $true; $u.AttrGrid.EditMode = 'EditProgrammatically'
    $u.FindingBox = New-Ui TextBox @{ Multiline = $true; ReadOnly = $true; Dock = 'Fill'; ScrollBars = 'Vertical'; BackColor = 'White'; BorderStyle = 'None'; Text = '分析を実行すると、要点を表示します。' }
    $u.ErrorGrid = New-UiGrid @(@('r', '順位', 'text', 45), @('c', '件数', 'text', 60), @('l', 'レベル', 'text', 70), @('m', 'メッセージ (正規化後)', 'text', 380), @('e', '例外クラス', 'text', 260), @('d', '最も下層の Caused by', 'text', 220), @('f', '最初の発生', 'text', 165), @('g', '最後の発生', 'text', 165)); $u.ErrorGrid.Dock = 'Fill'; $u.ErrorGrid.ReadOnly = $true; $u.ErrorGrid.EditMode = 'EditProgrammatically'; $u.ErrorGrid.SelectionMode = 'FullRowSelect'
    $u.ErrorGrid.Add_CellDoubleClick({
        param($s, $e)
        $u = $script:ui
        if ($e.RowIndex -lt 0 -or $null -eq $u.Session -or $null -eq $u.Session.Load -or $null -ne $u.Job) { return }
        $seq = [int]$u.ErrorGrid.Rows[$e.RowIndex].Tag
        $view = $u.Session.Analysis.ErrorRows()
        $targetLabel = 'ERROR 系'
        if ([Array]::IndexOf($view, $seq) -lt 0) {
            $view = $u.Session.Analysis.Target
            $targetLabel = '集計対象'
        }
        $u.Updating = $true
        try { $u.ViewBox.SelectedItem = $targetLabel } finally { $u.Updating = $false }
        $u.RelatedLabel.Text = ''; $u.BackButton.Visible = $false
        Set-UiGrid $view '' $seq
        $u.DetailTabs.SelectedIndex = 0
    })
    $tabs = New-Object Cwl.MonoTabControl; $tabs.Dock = 'Fill'; $u.DetailTabs = $tabs
    foreach ($p in @('ログ全文', $u.DetailBox), @('属性', $u.AttrGrid), @('分析結果の要点', $u.FindingBox), @('エラーの種類別ランキング', $u.ErrorGrid)) { $page = New-Object Windows.Forms.TabPage $p[0]; $page.BackColor = 'White'; $page.Padding = '4,4,4,4'; $page.Controls.Add($p[1]); [void]$tabs.TabPages.Add($page) }
    $top = New-UiTable @(@('Absolute', 58), @('AutoSize', 0), @('Percent', 100)) @($kpi, $bar, $grid) '0,0,0,0'
    $top.Dock = 'None'; $u.ResultTop = $top
    $view = New-Ui Panel @{ Dock = 'Fill'; AutoScroll = $true } @($top); $u.ResultView = $view   # 大きさは Update-UiResultLayout で決める
    $view.Add_Resize({ Update-UiResultLayout })
    $split = New-Ui SplitContainer @{ Dock = 'Fill'; Orientation = 'Horizontal'; SplitterWidth = 6; BackColor = [Cwl.MonoTheme]::Sub }
    $split.Panel1.BackColor = 'White'; $split.Panel2.BackColor = 'White'; $split.Panel1.Controls.Add($view); $split.Panel2.Controls.Add($tabs)
    $u.ResultSplit = $split
    return $split
}

function New-UiForm {
    $u = $script:ui
    $form = New-Object Windows.Forms.Form
    $form.Text = "AWS CloudWatch Logs Analysis Tool  $(Get-CwlVersion)"
    $form.Font = $u.Font; $form.BackColor = 'White'; $form.ForeColor = [Cwl.MonoTheme]::Text
    $form.AutoScaleMode = 'None'   # 部品をすべて配置した後に、まとめて表示倍率を反映する (下の Scale)
    $form.Size = New-Object Drawing.Size 1200, 700
    $form.StartPosition = 'CenterScreen'; $form.KeyPreview = $true; $form.AllowDrop = $true
    $u.Form = $form
    # ---- 上部の操作
    $u.RunButton = New-UiButton '分析を実行 (F5)' { Start-UiAnalysis } -Primary -Tip 'CSV の読み込み・検索・分析を行います。条件だけを変えた場合は読み込みを省略します'
    $u.CancelButton = New-UiButton 'キャンセル (Esc)' { $script:ui.Progress.Cancel() }; $u.CancelButton.Enabled = $false
    $u.ExportButton = New-UiButton 'Excel 出力 (Ctrl+E)' { Start-UiExport } -Primary
    $u.CsvButton = New-UiButton 'CSV 出力' { Start-UiExport -CsvOnly } -Tip '表示対象のログだけを CSV に出力します。Excel は使いません'
    $u.OpenButton = New-UiButton '条件を開く…' { Open-UiConditions } -Tip '保存した分析条件を読み込みます (Ctrl+L)'; $u.SaveButton = New-UiButton '条件を保存…' { Save-UiConditions } -Tip '現在の条件を JSON に保存します (Ctrl+S)。CLI でも使用できます'
    $folder = New-UiButton '出力先を開く' { Open-UiFolder }
    $help = New-UiButton '使い方 (F1)' { $g = Join-Path (Get-CwlToolRoot) 'docs\UserGuide.md'; if (Test-Path -LiteralPath $g) { Start-Process -FilePath notepad.exe -ArgumentList ('"{0}"' -f $g) } }; $u.HelpButton = $help
    $bar = New-UiFlow @($u.RunButton, $u.CancelButton, $u.ExportButton, $u.CsvButton, $u.OpenButton, $u.SaveButton, $folder, $help) 'Fill'; $bar.BackColor = [Cwl.MonoTheme]::Sub; $bar.Padding = '6,4,6,4'
    # ---- 左: 条件、右: 結果
    $tabs = New-Object Cwl.MonoTabControl; $tabs.Dock = 'Fill'; $tabs.Multiline = $true; $u.Tabs = $tabs
    foreach ($p in @('ファイル', (New-UiFileTab)), @('列の割り当て', (New-UiMapTab)), @('検索', (New-UiSearchTab)), @('除外', (New-UiExcludeTab)), @('日時・レベル', (New-UiTimeTab)), @('集計・出力', (New-UiOutputTab))) { $page = New-Object Windows.Forms.TabPage $p[0]; $page.BackColor = 'White'; $page.Controls.Add($p[1]); [void]$tabs.TabPages.Add($page) }
    $main = New-Ui SplitContainer @{ Dock = 'Fill'; SplitterWidth = 6; FixedPanel = 'Panel1'; BackColor = [Cwl.MonoTheme]::Sub }
    $main.Panel1.BackColor = 'White'; $main.Panel2.BackColor = 'White'; $main.Panel1.Controls.Add($tabs); $main.Panel2.Controls.Add((New-UiResultPanel)); $u.MainSplit = $main
    # ---- 下部: 進捗と操作ログ
    $u.StatusLabel = New-Ui Label @{ Text = '準備中…'; AutoSize = $false; Dock = 'Fill'; TextAlign = 'MiddleLeft'; AutoEllipsis = $true }; $u.Bar = New-Ui ProgressBar @{ Dock = 'Fill'; Visible = $false; MarqueeAnimationSpeed = 30; Margin = '3,5,6,5' }
    $u.LogBox = New-Ui TextBox @{ Multiline = $true; ReadOnly = $true; Dock = 'Fill'; ScrollBars = 'Vertical'; BackColor = [Cwl.MonoTheme]::Light; BorderStyle = 'FixedSingle'; Font = $u.SmallFont }
    $status = New-Ui TableLayoutPanel @{ Dock = 'Fill'; ColumnCount = 2; RowCount = 2; Padding = '6,2,6,4'; BackColor = 'White' }
    [void]$status.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle 'Percent', 68)); [void]$status.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle 'Percent', 32)); [void]$status.RowStyles.Add((New-Object Windows.Forms.RowStyle 'Absolute', 26)); [void]$status.RowStyles.Add((New-Object Windows.Forms.RowStyle 'Percent', 100))
    $status.Controls.Add($u.StatusLabel, 0, 0); $status.Controls.Add($u.Bar, 1, 0); $status.Controls.Add($u.LogBox, 0, 1); $status.SetColumnSpan($u.LogBox, 2)
    $root = New-UiTable @(@('AutoSize', 0), @('Percent', 100), @('Absolute', 108)) @($bar, $main, $status) '0,0,0,0'
    # 文字の大きさは OS の表示倍率に自動で追従する。固定の幅・高さ・余白も同じ倍率にそろえる。
    $root.Scale((New-Object Drawing.SizeF ([single]$u.Scale), ([single]$u.Scale)))
    $u.ViewBoxWidth = $u.ViewBox.Width
    $form.Controls.Add($root)
    $u.LockControls = @($u.RunButton, $u.ExportButton, $u.CsvButton, $u.OpenButton, $u.SaveButton, $tabs, $u.ViewBox)

    $form.Add_DragEnter({ param($s, $e) if ($e.Data.GetDataPresent([Windows.Forms.DataFormats]::FileDrop) -and $null -eq $script:ui.Job) { $e.Effect = 'Copy' } })
    $form.Add_DragDrop({ param($s, $e) Add-UiFiles ([string[]]$e.Data.GetData([Windows.Forms.DataFormats]::FileDrop)) })
    $form.Add_KeyDown({ param($s, $e)
            $u = $script:ui; $done = $true
            if ($e.KeyCode -eq 'F5') { Start-UiAnalysis }
            elseif ($e.KeyCode -eq 'Escape' -and $null -ne $u.Job) { $u.Progress.Cancel() }
            elseif ($e.KeyCode -eq 'F1') { $u.HelpButton.PerformClick() }
            elseif ($e.Control -and $e.KeyCode -eq 'E') { Start-UiExport }
            elseif ($e.Control -and $e.KeyCode -eq 'O') { $u.Tabs.SelectedIndex = 0; $u.AddButton.PerformClick() }
            elseif ($e.Control -and $e.KeyCode -eq 'S') { Save-UiConditions }
            elseif ($e.Control -and $e.KeyCode -eq 'L') { Open-UiConditions }
            elseif ($e.Control -and $e.KeyCode -eq 'F') { $u.Tabs.SelectedIndex = 2; [void]$u.ExpressionBox.Focus() }
            elseif ($e.Control -and $e.KeyCode -eq 'C' -and $u.Grid.ContainsFocus) { Copy-UiRows }
            else { $done = $false }
            if ($done) { $e.Handled = $true; $e.SuppressKeyPress = $true }
        })
    $form.Add_FormClosing({ param($s, $e)
            $u = $script:ui
            if ($null -eq $u.Job) { return }
            if ((Show-UiMessage '処理を実行中です。中止して終了しますか?' 'Question' 'YesNo') -ne 'Yes') { $e.Cancel = $true; return }
            # Excel の後始末まで終わるのを待ってから閉じる。完了時に Job は null になるため、Handle を直接読まない。
            $u.Progress.Cancel()
            $wait = {
                param([int]$Seconds)
                $limit = [DateTime]::UtcNow.AddSeconds($Seconds)
                while ($null -ne $u.Job -and -not $u.Job.Handle.IsCompleted -and [DateTime]::UtcNow -lt $limit) { [Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 50 }
            }
            & $wait 30
            if ($null -ne $u.Job -and -not $u.Job.Handle.IsCompleted) { try { $u.Job.PowerShell.Stop() } catch { Write-Verbose $_.Exception.Message }; & $wait 20 }
        })
    return $form
}

function Show-CwlGui {
    <# 画面を表示し、閉じられるまで待つ。TestScript は自動テスト用で、画面の準備ができた後に呼び出される。 #>
    param([Parameter(Mandatory)]$Config, [string[]]$InputPath = @(), [Parameter(Mandatory)][string]$OutputPath, [Parameter(Mandatory)][string]$LogDirectory, [string[]]$Warnings = @(), [scriptblock]$TestScript, [double]$TestScale = 1)
    [Cwl.DpiSupport]::Enable()
    [Windows.Forms.Application]::EnableVisualStyles()
    $g = [Drawing.Graphics]::FromHwnd([IntPtr]::Zero); $scale = $g.DpiX / 96.0 * $TestScale; $g.Dispose()
    $script:ui = @{
        Config = $Config; OutputPath = $OutputPath; Scale = $scale; TestScale = $TestScale; Files = (New-Object 'System.Collections.Generic.List[object]'); Session = $null; Pending = $null; PendingZone = ''; LoadedZone = ''; Job = $null; Worker = $null; Progress = (New-Object Cwl.ProgressState); NeedLoad = $true; Updating = $false
        HiddenStreams = (New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)); Tip = (New-Object Windows.Forms.ToolTip); LastError = $null; LastFiles = @(); TestMode = ($null -ne $TestScript); Messages = (New-Object 'System.Collections.Generic.List[string]')
        Font = (New-Object Drawing.Font 'Meiryo UI', (9 * $TestScale)); BoldFont = (New-Object Drawing.Font 'Meiryo UI', (9 * $TestScale), ([Drawing.FontStyle]::Bold)); SmallFont = (New-Object Drawing.Font 'Meiryo UI', (8 * $TestScale)); KpiFont = (New-Object Drawing.Font 'Meiryo UI', (11 * $TestScale), ([Drawing.FontStyle]::Bold)); MonoFont = (New-Object Drawing.Font 'Meiryo UI', (9.5 * $TestScale))
        ViewBoxWidth = 0; Arranging = $false; LogBox = $null; Log = (New-CwlRunLog -Directory $LogDirectory -KeepDays ([int]$Config.logging.keepDays)); SortColumn = -1; SortDescending = $false; RelatedSeq = -1; RelatedText = ''
    }
    $u = $script:ui
    $u.Log.Masker = New-CwlMasker $Config
    $form = New-UiForm
    $timer = New-Object Windows.Forms.Timer; $timer.Interval = 120
    $timer.Add_Tick({ try { Update-UiJob } catch { $script:ui.Job = $null; Set-UiBusy $false; $e = Get-CwlErrorInfo $_; Write-CwlRunLog $script:ui.Log $e.Detail 'ERROR'; Add-UiLog "画面の更新中にエラーが発生しました: $($e.Message)" 'ERROR' } })
    $u.Timer = $timer; $u.StartFiles = $InputPath; $u.StartWarnings = $Warnings; $u.TestScript = $TestScript
    if ($u.TestMode) { $form.StartPosition = 'Manual'; $form.Location = New-Object Drawing.Point -6000, -6000; $form.ShowInTaskbar = $false }
    $form.Add_Shown({
            $u = $script:ui
            # 表示倍率に合わせた大きさにする。画面に収まらない場合は作業領域いっぱいまでとする。
            $area = [Windows.Forms.Screen]::FromControl($u.Form).WorkingArea
            $size = New-Object Drawing.Size ([Math]::Min($area.Width, (Get-UiScaled 1360))), ([Math]::Min($area.Height, (Get-UiScaled 820)))
            $u.Form.MinimumSize = New-Object Drawing.Size ([Math]::Min($size.Width, (Get-UiScaled 980))), ([Math]::Min($size.Height, (Get-UiScaled 600)))
            $u.Form.Size = $size
            if (-not $u.TestMode) { $u.Form.Location = New-Object Drawing.Point ($area.X + ($area.Width - $size.Width) / 2), ($area.Y + ($area.Height - $size.Height) / 2) }
            $u.MainSplit.SplitterDistance = Get-UiScaled 480; $u.ResultSplit.SplitterDistance = [int]($u.ResultSplit.Height * 0.62)
            Update-UiResultLayout
            foreach ($p in $u.Tabs.TabPages) { Set-UiScrollRange $p.Controls[0] ($u.Tabs.DisplayRectangle.Width - (Get-UiScaled 12)) }
            Write-UiConfig $u.Config
            Add-UiLog "起動しました (バージョン $(Get-CwlVersion))。入力した CSV ファイルは変更しません。"
            foreach ($w in $u.StartWarnings) { Add-UiLog $w 'WARN' }
            if ($null -eq [Type]::GetTypeFromProgID('Excel.Application')) { Add-UiLog 'デスクトップ版の Excel が見つかりません。Excel 資料は作成できませんが、分析と CSV 出力は利用できます。' 'WARN' }
            Initialize-UiWorker
            $u.Timer.Start()
            if (-not $u.TestMode) { [Cwl.DpiSupport]::MinimizeConsole() }
            $wait = [DateTime]::UtcNow.AddSeconds(60)
            while ($null -ne $u.Job -and [DateTime]::UtcNow -lt $wait) { [Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 20 }
            if ($u.StartFiles) { Add-UiFiles $u.StartFiles }
            if ($null -ne $u.TestScript) { try { & $u.TestScript $u } catch { $u.TestError = $_ } finally { $u.Form.Close() } }
        })
    try { [void]$form.ShowDialog() }
    finally {
        $timer.Stop(); $timer.Dispose()
        $u.Grid.Bind($null, $null, $null, [TimeZoneInfo]::Utc)
        if ($null -ne $u.Session) { Close-CwlSession $u.Session }
        if ($null -ne $u.Worker) { $u.Worker.Dispose() }
        Write-CwlRunLog $u.Log '終了しました。'
        $form.Dispose()
    }
    if ($u.ContainsKey('TestError') -and $null -ne $u.TestError) { throw $u.TestError }
}

function Wait-UiIdle {
    <# 自動テスト用: 実行中の処理が終わるまで画面のメッセージを処理しながら待つ。 #>
    param([int]$TimeoutSeconds = 120)
    $limit = [DateTime]::UtcNow.AddSeconds($TimeoutSeconds)
    do { [Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 15 } while ($null -ne $script:ui.Job -and [DateTime]::UtcNow -lt $limit)
    [Windows.Forms.Application]::DoEvents()
    if ($null -ne $script:ui.Job) { throw "処理が $TimeoutSeconds 秒以内に終わりませんでした: $($script:ui.Job.Name)" }
}

Export-ModuleMember -Function Show-CwlGui, Wait-UiIdle, Add-UiFiles, Start-UiAnalysis, Start-UiExport, Add-UiCondition, Add-UiExclude, Read-UiConfig, Write-UiConfig, Update-UiView, Show-UiRelated, Show-UiAround, Start-UiSort, Save-UiMapping, Set-UiGrid, Test-UiRegex, Open-UiConditions, Update-UiStreams
