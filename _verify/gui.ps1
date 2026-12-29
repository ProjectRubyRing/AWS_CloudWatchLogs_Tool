# 画面を開き、部品と操作の結果をすべて書き出す。
param([string]$Ver, [string]$Root, [string]$Work, [string]$Out, [double]$Scale = 1)
. "$PSScriptRoot\common.ps1"
$in = 'C:\v\in'
Add-Type -Path "$PSScriptRoot\FakeExcel.cs" -ReferencedAssemblies System, System.Core, Microsoft.CSharp, System.IO.Compression, System.IO.Compression.FileSystem, ([psobject].Assembly.Location)
[void](New-Item -ItemType Directory $Work -Force); $env:FAKEXL_LOG = "$Work\fake.log"
$sw = [Diagnostics.Stopwatch]::StartNew()
if (Test-Path "$Root\src\CwlAnalysis.psm1") { Import-Module "$Root\src\CwlAnalysis.psm1" } else { Import-Module "$Root\src\ConfigManager.psm1" }
Import-Module "$Root\src\Gui.psm1"
$loadMs = $sw.ElapsedMilliseconds
$L = New-Object 'System.Collections.Generic.List[string]'
function Line([string]$s) { $L.Add(($s -replace "`r", '\r' -replace "`n", '\n')) }
function Dump($c, [string]$path, $tip) {
    $n = "$path/$($c.GetType().Name)"
    Line ("{0} text=[{1}] b={2} vis={3} en={4} font={5},{6},{7} bg={8} fg={9} dock={10} anc={11} tip=[{12}] tab={13}" -f $n, $c.Text, $c.Bounds, $c.Visible, $c.Enabled, $c.Font.Name, $c.Font.Size, $c.Font.Style, $c.BackColor.ToArgb(), $c.ForeColor.ToArgb(), $c.Dock, $c.Anchor, $(try { $tip.GetToolTip($c) } catch { '' }), $c.TabIndex)
    if ($c -is [Windows.Forms.DataGridView]) {
        foreach ($k in $c.Columns) { Line "$n col $($k.Name)|$($k.HeaderText)|$($k.Width)|$($k.Visible)|$($k.GetType().Name)" }
        if (-not $c.VirtualMode) { foreach ($r in $c.Rows) { Line "$n row tag=$($r.Tag) $(@($r.Cells | ForEach-Object { [string]$_.Value }) -join '|')" } }
        elseif ($c.RowCount) { for ($i = 0; $i -lt [Math]::Min(60, $c.RowCount); $i++) { $r = $c.RecordAt($i); Line "$n vrow $i $($r.Index.UtcTicks)|$($r.Message)" }; Line "$n rows=$($c.RowCount)" }
    }
    if ($c -is [Windows.Forms.ListView]) { foreach ($i in $c.Items) { Line "$n item $($i.Checked)|$(@($i.SubItems | ForEach-Object { $_.Text }) -join '|')" } }
    if ($c -is [Windows.Forms.ComboBox]) { Line "$n items=$(@($c.Items) -join '|') sel=$($c.SelectedIndex)" }
    if ($c -is [Windows.Forms.CheckedListBox]) { for ($i = 0; $i -lt $c.Items.Count; $i++) { Line "$n chk $($c.Items[$i])=$($c.GetItemChecked($i))" } }
    if ($c -is [Windows.Forms.CheckBox]) { Line "$n checked=$($c.Checked)" }
    if ($c -is [Windows.Forms.NumericUpDown]) { Line "$n value=$($c.Value) min=$($c.Minimum) max=$($c.Maximum)" }
    $j = 0; foreach ($k in $c.Controls) { Dump $k "$n[$j]" $tip; $j++ }
}
function Menu($items, [string]$p) { foreach ($i in $items) { Line "$p menu [$($i.Text)] en=$($i.Enabled) chk=$($i.Checked) tag=$($i.Tag)"; if ($i.PSObject.Properties['DropDownItems']) { Menu $i.DropDownItems "$p>" } } }
function State([string]$name, $u) { Line "##### $name"; foreach ($t in $u.Tabs.TabPages) { $u.Tabs.SelectedTab = $t; [Windows.Forms.Application]::DoEvents() }; Dump $u.Form '' $u.Tip; Line "messages=$($u.Messages -join ' // ')"; Line "last error=$(if ($u.LastError) { $u.LastError.Code + ' ' + $u.LastError.Message + ' ' + $u.LastError.Detail })"; Line "last files=$(@($u.LastFiles | ForEach-Object { Split-Path -Leaf $_ }) -join '|')"; Line "config=$([Cwl.JsonTree]::Write((Read-UiConfig)))" }
$perf = @{}
$warn = New-Object 'System.Collections.Generic.List[string]'
$cfg = Get-CwlConfig -Warnings $warn
Show-CwlGui -Config $cfg -InputPath @("$in\mid.csv") -OutputPath "$Work\出力" -LogDirectory "$Work\logs" -Warnings @('起動時の注意') -TestScale $Scale -TestScript {
    param($u)
    Wait-UiIdle; $perf.ready = $sw.ElapsedMilliseconds
    State '起動直後' $u; Menu $u.ColumnMenu.Items 'column'; if ($u.Grid.ContextMenuStrip) { Menu $u.Grid.ContextMenuStrip.Items 'grid' }
    $u.SearchGrid.Rows.Clear(); Add-UiCondition -Mode '正規表現' -Value 'ERROR|Exception'; Add-UiExclude -Name 'HC' -Value 'ELB-HealthChecker'; Start-UiAnalysis; Wait-UiIdle; State '分析' $u
    foreach ($p in @($u.ViewBox.Items)) { $u.ViewBox.SelectedItem = $p; [Windows.Forms.Application]::DoEvents(); Line "view $p rows=$($u.Grid.RowCount)" }
    $u.ViewBox.SelectedItem = '全件'
    foreach ($c in 'message', 'time', 'level', 'stream') { $x = $u.Grid.Columns[$c]; if ($null -eq $x) { Line "no column $c"; continue }; foreach ($r in 1, 2) { Start-UiSort $x.Index; Wait-UiIdle; Line "sort $c $r : $(@(0..20 | ForEach-Object { $u.Grid.RecordAt($_).Index.UtcTicks }) -join ',')" } }
    $u.ViewBox.SelectedItem = 'ERROR 系'; $u.Grid.CurrentCell = $u.Grid.Rows[3].Cells[0]; [Windows.Forms.Application]::DoEvents(); State 'ERROR 系の 4 件目' $u
    for ($i = 0; $i -lt $u.Session.Rules.IdRules.Count; $i++) { $u.ViewBox.SelectedItem = 'ERROR 系'; Update-UiView; $u.Grid.CurrentCell = $u.Grid.Rows[3].Cells[0]; Show-UiRelated $i; Wait-UiIdle; Line "related $i rows=$($u.Grid.RowCount) back=$($u.BackButton.Visible)" }
    Update-UiView; $u.Grid.CurrentCell = $u.Grid.Rows[3].Cells[0]; try { Show-UiAround 30 } catch { Line "around error: $($_.Exception.Message)" }; Wait-UiIdle; Line "around rows=$($u.Grid.RowCount)"; Update-UiView
    Add-UiCondition -Mode '正規表現' -Value '(abc'; Start-UiAnalysis; Wait-UiIdle; State '正規表現の誤り' $u; Test-UiRegex; Wait-UiIdle; Line "regex test: $($u.Messages[$u.Messages.Count - 1])"; $u.SearchGrid.Rows.RemoveAt($u.SearchGrid.Rows.Count - 1)
    $c1 = Read-UiConfig; Write-CwlJson "$Work\cond.json" $c1; $u.SearchGrid.Rows.Clear(); Open-UiConditions "$Work\cond.json"; Wait-UiIdle; Line "roundtrip=$([Cwl.JsonTree]::Write($c1) -ceq [Cwl.JsonTree]::Write((Read-UiConfig)))"
    Open-UiConditions "$in\cfg\broken.json"; Wait-UiIdle; Line "open broken: $($u.Messages[$u.Messages.Count - 1])"
    Start-UiAnalysis; $u.CancelButton.PerformClick(); Wait-UiIdle; State '中止' $u
    Start-UiAnalysis; Wait-UiIdle; $u.FileNameBox.Text = '画面から'; Start-UiExport -CsvOnly; Wait-UiIdle; State 'CSV 出力' $u
    $u.CsvBox.Checked = $true; Start-UiExport; Wait-UiIdle; State 'Excel 出力' $u
    $env:FAKEXL_FAIL = 'start'; Start-UiExport; Wait-UiIdle; State 'Excel 起動失敗' $u; $env:FAKEXL_FAIL = 'save'; Start-UiExport; Wait-UiIdle; State 'Excel 保存失敗' $u; $env:FAKEXL_FAIL = $null
    Start-UiExport; $lim = [DateTime]::UtcNow.AddSeconds(20); while ($null -ne $u.Job -and $u.Progress.Percent -lt 5 -and [DateTime]::UtcNow -lt $lim) { [Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 5 }; $u.CancelButton.PerformClick(); Wait-UiIdle; Line "cancel export: $(if ($u.LastError) { $u.LastError.Code } else { 'none' }) files=$(@(Get-ChildItem "$Work\出力" -Filter '~*').Count)"
    foreach ($f in 'empty', 'binary', 'unclosed', 'fieldcount', 'cp932', 'utf16', 'nocolumns') { $u.Files.Clear(); $u.NeedLoad = $true; Add-UiFiles @("$in\$f.csv"); Wait-UiIdle; Line "file $f : $($u.FormatBox.Text)"; Start-UiAnalysis; Wait-UiIdle; Line "  -> $(if ($u.LastError) { $u.LastError.Code + ' ' + $u.LastError.Message }) rows=$($u.Grid.RowCount) total=$($u.Kpi.total.Text) msg=$(if ($u.Messages.Count) { $u.Messages[$u.Messages.Count - 1] })" }
    $u.Files.Clear(); $u.NeedLoad = $true; Add-UiFiles @("$in\cp932.csv"); Wait-UiIdle; $u.MapGrid.Rows[1].Cells['column'].Value = 'レベル'; Save-UiMapping; Wait-UiIdle; Start-UiAnalysis; Wait-UiIdle; State '列の割り当て' $u
    Add-UiFiles @("$in\nothing.csv"); Wait-UiIdle; Line "add missing: $($u.Messages[$u.Messages.Count - 1])"
    Add-UiFiles @("$in\日本語 フォルダー [1]", "$in\samples\LogsInsights"); Wait-UiIdle; Start-UiAnalysis; Wait-UiIdle; State '複数ファイル' $u
}
Save-Text "$Out.txt" (Get-Normal (($L -join "`n") -replace '[A-Za-z]+\.psm1:\d+', 'PSM1:N' -replace '\d+(\.\d+)? 秒', 'N 秒'))
$logs = (Get-ChildItem "$Work\logs" -File | ForEach-Object { [IO.File]::ReadAllText($_.FullName) }) -join "`n"
Save-Text "$Out.log.txt" (Get-Normal ($logs -replace '[A-Za-z]+\.psm1:\d+', 'PSM1:N' -replace '\d+(\.\d+)? 秒', 'N 秒'))
if (Test-Path "$Work\fake.log") { Save-Text "$Out.fake.txt" (Get-Normal (Read-Shared "$Work\fake.log")) }
Save-Text "$Out.files.txt" ((Get-ChildItem "$Work\出力" -File | ForEach-Object { "$(Get-Normal $_.Name)" + $(if ($_.Extension -eq '.csv') { ' ' + (Get-FileHash $_.FullName).Hash }) } | Sort-Object) -join "`n")
"$Ver scale=$Scale load=$loadMs ms, ready=$($perf.ready) ms, lines=$($L.Count)"
