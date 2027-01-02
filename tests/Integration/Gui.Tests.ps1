# 画面を表示領域の外に開き、利用者の操作と同じ関数・コントロールを通して動作を確認する。
Set-StrictMode -Version 2.0
Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestHelpers.psm1'); Import-Module (Join-Path (Split-Path -Parent $PSScriptRoot) 'TestFramework.psm1')
if ($PSVersionTable.PSEdition -eq 'Core') { Describe 'GUI' { It '画面の動作' { Skip-Test 'GUI は Windows PowerShell 5.1 専用です' } }; Complete-Tests }
Import-Module (Join-Path (Get-RepoRoot) 'src\Gui.psm1'); Import-LogGenerator
$dir = New-TestDirectory; $n = "`n"
$gen = [CwlTest.LogGenerator]::Write((Join-Path $dir 'ログ.csv'), 3000, (New-Object DateTime 2026, 12, 26, 1, 0, 0), 3600, 9, $true, 'insights', $true, 1.0)
$custom = Write-TestFile (Join-Path $dir '独自.csv') "when,what,other${n}2026-12-26 01:00:00,first message here,ALT-1${n}2026-12-26 01:00:01,second message here,ALT-2"
$noHeader = Write-TestFile (Join-Path $dir '見出しなし.csv') "12/26/2026 01:00:00,hello there from the service${n}12/26/2026 01:00:01,second line from the service"
# 上の 2 つと列構成が同じで、内容が異なるファイル
$custom2 = Write-TestFile (Join-Path $dir '独自2.csv') "when,what,other${n}2026-12-26 02:00:00,third message here,ALT-3"
$noHeader2 = Write-TestFile (Join-Path $dir '見出しなし2.csv') "12/26/2026 02:00:00,another file from the service${n}12/26/2026 02:00:01,fourth line from the service"
$ctx = @{ Dir = $dir; Custom = $custom; Custom2 = $custom2; NoHeader = $noHeader; NoHeader2 = $noHeader2; Gen = $gen; Excel = ($null -ne [Type]::GetTypeFromProgID('Excel.Application')) }

Show-CwlGui -Config (Get-CwlConfig) -InputPath @(Join-Path $dir 'ログ.csv') -OutputPath (Join-Path $dir '出力') -LogDirectory (Join-Path $dir 'logs') -TestScript {
    param($u)
    Describe 'GUI' {
        It '起動時に指定したファイルの形式を判定して表示する' { Wait-UiIdle; Assert-Equal 1 $u.Files.Count; Assert-Match 'B: Logs Insights' $u.FormatBox.Text; Assert-Match 'UTF-8' $u.FormatBox.Text; Assert-Equal '@message' $u.MapGrid.Rows[1].Cells['column'].Value }
        It '14 の設定・表示領域がある' { Assert-Equal @('ファイル', '列の割り当て', '検索', '除外', '日時・レベル', '集計・出力') @($u.Tabs.TabPages | ForEach-Object { $_.Text }); foreach ($k in 'FormatBox', 'MapGrid', 'SearchGrid', 'ExpressionBox', 'TimeoutBox', 'ExcludeGrid', 'StartBox', 'LevelList', 'StreamList', 'Grid', 'SheetGrid', 'Bar', 'LogBox') { Assert-True ($null -ne $u[$k]) $k }; Assert-Equal 12 $u.Kpi.Count }
        It '任意の時差・集計間隔・前後 0 秒を設定に戻せる' {
            $initial = Read-UiConfig
            try {
                $c = Copy-CwlValue $initial
                $c.input.timeZone = '+05:30'; $c.display.timeZone = '-03:30'
                $c.analysis.intervalSeconds = 37; $c.correlation.windowSeconds = 0
                Write-UiConfig $c
                $saved = Read-UiConfig
                Assert-Equal '+05:30' $saved.input.timeZone
                Assert-Equal 'UTC-03:30' $saved.display.timeZone
                Assert-Equal 37 $saved.analysis.intervalSeconds
                Assert-Equal 0 $saved.correlation.windowSeconds
            } finally { Write-UiConfig $initial }
        }
        It '分析の実行中も画面が応答し、件数サマリーと一覧を表示する' {
            $u.SearchGrid.Rows.Clear(); Add-UiCondition -Mode '正規表現' -Value 'ERROR|Exception'; Add-UiExclude -Name 'HC' -Value 'ELB-HealthChecker'; Start-UiAnalysis
            $max = 0; $sw = [Diagnostics.Stopwatch]::StartNew(); while ($null -ne $u.Job) { [Windows.Forms.Application]::DoEvents(); $max = [Math]::Max($max, $sw.ElapsedMilliseconds); $sw.Restart(); Start-Sleep -Milliseconds 5 }
            Assert-Equal $null $u.LastError; $f = $u.Session.Filter; Assert-Equal ([int]$f.Displayed) $u.Grid.RowCount; Assert-Equal $f.Displayed.ToString('#,##0') $u.Kpi.shown.Text; Assert-Equal '3,000' $u.Kpi.total.Text; Assert-Equal ([long]$ctx.Gen.Error) $u.Session.Analysis.Error; Assert-True ($max -lt 2000) "画面が $max ミリ秒応答しませんでした"
        }
        It '選択したログの全文と属性を表示し、一致箇所を強調する' { $r = $u.Grid.RecordAt(0); Assert-Equal ($r.Message -replace "`r`n", "`n").TrimEnd() $u.DetailBox.Text.TrimEnd(); Assert-True ($u.AttrGrid.Rows.Count -ge 6); Assert-True (@($u.Grid.FindMatches($r.Message, 10)).Count -ge 1) }
        It '条件だけを変えた場合は、読み込み直さずに再検索する' { $load = $u.Session.Load; Add-UiExclude -Name '' -Value 'SocketTimeout'; Start-UiAnalysis; Wait-UiIdle; Assert-True ([object]::ReferenceEquals($load, $u.Session.Load)); Assert-True ($u.Session.Filter.Excluded -gt 0) }
        It '正規表現の誤りを知らせ、表示中の結果とデータを失わない' { $rows = $u.Grid.RowCount; Add-UiCondition -Mode '正規表現' -Value '(abc'; Start-UiAnalysis; Wait-UiIdle; Assert-Match '正規表現' $u.Messages[$u.Messages.Count - 1]; Assert-Equal $rows $u.Grid.RowCount; Assert-True ($null -ne $u.Session.Load); $u.SearchGrid.Rows.RemoveAt($u.SearchGrid.Rows.Count - 1) }
        It '除外・不一致・全件などの表示を切り替える' { foreach ($p in @('除外したログ', $u.Session.Filter.Excluded), @('検索に一致しないログ', $u.Session.Filter.Unmatched), @('全件', $u.Session.Filter.Valid), @('ERROR 系', $u.Session.Analysis.Error)) { $u.ViewBox.SelectedItem = $p[0]; Assert-Equal ([int]$p[1]) $u.Grid.RowCount $p[0] } }
        It '検索一致だけを集計した場合の「集計対象」と「ERROR 系」は集計値と一致する' {
            $u.TargetBox.SelectedIndex = 1
            $u.ExpressionBox.Text = 'level=INFO'
            try {
                Start-UiAnalysis; Wait-UiIdle
                Assert-Equal $null $u.LastError
                Assert-True ($u.Session.Analysis.Total -lt $u.Session.Filter.Population)
                $u.ViewBox.SelectedItem = '集計対象'
                Assert-Equal $u.Session.Analysis.Total $u.Grid.RowCount
                $u.ViewBox.SelectedItem = 'ERROR 系'
                Assert-Equal $u.Session.Analysis.Error $u.Grid.RowCount
            } finally {
                $u.TargetBox.SelectedIndex = 0; $u.ExpressionBox.Text = ''
                Start-UiAnalysis; Wait-UiIdle
            }
        }
        It '見出しのクリックで並べ替える (昇順・降順)' { $u.ViewBox.SelectedItem = '全件'; $c = $u.Grid.Columns['message'].Index; Start-UiSort $c; Wait-UiIdle; $a = @(0..50 | ForEach-Object { $u.Grid.RecordAt($_).Message }); for ($i = 1; $i -lt $a.Count; $i++) { Assert-True ([string]::Compare($a[$i - 1], $a[$i], [StringComparison]::Ordinal) -le 0 -or [string]::Compare($a[$i - 1], $a[$i], $true) -le 0) "$i 行目" }; Assert-Equal 'Ascending' "$($u.Grid.Columns[$c].HeaderCell.SortGlyphDirection)"; Start-UiSort $c; Wait-UiIdle; Assert-Equal 'Descending' "$($u.Grid.Columns[$c].HeaderCell.SortGlyphDirection)" }
        It '列の表示・非表示を切り替える' { $m = @($u.ColumnMenu.Items | Where-Object { $_.Tag -eq 'task' })[0]; $m.Checked = $true; Assert-True $u.Grid.Columns['task'].Visible; $m.Checked = $false; Assert-True (-not $u.Grid.Columns['task'].Visible) }
        It '同じ Trace ID のログと、前後の時刻のログを表示する' {
            $u.ViewBox.SelectedItem = 'ERROR 系'; $idx = 0; while ($u.Session.Rules.IdRules[$idx].Id -ne 'traceId') { $idx++ }; $row = 0; while (-not $u.Grid.RecordAt($row).Ids[$idx]) { $row++ }; $u.Grid.CurrentCell = $u.Grid.Rows[$row].Cells[0]; $r = $u.Grid.RecordAt($row)
            Show-UiRelated $idx; Wait-UiIdle; Assert-True ($u.Grid.RowCount -ge 1); for ($i = 0; $i -lt $u.Grid.RowCount; $i++) { Assert-Equal $r.Ids[$idx] $u.Grid.RecordAt($i).Ids[$idx] }; Assert-True $u.BackButton.Visible
            Update-UiView; $u.Grid.CurrentCell = $u.Grid.Rows[$row].Cells[0]; Show-UiAround 30; for ($i = 0; $i -lt $u.Grid.RowCount; $i++) { Assert-True ([Math]::Abs($u.Grid.RecordAt($i).Index.UtcTicks - $r.Index.UtcTicks) -le 300000000) }
        }
        It '条件を保存し、読み込むと同じ設定に戻る' {
            $u.StartBox.Text = '2026-12-26 10:00:00'; $u.EndBox.Text = '2026-12-26 10:30:00'; $u.LevelList.SetItemChecked(7, $false); $u.ExpressionBox.Text = 'NOT "a b"'; $u.TitleBox.Text = '題名 "A"'; $c1 = Read-UiConfig; $p = Join-Path $ctx.Dir '条件.json'; Write-CwlJson $p $c1
            $u.StartBox.Text = ''; $u.EndBox.Text = ''; $u.LevelList.SetItemChecked(7, $true); $u.ExpressionBox.Text = ''; $u.TitleBox.Text = 'x'; $u.ExcludeGrid.Rows.Clear(); $u.SearchGrid.Rows.Clear(); Open-UiConditions $p; Wait-UiIdle
            Assert-Equal ([Cwl.JsonTree]::Write($c1)) ([Cwl.JsonTree]::Write((Read-UiConfig)))
        }
        It '保存した条件を CLI の設定として読み込める' { $c = Get-CwlConfig -Path (Join-Path $ctx.Dir '条件.json'); Assert-Equal '2026-12-26 10:00:00' $c.time.start; Assert-Equal 'regex' $c.search.conditions[0].mode; Assert-Equal @('DEBUG') @($c.exclude.levels) }
        It '列の割り当てを変更して読み込み直す' {
            $u.Files.Clear(); $u.NeedLoad = $true; $u.StartBox.Text = ''; $u.EndBox.Text = ''; $u.ExpressionBox.Text = ''; $u.SearchGrid.Rows.Clear(); $u.ExcludeGrid.Rows.Clear(); Add-UiFiles @($ctx.Custom); Wait-UiIdle; Assert-Match '確認してください' $u.FormatBox.Text
            $u.MapGrid.Rows[1].Cells['column'].Value = 'other'; $u.InputZoneBox.SelectedItem = 'JST (日本標準時)'; Save-UiMapping; Wait-UiIdle; Start-UiAnalysis; Wait-UiIdle; $u.ViewBox.SelectedItem = '全件'; Assert-Equal 'ALT-1' $u.Grid.RecordAt(0).Message; Assert-Equal (Get-Ticks '2026-12-26T01:00:00+09:00') $u.Grid.RecordAt(0).Index.UtcTicks
        }
        It 'ヘッダーのない CSV で、日時の書式と日時列をまとめて指定できる' {
            $u.Files.Clear(); $u.NeedLoad = $true; Add-UiFiles @($ctx.NoHeader); Wait-UiIdle; Assert-Match 'ヘッダーあり' $u.FormatBox.Text
            $u.TsFormatBox.Text = 'MM/dd/yyyy HH:mm:ss'; $u.MapGrid.Rows[0].Cells['column'].Value = '12/26/2026 01:00:00'; Save-UiMapping; Wait-UiIdle; Assert-Match 'ヘッダーなし' $u.FormatBox.Text; Assert-Equal '列1' $u.MapGrid.Rows[0].Cells['column'].Value
            Start-UiAnalysis; Wait-UiIdle; Assert-Equal $null $u.LastError; $u.ViewBox.SelectedItem = '全件'; Assert-Equal 2 $u.Grid.RowCount; Assert-Equal 'hello there from the service' $u.Grid.RecordAt(0).Message; Assert-True $u.Grid.RecordAt(0).HasTime
        }
        It '列の割り当てを、列構成が同じ他のファイルにもまとめて適用する' {
            $u.Files.Clear(); $u.NeedLoad = $true; Add-UiFiles @($ctx.Custom, $ctx.Custom2); Wait-UiIdle; Assert-Equal 2 $u.Files.Count; Assert-True $u.ApplyAllBox.Checked
            $u.MapGrid.Rows[1].Cells['column'].Value = 'other'; Save-UiMapping; Wait-UiIdle
            foreach ($f in $u.Files) { Assert-Equal '' $f.Info.FatalError; Assert-Equal 'other' $f.Info.ColumnNames[$f.Info.Format.RoleIndex('message')] $f.Path }
        }
        It 'ヘッダーのない CSV が複数あっても、片方の割り当てを他方に適用できる' {
            $u.Files.Clear(); $u.NeedLoad = $true; Add-UiFiles @($ctx.NoHeader, $ctx.NoHeader2); Wait-UiIdle
            # 最初は 1 行目の値が列名になるため、1 つずつ指定する。適用後は同じ列名になり、もう一度適用すると両方が対象になる。
            foreach ($k in 0, 1, 0) {
                $u.FileList.SelectedIndices.Clear(); $u.FileList.Items[$k].Selected = $true; [Windows.Forms.Application]::DoEvents()
                $u.TsFormatBox.Text = 'MM/dd/yyyy HH:mm:ss'; $u.MapGrid.Rows[0].Cells['column'].Value = $u.Files[$k].Info.ColumnNames[0]; Save-UiMapping; Wait-UiIdle
            }
            foreach ($f in $u.Files) { Assert-Equal '' $f.Info.FatalError $f.Path; Assert-True (-not $f.Info.Format.HasHeader); Assert-Equal 0 $f.Info.Format.RoleIndex('timestamp') }
            Assert-Equal '列1' $u.Files[1].Settings['mapping']['timestamp']
        }
        It 'キャンセルした後も操作を続けられる' {
            $u.Files.Clear(); $u.NeedLoad = $true; Add-UiFiles @(Join-Path $ctx.Dir 'ログ.csv'); Wait-UiIdle; $u.LevelList.SetItemChecked(7, $true); Start-UiAnalysis; $u.CancelButton.PerformClick(); Wait-UiIdle; Assert-Equal 'CANCELLED' $u.LastError.Code; Assert-True $u.RunButton.Enabled; Start-UiAnalysis; Wait-UiIdle; Assert-Equal $null $u.LastError; Assert-Equal '3,000' $u.Kpi.total.Text
        }
        It 'Excel を使わずに、表示対象のログを CSV に出力する' {
            $u.FileNameBox.Text = '一覧だけ'; $u.ThresholdBox.Value = 1500; Start-UiAnalysis; Wait-UiIdle; $u.ViewBox.SelectedIndex = 0; Start-UiExport -CsvOnly; Wait-UiIdle; Assert-Equal $null $u.LastError; Assert-Equal 1 $u.LastFiles.Count; Assert-Equal '.csv' ([IO.Path]::GetExtension($u.LastFiles[0]))
            Assert-Equal ([int]$u.Session.Filter.Displayed) @(Import-Csv -LiteralPath $u.LastFiles[0] -Encoding UTF8).Count; Assert-Equal 1500.0 $u.Session.Analysis.Metrics[0].All.Threshold; Assert-Equal 1 @(Get-ChildItem -LiteralPath (Join-Path $ctx.Dir '出力') -Filter '*.run.json').Count
        }
        It 'Excel の資料を画面から作成する (Excel の処理中も画面が応答する)' {
            if (-not $ctx.Excel) { Skip-Test 'Excel がインストールされていません' }
            foreach ($r in $u.SheetGrid.Rows) { if ($r.Tag -notin 'summary', 'conditions') { $r.Cells['mode'].Value = '出力しない' } }; $u.CsvBox.Checked = $true; $u.FileNameBox.Text = '画面から出力'; Start-UiExport
            $max = 0; $sw = [Diagnostics.Stopwatch]::StartNew(); while ($null -ne $u.Job) { [Windows.Forms.Application]::DoEvents(); $max = [Math]::Max($max, $sw.ElapsedMilliseconds); $sw.Restart(); Start-Sleep -Milliseconds 5 }
            Assert-Equal $null $u.LastError; Assert-Equal @('.csv', '.xlsx') @($u.LastFiles | ForEach-Object { [IO.Path]::GetExtension($_) } | Sort-Object); foreach ($f in $u.LastFiles) { Assert-True (Test-Path -LiteralPath $f) $f }; Assert-True ($max -lt 2000) "画面が $max ミリ秒応答しませんでした"
        }
        It 'ファイル一覧のない設定でも相対パスで指定したファイルの条件を反映する' {
            $c = Get-CwlConfig
            $c.input.files = @(@{ path = (Resolve-Path -LiteralPath $u.Files[0].Path -Relative); label = '再読み込み' })
            $p = Join-Path $ctx.Dir '個別設定.json'; Write-CwlJson $p $c
            Open-UiConditions $p; Wait-UiIdle
            Assert-True $u.NeedLoad
            Assert-Equal '再読み込み' $u.Files[0].Settings.label
            Start-UiAnalysis; Wait-UiIdle
            Assert-Equal '再読み込み' $u.Session.Load.Store.Files[0].Label
        }
        It '表示倍率に合わせて部品の大きさを変える' { # 日本語フォントがない環境 (英語版の CI など) では、Windows が代わりのフォントを選ぶ。
            if (@((New-Object Drawing.Text.InstalledFontCollection).Families | Where-Object { $_.Name -eq 'Meiryo UI' }).Count) { Assert-Equal 'Meiryo UI' $u.Form.Font.Name }; Assert-True ([Math]::Abs($u.LabelBox.Width - 130 * $u.Scale) -le 2) "幅 $($u.LabelBox.Width)、倍率 $($u.Scale)" }
    }
}
# 表示倍率を変えて、部品が画面の外や他の部品の下に隠れないことを確認する。
function Get-HiddenControls {
    param([Windows.Forms.Control]$Parent, [string]$Path)
    foreach ($c in $Parent.Controls) {
        if (-not $c.Visible) { continue }
        $name = "$Path > $($c.GetType().Name)$(if ($c.Text) { "「$($c.Text.Substring(0, [Math]::Min($c.Text.Length, 12)))」" })"
        # スクロールできる領域では、スクロールの範囲に入っていれば到達できる。
        $scroll = $Parent -is [Windows.Forms.ScrollableControl] -and $Parent.AutoScroll -and $c.Right -le $Parent.ClientSize.Width + 3 -and $c.Bottom - $Parent.AutoScrollPosition.Y -le $(if ($Parent.VerticalScroll.Visible) { $Parent.VerticalScroll.Maximum } else { $Parent.ClientSize.Height }) + 3
        if (($c.Right -gt $Parent.ClientSize.Width + 3 -or $c.Bottom -gt $Parent.ClientSize.Height + 3) -and -not $scroll) { "$name (右下 $($c.Right),$($c.Bottom) / 領域 $($Parent.ClientSize.Width),$($Parent.ClientSize.Height))" }
        if ($c -is [Windows.Forms.DataGridView] -and $c.Height -lt 50) { "$name の高さが $($c.Height) しかない" }
        if ($c -is [Windows.Forms.Panel] -or $c -is [Windows.Forms.TabControl] -or $c -is [Windows.Forms.SplitContainer]) { Get-HiddenControls $c $name }
    }
}
$layout = @{}
foreach ($scale in 0.8, 1.2, 1.4) {
    $layout[$scale] = New-Object 'System.Collections.Generic.List[string]'
    Show-CwlGui -Config (Get-CwlConfig) -OutputPath $dir -LogDirectory (Join-Path $dir 'logs') -TestScale $scale -TestScript {
        param($u)
        Wait-UiIdle
        foreach ($p in $u.Tabs.TabPages) { $u.Tabs.SelectedTab = $p; [Windows.Forms.Application]::DoEvents(); foreach ($x in Get-HiddenControls $p $p.Text) { $layout[$scale].Add($x) } }
        foreach ($x in Get-HiddenControls $u.Form '画面') { $layout[$scale].Add($x) }
        foreach ($k in $u.Kpi.Keys) { $l = $u.Kpi[$k]; $l.Text = '1,000,000'; $w = [Windows.Forms.TextRenderer]::MeasureText($l.Text, $l.Font).Width; if ($l.Width -lt $w -or $l.Height -lt $l.Font.Height) { $layout[$scale].Add("件数サマリーの $k が切れる (幅 $($l.Width) / 必要 $w、高さ $($l.Height) / 必要 $($l.Font.Height))") } }
        $u.Tabs.SelectedTab = $u.Tabs.TabPages[5]; [Windows.Forms.Application]::DoEvents(); $t = $u.Tabs.TabPages[5].Controls[0]; $layout["scroll $scale"] = $t.VerticalScroll.Visible -or $u.SheetGrid.Bottom -le $t.ClientSize.Height
    }.GetNewClosure()
}
Describe 'GUI の配置' { foreach ($scale in 0.8, 1.2, 1.4) { It "表示倍率をこの環境の $scale 倍にしても、部品が隠れない" { Assert-Equal '' (($layout[$scale] | Select-Object -Unique -First 5) -join ' / '); Assert-True $layout["scroll $scale"] 'Excel のシートの一覧に到達できません' }.GetNewClosure() } }

Describe 'GUI の終了' { It '画面を閉じた後に、一時ファイルを残さない' { $t = Get-CwlTempDirectory (Get-CwlConfig); Assert-Equal 0 @(Get-ChildItem -LiteralPath $t -File -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -gt (Get-Date).AddMinutes(-3) -and $_.Name -like "*$PID*" }).Count } }
Complete-Tests
