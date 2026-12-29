# 画面の広さと表示倍率ごとに、修正前 (new) と修正後 (fix) で見えるものを測る。
param([string]$Ver, [string]$Root, [string]$Label, [double]$Scale, [string]$Shot)
. "$PSScriptRoot\common.ps1"
$in = 'C:\v\in'; $work = "C:\v\layout\$Ver-$Label-$Scale"; [void](New-Item -ItemType Directory $work -Force)
Import-Module "$Root\src\CwlAnalysis.psm1"; Import-Module "$Root\src\Gui.psm1"
$res = New-Object 'System.Collections.Generic.List[string]'
Show-CwlGui -Config (Get-CwlConfig) -InputPath @("$in\mid.csv") -OutputPath $work -LogDirectory "$work\logs" -TestScale $Scale -TestScript {
    param($u)
    function Measure-View([string]$what) {
        [Windows.Forms.Application]::DoEvents(); $g = $u.Grid; $f = $u.Form
        $clip = @(foreach ($k in $u.Kpi.Keys) { $l = $u.Kpi[$k]; if ($l.Width -lt [Windows.Forms.TextRenderer]::MeasureText($l.Text, $l.Font).Width) { $k } })
        $lab = @(foreach ($c in $u.KpiCells) { $l = $c.Controls[0]; if ($l.Right -gt $c.ClientSize.Width) { $l.Text } })
        # 一覧のうち、親の枠に切り取られずに見えている高さ
        $rect = $g.RectangleToScreen($g.ClientRectangle); $p = $g.Parent; while ($p) { $rect = [Drawing.Rectangle]::Intersect($rect, $p.RectangleToScreen($p.ClientRectangle)); $p = $p.Parent }
        $body = [Math]::Max(0, $rect.Height - $g.ColumnHeadersHeight); $rows = [Math]::Round($body / $g.RowTemplate.Height, 1)
        $scroll = if ($u.ContainsKey('ResultView')) { $u.ResultView.VerticalScroll.Visible } else { $false }
        return ('{0}: 件数 {1}列, 切れた件数={2}, 切れた項目名={3}, 一覧の高さ={4} 見えている高さ={5} (約{6}行), 右上の縦スクロール={7}' -f $what, $u.KpiPanel.ColumnCount, $clip.Count, $lab.Count, $g.Height, $rect.Height, $rows, $scroll)
    }
    Wait-UiIdle; $res.Add("画面 $($u.Form.Width)x$($u.Form.Height) / 右上 $($u.ResultSplit.Panel1.Width)x$($u.ResultSplit.Panel1.Height)")
    $res.Add((Measure-View '分析前'))
    Start-UiAnalysis; Wait-UiIdle; $res.Add((Measure-View '4,000件'))
    if ($Shot) { $b = New-Object Drawing.Bitmap $u.Form.Width, $u.Form.Height; $u.Form.DrawToBitmap($b, (New-Object Drawing.Rectangle 0, 0, $u.Form.Width, $u.Form.Height)); $b.Save($Shot, [Drawing.Imaging.ImageFormat]::Png); $b.Dispose() }
    $u.ViewBox.SelectedItem = 'ERROR 系'; $u.Grid.CurrentCell = $u.Grid.Rows[20].Cells[0]
    try { Show-UiAround 300; $res.Add("前後のログ: ok $($u.Grid.RowCount) 件") } catch { $res.Add("前後のログ: エラー $($_.Exception.Message)") }
    Wait-UiIdle; $res.Add((Measure-View '前後のログ')); Update-UiView
    foreach ($k in @($u.Kpi.Keys)) { if ($k -notin 'rate', 'time') { $u.Kpi[$k].Text = '1,234,567' } }; $res.Add((Measure-View '1,234,567件'))
    # 一覧を選ぶと、その位置まで自動でスクロールするか
    if ($u.ContainsKey('ResultView')) { [void]$u.Grid.Focus(); [Windows.Forms.Application]::DoEvents(); $res.Add((Measure-View '一覧を選んだ後')); $u.ResultView.AutoScrollPosition = New-Object Drawing.Point 0, 0 }
    # 利用者が境界を動かした場合
    $d = $u.ResultSplit.SplitterDistance; $u.ResultSplit.SplitterDistance = [Math]::Max($u.ResultSplit.Panel1MinSize, [int]($u.ResultSplit.Height * 0.3)); $res.Add((Measure-View '上下の境界を上へ')); $u.ResultSplit.SplitterDistance = [int]($u.ResultSplit.Height * 0.85); $res.Add((Measure-View '上下の境界を下へ')); $u.ResultSplit.SplitterDistance = $d
    $m = $u.MainSplit.SplitterDistance; $u.MainSplit.SplitterDistance = [int]($u.MainSplit.Width * 0.7); $res.Add((Measure-View '左右の境界を右へ')); $u.MainSplit.SplitterDistance = $m; $res.Add((Measure-View '元に戻した後'))
    $u.Form.WindowState = 'Maximized'; $res.Add((Measure-View '最大化')); $u.Form.WindowState = 'Normal'; $res.Add((Measure-View '最大化を解除'))
    $u.Form.Size = $u.Form.MinimumSize; $res.Add((Measure-View "最小 $($u.Form.Width)x$($u.Form.Height)"))
}
"## $Ver $Label x$Scale"; $res
