# Excel 出力のテスト用。XLSX の内部 (XML) を直接調べる関数と、Excel (COM) で開いて値を読む関数。
Set-StrictMode -Version 2.0
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
if (-not ('CwlTest.Native' -as [type])) { Add-Type -Namespace CwlTest -Name Native -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);' }

function Test-ExcelInstalled { return $null -ne [Type]::GetTypeFromProgID('Excel.Application') }

function Wait-ExcelExit {
    <# 指定した Excel プロセスの終了を待ち、残っていれば $false を返す。他のテストや利用者の Excel は数えない。 #>
    param([int]$ProcessId, [int]$Seconds = 10)
    for ($i = 0; $i -lt $Seconds * 10; $i++) { if (-not (Get-Process -Id $ProcessId -ErrorAction SilentlyContinue)) { return $true }; Start-Sleep -Milliseconds 100 }
    return $false
}

function Read-XlsxPackage {
    <# XLSX を ZIP として読み、部品名 → 文字列の一覧と、シートごとの情報を返す。Excel は使わない。 #>
    param([Parameter(Mandatory)][string]$Path)
    $parts = @{}
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try { foreach ($e in $zip.Entries) { $r = New-Object IO.StreamReader ($e.Open()), ([Text.Encoding]::UTF8); try { $parts[$e.FullName] = $r.ReadToEnd() } finally { $r.Dispose() } } } finally { $zip.Dispose() }
    $load = { param($n) $d = New-Object Xml.XmlDocument; $d.LoadXml($parts[$n]); $d }
    $wb = & $load 'xl/workbook.xml'
    $rels = @{}; foreach ($r in (& $load 'xl/_rels/workbook.xml.rels').DocumentElement.ChildNodes) { $rels[$r.GetAttribute('Id')] = 'xl/' + $r.GetAttribute('Target').TrimStart('/').Replace('xl/', '') }
    $sheets = [ordered]@{}
    foreach ($s in $wb.GetElementsByTagName('sheet')) {
        $file = $rels[$s.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')]
        $x = & $load $file
        $info = @{ Name = $s.GetAttribute('name'); State = $s.GetAttribute('state'); File = $file; Xml = $x; Tables = @(); Anchors = @(); Charts = @(); Frozen = $false; Orientation = ''; FitToWidth = ''; FitToHeight = '' }
        foreach ($p in $x.GetElementsByTagName('pane')) { if ($p.GetAttribute('state') -like 'frozen*') { $info.Frozen = $true } }
        foreach ($p in $x.GetElementsByTagName('pageSetup')) { $info.Orientation = $p.GetAttribute('orientation'); $info.FitToHeight = $p.GetAttribute('fitToHeight') }
        $relFile = 'xl/worksheets/_rels/' + [IO.Path]::GetFileName($file) + '.rels'
        if ($parts.ContainsKey($relFile)) {
            foreach ($r in (& $load $relFile).DocumentElement.ChildNodes) {
                $t = 'xl/' + ($r.GetAttribute('Target') -replace '^\.\./', '')
                if ($r.GetAttribute('Type') -like '*/table') { $tx = (& $load $t).DocumentElement; $info.Tables += @{ Name = $tx.GetAttribute('name'); Ref = $tx.GetAttribute('ref'); Filter = @($tx.GetElementsByTagName('autoFilter')).Count -gt 0 } }
                elseif ($r.GetAttribute('Type') -like '*/drawing') {
                    $dx = & $load $t
                    foreach ($a in $dx.GetElementsByTagName('xdr:twoCellAnchor')) { $f = $a.GetElementsByTagName('xdr:from')[0]; $o = $a.GetElementsByTagName('xdr:to')[0]; $info.Anchors += @{ FromCol = [int]$f.ChildNodes[0].InnerText; FromRow = [int]$f.ChildNodes[2].InnerText; ToCol = [int]$o.ChildNodes[0].InnerText; ToRow = [int]$o.ChildNodes[2].InnerText } }
                    $dr = 'xl/drawings/_rels/' + [IO.Path]::GetFileName($t) + '.rels'
                    if ($parts.ContainsKey($dr)) { foreach ($q in (& $load $dr).DocumentElement.ChildNodes) { if ($q.GetAttribute('Type') -like '*/chart') { $info.Charts += (& $load ('xl/' + ($q.GetAttribute('Target') -replace '^\.\./', ''))) } } }
                }
            }
        }
        $sheets[$info.Name] = $info
    }
    $names = @{}; foreach ($d in $wb.GetElementsByTagName('definedName')) { $names["$($d.GetAttribute('name'))|$($d.GetAttribute('localSheetId'))"] = $d.InnerText }
    return @{ Parts = $parts; Sheets = $sheets; Names = $names }
}

function ConvertFrom-CellRef {
    <# "B5:R20" を行・列の番号 (1 始まり) に変換する。 #>
    param([string]$Ref)
    $n = @(foreach ($m in [regex]::Matches($Ref, '\$?([A-Z]+)\$?(\d+)')) { $c = 0; foreach ($ch in $m.Groups[1].Value.ToCharArray()) { $c = $c * 26 + [int]$ch - 64 }; , @([int]$m.Groups[2].Value, $c) })
    return @{ Row1 = $n[0][0]; Col1 = $n[0][1]; Row2 = $n[$n.Count - 1][0]; Col2 = $n[$n.Count - 1][1] }
}

function Read-WorkbookValues {
    <#
      Excel でブックを開き、シートごとの全セルの値・数式の有無・表の範囲を読み取る。使用した Excel は必ず終了する。
      CheckText のシートでは、数値のセルの表示が「####」になっていないかも調べる。
    #>
    param([Parameter(Mandatory)][string]$Path, [string[]]$CheckText = @(), [int]$MaxTextRows = 60)
    [uint32]$excelPid = 0
    $app = $null; $wb = $null; $out = @{ Sheets = [ordered]@{}; Hash = @(); Opened = $false }
    try {
        $app = New-Object -ComObject Excel.Application
        $app.Visible = $false; $app.DisplayAlerts = $false; $app.AutomationSecurity = 3
        [void][CwlTest.Native]::GetWindowThreadProcessId([IntPtr]$app.Hwnd, [ref]$excelPid)
        $wb = $app.Workbooks.Open($Path, 0, $true)
        $out.Opened = $true
        foreach ($ws in $wb.Worksheets) {
            $used = $ws.UsedRange
            $v = $used.Value2
            if ($v -isnot [array]) { $one = New-Object 'object[,]' 1, 1; $one[0, 0] = $v; $v = $one }
            $tables = @(foreach ($lo in $ws.ListObjects) { @{ Name = $lo.Name; Address = $lo.Range.Address($false, $false); Filter = [bool]$lo.ShowAutoFilter } })
            $out.Sheets[$ws.Name] = @{ Values = $v; Row = $used.Row; Column = $used.Column; HasFormula = $used.HasFormula; Tables = $tables; Font = $used.Font.Name }
            if ($CheckText -contains $ws.Name) {
                $base = $v.GetLowerBound(0); $rows = [Math]::Min($v.GetLength(0), $MaxTextRows)
                for ($r = 0; $r -lt $rows; $r++) { for ($c = 0; $c -lt $v.GetLength(1); $c++) { if ($v[($r + $base), ($c + $base)] -is [double]) { $cell = $ws.Cells.Item($used.Row + $r, $used.Column + $c); $t = $cell.Text; if ($t -like '*##*') { $out.Hash += "$($ws.Name)!$($cell.Address($false, $false))" } } } }
            }
        }
    }
    finally {
        if ($null -ne $wb) { $wb.Close($false) }
        if ($null -ne $app) { $app.Quit() }
        foreach ($o in $wb, $app) { if ($null -ne $o) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($o) } }
        $wb = $null; $app = $null; $ws = $null; $used = $null; $lo = $null; $cell = $null; $tables = $null
        [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
        if ($excelPid) { [void](Wait-ExcelExit ([int]$excelPid)) }
    }
    return $out
}

function Get-TableRows {
    <# シートの中で、指定した見出しをすべて含む表を探し、行を辞書の一覧として返す。 #>
    param([Parameter(Mandatory)]$Sheet, [Parameter(Mandatory)][string[]]$Headers)
    $v = $Sheet.Values; $b = $v.GetLowerBound(0)
    foreach ($t in $Sheet.Tables) {
        $a = ConvertFrom-CellRef $t.Address; $names = @(for ($c = $a.Col1; $c -le $a.Col2; $c++) { [string]$v[($a.Row1 - $Sheet.Row + $b), ($c - $Sheet.Column + $b)] })
        if (@($Headers | Where-Object { $names -notcontains $_ }).Count) { continue }
        for ($r = $a.Row1 + 1; $r -le $a.Row2; $r++) { $d = [ordered]@{}; for ($c = 0; $c -lt $names.Count; $c++) { $d[$names[$c]] = $v[($r - $Sheet.Row + $b), ($a.Col1 + $c - $Sheet.Column + $b)] }; $d }
        return
    }
    throw "見出し「$($Headers -join ', ')」を持つ表がありません。"
}

function Find-CellBelow {
    <# 見出しの文字列を持つセルを探し、その下のセルの値を返す。 #>
    param([Parameter(Mandatory)]$Sheet, [string]$Label, [int]$Down = 1, [int]$Right = 0)
    $v = $Sheet.Values; $b = $v.GetLowerBound(0)
    for ($r = $b; $r -le $v.GetUpperBound(0); $r++) { for ($c = $b; $c -le $v.GetUpperBound(1); $c++) { if ([string]$v[$r, $c] -eq $Label) { return $v[($r + $Down), ($c + $Right)] } } }
    throw "見出し「$Label」がありません。"
}

Export-ModuleMember -Function Test-ExcelInstalled, Wait-ExcelExit, Read-XlsxPackage, ConvertFrom-CellRef, Read-WorkbookValues, Get-TableRows, Find-CellBelow
