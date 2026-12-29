# 利用者と同じように Start.bat から画面を開き、表示されたら閉じる。
param([string]$Result)
. "$PSScriptRoot\common.ps1"
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
foreach ($v in $script:Vers) {
    $t = "C:\s\tmp\$v-first"; $h = Start-Tool -Exe $env:ComSpec -Arguments "/d /s /c """"C:\t\$v\tool\Start.bat"" C:\v\in\mid.csv""" -Cwd 'C:\' -Env @{ TEMP = $t; TMP = $t }
    $w = $null; $lim = (Get-Date).AddSeconds(60); while (-not $w -and (Get-Date) -lt $lim -and -not $h.P.HasExited) { Start-Sleep -Milliseconds 100; $w = @(Get-Process powershell | Where-Object { $_.Id -ne $PID -and $_.MainWindowTitle -like '*CloudWatch*' -and $_.MainWindowHandle -ne 0 })[0] }
    $title = if ($w) { $w.MainWindowTitle } else { 'NO WINDOW' }; $ms = $h.W.ElapsedMilliseconds; Start-Sleep -Seconds 5
    $b = [Windows.Forms.Screen]::PrimaryScreen.Bounds; $bmp = New-Object Drawing.Bitmap $b.Width, $b.Height; $g = [Drawing.Graphics]::FromImage($bmp); try { $g.CopyFromScreen(0, 0, 0, 0, $bmp.Size); $bmp.Save("$Result\window-$v.png") } catch { "screenshot: $($_.Exception.Message)" }
    if ($w) { [void]$w.CloseMainWindow() }; $r = Wait-Tool $h 60; "$v : window=[$title] shown after $ms ms, exit=$($r.Code) out=[$(($r.Out -replace '\s+', ' '))] err=[$($r.Err)]"
}
