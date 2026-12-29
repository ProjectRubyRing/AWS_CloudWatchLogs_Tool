$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object Text.UTF8Encoding $false
$script:PsExe = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
$script:Vers = 'old', 'new'
function Copy-Tree([string]$From, [string]$To) { [void](New-Item -ItemType Directory -Path $To -Force); & robocopy $From $To /E /NFL /NDL /NJH /NJS /XD .git | Out-Null; if ($LASTEXITCODE -ge 8) { throw "robocopy $LASTEXITCODE" }; $global:LASTEXITCODE = 0 }
function Start-Tool {
    param([string]$Exe = $script:PsExe, [string]$Arguments, [string]$Cwd, [hashtable]$Env = @{})
    $psi = New-Object Diagnostics.ProcessStartInfo $Exe, $Arguments
    $psi.UseShellExecute = $false; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true; $psi.CreateNoWindow = $true; $psi.WorkingDirectory = $Cwd
    $psi.StandardOutputEncoding = [Text.Encoding]::UTF8; $psi.StandardErrorEncoding = [Text.Encoding]::UTF8
    $psi.EnvironmentVariables['CWL_NOPAUSE'] = '1'
    foreach ($k in $Env.Keys) { if ($null -eq $Env[$k]) { $psi.EnvironmentVariables.Remove($k) } else { $psi.EnvironmentVariables[$k] = [string]$Env[$k] } }
    $w = [Diagnostics.Stopwatch]::StartNew()
    $p = [Diagnostics.Process]::Start($psi)
    return @{ P = $p; Out = $p.StandardOutput.ReadToEndAsync(); Err = $p.StandardError.ReadToEndAsync(); W = $w }
}
function Wait-Tool($h, [int]$Seconds = 300) {
    if (-not $h.P.WaitForExit($Seconds * 1000)) { try { $h.P.Kill() } catch { }; return @{ Code = 'TIMEOUT'; Out = $h.Out.Result; Err = $h.Err.Result; Ms = $h.W.ElapsedMilliseconds } }
    $h.P.WaitForExit()
    return @{ Code = $h.P.ExitCode; Out = $h.Out.Result; Err = $h.Err.Result; Ms = ($h.P.ExitTime - $h.P.StartTime).TotalMilliseconds }
}
function Invoke-Tool { param([string]$Exe = $script:PsExe, [string]$Arguments, [string]$Cwd, [hashtable]$Env = @{}, [int]$Seconds = 300) return Wait-Tool (Start-Tool -Exe $Exe -Arguments $Arguments -Cwd $Cwd -Env $Env) $Seconds }
$d0 = [DateTime]::UtcNow.Date
$script:Today = (@(-1, 0, 1 | ForEach-Object { $d0.AddDays($_).ToString('yyyy[-/]MM[-/]dd') }) -join '|')
$script:TodayC = (@(-1, 0, 1 | ForEach-Object { $d0.AddDays($_).ToString('yyyyMMdd') }) -join '|')
function Get-Normal([string]$t) {
    $t = $t -replace '(?i)([\\/])(old|new|ol2|fix)(?=[\\/])', '$1VER'
    $t = $t -replace "(?:$script:Today)([T ]\d\d:\d\d(:\d\d)?(\.\d+)?(Z|\s?[+-]\d\d:\d\d)?)?", 'NOW'
    $t = $t -replace "(?:$script:TodayC)_\d{6}(_\d+)*", 'STAMP'
    $t = $t -replace '~cwl_[0-9a-f]{12}', '~cwl_GUID'
    $t = $t -replace '\d+(\.\d+)? 秒(?=[、）)\s]|$)', 'N 秒'
    $t = $t -replace '(?m)(PID|プロセス)[ =:]*\d+', 'PID'
    $t = $t -replace '("(?:peakWorkingSetMB|[A-Za-z]*[sS]econds|elapsedMs)"): [\d.]+(E-\d+)?', '$1: N'
    return $t
}
function Save-Text([string]$Path, [string]$Text) { [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($Path)); [IO.File]::WriteAllText($Path, $Text, (New-Object Text.UTF8Encoding $false)) }
function Read-Shared([string]$Path) { $fs = New-Object IO.FileStream $Path, 'Open', 'Read', 'ReadWrite'; $rd = New-Object IO.StreamReader $fs, ([Text.Encoding]::UTF8); try { return $rd.ReadToEnd() } finally { $rd.Dispose() } }
