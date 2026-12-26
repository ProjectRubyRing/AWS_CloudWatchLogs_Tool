# 外部モジュールに依存しない小さなテスト基盤。
# 結果は Passed / Failed / Skipped (未実施) の 3 つに分け、未実施を成功に数えない。
Set-StrictMode -Version 2.0

$script:Results = New-Object 'System.Collections.Generic.List[object]'
$script:Group = ''
$script:TempDirs = New-Object 'System.Collections.Generic.List[string]'

function Describe { param([string]$Name, [scriptblock]$Body) $old = $script:Group; $script:Group = if ($old) { "$old / $Name" } else { $Name }; try { & $Body } catch { Add-TestResult '(準備処理)' 'Failed' $_ 0 } finally { $script:Group = $old } }

function It {
    param([string]$Name, [scriptblock]$Body)
    $sw = [Diagnostics.Stopwatch]::StartNew()
    try { [void](& $Body); Add-TestResult $Name 'Passed' $null $sw.ElapsedMilliseconds }
    catch {
        if ($_.Exception.Message -like 'CWL-SKIP:*') { Add-TestResult $Name 'Skipped' $_.Exception.Message.Substring(9) $sw.ElapsedMilliseconds }
        else { Add-TestResult $Name 'Failed' $_ $sw.ElapsedMilliseconds }
    }
}

function Skip-Test { param([string]$Reason) throw "CWL-SKIP:$Reason" }

function Add-TestResult {
    param([string]$Name, [string]$Status, $Detail, [long]$Milliseconds)
    $text = ''
    if ($Detail -is [Management.Automation.ErrorRecord]) { $text = "$($Detail.Exception.Message) @ $($Detail.InvocationInfo.ScriptName -replace '^.*[\\/]', ''):$($Detail.InvocationInfo.ScriptLineNumber)" } elseif ($Detail) { $text = [string]$Detail }
    $script:Results.Add([pscustomobject]@{ Group = $script:Group; Name = $Name; Status = $Status; Detail = $text; Milliseconds = $Milliseconds })
    $mark = switch ($Status) { 'Passed' { '  [成功] ' } 'Failed' { '  [失敗] ' } default { '  [未実施] ' } }
    if ($Status -ne 'Passed') { [Console]::Out.WriteLine("$mark$($script:Group) / $Name  $text") }
}

function Format-TestValue { param($V) if ($null -eq $V) { return '<null>' } if ($V -is [array]) { return '[' + (($V | ForEach-Object { Format-TestValue $_ }) -join ', ') + ']' } return "「$V」($($V.GetType().Name))" }

function Assert-Equal {
    param($Expected, $Actual, [string]$Message = '')
    $same = if ($null -eq $Expected -or $null -eq $Actual) { $null -eq $Expected -and $null -eq $Actual }
    elseif ($Expected -is [array] -or $Actual -is [array]) { (@($Expected) -join [char]1) -ceq (@($Actual) -join [char]1) -and @($Expected).Count -eq @($Actual).Count }
    elseif ($Expected -is [string] -or $Actual -is [string]) { [string]$Expected -ceq [string]$Actual }
    else { $Expected -eq $Actual }
    if (-not $same) { throw "期待値 $(Format-TestValue $Expected) に対し、実際は $(Format-TestValue $Actual)。$Message" }
}
function Assert-True { param($Condition, [string]$Message = '条件が成り立ちません') if (-not $Condition) { throw $Message } }
function Assert-Match { param([string]$Pattern, [string]$Actual) if ($Actual -notmatch $Pattern) { throw "「$Actual」が /$Pattern/ に一致しません。" } }
function Assert-Close { param([double]$Expected, [double]$Actual, [double]$Tolerance = 1e-9) if ([Math]::Abs($Expected - $Actual) -gt $Tolerance) { throw "期待値 $Expected に対し、実際は $Actual (許容差 $Tolerance)。" } }
function Assert-Throws {
    param([scriptblock]$Body, [string]$Pattern = '')
    $caught = $null
    try { [void](& $Body) } catch { $caught = $_ }
    if ($null -eq $caught) { throw '例外が発生しませんでした。' }
    # PowerShell が包んだ例外の中にある、元の例外まで含めて確認する。
    $messages = @(for ($ex = $caught.Exception; $null -ne $ex; $ex = $ex.InnerException) { $ex.Message })
    if ($Pattern -and -not @($messages | Where-Object { $_ -match $Pattern }).Count) { throw "例外の内容「$($messages -join ' ← ')」が /$Pattern/ に一致しません。" }
}

function New-TestDirectory {
    <# 日本語と空白を含む一時フォルダーを作る。テスト終了時に削除する。 #>
    $d = Join-Path ([IO.Path]::GetTempPath()) ('CWL テスト {0}' -f [Guid]::NewGuid().ToString('N').Substring(0, 8))
    [void](New-Item -ItemType Directory -Path $d -Force); $script:TempDirs.Add($d); return $d
}
function Write-TestFile { param([string]$Path, [string]$Text, [Text.Encoding]$Encoding = (New-Object Text.UTF8Encoding $false)) [IO.File]::WriteAllText($Path, $Text, $Encoding); return $Path }

function Complete-Tests {
    <# 結果を JSON に書き出し、失敗があれば終了コード 1 を返す。 #>
    foreach ($d in $script:TempDirs) { try { [IO.Directory]::Delete($d, $true) } catch { Write-Verbose $_.Exception.Message } }
    $p = @($script:Results | Where-Object { $_.Status -eq 'Passed' }).Count; $f = @($script:Results | Where-Object { $_.Status -eq 'Failed' }).Count; $s = @($script:Results | Where-Object { $_.Status -eq 'Skipped' }).Count
    if ($env:CWL_TEST_RESULT) { [IO.File]::WriteAllText($env:CWL_TEST_RESULT, (ConvertTo-Json $script:Results.ToArray() -Depth 4), (New-Object Text.UTF8Encoding $false)) }
    [Console]::Out.WriteLine("  成功 $p / 失敗 $f / 未実施 $s")
    if ($f -gt 0) { exit 1 }
    exit 0
}

Export-ModuleMember -Function Describe, It, Skip-Test, Assert-Equal, Assert-True, Assert-Match, Assert-Close, Assert-Throws, New-TestDirectory, Write-TestFile, Complete-Tests
