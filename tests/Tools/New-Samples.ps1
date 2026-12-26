<#
.SYNOPSIS
  samples フォルダーの CSV を作成する。乱数の種を固定しているため、何度実行しても同じ内容になる。
.NOTES
  すべて架空のデータ。IP アドレスとドメインは、文書用・プライベート用に予約された範囲だけを使う。
#>
param([string]$OutputDirectory)
Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
if (-not $OutputDirectory) { $OutputDirectory = Join-Path $root 'samples' }
if (-not ('CwlTest.LogGenerator' -as [type])) { Add-Type -Path (Join-Path $PSScriptRoot 'LogGenerator.cs') }
$utf8 = New-Object Text.UTF8Encoding $false
$dir = @{}; foreach ($d in 'LogsInsights', 'LogEvents', 'StructuredLogs', 'JavaLogs', 'AggregatedLogs') { $dir[$d] = Join-Path $OutputDirectory $d; [void](New-Item -ItemType Directory -Path $dir[$d] -Force) }
function ConvertTo-CsvField { param([string]$Text) if ($Text.IndexOfAny([char[]]",`"`r`n") -ge 0) { return '"' + $Text.Replace('"', '""') + '"' } return $Text }
function Write-Sample { param([string]$Path, [string]$Header, $Rows) $sb = New-Object Text.StringBuilder; [void]$sb.Append($Header); foreach ($r in $Rows) { [void]$sb.Append("`n"); for ($i = 0; $i -lt $r.Count; $i++) { if ($i) { [void]$sb.Append(',') }; [void]$sb.Append((ConvertTo-CsvField ([string]$r[$i]))) } }; [IO.File]::WriteAllText($Path, $sb.ToString(), $utf8) }

# --- パターン B: 性能試験 2 回分 (2 回目は応答が遅く、途中で DB のタイムアウトが増える)
$t0 = New-Object DateTime 2026, 12, 26, 1, 0, 0
[void][CwlTest.LogGenerator]::Write((Join-Path $dir.LogsInsights 'load-test-1.csv'), 1500, $t0, 3600, 41, $false, 'insights', $true, 1.0)
[void][CwlTest.LogGenerator]::Write((Join-Path $dir.LogsInsights 'load-test-2.csv'), 1500, $t0.AddHours(3), 3600, 42, $true, 'insights', $true, 1.6)

# --- パターン C: コンソールのログイベント画面 (Epoch ミリ秒)、および API の結果を変換した形式
[void][CwlTest.LogGenerator]::Write((Join-Path $dir.LogEvents 'log-events-viewer-result.csv'), 400, $t0, 1800, 43, $false, 'viewer', $false, 1.0)
$epoch = New-Object DateTime 1970, 1, 1, 0, 0, 0; $rnd = New-Object Random 44; $task = '0a1b2c3d4e5f60718293a4b5c6d7e8f9'
$rows = for ($i = 0; $i -lt 60; $i++) { $ts = [long](($t0.AddSeconds($i * 20 + $rnd.NextDouble() * 5) - $epoch).TotalMilliseconds); $m = switch ($i % 12) { 5 { 'WARN  [batch] slow query detected: 2350 ms' } 9 { 'ERROR [batch] job failed: java.sql.SQLTransientConnectionException: connection is not available, request timed out after 30000ms' } default { "INFO  [batch] step $i finished in $(100 + $rnd.Next(400)) ms" } }; , @($ts, ($ts + 400 + $rnd.Next(1500)), $m, ('3781234567890{0:0000000000000000000000000000000000000000000}' -f $i), "batch/worker/$task") }
Write-Sample (Join-Path $dir.LogEvents 'filter-log-events.csv') 'timestamp,ingestionTime,message,eventId,logStreamName' $rows

# --- パターン D: JSON 構造化ログ
$rows = for ($i = 0; $i -lt 300; $i++) {
    $bad = $i -ge 120 -and $i -lt 150 -and $rnd.Next(3) -gt 0; $ms = if ($bad) { 3000 + $rnd.Next(2500) } else { 20 + $rnd.Next(180) }; $trace = '1-694dd5b0-{0:x24}' -f [int](1000 + [Math]::Floor($i / 2))
    $o = [ordered]@{ timestamp = $t0.AddSeconds($i * 4).ToString('yyyy-MM-ddTHH:mm:ss.fffZ'); level = $(if ($bad) { 'ERROR' } elseif ($i % 25 -eq 0) { 'WARN' } else { 'INFO' }); logger = 'com.example.order.OrderController'; thread = "http-nio-8080-exec-$(1 + $i % 8)"; message = $(if ($bad) { 'Payment API call failed' } elseif ($i % 25 -eq 0) { 'Retrying payment API call' } else { 'Order accepted' }); traceId = $trace; requestId = ('req-{0:00000}' -f $i); context = [ordered]@{ httpStatus = $(if ($bad) { 502 } else { 200 }); duration = $ms; path = '/orders'; items = @(1 + $rnd.Next(5)) } }
    if ($bad) { $o['exception'] = 'java.net.SocketTimeoutException: Read timed out' }
    , @($t0.AddSeconds($i * 4).ToString('yyyy-MM-dd HH:mm:ss.fff'), (ConvertTo-Json $o -Compress -Depth 5), "ecs/order-api/$task")
}
Write-Sample (Join-Path $dir.StructuredLogs 'order-api.csv') '@timestamp,@message,@logStream' $rows

# --- パターン G: 複数行のスタックトレース。split-stacktrace.csv は、1 行ごとに別のイベントへ分割された例
$npe = "java.lang.NullPointerException: Cannot invoke `"com.example.Customer.getName()`" because `"customer`" is null`n`tat com.example.CustomerService.find(CustomerService.java:58)`n`tat com.example.CustomerResource.get(CustomerResource.java:31)`n`tat org.jboss.resteasy.core.MethodInjectorImpl.invoke(MethodInjectorImpl.java:170)"
$db = "org.hibernate.exception.JDBCConnectionException: Unable to acquire JDBC Connection`n`tat org.hibernate.exception.internal.SQLStateConversionDelegate.convert(SQLStateConversionDelegate.java:98)`n`tat com.example.OrderRepository.save(OrderRepository.java:44)`nCaused by: jakarta.resource.ResourceException: IJ000453: Unable to get managed connection for java:jboss/datasources/AppDS`n`tat org.jboss.jca.core.connectionmanager.AbstractConnectionManager.getManagedConnection(AbstractConnectionManager.java:704)`n`t... 24 more`nCaused by: jakarta.resource.ResourceException: IJ000655: No managed connections available within configured blocking timeout (30000 [ms])`n`tat org.jboss.jca.core.connectionmanager.pool.mcp.SemaphoreConcurrentLinkedQueueManagedConnectionPool.getConnection(SemaphoreConcurrentLinkedQueueManagedConnectionPool.java:570)`n`t... 28 more"
$rows = @(
    , @('2026-12-26 01:00:00.012', '10:00:00,012 INFO  [org.jboss.as] (MSC service thread 1-1) WFLYSRV0049: JBoss EAP 8.0.0.GA (WildFly Core 21.0.5.Final-redhat-00001) starting')
    , @('2026-12-26 01:00:14.230', '10:00:14,230 INFO  [org.wildfly.extension.undertow] (MSC service thread 1-4) WFLYUT0006: Undertow HTTP listener default listening on 0.0.0.0:8080')
    , @('2026-12-26 01:00:19.871', '10:00:19,871 INFO  [org.jboss.as] (Controller Boot Thread) WFLYSRV0025: JBoss EAP 8.0.0.GA started in 21034ms - Started 612 of 844 services')
    for ($i = 0; $i -lt 40; $i++) {
        $s = $t0.AddSeconds(60 + $i * 37); $x = $s.ToString('yyyy-MM-dd HH:mm:ss.fff'); $l = $s.AddHours(9).ToString('HH:mm:ss,fff'); $n = "(default task-$(1 + $i % 6))"
        if ($i % 13 -eq 6) { , @($x, "$l ERROR [io.undertow.request] $n UT005023: Exception handling request to /api/customers/$(100 + $i): $npe") }
        elseif ($i % 11 -eq 7) { , @($x, "$l ERROR [com.example.OrderResource] $n requestId=req-$i order registration failed`n$db") }
        elseif ($i % 9 -eq 4) { , @($x, "$l WARN  [org.jboss.jca.core.connectionmanager.pool.strategy.OnePool] $n IJ000604: Throwable while attempting to get a new connection: null") }
        else { , @($x, "$l INFO  [com.example.OrderResource] $n requestId=req-$i GET /api/orders/$i completed in $(20 + $rnd.Next(300)) ms") }
    }
    , @('2026-12-26 01:26:00.500', '10:26:00,500 INFO  [org.jboss.as.server] (Thread-1) WFLYSRV0220: Server shutdown has been requested via an OS signal')
    , @('2026-12-26 01:26:02.910', '10:26:02,910 INFO  [org.jboss.as] (MSC service thread 1-2) WFLYSRV0050: JBoss EAP 8.0.0.GA stopped in 2388ms')
)
Write-Sample (Join-Path $dir.JavaLogs 'jboss-eap.csv') '@timestamp,@message' $rows
$k = 0; $rows = @(foreach ($block in @("10:30:00,100 ERROR [com.example.OrderResource] (default task-3) order registration failed`n$db", '10:30:05,000 INFO  [com.example.OrderResource] (default task-3) GET /api/orders/9 completed in 31 ms')) { foreach ($line in $block -split "`n") { , @($t0.AddMinutes(30).AddMilliseconds(100 + $k).ToString('yyyy-MM-dd HH:mm:ss.fff'), $line, "ecs/back/$task"); $k++ }; $k += 4900 })
Write-Sample (Join-Path $dir.JavaLogs 'split-stacktrace.csv') '@timestamp,@message,@logStream' $rows

# --- パターン F: Logs Insights の集計結果 (ログの明細ではない)
$rows = for ($i = 0; $i -lt 24; $i++) { $peak = $i -ge 10 -and $i -lt 14; , @($t0.AddMinutes($i * 5).ToString('yyyy-MM-dd HH:mm:ss.fff'), (900 + $rnd.Next(200)), $(if ($peak) { 25 + $rnd.Next(20) } else { $rnd.Next(4) }), [Math]::Round($(if ($peak) { 900 } else { 120 }) + $rnd.NextDouble() * 60, 2), $(if ($peak) { 10000 + $rnd.Next(300) } else { 400 + $rnd.Next(500) }), $(if ($peak) { 5200 + $rnd.Next(800) } else { 260 + $rnd.Next(120) })) }
Write-Sample (Join-Path $dir.AggregatedLogs 'errors-by-5m.csv') 'bin(5m),requestCount,errorCount,avg(duration),max(duration),"pct(duration, 95)"' $rows
[Console]::Out.WriteLine("サンプルを作成しました: $OutputDirectory")
