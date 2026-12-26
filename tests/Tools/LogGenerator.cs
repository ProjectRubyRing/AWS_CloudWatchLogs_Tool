// 試験用・サンプル用のログ生成器。乱数の種を固定するため、同じ引数なら常に同じ内容になる。
// 実在のシステムのログは含まない。IP アドレスとドメインは文書用・プライベート用の範囲だけを使う。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace CwlTest
{
    public sealed class GeneratedCounts
    {
        public int Records, Error, Warn, HealthCheck, SocketTimeout, MultiLine, Http5xx;
        public Dictionary<string, int> ErrorByTask = new Dictionary<string, int>();
        public Dictionary<string, int> ByContainer = new Dictionary<string, int>();
        public List<double> Durations = new List<double>();
        public string SampleTraceId = "";
        public int SampleTraceRecords;
        public DateTime FirstUtc = DateTime.MaxValue, LastUtc = DateTime.MinValue;
    }

    public static class LogGenerator
    {
        private sealed class Row { public DateTime Utc; public string Message, Stream; public long Seq; }

        private static readonly string[] Paths = { "/api/orders", "/api/customers", "/api/items", "/api/reports/monthly", "/api/login", "/api/stock" };
        private static readonly string[] Methods = { "GET", "GET", "GET", "POST", "GET", "PUT" };

        /// <summary>
        /// ECS (フロント・バック・サイドカー) を模したログを生成する。
        /// incident=true の場合、期間の 40%～55% の範囲で DB 応答待ちのタイムアウトが増える。
        /// format: insights (B) / viewer (C) / basic (A)
        /// </summary>
        public static GeneratedCounts Write(string path, int records, DateTime startUtc, double seconds, int seed, bool incident, string format, bool descending, double slowFactor)
        {
            Random rnd = new Random(seed);
            GeneratedCounts c = new GeneratedCounts();
            string[] tasks = new string[4];
            for (int i = 0; i < tasks.Length; i++) { StringBuilder sb = new StringBuilder(); for (int k = 0; k < 32; k++) sb.Append("0123456789abcdef"[rnd.Next(16)]); tasks[i] = sb.ToString(); }
            List<Row> rows = new List<Row>(records + 64);
            long seq = 0;
            int req = 0, gc = 0;
            double heap = 300;
            double step = seconds / Math.Max(1, records) * 2.75; // 1 回の処理で平均 2.7 行を出力するため、期間全体に行き渡るよう間隔を広げる
            double t = 0;
            while (rows.Count < records)
            {
                t += step * (0.2 + 1.6 * rnd.NextDouble()) * 1.0;
                if (t > seconds) t = seconds * rnd.NextDouble();
                DateTime utc = startUtc.AddMilliseconds(Math.Floor(t * 1000));
                double phase = t / seconds;
                bool bad = incident && phase >= 0.40 && phase < 0.55;
                int task = rnd.Next(4);
                if (bad && rnd.Next(100) < 45) task = 2; // 障害時は 1 つのタスクに偏らせる
                int kind = rnd.Next(1000);
                if (kind < 120) Health(rows, c, utc, tasks[task], ref seq);
                else if (kind < 150)
                {
                    heap += 15 + rnd.NextDouble() * 10;
                    if (heap > 900) heap = 280;
                    double pause = 4 + rnd.NextDouble() * 18 + (bad ? 25 : 0);
                    Add(rows, c, utc, "ecs/back/" + tasks[task], string.Format(CultureInfo.InvariantCulture, "[{0}+0900][info][gc] GC({1}) Pause Young (Normal) (G1 Evacuation Pause) {2}M->{3}M(1024M) {4:0.000}ms", utc.AddHours(9).ToString("yyyy-MM-ddTHH:mm:ss.fff", CultureInfo.InvariantCulture), gc++, (int)heap + 200, (int)heap, pause), ref seq);
                }
                else if (kind < 165) Add(rows, c, utc, "ecs/cwagent/" + tasks[task], utc.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture) + "Z I! [logagent] piping log from stdout to cloudwatch with retention -1", ref seq);
                else if (kind < 168) { Add(rows, c, utc, "ecs/cwagent/" + tasks[task], utc.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture) + "Z E! [outputs.cloudwatchlogs] Aws error received when sending logs: RequestError: send request failed", ref seq); c.Error++; Err(c, tasks[task]); }
                else if (kind < 171) { Add(rows, c, utc, "ecs/adot/" + tasks[task], utc.ToString("yyyy-MM-ddTHH:mm:ss.fff", CultureInfo.InvariantCulture) + "Z\terror\texporterhelper/queue_sender.go:128\tExporting failed. Dropping data.\t{\"kind\": \"exporter\", \"name\": \"awsxray\", \"error\": \"context deadline exceeded\"}", ref seq); c.Error++; Err(c, tasks[task]); }
                else Request(rows, c, rnd, utc, tasks[task], ++req, bad, slowFactor, ref seq);
            }
            if (rows.Count > records) { for (int i = records; i < rows.Count; i++) Uncount(c, rows[i]); rows.RemoveRange(records, rows.Count - records); }
            rows.Sort(delegate(Row a, Row b) { int d = a.Utc.CompareTo(b.Utc); return d != 0 ? d : a.Seq.CompareTo(b.Seq); });
            if (descending)
            {
                // Logs Insights の既定 (降順)。同時刻の並びは元の順序を保つ。
                List<Row> rev = new List<Row>(rows.Count);
                int e = rows.Count;
                while (e > 0) { int s = e - 1; while (s > 0 && rows[s - 1].Utc == rows[e - 1].Utc) s--; for (int i = s; i < e; i++) rev.Add(rows[i]); e = s; }
                rows = rev;
            }
            c.Records = rows.Count;
            using (StreamWriter w = new StreamWriter(path, false, new UTF8Encoding(false)))
            {
                w.NewLine = "\n";
                if (format == "viewer") w.Write("timestamp,message,logStreamName");
                else if (format == "basic") w.Write("@timestamp,@message");
                else w.Write("@timestamp,@message,@logStream,@log");
                foreach (Row r in rows)
                {
                    w.Write('\n');
                    if (format == "viewer") w.Write(((r.Utc.Ticks - 621355968000000000L) / 10000).ToString(CultureInfo.InvariantCulture));
                    else w.Write(r.Utc.ToString("yyyy-MM-dd HH:mm:ss.fff", CultureInfo.InvariantCulture));
                    w.Write(',');
                    w.Write(Q(r.Message));
                    if (format == "basic") continue;
                    w.Write(',');
                    w.Write(r.Stream);
                    if (format != "viewer") w.Write(",123456789012:/ecs/intra-api");
                    if (r.Utc < c.FirstUtc) c.FirstUtc = r.Utc;
                    if (r.Utc > c.LastUtc) c.LastUtc = r.Utc;
                }
            }
            return c;
        }

        private static string Q(string s)
        {
            return s.IndexOfAny(new[] { ',', '"', '\n', '\r' }) < 0 ? s : "\"" + s.Replace("\"", "\"\"") + "\"";
        }

        private static void Err(GeneratedCounts c, string task) { int n; c.ErrorByTask.TryGetValue(task, out n); c.ErrorByTask[task] = n + 1; }

        private static void Add(List<Row> rows, GeneratedCounts c, DateTime utc, string stream, string message, ref long seq)
        {
            Row r = new Row();
            r.Utc = utc; r.Stream = stream; r.Message = message; r.Seq = seq++;
            rows.Add(r);
            string con = stream.Split('/')[1];
            int n;
            c.ByContainer.TryGetValue(con, out n);
            c.ByContainer[con] = n + 1;
            if (message.IndexOf('\n') >= 0) c.MultiLine++;
            if (message.IndexOf("SocketTimeoutException", StringComparison.Ordinal) >= 0) c.SocketTimeout++;
        }

        /// <summary>件数をそろえるために切り捨てる行を、期待値の集計からも取り除く。</summary>
        private static void Uncount(GeneratedCounts c, Row r)
        {
            string[] seg = r.Stream.Split('/');
            c.ByContainer[seg[1]]--;
            if (r.Message.IndexOf('\n') >= 0) c.MultiLine--;
            if (r.Message.IndexOf("SocketTimeoutException", StringComparison.Ordinal) >= 0) c.SocketTimeout--;
            if (r.Message.IndexOf(" ERROR [", StringComparison.Ordinal) > 0) { c.Error--; c.ErrorByTask[seg[2]]--; }
            if (r.Message.IndexOf(" WARN  [", StringComparison.Ordinal) > 0) c.Warn--;
            if (r.Message.IndexOf("\" 50", StringComparison.Ordinal) > 0) c.Http5xx--;
            if (r.Message.IndexOf(" completed in ", StringComparison.Ordinal) > 0) c.Durations.RemoveAt(c.Durations.Count - 1);
            if (c.SampleTraceId.Length > 0 && r.Message.IndexOf(c.SampleTraceId, StringComparison.Ordinal) >= 0) c.SampleTraceRecords--;
        }

        private static void Health(List<Row> rows, GeneratedCounts c, DateTime utc, string task, ref long seq)
        {
            c.HealthCheck++;
            Add(rows, c, utc, "ecs/front/" + task, "10.0.1.200 - - [" + utc.AddHours(9).ToString("dd/MMM/yyyy:HH:mm:ss", CultureInfo.InvariantCulture) + " +0900] \"GET /healthcheck HTTP/1.1\" 200 2 \"-\" \"ELB-HealthChecker/2.0\"", ref seq);
        }

        private static string Ts(DateTime utc) { return utc.AddHours(9).ToString("yyyy-MM-dd HH:mm:ss,fff", CultureInfo.InvariantCulture); }

        private static void Request(List<Row> rows, GeneratedCounts c, Random rnd, DateTime utc, string task, int req, bool bad, double slowFactor, ref long seq)
        {
            int p = rnd.Next(Paths.Length);
            string rid = "REQ-" + req.ToString("000000", CultureInfo.InvariantCulture);
            StringBuilder hex = new StringBuilder();
            for (int k = 0; k < 24; k++) hex.Append("0123456789abcdef"[rnd.Next(16)]);
            long epoch = (utc.Ticks - 621355968000000000L) / 10000000;
            string trace = "1-" + epoch.ToString("x8", CultureInfo.InvariantCulture) + "-" + hex;
            string back = "ecs/back/" + task, front = "ecs/front/" + task;
            int th = rnd.Next(1, 33);
            string ids = "requestId=" + rid + " traceId=" + trace;
            string head = "[com.example.intra." + (p == 3 ? "ReportService" : "OrderService") + "] (default task-" + th + ") ";
            double db = (8 + rnd.NextDouble() * 40 + (p == 3 ? 250 : 0)) * slowFactor;
            double total = db + 10 + rnd.NextDouble() * 60 * slowFactor;
            if (rnd.Next(100) == 0) total *= 6;
            string path = Paths[p] + "/" + rnd.Next(1000, 99999);
            string client = "192.0.2." + rnd.Next(1, 254);
            bool fail = bad ? rnd.Next(100) < 38 : rnd.Next(1000) < 4;
            Add(rows, c, utc, back, Ts(utc) + " INFO  " + head + ids + " 受付 " + Methods[p] + " " + path, ref seq);
            if (fail)
            {
                double wait = 10000 + rnd.Next(5, 160);
                DateTime at = utc.AddMilliseconds(Math.Min(wait, 400)); // 受付から失敗までの記録上の間隔は短く保つ
                int type = rnd.Next(10);
                string msg;
                if (type < 6)
                    msg = Ts(at) + " ERROR " + head + ids + " Request ID: " + rid + " failed after " + wait.ToString("0", CultureInfo.InvariantCulture) + "ms: com.mysql.cj.jdbc.exceptions.CommunicationsException: Communications link failure\n"
                        + "\nThe last packet successfully received from the server was " + wait.ToString("0", CultureInfo.InvariantCulture) + " milliseconds ago.\n"
                        + "\tat com.mysql.cj.jdbc.exceptions.SQLError.createCommunicationsException(SQLError.java:165)\n\tat com.example.intra.OrderRepository.find(OrderRepository.java:88)\n"
                        + "Caused by: com.mysql.cj.exceptions.CJCommunicationsException: Communications link failure\n\tat java.base/jdk.internal.reflect.DirectConstructorHandleAccessor.newInstance(DirectConstructorHandleAccessor.java:62)\n\t... 42 more\n"
                        + "Caused by: java.net.SocketTimeoutException: Read timed out\n\tat java.base/sun.nio.ch.NioSocketImpl.implRead(NioSocketImpl.java:288)\n\tat com.mysql.cj.protocol.a.NativeProtocol.readMessage(NativeProtocol.java:576)\n\t... 45 more";
                else if (type < 9)
                    msg = Ts(at) + " ERROR " + head + ids + " IJ031084: Unable to create connection: jakarta.resource.ResourceException: IJ000453: Unable to get managed connection for java:jboss/datasources/IntraDS\n"
                        + "\tat org.jboss.jca.core.connectionmanager.AbstractConnectionManager.getManagedConnection(AbstractConnectionManager.java:711)\n"
                        + "Caused by: jakarta.resource.ResourceException: IJ000655: No managed connections available within configured blocking timeout (30000 [ms])\n\tat org.jboss.jca.core.connectionmanager.pool.mcp.SemaphoreConcurrentLinkedQueueManagedConnectionPool.getConnection(SemaphoreConcurrentLinkedQueueManagedConnectionPool.java:570)";
                else
                    msg = Ts(at) + " ERROR [io.undertow.request] (default task-" + th + ") " + ids + " UT005023: Exception handling request to " + path + ": java.lang.IllegalStateException: UT010067: Servlet container does not permit session creation after response was committed.\n"
                        + "\tat io.undertow.servlet.spec.HttpServletRequestImpl.getSession(HttpServletRequestImpl.java:436)";
                Add(rows, c, at, back, msg, ref seq);
                c.Error++;
                Err(c, task);
                int status = type < 6 ? 504 : (type < 9 ? 503 : 500);
                c.Http5xx++;
                Add(rows, c, at.AddMilliseconds(2), front, client + " - - [" + at.AddHours(9).ToString("dd/MMM/yyyy:HH:mm:ss", CultureInfo.InvariantCulture) + " +0900] \"" + Methods[p] + " " + path + " HTTP/1.1\" " + status + " 512 \"-\" \"Mozilla/5.0\" trace_id=" + trace, ref seq);
                if (c.SampleTraceId.Length == 0) { c.SampleTraceId = trace; c.SampleTraceRecords = 3; }
                return;
            }
            DateTime done = utc.AddMilliseconds(Math.Floor(total));
            Add(rows, c, done, back, Ts(done) + " INFO  " + head + ids + " " + Methods[p] + " " + path + " completed in " + total.ToString("0.0", CultureInfo.InvariantCulture) + " ms (db time=" + db.ToString("0.0", CultureInfo.InvariantCulture) + " ms)", ref seq);
            c.Durations.Add(double.Parse(total.ToString("0.0", CultureInfo.InvariantCulture), CultureInfo.InvariantCulture));
            if (rnd.Next(100) < (bad ? 12 : 2))
            {
                Add(rows, c, done.AddMilliseconds(1), back, Ts(done.AddMilliseconds(1)) + " WARN  [org.jboss.jca.core.connectionmanager.pool.strategy.OnePool] (default task-" + th + ") IJ000604: Throwable while attempting to get a new connection: null", ref seq);
                c.Warn++;
            }
            Add(rows, c, done.AddMilliseconds(2), front, client + " - - [" + done.AddHours(9).ToString("dd/MMM/yyyy:HH:mm:ss", CultureInfo.InvariantCulture) + " +0900] \"" + Methods[p] + " " + path + " HTTP/1.1\" 200 " + rnd.Next(200, 9000) + " \"-\" \"Mozilla/5.0\" trace_id=" + trace, ref seq);
        }
    }
}
