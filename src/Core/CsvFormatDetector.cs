// CSV 形式の自動判定と列の役割推定。
// 判定は実際のヘッダー・値の内容に基づく推定であり、AWS が保証する固定形式ではない。根拠を Reasons に残す。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace Cwl
{
    public sealed class ColumnInfo
    {
        public int Index;
        /// <summary>重複や空欄を解消した一意な列名。</summary>
        public string Name;
        /// <summary>CSV に書かれていた元の列名。</summary>
        public string Original;
        public string Role = "";
        /// <summary>集計結果 CSV での列の意味: timebin / key / count / sum / distinct / avg / min / max / pct / stddev / ratio / unknown</summary>
        public string AggKind = "";
        public int NonEmpty;
        public int Numeric;
        /// <summary>日時と読める値の数 (指定された書式・単位、または組み込みの解析のどちらかで読めるもの)。</summary>
        public int TimeLike;
        /// <summary>読み込みと同じ解釈で日時と読める値の数。書式・単位の指定がなければ TimeLike と同じ。</summary>
        public int TimeInFormat;
        public int JsonLike;
        public int MultiLine;
        public long TotalLength;
        public string Sample = "";
        public double AverageLength { get { return NonEmpty == 0 ? 0 : (double)TotalLength / NonEmpty; } }
    }

    public sealed class FormatInfo
    {
        /// <summary>A～H</summary>
        public string Pattern = "H";
        public string PatternName = "";
        /// <summary>D (JSON) と判定した場合の土台となる形式。</summary>
        public string BasePattern = "";
        public string Confidence = "低";
        public readonly List<string> Reasons = new List<string>();
        public bool IsAggregated;
        public bool IsJson;
        public bool IsMultiLine;
        public bool HasHeader = true;
        /// <summary>利用者による列マッピングの確認が必要。</summary>
        public bool NeedsReview;
        public bool IsEmptyFile;
        public bool HeaderOnly;
        public char Delimiter = ',';
        public ColumnInfo[] Columns = new ColumnInfo[0];
        /// <summary>ヘッダーなしと判定した場合の 1 行目の値。</summary>
        internal string[] FirstRow = new string[0];
        public string TimestampSample = "";
        public string TimestampKind = "";
        public int SampleRecords;
        public readonly List<string> Warnings = new List<string>();

        public int RoleIndex(string role)
        {
            for (int i = 0; i < Columns.Length; i++) if (Columns[i].Role == role) return i;
            return -1;
        }

        public string DelimiterLabel
        {
            get
            {
                switch (Delimiter) { case ',': return "カンマ"; case '\t': return "タブ"; case ';': return "セミコロン"; case '|': return "パイプ"; default: return Delimiter.ToString(); }
            }
        }

        public string Summary
        {
            get
            {
                string s = Pattern + ": " + PatternName;
                if (Pattern == "D" && BasePattern.Length > 0) s += " (土台: " + BasePattern + ")";
                if (IsMultiLine && Pattern != "G") s += " + G: 複数行ログを含む";
                return s;
            }
        }
    }

    public static class Roles
    {
        public const string Timestamp = "timestamp", Message = "message", Level = "level", LogGroup = "logGroup", LogStream = "logStream",
            Ingestion = "ingestionTime", EventId = "eventId", Ptr = "ptr", Container = "container", Task = "task", Thread = "thread", HttpStatus = "httpStatus",
            RequestId = "requestId", TraceId = "traceId", SpanId = "spanId", CorrelationId = "correlationId", SessionId = "sessionId";

        public static readonly string[] All = { Timestamp, Message, Level, LogGroup, LogStream, Ingestion, EventId, Ptr, Container, Task, Thread, HttpStatus, RequestId, TraceId, SpanId, CorrelationId, SessionId };

        /// <summary>役割ごとの既知の列名 (記号を除き小文字化したもの)。先頭ほど優先する。</summary>
        internal static readonly Dictionary<string, string[]> Known = new Dictionary<string, string[]>
        {
            { Timestamp, new[] { "timestamp", "eventtime", "eventtimestamp", "datetime", "time", "date", "logtime", "logtimestamp", "ts", "日時", "時刻", "タイムスタンプ", "発生日時", "発生時刻", "出力日時", "ログ日時" } },
            { Message, new[] { "message", "msg", "logmessage", "log", "text", "body", "rawmessage", "errormessage", "errormsg", "detail", "details", "description", "メッセージ", "ログ", "ログメッセージ", "ログ内容", "内容", "本文", "エラーメッセージ" } },
            { Level, new[] { "level", "loglevel", "severity", "severitytext", "lvl", "levelname", "priority", "レベル", "ログレベル", "重要度" } },
            { LogGroup, new[] { "loggroup", "loggroupname", "loggroupidentifier", "ロググループ", "ロググループ名" } },
            { LogStream, new[] { "logstream", "logstreamname", "stream", "streamname", "ログストリーム", "ログストリーム名" } },
            { Ingestion, new[] { "ingestiontime", "ingestiontimestamp", "取り込み時刻", "取込時刻", "取り込み日時" } },
            { EventId, new[] { "eventid", "イベントid" } },
            { Ptr, new[] { "ptr" } },
            { Container, new[] { "containername", "container", "ecscontainername", "コンテナ", "コンテナ名" } },
            { Task, new[] { "taskid", "ecstaskid", "task", "タスクid", "タスク" } },
            { Thread, new[] { "threadname", "thread", "スレッド", "スレッド名" } },
            { HttpStatus, new[] { "httpstatus", "httpstatuscode", "statuscode", "status", "responsecode", "httpcode", "elbstatuscode" } },
            { RequestId, new[] { "requestid", "reqid", "xrequestid", "awsrequestid", "リクエストid" } },
            { TraceId, new[] { "traceid", "xraytraceid", "xamzntraceid", "トレースid" } },
            { SpanId, new[] { "spanid", "xraysegmentid" } },
            { CorrelationId, new[] { "correlationid", "xcorrelationid", "相関id" } },
            { SessionId, new[] { "sessionid", "jsessionid", "セッションid" } }
        };
    }

    public static class CsvFormatDetector
    {
        private static readonly Regex TimeBin = new Regex(@"^(?:bin|datefloor|dateceil)\s*\(", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex AggFunction = new Regex(@"^(?<f>count_distinct|count|sum|avg|min|max|pct|percentile|stddev|median|latest|earliest|sortsfirst|sortslast)\s*\(", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        /// <summary>ファイル先頭を読み、区切り文字・ヘッダー有無・形式・列の役割を判定する。</summary>
        public static FormatInfo Detect(string path, Encoding encoding, string delimiter, string hasHeader, IDictionary<string, string[]> extraAliases, int sampleRecords)
        {
            return Detect(path, encoding, delimiter, hasHeader, extraAliases, sampleRecords, EpochUnit.Auto, null);
        }

        /// <summary>日時の書式や Epoch の単位が指定されている場合は、1 行目や各列の値が日時かどうかを、その指定で判定する。</summary>
        public static FormatInfo Detect(string path, Encoding encoding, string delimiter, string hasHeader, IDictionary<string, string[]> extraAliases, int sampleRecords, EpochUnit epochUnit, string timestampFormat)
        {
            List<string[]> best = null;
            char bestDelim = ',';
            if (!string.IsNullOrEmpty(delimiter)) { bestDelim = ParseDelimiter(delimiter); best = ReadSample(path, encoding, bestDelim, sampleRecords); }
            else
            {
                double bestScore = double.MinValue;
                char[] candidates = { ',', '\t', ';', '|' };
                for (int i = 0; i < candidates.Length; i++)
                {
                    List<string[]> rows = ReadSample(path, encoding, candidates[i], Math.Min(sampleRecords, 60));
                    double score = Score(rows, extraAliases) - i * 0.01;
                    if (score > bestScore) { bestScore = score; best = rows; bestDelim = candidates[i]; }
                }
                if (sampleRecords > 60) best = ReadSample(path, encoding, bestDelim, sampleRecords);
            }
            FormatInfo info = Analyze(best, hasHeader, extraAliases, epochUnit, timestampFormat);
            info.Delimiter = bestDelim;
            if (string.IsNullOrEmpty(delimiter) && bestDelim != ',') info.Reasons.Add("区切り文字は" + info.DelimiterLabel + "と推定");
            return info;
        }

        public static char ParseDelimiter(string s)
        {
            switch ((s ?? "").Trim().ToLowerInvariant())
            {
                case "": return s != null && s.IndexOf('\t') >= 0 ? '\t' : ',';
                case ",": case "comma": case "カンマ": return ',';
                case "\\t": case "tab": case "タブ": return '\t';
                case ";": case "semicolon": case "セミコロン": return ';';
                case "|": case "pipe": case "パイプ": return '|';
                default:
                    if (s.Length == 1 && s[0] != '"' && s[0] != '\r' && s[0] != '\n') return s[0];
                    throw new CwlException("DELIMITER", "区切り文字「" + s + "」は指定できません。1 文字、または tab / comma / semicolon / pipe を指定してください。");
            }
        }

        private static List<string[]> ReadSample(string path, Encoding encoding, char delim, int max)
        {
            List<string[]> rows = new List<string[]>();
            using (CsvParser p = new CsvParser(FileProbe.OpenText(path, encoding), delim, '"', 4 * 1024 * 1024))
            {
                List<string> f = new List<string>();
                int guard = 0;
                while (rows.Count <= max && guard++ < max * 4 + 16 && p.Read(f))
                {
                    if (p.Status != CsvStatus.Ok) continue;
                    if (f.Count == 1 && string.IsNullOrWhiteSpace(f[0])) continue;
                    rows.Add(f.ToArray());
                }
            }
            return rows;
        }

        private static double Score(List<string[]> rows, IDictionary<string, string[]> extra)
        {
            if (rows.Count == 0) return -1;
            int n = rows[0].Length;
            int known = 0;
            foreach (string h in rows[0]) if (RoleOf(h, extra) != "" || TimeBin.IsMatch(h) || AggFunction.IsMatch(h)) known++;
            int same = 0;
            for (int i = 0; i < rows.Count; i++) if (rows[i].Length == n) same++;
            double consistency = (double)same / rows.Count;
            return known * 10 + (n > 1 ? 5 * consistency + Math.Min(n, 10) * 0.1 : 0);
        }

        public static string RoleOf(string header, IDictionary<string, string[]> extra)
        {
            string k = JsonDocument.NormalizeName(header ?? "");
            if (k.Length == 0) return "";
            if (string.Equals(header, "@log", StringComparison.OrdinalIgnoreCase)) return Roles.LogGroup; // Insights の @log は「アカウントID:ロググループ名」
            if (extra != null)
                foreach (KeyValuePair<string, string[]> e in extra)
                    foreach (string a in e.Value) if (JsonDocument.NormalizeName(a) == k) return e.Key;
            foreach (string role in Roles.All)
                foreach (string a in Roles.Known[role]) if (a == k) return role;
            return "";
        }

        private static int Rank(string header, string role, IDictionary<string, string[]> extra)
        {
            string k = JsonDocument.NormalizeName(header);
            string[] ex;
            if (extra != null && extra.TryGetValue(role, out ex)) foreach (string a in ex) if (JsonDocument.NormalizeName(a) == k) return -1;
            string[] list = Roles.Known[role];
            for (int i = 0; i < list.Length; i++) if (list[i] == k) return header.StartsWith("@", StringComparison.Ordinal) ? i : i + 1;
            return 99;
        }

        private static FormatInfo Analyze(List<string[]> rows, string hasHeader, IDictionary<string, string[]> extra, EpochUnit epochUnit, string timestampFormat)
        {
            FormatInfo r = new FormatInfo();
            if (rows.Count == 0)
            {
                r.IsEmptyFile = true;
                r.PatternName = "データなし";
                r.Reasons.Add("レコードが 1 件もありません");
                return r;
            }
            // 書式や単位の指定があれば、読み込みと同じ解釈で調べる。タイムゾーンは UTC のままとする (夏時間で存在しない時刻を、日時ではないと誤らないため)。
            TimestampParser builtIn = new TimestampParser(TimeZoneInfo.Utc, EpochUnit.Auto, null);
            bool specified = epochUnit != EpochUnit.Auto || !string.IsNullOrWhiteSpace(timestampFormat);
            TimestampParser tp = specified ? new TimestampParser(TimeZoneInfo.Utc, epochUnit, timestampFormat) : builtIn;
            string[] first = rows[0];
            bool header;
            if (string.Equals(hasHeader, "true", StringComparison.OrdinalIgnoreCase)) header = true;
            else if (string.Equals(hasHeader, "false", StringComparison.OrdinalIgnoreCase)) header = false;
            else
            {
                header = !HasTime(tp, first);
                if (!header)
                {
                    r.Reasons.Add("1 行目に日時の値が含まれるため、ヘッダーなしと判定");
                    r.Warnings.Add("ヘッダー行がありません。列名を「列1」「列2」… として扱います。");
                }
                // 指定が誤っていると 1 行目のログを見出しとして失うため、黙って進めずに知らせる。
                else if (specified && HasTime(builtIn, first))
                    r.Warnings.Add("1 行目に日時と読める値がありますが、指定された日時の書式や Epoch の単位に合わないため、見出しとして扱います。1 行目もログの場合は、書式と単位の指定を確認してください。");
            }
            r.HasHeader = header;
            if (!header) r.FirstRow = first;
            string[] names = new string[first.Length];
            for (int i = 0; i < names.Length; i++) names[i] = header ? first[i] : "";
            r.Columns = BuildColumns(names, r.Warnings, header);
            int start = header ? 1 : 0;
            r.SampleRecords = rows.Count - start;
            r.HeaderOnly = header && rows.Count == 1;
            for (int i = start; i < rows.Count; i++)
            {
                string[] f = rows[i];
                for (int c = 0; c < f.Length && c < r.Columns.Length; c++) Observe(r.Columns[c], f[c], tp, builtIn);
            }
            AssignRoles(r, extra);
            Classify(r);
            int ts = r.RoleIndex(Roles.Timestamp);
            if (ts >= 0)
            {
                r.TimestampSample = r.Columns[ts].Sample;
                long t; TsKind k; string why;
                if (tp.TryParse(r.TimestampSample, out t, out k, out why))
                    r.TimestampKind = k == TsKind.Epoch ? "Unix Epoch (UTC)" : (k == TsKind.WithZone ? "タイムゾーン情報あり" : "タイムゾーン情報なし");
                else r.TimestampKind = r.TimestampSample.Length == 0 ? "" : "解析不可: " + why;
            }
            return r;
        }

        /// <summary>重複・空欄の列名を一意化する。元の名前は Original に残す。</summary>
        public static ColumnInfo[] BuildColumns(string[] names, List<string> warnings, bool header)
        {
            ColumnInfo[] cols = new ColumnInfo[names.Length];
            Dictionary<string, int> seen = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < names.Length; i++)
            {
                string original = names[i] ?? "";
                string name = original.Trim().Trim('\uFEFF');
                if (name.Length == 0)
                {
                    name = "列" + (i + 1).ToString(CultureInfo.InvariantCulture);
                    if (header && warnings != null) warnings.Add("列名が空のため「" + name + "」として扱います。");
                }
                string unique = name;
                int n = 2;
                while (seen.ContainsKey(unique)) unique = name + " (" + (n++).ToString(CultureInfo.InvariantCulture) + ")";
                if (unique != name && warnings != null) warnings.Add("列名「" + name + "」が重複しているため、" + (i + 1).ToString(CultureInfo.InvariantCulture) + " 列目を「" + unique + "」として扱います。");
                seen[unique] = i;
                ColumnInfo c = new ColumnInfo();
                c.Index = i;
                c.Name = unique;
                c.Original = original;
                cols[i] = c;
            }
            return cols;
        }

        private static bool IsTime(TimestampParser tp, string v)
        {
            if (string.IsNullOrWhiteSpace(v) || v.Length > 64) return false;
            long t; TsKind k; string why;
            if (!tp.TryParse(v, out t, out k, out why)) return false;
            // 解析結果が DateTime の範囲外だと、ここで例外になり形式判定全体が止まる。
            if (t < 0 || t > DateTime.MaxValue.Ticks) return false;
            // 数値は Epoch の候補になりやすいため、2000 年から 2100 年の範囲だけを日時とみなす。
            int year = new DateTime(t).Year;
            return year >= 2000 && year <= 2100;
        }

        private static bool HasTime(TimestampParser tp, string[] row)
        {
            foreach (string v in row) if (IsTime(tp, v)) return true;
            return false;
        }

        private static void Observe(ColumnInfo c, string v, TimestampParser tp, TimestampParser builtIn)
        {
            if (Text.IsNullLike(v)) return;
            c.NonEmpty++;
            c.TotalLength += v.Length;
            if (c.Sample.Length == 0) c.Sample = Text.Left(v, 200);
            double d;
            if (double.TryParse(v, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out d)) c.Numeric++;
            bool inFormat = IsTime(tp, v);
            if (inFormat) c.TimeInFormat++;
            // 指定と異なる書式の日時の列を本文などと取り違えないように、組み込みの解析で読めるものも数える。
            if (inFormat || (tp != builtIn && IsTime(builtIn, v))) c.TimeLike++;
            int i = 0;
            while (i < v.Length && char.IsWhiteSpace(v[i])) i++;
            if (i < v.Length && v[i] == '{' && v.TrimEnd().EndsWith("}", StringComparison.Ordinal))
            {
                JsonDocument j = new JsonDocument();
                if (j.TryParseWhole(v, i)) c.JsonLike++;
            }
            string trimmed = v.TrimEnd('\r', '\n');
            if (trimmed.IndexOf('\n') >= 0 || trimmed.IndexOf('\r') >= 0) c.MultiLine++;
        }

        private static void AssignRoles(FormatInfo r, IDictionary<string, string[]> extra)
        {
            foreach (string role in Roles.All)
            {
                int best = -1, bestRank = int.MaxValue;
                for (int i = 0; i < r.Columns.Length; i++)
                {
                    if (r.Columns[i].Role.Length > 0 || RoleOf(r.Columns[i].Name, extra) != role) continue;
                    int rank = Rank(r.Columns[i].Name, role, extra);
                    if (rank < bestRank) { bestRank = rank; best = i; }
                }
                if (best < 0) continue;
                ColumnInfo c = r.Columns[best];
                // HTTP ステータスは値が 100～599 の数値である場合だけ採用する ("status=OK" などを除く)。
                if (role == Roles.HttpStatus && c.NonEmpty > 0 && c.Numeric * 2 < c.NonEmpty) continue;
                c.Role = role;
            }
        }

        public static string ClassifyAggregate(string name)
        {
            if (TimeBin.IsMatch(name)) return "timebin";
            Match m = AggFunction.Match(name);
            if (m.Success)
            {
                switch (m.Groups["f"].Value.ToLowerInvariant())
                {
                    case "count": return "count";
                    case "count_distinct": return "distinct";
                    case "sum": return "sum";
                    case "avg": return "avg";
                    case "min": return "min";
                    case "max": return "max";
                    case "pct": case "percentile": case "median": return "pct";
                    case "stddev": return "stddev";
                    default: return "unknown";
                }
            }
            if (name.StartsWith("@", StringComparison.Ordinal)) return ""; // @maxMemoryUsed などは CloudWatch が生成するレコード単位の値
            string k = JsonDocument.NormalizeName(name);
            if (Regex.IsMatch(k, @"(?:ratio|rate|percent|pct)$|率$|割合$")) return "ratio";
            if (Regex.IsMatch(k, @"^p\d{2,3}(?:$|ms$|sec$|s$|us$)|p\d{2,3}$|p\d{2,3}(?:ms|sec|s)$|percentile|median|ninetieth|ninetyfifth|ninetyninth|中央値|パーセンタイル")) return "pct";
            if (Regex.IsMatch(k, @"stddev|標準偏差")) return "stddev";
            if (Regex.IsMatch(k, @"^avg|avg$|average|^mean|mean$|平均")) return "avg";
            if (Regex.IsMatch(k, @"^max|max$|maximum|最大")) return "max";
            if (Regex.IsMatch(k, @"^min(?!ute)|min$|minimum|最小")) return "min";
            if (Regex.IsMatch(k, @"distinct|unique|ユニーク")) return "distinct";
            if (Regex.IsMatch(k, @"count|cnt$|^num|^number|hits$|invocations$|requests$|errors$|件数|回数")) return "count";
            if (Regex.IsMatch(k, @"^sum|sum$|^total|total$|合計")) return "sum";
            return "";
        }

        private static void Classify(FormatInfo r)
        {
            ColumnInfo[] cols = r.Columns;
            int ts = r.RoleIndex(Roles.Timestamp), msg = r.RoleIndex(Roles.Message);

            // --- 集計結果 (F) かどうかを最初に判定する。生ログとして数えてしまうことを防ぐため。
            int func = 0, alias = 0, numericOther = 0, other = 0;
            bool hasAtTimestamp = false, hasRecordId = false;
            for (int i = 0; i < cols.Length; i++)
            {
                string n = cols[i].Name;
                string kind = ClassifyAggregate(n);
                if (string.Equals(n, "@timestamp", StringComparison.OrdinalIgnoreCase)) hasAtTimestamp = true;
                if (cols[i].Role == Roles.EventId || cols[i].Role == Roles.Ptr || cols[i].Role == Roles.RequestId || cols[i].Role == Roles.TraceId) hasRecordId = true;
                if (TimeBin.IsMatch(n) || AggFunction.IsMatch(n)) func++;
                else if (kind.Length > 0)
                {
                    alias++;
                    if (cols[i].NonEmpty > 0 && cols[i].Numeric * 100 < cols[i].NonEmpty * 95) alias--;
                }
                if (cols[i].Role.Length == 0 && !TimeBin.IsMatch(n)) { other++; if (cols[i].NonEmpty == 0 || cols[i].Numeric == cols[i].NonEmpty) numericOther++; }
            }
            bool aggregated = func > 0;
            bool byAlias = !aggregated && msg < 0 && !hasAtTimestamp && !hasRecordId && alias > 0 && r.HasHeader && numericOther * 2 >= other;
            if (aggregated || byAlias)
            {
                r.Pattern = "F";
                r.PatternName = "Logs Insights の集計結果";
                r.IsAggregated = true;
                r.Confidence = aggregated ? "高" : "中";
                r.NeedsReview = byAlias;
                if (aggregated) r.Reasons.Add("bin() や集計関数の名前を持つ列がある");
                else r.Reasons.Add("メッセージ列がなく、件数・平均・最大などを表す数値列で構成されている (列名からの推定)");
                for (int i = 0; i < cols.Length; i++)
                {
                    string kind = ClassifyAggregate(cols[i].Name);
                    if (kind.Length == 0)
                    {
                        if (cols[i].NonEmpty > 0 && cols[i].TimeLike == cols[i].NonEmpty) kind = "timebin";
                        else kind = cols[i].NonEmpty > 0 && cols[i].Numeric == cols[i].NonEmpty && cols[i].Role.Length == 0 ? "unknown" : "key";
                    }
                    cols[i].AggKind = kind;
                    if (cols[i].Role == Roles.Message || cols[i].Role == Roles.HttpStatus) cols[i].Role = "";
                    if (kind == "timebin" && r.RoleIndex(Roles.Timestamp) < 0) cols[i].Role = Roles.Timestamp;
                }
                r.Reasons.Add("1 行は「集計済みの 1 区間」であり、ログ 1 件ではない");
                return;
            }

            // --- 生ログ
            bool tsByName = ts >= 0, msgByName = msg >= 0;
            if (ts < 0)
            {
                // 日時列は指定された書式で読み込むため、その書式に合う列を優先する。
                int best = -1;
                for (int i = 0; i < cols.Length; i++)
                    if (cols[i].Role.Length == 0 && cols[i].NonEmpty > 0 && cols[i].TimeLike * 10 >= cols[i].NonEmpty * 8
                        && (best < 0 || cols[i].TimeInFormat > cols[best].TimeInFormat || (cols[i].TimeInFormat == cols[best].TimeInFormat && cols[i].TimeLike > cols[best].TimeLike))) best = i;
                if (best >= 0)
                {
                    cols[best].Role = Roles.Timestamp;
                    ts = best;
                    r.Reasons.Add("「" + cols[best].Name + "」の値の多くが日時として解析できるため、日時列と推定");
                }
            }
            else if (cols[ts].NonEmpty > 0 && cols[ts].TimeInFormat == 0)
            {
                r.NeedsReview = true;
                r.Warnings.Add("日時列「" + cols[ts].Name + "」の値を日時として解析できません。列マッピングまたは日時書式を確認してください。");
            }
            if (msg < 0)
            {
                int best = -1;
                for (int i = 0; i < cols.Length; i++)
                    if (cols[i].Role.Length == 0 && cols[i].NonEmpty > 0 && cols[i].Numeric * 2 < cols[i].NonEmpty && cols[i].TimeLike * 2 < cols[i].NonEmpty && cols[i].AverageLength >= 20 && (best < 0 || cols[i].AverageLength > cols[best].AverageLength)) best = i;
                if (best >= 0)
                {
                    cols[best].Role = Roles.Message;
                    msg = best;
                    r.Reasons.Add("「" + cols[best].Name + "」が最も長い文字列を含むため、メッセージ列と推定");
                }
            }

            string tsName = ts >= 0 ? cols[ts].Name : "", msgName = msg >= 0 ? cols[msg].Name : "";
            int extras = 0, streamCols = 0, eventCols = 0;
            for (int i = 0; i < cols.Length; i++)
            {
                if (i == ts || i == msg || cols[i].Role == Roles.Ptr) continue;
                string role = cols[i].Role;
                if (role == Roles.LogStream || role == Roles.LogGroup) streamCols++;
                else if (role == Roles.Ingestion || role == Roles.EventId) eventCols++;
                else extras++;
            }
            if (Eq(tsName, "@timestamp") && Eq(msgName, "@message"))
            {
                if (extras > 0) Set(r, "E", "Logs Insights のカスタムクエリ結果", "高", "@timestamp と @message に加えて独自の列がある");
                else if (streamCols + eventCols > 0) Set(r, "B", "Logs Insights (ログストリーム情報あり)", "高", "@timestamp、@message とログの出所を示す列で構成される");
                else Set(r, "A", "Logs Insights の基本形", "高", "@timestamp と @message で構成される");
            }
            else if (Eq(tsName, "timestamp") && Eq(msgName, "message") && extras == 0)
            {
                if (streamCols + eventCols == 0) Set(r, "C", "ログイベント形式", "高", "timestamp と message で構成される (コンソールのログイベント画面の CSV と同じ列構成)");
                else Set(r, "C", "ログイベント形式", "高", "timestamp、message とイベント情報の列で構成される");
            }
            else if (tsByName && (msgByName || Eq(tsName, "@timestamp") || cols.Length > 2))
            {
                Set(r, "E", "カスタム列の CSV", Eq(tsName, "@timestamp") ? "高" : "中", "日時列「" + tsName + "」と任意の列で構成される");
                if (msg < 0) r.Reasons.Add("メッセージに相当する列がないため、全列を「列名=値」で連結した文字列をメッセージとして扱う");
            }
            else
            {
                r.Pattern = "H";
                r.PatternName = "その他の CSV";
                r.Confidence = "低";
                r.NeedsReview = true;
                r.Reasons.Add("既知の列名の組み合わせに一致しない。列マッピングの確認が必要");
            }

            if (msg >= 0 && cols[msg].NonEmpty > 0)
            {
                ColumnInfo mc = cols[msg];
                if (mc.JsonLike * 2 >= mc.NonEmpty)
                {
                    r.IsJson = true;
                    r.Reasons.Add("メッセージの " + (mc.JsonLike * 100 / mc.NonEmpty).ToString(CultureInfo.InvariantCulture) + "% が JSON (標本 " + Text.N0(mc.NonEmpty) + " 件)");
                    if (r.Pattern == "A" || r.Pattern == "B" || r.Pattern == "C") { r.BasePattern = r.Pattern; r.Pattern = "D"; r.PatternName = "JSON 構造化ログ"; }
                }
                if (mc.MultiLine > 0)
                {
                    r.IsMultiLine = true;
                    r.Reasons.Add("引用符内に改行を含むメッセージがある (標本 " + Text.N0(mc.NonEmpty) + " 件中 " + Text.N0(mc.MultiLine) + " 件)");
                }
            }
            if (ts < 0)
            {
                r.NeedsReview = true;
                r.Warnings.Add("日時列を特定できません。時系列に関する分析は算出できません。列マッピングを確認してください。");
            }
            if (r.HeaderOnly) r.Warnings.Add("ヘッダーのみで、データのレコードがありません。");
            if (!r.HasHeader) { r.NeedsReview = true; if (r.Confidence == "高") r.Confidence = "中"; }
        }

        private static bool Eq(string a, string b) { return string.Equals(a, b, StringComparison.OrdinalIgnoreCase); }

        private static void Set(FormatInfo r, string pattern, string name, string confidence, string reason)
        {
            r.Pattern = pattern;
            r.PatternName = name;
            r.Confidence = confidence;
            r.Reasons.Add(reason);
        }
    }
}
