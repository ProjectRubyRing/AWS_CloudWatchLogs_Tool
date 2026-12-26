// 1 レコードの解釈: ログレベル、識別子、出所、性能値、例外の有無、プリセットへの該当。
// 正規表現オブジェクトを使い回すため、スレッドごとに 1 つ生成して使用する。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace Cwl
{
    /// <summary>CSV から読んだままのレコード。</summary>
    public struct RawRecord
    {
        public int RecordNo;
        public long LineNo;
        public string[] Fields;
    }

    /// <summary>解釈済みのレコード。LogStore へ追記する前の中間形式。</summary>
    public sealed class ParsedRecord
    {
        public RawRecord Raw;
        public RecIndex Index;
        public string[] Ids;
        public string Group = "", Stream = "", Container = "", Task = "", SourceBasis = "", Thread = "";
        public TsKind TimeKind;
        public string TimeError;
        public Hash128 IdHash;
        /// <summary>0=なし, 1=イベント ID, 2=@ptr</summary>
        public byte IdHashKind;
        public Hash128 ContentHash;
        public List<MetricPoint> Metrics;
        public int RegexTimeouts;
    }

    /// <summary>ログの先頭部分 (日時・レベル・スレッド・ロガー) の解析結果。</summary>
    public struct HeaderInfo
    {
        public LogLevel Level;
        public byte Basis;
        public string Thread;
        public string Logger;
        /// <summary>本文が始まる位置。ヘッダーを認識できなければ 0。</summary>
        public int BodyStart;
    }

    /// <summary>既知のログ書式からログレベルを判定する。本文中に ERROR などの語があるだけでは判定しない。</summary>
    public sealed class LevelDetector
    {
        public const byte BasisNone = 0, BasisColumn = 1, BasisJson = 2, BasisKeyValue = 3;
        private const string Ts = @"(?:\d{4}[-/]\d{2}[-/]\d{2}[T ])?\d{2}:\d{2}:\d{2}(?:[.,]\d{1,9})?(?:\s?(?:Z|[+-]\d{2}:?\d{2}))?";
        private const string Lv = @"(?:TRACE|DEBUG|INFO|NOTICE|WARN(?:ING)?|ERROR|FATAL|CRITICAL|SEVERE|FINE(?:R|ST)?|CONFIG|CRIT|ALERT|EMERG)";

        private const string LvJa = @"(?:重大|警告|情報|構成|普通|詳細|最も詳細)";

        private sealed class Format { public Regex R; public byte Basis; public bool Telegraf; public LogLevel Fixed; public bool UseFixed; }

        /// <summary>判定根拠の一覧 (添字が RecIndex.LevelBasis に対応)。</summary>
        public static List<string> BasisNames(RuleSet rules)
        {
            List<string> l = new List<string>();
            l.Add("判定不可");
            l.Add("ログレベル列");
            l.Add("JSON のフィールド");
            l.Add("キー=値 (level=... など)");
            foreach (string[] f in BuiltIn) l.Add(f[0]);
            foreach (LevelRule r in rules.LevelRules) l.Add("利用者定義: " + r.Name);
            return l;
        }

        /// <summary>判定根拠ごとの確からしさ。</summary>
        public static List<string> BasisConfidence(RuleSet rules)
        {
            List<string> l = new List<string>();
            l.Add("-"); l.Add("高"); l.Add("高"); l.Add("高");
            foreach (string[] f in BuiltIn) l.Add(f[1]);
            foreach (LevelRule r in rules.LevelRules) l.Add(r.Confidence);
            return l;
        }

        // 名称, 確からしさ, 正規表現, 大文字小文字の無視 (i) / Telegraf 形式 (t)
        private static readonly string[][] BuiltIn =
        {
            new[] { "JBoss EAP / WildFly 形式", "高", @"^(?:" + Ts + @")\s+(?<level>" + Lv + @")\s+\[(?<logger>[^\]\s]+)\]\s+\((?<thread>[^()]*)\)\s*", "" },
            new[] { "Spring Boot 形式", "高", @"^(?:" + Ts + @")\s+(?<level>" + Lv + @")\s+\d+\s+---\s+(?:\[[^\]]*\]\s+)?\[(?<thread>[^\]]*)\]\s+(?<logger>\S+)\s*:\s*", "" },
            new[] { "Logback / Log4j2 形式 (スレッドが先)", "高", @"^(?:" + Ts + @")\s+\[(?<thread>[^\]]*)\]\s+(?<level>" + Lv + @")\s+(?:(?<logger>[\w.$\-\[\]/]+)\s+-\s+)?", "" },
            new[] { "Log4j2 / SLF4J 形式 (日時 レベル)", "高", @"^(?:" + Ts + @")\s+\[?(?<level>" + Lv + @")\]?(?=[\s:|])\s*(?:\[(?<logger>[^\]\s]+)\]\s*)?", "" },
            new[] { "Python logging 形式", "高", @"^(?:" + Ts + @")\s+-\s+(?<logger>\S+)\s+-\s+(?<level>" + Lv + @")\s+-\s+", "" },
            new[] { "Python logging 形式 (basicConfig)", "高", @"^(?<level>DEBUG|INFO|WARNING|ERROR|CRITICAL):(?<logger>[\w.\-]+):", "" },
            new[] { "AWS Lambda (Node.js) 形式", "高", @"^\d{4}-\d{2}-\d{2}T[\d:.]+Z\t(?:[0-9a-fA-F-]{36}|undefined)\t(?<level>" + Lv + @")\t", "" },
            new[] { "AWS Lambda (Python) 形式", "高", @"^\[(?<level>" + Lv + @")\]\t\d{4}-\d{2}-\d{2}T[\d:.]+Z\t(?:[0-9a-fA-F-]{36})?\t?", "" },
            new[] { "JVM 統合ログ (GC など) 形式", "高", @"^\[[\d.,:T+\-Zs]+\](?:\[[\d.]+m?s\])?(?:\[\d+\])*\[(?<level>error|warning|info|debug|trace)\s*\]\[[\w, ,+]+\]\s*", "i" },
            new[] { "MySQL エラーログ形式", "高", @"^\d{4}-\d{2}-\d{2}T[\d:.]+(?:Z|[+-]\d{2}:\d{2})\s+\d+\s+\[(?<level>Note|Warning|Error)\]\s+(?:\[MY-\d+\]\s+)?(?:\[\w+\]\s+)?", "i" },
            new[] { "CloudWatch Agent (Telegraf) 形式", "高", @"^(?:" + Ts + @")\s+(?<level>[DIWE])!\s+", "t" },
            new[] { "OpenTelemetry Collector / zap 形式", "高", @"^(?:" + Ts + @")\t(?<level>debug|info|warn|error|panic|fatal)\t", "i" },
            new[] { "Tomcat (OneLineFormatter) 形式", "高", @"^\d{2}-[A-Za-z]{3}-\d{4}\s+\d{2}:\d{2}:\d{2}(?:\.\d{1,3})?\s+(?<level>" + Lv + @")\s+\[(?<thread>[^\]]*)\]\s+(?<logger>\S+)\s*", "" },
            // java.util.logging の既定 (SimpleFormatter) は 2 行で出力する。日本語ロケールではレベル名も日本語になる。
            new[] { "java.util.logging 形式", "高", @"^(?:[A-Z][a-z]{2}|\d{1,2}月)\s+\d{1,2},\s+\d{4}\s+\d{1,2}:\d{2}:\d{2}\s+(?:AM|PM|午前|午後)\s+(?<logger>\S+)[^\r\n]*\r?\n(?<level>" + Lv + "|" + LvJa + @")\s*:\s*", "" },
            // 「詳細: …」などは通常の文章の見出しとしても使われるため、単独の行では重大・警告・情報だけを対象にする。
            new[] { "行頭の日本語レベル", "中", @"^\s*(?<level>重大|警告|情報)\s*[:：]\s*", "" },
            new[] { "角括弧つきレベル", "高", @"^\s*(?:(?:" + Ts + @")\s+)?\[\s*(?<level>" + Lv + @")\s*\]\s*:?\s*", "i" },
            new[] { "行頭の大文字レベル", "中", @"^\s*(?<level>" + Lv + @")(?=[\s:|\-,]|$)[\s:|\-,]*", "" }
        };

        private static readonly Regex KeyValueSource = new Regex(@"(?:^|[\s,;{\[(""])(?:log[_.]?level|level|lvl|severity)""?\s*[=:]\s*""?(?<level>" + Lv + @")\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

        private readonly List<Format> _formats = new List<Format>();
        private readonly Regex _kv;
        public int Timeouts;

        public LevelDetector(RuleSet rules)
        {
            TimeSpan limit = TimeSpan.FromMilliseconds(rules.RegexTimeoutMs);
            // 利用者定義ルールを組み込みの書式より先に評価する。
            for (int i = 0; i < rules.LevelRules.Count; i++)
            {
                LevelRule r = rules.LevelRules[i];
                Format f = new Format();
                f.R = new Regex(r.Pattern, RegexOptions.CultureInvariant | RegexOptions.Compiled | (r.IgnoreCase ? RegexOptions.IgnoreCase : RegexOptions.None), limit);
                f.Basis = (byte)(4 + BuiltIn.Length + i);
                if (r.FixedLevel.Length > 0)
                {
                    LogLevel lv;
                    if (!Levels.TryParse(r.FixedLevel, out lv) && !string.Equals(r.FixedLevel, "UNKNOWN", StringComparison.OrdinalIgnoreCase)) throw new CwlException("CONFIG", "ログレベル規則「" + r.Name + "」の level「" + r.FixedLevel + "」は使用できません。");
                    f.UseFixed = true;
                    f.Fixed = lv;
                }
                _formats.Add(f);
            }
            for (int i = 0; i < BuiltIn.Length; i++)
            {
                Format f = new Format();
                RegexOptions o = RegexOptions.CultureInvariant | RegexOptions.Compiled;
                if (BuiltIn[i][3] == "i") o |= RegexOptions.IgnoreCase;
                f.R = new Regex(BuiltIn[i][2], o, limit);
                f.Basis = (byte)(4 + i);
                f.Telegraf = BuiltIn[i][3] == "t";
                _formats.Add(f);
            }
            _kv = new Regex(KeyValueSource.ToString(), RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, limit);
        }

        public HeaderInfo Detect(string message)
        {
            HeaderInfo h = new HeaderInfo();
            h.Thread = "";
            h.Logger = "";
            if (string.IsNullOrEmpty(message)) return h;
            for (int i = 0; i < _formats.Count; i++)
            {
                Format f = _formats[i];
                Match m;
                try { m = f.R.Match(message); if (!m.Success) continue; }
                catch (RegexMatchTimeoutException) { Timeouts++; continue; }
                LogLevel lv = LogLevel.UNKNOWN;
                Group g = m.Groups["level"];
                if (f.UseFixed) lv = f.Fixed;
                else if (f.Telegraf) lv = g.Value == "E" ? LogLevel.ERROR : (g.Value == "W" ? LogLevel.WARN : (g.Value == "I" ? LogLevel.INFO : LogLevel.DEBUG));
                else if (!Levels.TryParse(g.Value, out lv)) continue;
                h.Level = lv;
                h.Basis = f.Basis;
                h.Thread = m.Groups["thread"].Value.Trim();
                h.Logger = m.Groups["logger"].Value;
                h.BodyStart = m.Index == 0 ? m.Length : 0;
                return h;
            }
            int limitLen = Math.Min(message.Length, 400);
            string head = limitLen == message.Length ? message : message.Substring(0, limitLen);
            if (head.IndexOf('=') >= 0 || head.IndexOf(':') >= 0)
            {
                Match m;
                try { m = _kv.Match(head); }
                catch (RegexMatchTimeoutException) { Timeouts++; return h; }
                LogLevel lv;
                if (m.Success && Levels.TryParse(m.Groups["level"].Value, out lv)) { h.Level = lv; h.Basis = BasisKeyValue; }
            }
            return h;
        }

        private static readonly string[] JsonLevelNames = { "level", "loglevel", "severity", "severitytext", "levelname", "lvl" };

        /// <summary>JSON ログのレベル。数値の場合は Bunyan / Pino (10～60) と Python の levelno を解釈する。</summary>
        public static LogLevel FromJson(JsonDocument doc)
        {
            LogLevel lv;
            foreach (string n in JsonLevelNames)
            {
                JsonField f = doc.FindField(n);
                if (f == null) continue;
                if (f.Kind == 's' && Levels.TryParse(f.Value, out lv)) return lv;
                if (f.Kind == 'n')
                {
                    switch (f.Value)
                    {
                        case "10": return LogLevel.TRACE;
                        case "20": return LogLevel.DEBUG;
                        case "30": return LogLevel.INFO;
                        case "40": return LogLevel.WARN;
                        case "50": return LogLevel.ERROR;
                        case "60": return LogLevel.FATAL;
                    }
                }
            }
            JsonField no = doc.FindField("levelno");
            if (no != null)
            {
                switch (no.Value)
                {
                    case "10": return LogLevel.DEBUG;
                    case "20": return LogLevel.INFO;
                    case "30": return LogLevel.WARNING;
                    case "40": return LogLevel.ERROR;
                    case "50": return LogLevel.CRITICAL;
                }
            }
            return LogLevel.UNKNOWN;
        }
    }

    /// <summary>ログストリーム名からコンテナ名とタスク ID を取り出す。結果はストリーム名ごとに保持する。</summary>
    public sealed class StreamNameParser
    {
        private readonly List<Regex> _custom = new List<Regex>();
        private static readonly Regex Lambda = new Regex(@"^\d{4}/\d{2}/\d{2}/", RegexOptions.CultureInvariant);
        private static readonly Regex TaskHex = new Regex(@"^(?:[0-9a-f]{32}|[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12})$", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);
        private static readonly Regex FireLens = new Regex(@"(?<container>[^/]+?)-firelens-(?<task>[0-9a-f]{32})$", RegexOptions.CultureInvariant);
        private readonly Dictionary<string, string[]> _cache = new Dictionary<string, string[]>(StringComparer.Ordinal);

        public StreamNameParser(RuleSet rules)
        {
            foreach (string p in rules.StreamPatterns) _custom.Add(new Regex(p, RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(rules.RegexTimeoutMs)));
        }

        /// <summary>[コンテナ名, タスク ID, 根拠]。該当しない場合は空文字。</summary>
        public string[] Parse(string stream)
        {
            string[] r;
            if (string.IsNullOrEmpty(stream)) return new[] { "", "", "" };
            if (_cache.TryGetValue(stream, out r)) return r;
            r = Compute(stream);
            if (_cache.Count > 200000) _cache.Clear();
            _cache[stream] = r;
            return r;
        }

        private string[] Compute(string stream)
        {
            foreach (Regex c in _custom)
            {
                Match m = c.Match(stream);
                if (m.Success) return new[] { m.Groups["container"].Value, m.Groups["task"].Value, "利用者定義の書式" };
            }
            Match fl = FireLens.Match(stream);
            if (fl.Success) return new[] { fl.Groups["container"].Value, fl.Groups["task"].Value, "FireLens の書式" };
            if (Lambda.IsMatch(stream)) return new[] { "", "", "" };
            string[] seg = stream.Split('/');
            if (seg.Length >= 3 && TaskHex.IsMatch(seg[seg.Length - 1])) return new[] { seg[seg.Length - 2], seg[seg.Length - 1], "awslogs の書式 (プレフィックス/コンテナ名/タスクID)" };
            if (seg.Length == 3 && seg[0].Length > 0 && seg[1].Length > 0 && seg[2].Length > 0) return new[] { seg[1], seg[2], "3 階層のストリーム名からの推定" };
            return new[] { "", "", "" };
        }
    }

    public sealed class RecordEnricher
    {
        private struct MetricName { public ushort Metric; public double Factor; public bool Assumed; }
        private struct FileMetricColumn { public int Column; public ushort Metric; public double Factor; public bool Assumed; }

        private readonly RuleSet _rules;
        private readonly LevelDetector _levels;
        private readonly StreamNameParser _streams;
        private readonly KeywordMatcher _keywords;
        private readonly KeywordMatcher _hints;
        private readonly ulong _always;
        private readonly Regex[] _presetRegex;
        private readonly Regex[] _idRegex;
        private readonly Regex[][] _metricRegex;
        private readonly Dictionary<string, MetricName> _metricNames = new Dictionary<string, MetricName>(StringComparer.Ordinal);
        private readonly Dictionary<string, int> _idNames = new Dictionary<string, int>(StringComparer.Ordinal);
        private readonly Regex _continuation;
        private readonly Regex _exception;
        private readonly Regex _status;
        private readonly Regex _access;
        private readonly JsonDocument _json = new JsonDocument();
        private int _timeouts;

        // ファイルごとの状態
        private InputFile _file;
        private TimestampParser _ts;
        private TimestampParser _tsIngest;
        private int[] _idColumns;
        private readonly List<FileMetricColumn> _metricColumns = new List<FileMetricColumn>();

        /// <summary>識別子規則と性能指標の手掛かり語を、まとめて 1 回で探すための検索器を作る。</summary>
        public static KeywordMatcher CreateHintMatcher(RuleSet rules)
        {
            List<string[]> sets = new List<string[]>();
            foreach (IdRule r in rules.IdRules) sets.Add(r.Hints);
            foreach (MetricRule r in rules.Metrics) sets.Add(r.Hints);
            if (sets.Count > 64) throw new CwlException("CONFIG", "識別子規則と性能指標の合計は 64 件までです (現在 " + sets.Count + " 件)。");
            return new KeywordMatcher(sets);
        }

        public RecordEnricher(RuleSet rules, KeywordMatcher keywords, KeywordMatcher hints)
        {
            _rules = rules;
            _keywords = keywords;
            _hints = hints;
            for (int i = 0; i < rules.IdRules.Count; i++) if (rules.IdRules[i].Hints.Length == 0) _always |= 1UL << i;
            for (int i = 0; i < rules.Metrics.Count; i++) if (rules.Metrics[i].Hints.Length == 0) _always |= 1UL << (rules.IdRules.Count + i);
            _levels = new LevelDetector(rules);
            _streams = new StreamNameParser(rules);
            TimeSpan limit = TimeSpan.FromMilliseconds(rules.RegexTimeoutMs);
            const RegexOptions o = RegexOptions.CultureInvariant | RegexOptions.Compiled;
            _presetRegex = new Regex[rules.Presets.Count];
            for (int i = 0; i < _presetRegex.Length; i++) if (rules.Presets[i].Pattern.Length > 0) _presetRegex[i] = new Regex(rules.Presets[i].Pattern, o, limit);
            _idRegex = new Regex[rules.IdRules.Count];
            for (int i = 0; i < _idRegex.Length; i++)
            {
                if (rules.IdRules[i].Pattern.Length > 0) _idRegex[i] = new Regex(rules.IdRules[i].Pattern, o, limit);
                foreach (string n in rules.IdRules[i].Names) _idNames[JsonDocument.NormalizeName(n)] = i;
            }
            _metricRegex = new Regex[rules.Metrics.Count][];
            for (int i = 0; i < rules.Metrics.Count; i++)
            {
                MetricRule m = rules.Metrics[i];
                _metricRegex[i] = new Regex[m.Patterns.Length];
                for (int k = 0; k < m.Patterns.Length; k++) _metricRegex[i][k] = new Regex(m.Patterns[k], o, limit);
                double def;
                TimeUnits.TryFactor(m.DefaultUnit, out def);
                foreach (string raw in m.Names)
                {
                    string n = JsonDocument.NormalizeName(raw);
                    MetricName mn;
                    mn.Metric = (ushort)i;
                    if (!m.IsTime) { mn.Factor = 1; mn.Assumed = false; if (!_metricNames.ContainsKey(n)) _metricNames[n] = mn; continue; }
                    bool suffixed = false;
                    foreach (KeyValuePair<string, double> s in TimeUnits.NameSuffixes)
                    {
                        if (n.Length > s.Key.Length + 3 && n.EndsWith(s.Key, StringComparison.Ordinal) && s.Key != "s") { mn.Factor = s.Value; mn.Assumed = false; if (!_metricNames.ContainsKey(n)) _metricNames[n] = mn; suffixed = true; break; }
                    }
                    if (suffixed) continue;
                    mn.Factor = def;
                    mn.Assumed = true;
                    if (!_metricNames.ContainsKey(n)) _metricNames[n] = mn;
                    foreach (KeyValuePair<string, double> s in TimeUnits.NameSuffixes)
                    {
                        if (s.Key == "s") continue; // 「requests」など複数形と区別できないため、末尾の s だけでは秒と判断しない
                        MetricName sn;
                        sn.Metric = (ushort)i;
                        sn.Factor = s.Value;
                        sn.Assumed = false;
                        if (!_metricNames.ContainsKey(n + s.Key)) _metricNames[n + s.Key] = sn;
                    }
                }
            }
            _continuation = new Regex(rules.ContinuationPattern, o, limit);
            _exception = new Regex(@"(?<![\w$.])(?:[A-Za-z_$][\w$]*\.)+[A-Z][\w$]*(?:Exception|Error|Throwable)\b|\b[A-Z][A-Za-z0-9]*(?:Exception|Error):\s", o, limit);
            // 「exited with status 137」のような終了コードを、HTTP ステータスと取り違えない。
            _status = new Regex(@"(?:\bHTTP(?:/\d(?:\.\d)?)?""?\s+|(?<!\bexit(?:ed|ing)?(?:\s+with)?\s+)\b(?:http[_ ]?)?status(?:[_ ]?code)?\s*[=:]?\s*|\bresponse[_ ]?code\s*[=:]?\s*)(?<s>[1-5]\d{2})\b", o | RegexOptions.IgnoreCase, limit);
            _access = new Regex(@"""(?:GET|POST|PUT|DELETE|PATCH|HEAD|OPTIONS)\s+\S+(?:\s+HTTP/\d(?:\.\d)?)?""\s+(?<s>[1-5]\d{2})\b", o, limit);
        }

        /// <summary>処理対象のファイルを切り替える。</summary>
        public void Bind(InputFile file)
        {
            if (ReferenceEquals(_file, file)) return;
            _file = file;
            InputFileSpec spec = file.Spec;
            _ts = new TimestampParser(spec.InputTimeZone, spec.EpochUnit, spec.TimestampFormat);
            _tsIngest = new TimestampParser(spec.InputTimeZone, EpochUnit.Auto, null);
            _idColumns = new int[_rules.IdRules.Count];
            for (int i = 0; i < _idColumns.Length; i++) _idColumns[i] = -1;
            _metricColumns.Clear();
            bool[] metricUsed = new bool[_rules.Metrics.Count];
            for (int c = 0; c < file.ColumnNames.Length; c++)
            {
                string n = JsonDocument.NormalizeName(file.ColumnNames[c]);
                int id;
                string role = file.Format.Columns[c].Role;
                if (role.Length > 0 && RuleIndexForRole(role) >= 0) _idColumns[RuleIndexForRole(role)] = c;
                else if (role.Length == 0 && _idNames.TryGetValue(n, out id) && _idColumns[id] < 0) _idColumns[id] = c;
                string unit;
                MetricName mn;
                FileMetricColumn mc = new FileMetricColumn();
                mc.Column = c;
                if (spec.MetricColumns.TryGetValue(file.ColumnNames[c], out unit))
                {
                    for (int k = 0; k < _rules.Metrics.Count; k++)
                    {
                        if (_rules.Metrics[k].Id != "column:" + file.ColumnNames[c]) continue;
                        mc.Metric = (ushort)k;
                        double f;
                        mc.Factor = TimeUnits.TryFactor(unit, out f) ? f : 1;
                        _metricColumns.Add(mc);
                    }
                }
                else if (_metricNames.TryGetValue(n, out mn) && !metricUsed[mn.Metric])
                {
                    metricUsed[mn.Metric] = true;
                    mc.Metric = mn.Metric;
                    mc.Factor = mn.Factor;
                    // @duration などは CloudWatch Logs がミリ秒で生成する値
                    mc.Assumed = mn.Assumed && !file.ColumnNames[c].StartsWith("@", StringComparison.Ordinal);
                    _metricColumns.Add(mc);
                }
            }
        }

        private int RuleIndexForRole(string role)
        {
            for (int i = 0; i < _rules.IdRules.Count; i++) if (_rules.IdRules[i].Id == role) return i;
            return -1;
        }

        public long TakeAmbiguousLocalTimes()
        {
            long v = _ts == null ? 0 : _ts.AmbiguousLocalTimes;
            if (_ts != null) _ts.AmbiguousLocalTimes = 0;
            return v;
        }

        private static string Field(string[] f, int i) { return i >= 0 && i < f.Length ? f[i] : ""; }

        public ParsedRecord Enrich(RawRecord raw)
        {
            InputFile file = _file;
            string[] f = raw.Fields;
            ParsedRecord p = new ParsedRecord();
            p.Raw = raw;
            RecIndex ix = new RecIndex();
            ix.RecordNo = raw.RecordNo;
            ix.FileId = (ushort)file.Id;
            ix.UtcTicks = TimestampParser.Unknown;
            _timeouts = 0;
            _levels.Timeouts = 0;

            // --- 日時
            if (file.ColTimestamp >= 0)
            {
                long t; TsKind k; string why;
                if (_ts.TryParse(Field(f, file.ColTimestamp), out t, out k, out why))
                {
                    ix.UtcTicks = t;
                    p.TimeKind = k;
                    if (k == TsKind.WithoutZone) ix.Flags |= RecFlags.ZoneAssumed;
                }
                else p.TimeError = why;
            }

            string msg = file.MessageOf(f);
            int start = 0;
            while (start < msg.Length && char.IsWhiteSpace(msg[start])) start++;
            int end = msg.Length;
            while (end > start && (msg[end - 1] == '\n' || msg[end - 1] == '\r')) end--;

            // --- JSON
            bool json = false;
            if (start < msg.Length && msg[start] == '{')
            {
                json = _json.TryParse(msg, start);
                if (json)
                {
                    ix.Flags |= RecFlags.Json;
                    ExpandNested();
                }
            }
            else if (_rules.ParseEmbeddedJson)
            {
                int b = msg.IndexOf("{\"", StringComparison.Ordinal);
                if (b > 0 && _json.TryParse(msg, b)) { json = true; ix.Flags |= RecFlags.EmbeddedJson; }
            }

            // --- ログレベル
            HeaderInfo h = new HeaderInfo();
            h.Thread = "";
            LogLevel lv = LogLevel.UNKNOWN;
            if (file.ColLevel >= 0 && Levels.TryParse(Field(f, file.ColLevel), out lv)) ix.LevelBasis = LevelDetector.BasisColumn;
            bool wholeJson = (ix.Flags & RecFlags.Json) != 0;
            if (lv == LogLevel.UNKNOWN && wholeJson)
            {
                lv = LevelDetector.FromJson(_json);
                if (lv != LogLevel.UNKNOWN) ix.LevelBasis = LevelDetector.BasisJson;
                else
                {
                    // FireLens などで包まれた元の行 (log / message) の書式を調べる。
                    string inner = _json.Find("message", "msg", "log");
                    if (!string.IsNullOrEmpty(inner)) { h = _levels.Detect(inner); lv = h.Level; ix.LevelBasis = h.Basis; }
                }
            }
            else if (!wholeJson)
            {
                h = _levels.Detect(msg);
                if (lv == LogLevel.UNKNOWN) { lv = h.Level; ix.LevelBasis = h.Basis; }
            }
            if (lv == LogLevel.UNKNOWN && (ix.Flags & RecFlags.EmbeddedJson) != 0)
            {
                lv = LevelDetector.FromJson(_json);
                if (lv != LogLevel.UNKNOWN) ix.LevelBasis = LevelDetector.BasisJson;
            }
            ix.Level = (byte)lv;

            // --- 出所
            p.Group = Field(f, file.ColGroup);
            p.Stream = Field(f, file.ColStream);
            string[] sp = _streams.Parse(p.Stream);
            p.Container = sp[0];
            p.Task = sp[1];
            p.SourceBasis = sp[2];
            string cc = Field(f, file.ColContainer), tc = Field(f, file.ColTask);
            if (json && cc.Length == 0) cc = _json.Find("containername", "ecscontainername", "kubernetescontainername") ?? "";
            if (json && tc.Length == 0) tc = TaskFromArn(_json.Find("ecstaskarn", "taskarn", "ecstaskid", "taskid") ?? "");
            if (!Text.IsNullLike(cc)) { p.Container = cc.TrimStart('/'); p.SourceBasis = "列または JSON の値"; }
            if (!Text.IsNullLike(tc)) { p.Task = TaskFromArn(tc); p.SourceBasis = "列または JSON の値"; }

            // --- スレッド
            p.Thread = Field(f, file.ColThread);
            if (p.Thread.Length == 0) p.Thread = json ? (_json.Find("threadname", "thread") ?? h.Thread ?? "") : (h.Thread ?? "");

            // --- 識別子
            ulong hints = _hints.Scan(msg) | _always;
            string[] ids = null;
            for (int i = 0; i < _rules.IdRules.Count; i++)
            {
                string v = Field(f, _idColumns[i]);
                if (Text.IsNullLike(v) && json) v = FindId(i);
                if (Text.IsNullLike(v) && _idRegex[i] != null && (hints & (1UL << i)) != 0) v = Capture(_idRegex[i], msg, "id");
                if (Text.IsNullLike(v)) continue;
                if (ids == null) ids = new string[_rules.IdRules.Count];
                ids[i] = Text.Left(v.Trim(), 512);
            }
            p.Ids = ids;
            if (ids != null) ix.Flags |= RecFlags.HasIds;

            // --- 内容の特徴
            for (int i = start; i < end; i++) if (msg[i] == '\n' || msg[i] == '\r') { ix.Flags |= RecFlags.MultiLine; break; }
            if (msg.IndexOf('\uFFFD') >= 0) ix.Flags |= RecFlags.Replacement;
            if (msg.Length > 32000) ix.Flags |= RecFlags.LongMessage;
            if (msg.IndexOf("Exception", StringComparison.Ordinal) >= 0 || msg.IndexOf("Error", StringComparison.Ordinal) >= 0 || msg.IndexOf("Throwable", StringComparison.Ordinal) >= 0)
                if (Matches(_exception, msg)) ix.Flags |= RecFlags.HasException;
            if (HasStackLine(msg)) ix.Flags |= RecFlags.HasStack;
            if (Matches(_continuation, msg)) ix.Flags |= RecFlags.Continuation;

            // --- HTTP ステータス
            int status = 0;
            if (file.ColHttpStatus >= 0) status = StatusOf(Field(f, file.ColHttpStatus));
            if (status == 0 && json) status = StatusOf(_json.Find("httpstatus", "httpstatuscode", "statuscode", "status", "responsecode", "responsestatus", "httpresponsestatuscode"));
            if (status != 0) ix.Flags |= RecFlags.AccessLog;
            else
            {
                if (msg.IndexOf('"') >= 0 && (msg.IndexOf("GET ", StringComparison.Ordinal) >= 0 || msg.IndexOf("POST ", StringComparison.Ordinal) >= 0 || msg.IndexOf("HTTP/", StringComparison.Ordinal) >= 0
                    || msg.IndexOf("PUT ", StringComparison.Ordinal) >= 0 || msg.IndexOf("DELETE ", StringComparison.Ordinal) >= 0 || msg.IndexOf("HEAD ", StringComparison.Ordinal) >= 0))
                {
                    status = StatusOf(Capture(_access, msg, "s"));
                    if (status != 0) ix.Flags |= RecFlags.AccessLog;
                }
                if (status == 0 && (msg.IndexOf("HTTP", StringComparison.OrdinalIgnoreCase) >= 0 || msg.IndexOf("status", StringComparison.OrdinalIgnoreCase) >= 0 || msg.IndexOf("response", StringComparison.OrdinalIgnoreCase) >= 0))
                    status = StatusOf(Capture(_status, msg, "s"));
            }
            ix.HttpStatus = (short)status;

            // --- プリセット
            ulong cand = _keywords.Scan(msg);
            ulong hit = 0;
            if (cand != 0)
            {
                for (int i = 0; i < _presetRegex.Length; i++)
                {
                    ulong bit = 1UL << i;
                    if ((cand & bit) == 0) continue;
                    if (_presetRegex[i] == null || Matches(_presetRegex[i], msg)) hit |= bit;
                }
            }
            ix.PresetMask = hit;

            // --- 性能値
            ExtractMetrics(p, f, msg, json, hints);
            if (file.ColIngestion >= 0 && ix.UtcTicks != TimestampParser.Unknown)
            {
                long t; TsKind k; string why;
                if (_tsIngest.TryParse(Field(f, file.ColIngestion), out t, out k, out why)) AddMetric(p, IngestionMetric, (t - ix.UtcTicks) / (double)TimeSpan.TicksPerMillisecond, false);
            }

            // --- 重複検出用のハッシュ
            string eid = Field(f, file.ColEventId);
            byte idKind = 1;
            if (Text.IsNullLike(eid)) { eid = Field(f, file.ColPtr); idKind = 2; }
            if (!Text.IsNullLike(eid))
            {
                // イベント ID はロググループ・ストリームの範囲内での一意性として扱う。
                Hash128 a = Hash128.Start();
                a.Add(eid); a.Add(p.Group); a.Add(p.Stream);
                p.IdHash = a;
                p.IdHashKind = idKind;
            }
            Hash128 b2 = Hash128.Start();
            b2.Add(p.Group); b2.Add(p.Stream);
            if (ix.UtcTicks != TimestampParser.Unknown) b2.Add(ix.UtcTicks); else b2.Add(Field(f, file.ColTimestamp));
            b2.Add(end == msg.Length ? msg : msg.Substring(0, end)); // 末尾の改行の有無だけが異なるものは同じ内容とみなす
            p.ContentHash = b2;

            p.Index = ix;
            p.RegexTimeouts = _timeouts + _levels.Timeouts;
            return p;
        }

        /// <summary>取り込み遅延を表す指標の番号 (RuleSet.Metrics の添字)。Loader が設定する。</summary>
        public ushort IngestionMetric = ushort.MaxValue;

        private static void AddMetric(ParsedRecord p, ushort metric, double value, bool assumed)
        {
            if (metric == ushort.MaxValue || double.IsNaN(value) || double.IsInfinity(value)) return;
            if (p.Metrics == null) p.Metrics = new List<MetricPoint>(2);
            for (int i = 0; i < p.Metrics.Count; i++) if (p.Metrics[i].Metric == metric) return; // 1 レコードにつき指標ごとに 1 値。先に見つけた出所 (列 → JSON → 本文) を優先
            MetricPoint m = new MetricPoint();
            m.Metric = metric;
            m.Value = value;
            m.UnitAssumed = assumed;
            p.Metrics.Add(m);
        }

        private void ExtractMetrics(ParsedRecord p, string[] f, string msg, bool json, ulong hints)
        {
            double v;
            for (int i = 0; i < _metricColumns.Count; i++)
            {
                FileMetricColumn c = _metricColumns[i];
                string s = Field(f, c.Column);
                if (!Text.IsNullLike(s) && TryNumber(s, c.Factor, out v)) AddMetric(p, c.Metric, v, c.Assumed);
            }
            if (json)
            {
                for (int i = 0; i < _json.Fields.Count; i++)
                {
                    JsonField jf = _json.Fields[i];
                    if (jf.Kind != 'n' && jf.Kind != 's') continue;
                    if (jf.Key.Length > 64) continue;
                    MetricName mn;
                    string key = jf.Key;
                    if (!_metricNames.TryGetValue(JsonDocument.NormalizeName(key), out mn))
                    {
                        int dot = key.LastIndexOf('.'); // 入れ子の場合は末端の名前でも照合する
                        if (dot < 0 || !_metricNames.TryGetValue(JsonDocument.NormalizeName(key.Substring(dot + 1)), out mn)) continue;
                    }
                    if (TryNumber(jf.Value, mn.Factor, out v)) AddMetric(p, mn.Metric, v, mn.Assumed);
                }
            }
            if ((p.Metrics != null && json) || !HasDigit(msg)) return;
            for (int i = 0; i < _metricRegex.Length; i++)
            {
                if ((hints & (1UL << (_rules.IdRules.Count + i))) == 0) continue;
                for (int k = 0; k < _metricRegex[i].Length; k++)
                {
                    Match m;
                    try { m = _metricRegex[i][k].Match(msg); }
                    catch (RegexMatchTimeoutException) { _timeouts++; continue; }
                    if (!m.Success) continue;
                    double factor = 1;
                    bool assumed = false;
                    if (_rules.Metrics[i].IsTime && !TimeUnits.TryFactor(m.Groups["unit"].Value, out factor))
                    {
                        TimeUnits.TryFactor(_rules.Metrics[i].DefaultUnit, out factor);
                        assumed = true;
                    }
                    if (TryNumber(m.Groups["value"].Value, factor, out v)) { AddMetric(p, (ushort)i, v, assumed); break; }
                }
            }
        }

        private static bool HasDigit(string s)
        {
            for (int i = 0; i < s.Length; i++) if (s[i] >= '0' && s[i] <= '9') return true;
            return false;
        }

        private static bool TryNumber(string s, double factor, out double v)
        {
            v = 0;
            string t = s.Trim();
            double unit = factor;
            if (!double.TryParse(t, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out v))
            {
                // 「123ms」「1.5 s」のように単位が付いた値
                int e = 0;
                while (e < t.Length && ((t[e] >= '0' && t[e] <= '9') || t[e] == '.' || t[e] == ',')) e++;
                if (e == 0 || e == t.Length || !TimeUnits.TryFactor(t.Substring(e), out unit)) return false;
                if (!double.TryParse(t.Substring(0, e), NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out v)) return false;
            }
            v *= unit;
            return !double.IsNaN(v) && !double.IsInfinity(v);
        }

        /// <summary>{"log":"{...}"} のように JSON が文字列として入れ子になっている場合、内側も平坦化する。</summary>
        private void ExpandNested()
        {
            for (int i = 0; i < _json.Fields.Count && i < 50; i++)
            {
                JsonField f = _json.Fields[i];
                if (f.Kind != 's' || f.Value.Length < 2 || f.Value[0] != '{') continue;
                if (!(JsonDocument.NameEquals(f.Key, "log") || JsonDocument.NameEquals(f.Key, "message") || JsonDocument.NameEquals(f.Key, "msg"))) continue;
                JsonDocument inner = new JsonDocument();
                if (!inner.TryParse(f.Value, 0)) continue;
                List<JsonField> add = new List<JsonField>(inner.Fields);
                _json.Fields.InsertRange(0, add); // 内側のフィールドを優先して参照する
                return;
            }
        }

        private string FindId(int rule)
        {
            string[] names = _rules.IdRules[rule].Names;
            for (int i = 0; i < names.Length; i++)
            {
                string v = _json.Find(JsonDocument.NormalizeName(names[i]));
                if (!Text.IsNullLike(v)) return v;
            }
            for (int k = 0; k < _json.Fields.Count; k++)
            {
                string key = _json.Fields[k].Key;
                int dot = key.LastIndexOf('.');
                int id;
                if (dot > 0 && _idNames.TryGetValue(JsonDocument.NormalizeName(key.Substring(dot + 1)), out id) && id == rule && !Text.IsNullLike(_json.Fields[k].Value)) return _json.Fields[k].Value;
            }
            return null;
        }

        private static string TaskFromArn(string s)
        {
            if (string.IsNullOrEmpty(s) || !s.StartsWith("arn:", StringComparison.Ordinal)) return s ?? "";
            int i = s.LastIndexOf('/');
            return i >= 0 ? s.Substring(i + 1) : s;
        }

        private static int StatusOf(string s)
        {
            int v;
            if (string.IsNullOrEmpty(s) || s.Length > 8) return 0;
            return int.TryParse(s.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out v) && v >= 100 && v <= 599 ? v : 0;
        }

        private static bool HasStackLine(string msg)
        {
            int i = -1;
            while ((i = msg.IndexOf("at ", i + 1, StringComparison.Ordinal)) >= 0)
            {
                if (i == 0 || !char.IsWhiteSpace(msg[i - 1])) continue;
                int b = i - 1;
                while (b >= 0 && (msg[b] == ' ' || msg[b] == '\t')) b--;
                if (b >= 0 && msg[b] != '\n' && msg[b] != '\r') { if (!(b >= 1 && msg[b] == 'n' && msg[b - 1] == '\\') && !(b >= 1 && msg[b] == 't' && msg[b - 1] == '\\')) continue; }
                int e = i + 3;
                while (e < msg.Length && (char.IsLetterOrDigit(msg[e]) || msg[e] == '.' || msg[e] == '$' || msg[e] == '_' || msg[e] == '<' || msg[e] == '>' || msg[e] == '/' || msg[e] == '@' || msg[e] == '-')) e++;
                if (e < msg.Length && msg[e] == '(' && e > i + 3) return true;
            }
            return false;
        }

        private bool Matches(Regex r, string s)
        {
            try { return r.IsMatch(s); }
            catch (RegexMatchTimeoutException) { _timeouts++; return false; }
        }

        private string Capture(Regex r, string s, string group)
        {
            try { Match m = r.Match(s); return m.Success ? m.Groups[group].Value : ""; }
            catch (RegexMatchTimeoutException) { _timeouts++; return ""; }
        }
    }
}
