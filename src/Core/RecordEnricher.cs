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

    /// <summary>ログレベル判定規則の定義 (不変)。正規表現は初回使用時に 1 度だけコンパイルして全ワーカーで共有する。</summary>
    public sealed class CompiledLevelDetector
    {
        internal sealed class Format { public string Pattern; public RegexOptions Options; public byte Basis; public byte Gate; public bool Telegraf; public LogLevel Fixed; public bool UseFixed; public Regex Compiled; }

        private static readonly object BuiltInLock = new object();
        private static readonly Dictionary<int, Format[]> BuiltInCache = new Dictionary<int, Format[]>();
        private static readonly Dictionary<int, Regex> KvCache = new Dictionary<int, Regex>();

        internal readonly Format[] Formats;
        internal readonly TimeSpan Timeout;
        private readonly int _timeoutMs;
        private Regex _kv;

        public CompiledLevelDetector(RuleSet rules)
        {
            _timeoutMs = rules.RegexTimeoutMs;
            Timeout = TimeSpan.FromMilliseconds(_timeoutMs);
            Format[] builtIn = GetBuiltIn(_timeoutMs);
            List<Format> list = new List<Format>(rules.LevelRules.Count + builtIn.Length);
            // 利用者定義ルールを組み込みの書式より先に評価する。
            for (int i = 0; i < rules.LevelRules.Count; i++)
            {
                LevelRule r = rules.LevelRules[i];
                Format f = new Format();
                f.Pattern = r.Pattern;
                f.Options = RegexOptions.CultureInvariant | RegexOptions.Compiled | (r.IgnoreCase ? RegexOptions.IgnoreCase : RegexOptions.None);
                f.Basis = (byte)(4 + LevelDetector.BuiltInCount + i);
                f.Gate = 0;
                if (r.FixedLevel.Length > 0)
                {
                    LogLevel lv;
                    if (!Levels.TryParse(r.FixedLevel, out lv) && !string.Equals(r.FixedLevel, "UNKNOWN", StringComparison.OrdinalIgnoreCase)) throw new CwlException("CONFIG", "ログレベル規則「" + r.Name + "」の level「" + r.FixedLevel + "」は使用できません。");
                    f.UseFixed = true;
                    f.Fixed = lv;
                }
                list.Add(f);
            }
            list.AddRange(builtIn);
            Formats = list.ToArray();
        }

        internal Regex GetFormatRegex(Format f)
        {
            Regex r = System.Threading.Volatile.Read(ref f.Compiled);
            if (r != null) return r;
            lock (BuiltInLock)
            {
                r = f.Compiled;
                if (r == null) { r = new Regex(f.Pattern, f.Options, Timeout); System.Threading.Volatile.Write(ref f.Compiled, r); }
                return r;
            }
        }

        internal Regex GetKvRegex()
        {
            Regex r = System.Threading.Volatile.Read(ref _kv);
            if (r != null) return r;
            lock (BuiltInLock)
            {
                if (!KvCache.TryGetValue(_timeoutMs, out r))
                {
                    r = new Regex(LevelDetector.KeyValuePattern, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, Timeout);
                    KvCache[_timeoutMs] = r;
                }
                System.Threading.Volatile.Write(ref _kv, r);
                return r;
            }
        }

        private static Format[] GetBuiltIn(int timeoutMs)
        {
            lock (BuiltInLock)
            {
                Format[] cached;
                if (BuiltInCache.TryGetValue(timeoutMs, out cached)) return cached;
                Format[] built = LevelDetector.BuildBuiltInFormats();
                BuiltInCache[timeoutMs] = built;
                return built;
            }
        }
    }

    /// <summary>既知のログ書式からログレベルを判定する。本文中に ERROR などの語があるだけでは判定しない。</summary>
    public sealed class LevelDetector
    {
        public const byte BasisNone = 0, BasisColumn = 1, BasisJson = 2, BasisKeyValue = 3;
        private const string Ts = @"(?:\d{4}[-/]\d{2}[-/]\d{2}[T ])?\d{2}:\d{2}:\d{2}(?:[.,]\d{1,9})?(?:\s?(?:Z|[+-]\d{2}:?\d{2}))?";
        private const string Lv = @"(?:TRACE|DEBUG|INFO|NOTICE|WARN(?:ING)?|ERROR|FATAL|CRITICAL|SEVERE|FINE(?:R|ST)?|CONFIG|CRIT|ALERT|EMERG)";

        private const string LvJa = @"(?:重大|警告|情報|構成|普通|詳細|最も詳細)";

        internal static int BuiltInCount { get { return BuiltIn.Length; } }
        internal const string KeyValuePattern = @"(?:^|[\s,;{\[(""])(?:log[_.]?level|level|lvl|severity)""?\s*[=:]\s*""?(?<level>" + Lv + @")\b";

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

        // 名称, 確からしさ, 正規表現, 大文字小文字の無視 (i) / Telegraf 形式 (t), 先頭文字ゲート種別
        private static readonly string[][] BuiltIn =
        {
            new[] { "JBoss EAP / WildFly 形式", "高", @"^(?:" + Ts + @")\s+(?<level>" + Lv + @")\s+\[(?<logger>[^\]\s]+)\]\s+\((?<thread>[^()]*)\)\s*", "", "1" },
            new[] { "Spring Boot 形式", "高", @"^(?:" + Ts + @")\s+(?<level>" + Lv + @")\s+\d+\s+---\s+(?:\[[^\]]*\]\s+)?\[(?<thread>[^\]]*)\]\s+(?<logger>\S+)\s*:\s*", "", "1" },
            new[] { "Logback / Log4j2 形式 (スレッドが先)", "高", @"^(?:" + Ts + @")\s+\[(?<thread>[^\]]*)\]\s+(?<level>" + Lv + @")\s+(?:(?<logger>[\w.$\-\[\]/]+)\s+-\s+)?", "", "1" },
            new[] { "Log4j2 / SLF4J 形式 (日時 レベル)", "高", @"^(?:" + Ts + @")\s+\[?(?<level>" + Lv + @")\]?(?=[\s:|])\s*(?:\[(?<logger>[^\]\s]+)\]\s*)?", "", "1" },
            new[] { "Python logging 形式", "高", @"^(?:" + Ts + @")\s+-\s+(?<logger>\S+)\s+-\s+(?<level>" + Lv + @")\s+-\s+", "", "1" },
            new[] { "Python logging 形式 (basicConfig)", "高", @"^(?<level>DEBUG|INFO|WARNING|ERROR|CRITICAL):(?<logger>[\w.\-]+):", "", "6" },
            new[] { "AWS Lambda (Node.js) 形式", "高", @"^\d{4}-\d{2}-\d{2}T[\d:.]+Z\t(?:[0-9a-fA-F-]{36}|undefined)\t(?<level>" + Lv + @")\t", "", "2" },
            new[] { "AWS Lambda (Python) 形式", "高", @"^\[(?<level>" + Lv + @")\]\t\d{4}-\d{2}-\d{2}T[\d:.]+Z\t(?:[0-9a-fA-F-]{36})?\t?", "", "3" },
            new[] { "JVM 統合ログ (GC など) 形式", "高", @"^\[[\d.,:T+\-Zs]+\](?:\[[\d.]+m?s\])?(?:\[\d+\])*\[(?<level>error|warning|info|debug|trace)\s*\]\[[\w, ,+]+\]\s*", "i", "3" },
            new[] { "MySQL エラーログ形式", "高", @"^\d{4}-\d{2}-\d{2}T[\d:.]+(?:Z|[+-]\d{2}:\d{2})\s+\d+\s+\[(?<level>Note|Warning|Error)\]\s+(?:\[MY-\d+\]\s+)?(?:\[\w+\]\s+)?", "i", "2" },
            new[] { "CloudWatch Agent (Telegraf) 形式", "高", @"^(?:" + Ts + @")\s+(?<level>[DIWE])!\s+", "t", "1" },
            new[] { "OpenTelemetry Collector / zap 形式", "高", @"^(?:" + Ts + @")\t(?<level>debug|info|warn|error|panic|fatal)\t", "i", "1" },
            new[] { "Tomcat (OneLineFormatter) 形式", "高", @"^\d{2}-[A-Za-z]{3}-\d{4}\s+\d{2}:\d{2}:\d{2}(?:\.\d{1,3})?\s+(?<level>" + Lv + @")\s+\[(?<thread>[^\]]*)\]\s+(?<logger>\S+)\s*", "", "4" },
            // java.util.logging の既定 (SimpleFormatter) は 2 行で出力する。日本語ロケールではレベル名も日本語になる。
            new[] { "java.util.logging 形式", "高", @"^(?:[A-Z][a-z]{2}|\d{1,2}月)\s+\d{1,2},\s+\d{4}\s+\d{1,2}:\d{2}:\d{2}\s+(?:AM|PM|午前|午後)\s+(?<logger>\S+)[^\r\n]*\r?\n(?<level>" + Lv + "|" + LvJa + @")\s*:\s*", "", "5" },
            // 「詳細: …」などは通常の文章の見出しとしても使われるため、単独の行では重大・警告・情報だけを対象にする。
            new[] { "行頭の日本語レベル", "中", @"^\s*(?<level>重大|警告|情報)\s*[:：]\s*", "", "7" },
            new[] { "角括弧つきレベル", "高", @"^\s*(?:(?:" + Ts + @")\s+)?\[\s*(?<level>" + Lv + @")\s*\]\s*:?\s*", "i", "8" },
            new[] { "行頭の大文字レベル", "中", @"^\s*(?<level>" + Lv + @")(?=[\s:|\-,]|$)[\s:|\-,]*", "", "9" }
        };

        internal static CompiledLevelDetector.Format[] BuildBuiltInFormats()
        {
            CompiledLevelDetector.Format[] list = new CompiledLevelDetector.Format[BuiltIn.Length];
            for (int i = 0; i < BuiltIn.Length; i++)
            {
                CompiledLevelDetector.Format f = new CompiledLevelDetector.Format();
                RegexOptions o = RegexOptions.CultureInvariant | RegexOptions.Compiled;
                if (BuiltIn[i][3] == "i") o |= RegexOptions.IgnoreCase;
                f.Pattern = BuiltIn[i][2];
                f.Options = o;
                f.Basis = (byte)(4 + i);
                f.Telegraf = BuiltIn[i][3] == "t";
                f.Gate = byte.Parse(BuiltIn[i][4], CultureInfo.InvariantCulture);
                list[i] = f;
            }
            return list;
        }

        private readonly CompiledLevelDetector _compiled;
        public int Timeouts;

        public LevelDetector(RuleSet rules) : this(new CompiledLevelDetector(rules)) { }

        public LevelDetector(CompiledLevelDetector compiled) { _compiled = compiled; }

        private static bool StartsWithTs(string s, int at)
        {
            int rem = s.Length - at;
            if (rem < 8) return false;
            char c = s[at];
            if (c < '0' || c > '9') return false;
            if (s[at + 2] == ':' && s[at + 5] == ':') return true;
            if (rem >= 19 && (s[at + 4] == '-' || s[at + 4] == '/') && s[at + 7] == s[at + 4]) return true;
            return false;
        }

        public HeaderInfo Detect(string message)
        {
            HeaderInfo h = new HeaderInfo();
            h.Thread = "";
            h.Logger = "";
            if (string.IsNullOrEmpty(message)) return h;
            char c0 = message[0];
            int ws = 0;
            while (ws < message.Length && char.IsWhiteSpace(message[ws])) ws++;
            char cn = ws < message.Length ? message[ws] : '\0';
            bool ts0 = StartsWithTs(message, 0);
            bool isoT = ts0 && message.Length >= 11 && message[4] == '-' && message[10] == 'T';
            bool tsWs = ws == 0 ? ts0 : StartsWithTs(message, ws);
            CompiledLevelDetector.Format[] formats = _compiled.Formats;
            for (int i = 0; i < formats.Length; i++)
            {
                CompiledLevelDetector.Format f = formats[i];
                switch (f.Gate)
                {
                    case 1: if (!ts0) continue; break;
                    case 2: if (!isoT) continue; break;
                    case 3: if (c0 != '[') continue; break;
                    case 4: if (message.Length < 11 || c0 < '0' || c0 > '9' || message[2] != '-') continue; break;
                    case 5: if (!((c0 >= 'A' && c0 <= 'Z') || (c0 >= '0' && c0 <= '9')) || message.IndexOf('\n') < 0) continue; break;
                    case 6: if (c0 != 'D' && c0 != 'I' && c0 != 'W' && c0 != 'E' && c0 != 'C') continue; break;
                    case 7: if (cn != '重' && cn != '警' && cn != '情') continue; break;
                    case 8: if (cn != '[' && !tsWs) continue; break;
                    case 9: if (cn < 'A' || cn > 'Z') continue; break;
                }
                Regex rx = _compiled.GetFormatRegex(f);
                Match m;
                try { m = rx.Match(message); if (!m.Success) continue; }
                catch (RegexMatchTimeoutException) { Timeouts++; continue; }
                LogLevel lv = LogLevel.UNKNOWN;
                Group g = m.Groups["level"];
                if (f.Telegraf) lv = g.Value == "E" ? LogLevel.ERROR : (g.Value == "W" ? LogLevel.WARN : (g.Value == "I" ? LogLevel.INFO : LogLevel.DEBUG));
                else if (g.Success && Levels.TryParse(g.Value, out lv)) { }
                else if (f.UseFixed) lv = f.Fixed;
                else continue;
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
                try { m = _compiled.GetKvRegex().Match(head); }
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

    /// <summary>レコード解釈規則の事前構築データ (不変)。Aho-Corasick オートマトンと名前辞書を共有し、正規表現は初回該当時のみ 1 度コンパイルして全ワーカーで共有する。</summary>
    public sealed class CompiledEnricherRules
    {
        internal struct MetricName { public ushort Metric; public double Factor; public bool Assumed; public bool IsTime; }
        internal const uint BuiltInException = 1U << 0;
        internal const uint BuiltInStack = 1U << 1;
        internal const uint BuiltInAccess = 1U << 2;
        internal const uint BuiltInStatus = 1U << 3;
        internal const string DefaultContinuationPattern = @"^(?:\s+at\s+[\w$.<>/@]+|\s*\.{3}\s+\d+\s+(?:more|common frames omitted)|Caused by:\s|\s*Suppressed:\s)";
        private const string ExceptionPattern = @"(?<![\w$.])(?:[A-Za-z_$][\w$]*\.)+[A-Z][\w$]*(?:Exception|Error|Throwable)\b|\b[A-Z][A-Za-z0-9]*(?:Exception|Error):\s";
        // 「exited with status 137」「terminated with status 137」のような終了コードを、HTTP ステータスと取り違えない。
        private const string StatusPattern = @"(?:\bHTTP(?:/\d(?:\.\d)?)?""?\s+|(?<!\b(?:exit(?:ed|ing)?|kill(?:ed|ing)?|terminat(?:ed|ing)|stopp(?:ed|ing)|abort(?:ed|ing)?|died|process)(?:\s+with)?\s+)\b(?:http[_ ]?)?status(?:[_ ]?code)?\s*[=:]?\s*|\bresponse[_ ]?code\s*[=:]?\s*)(?<s>[1-5]\d{2})\b";
        private const string AccessPattern = @"""(?:GET|POST|PUT|DELETE|PATCH|HEAD|OPTIONS)\s+\S+(?:\s+HTTP/\d(?:\.\d)?)?""\s+(?<s>[1-5]\d{2})\b";
        private const RegexOptions RxOpt = RegexOptions.CultureInvariant | RegexOptions.Compiled;

        private static readonly string[][] BuiltInHints =
        {
            new[] { "exception", "error", "throwable" },
            new[] { "at " },
            new[] { "\"get ", "\"post ", "\"put ", "\"delete ", "\"patch ", "\"head ", "\"options " },
            new[] { "http", "status", "response" }
        };

        private readonly object _compileLock = new object();
        internal readonly RuleSet Rules;
        internal readonly CompiledLevelDetector Levels;
        internal readonly MessageScanner Scanner;
        internal readonly TimeSpan Timeout;
        internal readonly ulong AlwaysHints;
        internal readonly int[] IdHintBit;
        internal readonly int[] MetricHintBit;
        internal readonly Dictionary<string, MetricName> MetricNames = new Dictionary<string, MetricName>(StringComparer.Ordinal);
        internal readonly Dictionary<string, int> IdNames = new Dictionary<string, int>(StringComparer.Ordinal);
        internal readonly bool IsDefaultContinuation;

        private readonly Regex[] _presetRegex;
        private readonly Regex[] _idRegex;
        private readonly Regex[][] _metricRegex;
        private Regex _continuation;
        private Regex _exceptionRegex;
        private Regex _statusRegex;
        private Regex _accessRegex;

        public CompiledEnricherRules(RuleSet rules)
        {
            Rules = rules;
            Levels = new CompiledLevelDetector(rules);
            Timeout = TimeSpan.FromMilliseconds(rules.RegexTimeoutMs);
            _presetRegex = new Regex[rules.Presets.Count];
            _idRegex = new Regex[rules.IdRules.Count];
            _metricRegex = new Regex[rules.Metrics.Count][];

            List<string[]> presetSets = new List<string[]>(rules.Presets.Count);
            for (int i = 0; i < rules.Presets.Count; i++) presetSets.Add(rules.Presets[i].Keywords);

            List<string[]> hintSets = new List<string[]>();
            IdHintBit = new int[rules.IdRules.Count];
            for (int i = 0; i < rules.IdRules.Count; i++)
            {
                IdHintBit[i] = -1;
                if (rules.IdRules[i].Pattern.Length > 0)
                {
                    int bit = hintSets.Count;
                    if (bit >= 64) throw new CwlException("CONFIG", "本文抽出を行う識別子規則と性能指標の合計は 64 件までです。");
                    IdHintBit[i] = bit;
                    hintSets.Add(rules.IdRules[i].Hints);
                    if (rules.IdRules[i].Hints.Length == 0) AlwaysHints |= 1UL << bit;
                }
                foreach (string n in rules.IdRules[i].Names) IdNames[JsonDocument.NormalizeName(n)] = i;
            }

            MetricHintBit = new int[rules.Metrics.Count];
            for (int i = 0; i < rules.Metrics.Count; i++)
            {
                MetricHintBit[i] = -1;
                MetricRule m = rules.Metrics[i];
                if (m.Patterns.Length > 0)
                {
                    int bit = hintSets.Count;
                    if (bit >= 64) throw new CwlException("CONFIG", "本文抽出を行う識別子規則と性能指標の合計は 64 件までです。");
                    MetricHintBit[i] = bit;
                    hintSets.Add(m.Hints);
                    if (m.Hints.Length == 0) AlwaysHints |= 1UL << bit;
                }
                double def;
                TimeUnits.TryFactor(m.DefaultUnit, out def);
                foreach (string raw in m.Names)
                {
                    string n = JsonDocument.NormalizeName(raw);
                    MetricName mn;
                    mn.Metric = (ushort)i;
                    mn.IsTime = m.IsTime;
                    if (!m.IsTime) { mn.Factor = 1; mn.Assumed = false; if (!MetricNames.ContainsKey(n)) MetricNames[n] = mn; continue; }
                    bool suffixed = false;
                    foreach (KeyValuePair<string, double> s in TimeUnits.NameSuffixes)
                    {
                        if (n.Length > s.Key.Length + 3 && n.EndsWith(s.Key, StringComparison.Ordinal) && s.Key != "s") { mn.Factor = s.Value; mn.Assumed = false; if (!MetricNames.ContainsKey(n)) MetricNames[n] = mn; suffixed = true; break; }
                    }
                    if (suffixed) continue;
                    mn.Factor = def;
                    mn.Assumed = true;
                    if (!MetricNames.ContainsKey(n)) MetricNames[n] = mn;
                    foreach (KeyValuePair<string, double> s in TimeUnits.NameSuffixes)
                    {
                        if (s.Key == "s") continue; // 「requests」など複数形と区別できないため、末尾の s だけでは秒と判断しない
                        MetricName sn;
                        sn.Metric = (ushort)i;
                        sn.Factor = s.Value;
                        sn.Assumed = false;
                        sn.IsTime = true;
                        if (!MetricNames.ContainsKey(n + s.Key)) MetricNames[n + s.Key] = sn;
                    }
                }
            }

            Scanner = new MessageScanner(presetSets, hintSets, BuiltInHints);
            IsDefaultContinuation = rules.ContinuationPattern == DefaultContinuationPattern;
        }

        internal Regex GetPresetRegex(int i)
        {
            Regex r = System.Threading.Volatile.Read(ref _presetRegex[i]);
            if (r != null) return r;
            lock (_compileLock)
            {
                r = _presetRegex[i];
                if (r == null) { r = new Regex(Rules.Presets[i].Pattern, RxOpt, Timeout); System.Threading.Volatile.Write(ref _presetRegex[i], r); }
                return r;
            }
        }

        internal Regex GetIdRegex(int i)
        {
            Regex r = System.Threading.Volatile.Read(ref _idRegex[i]);
            if (r != null) return r;
            lock (_compileLock)
            {
                r = _idRegex[i];
                if (r == null) { r = new Regex(Rules.IdRules[i].Pattern, RxOpt, Timeout); System.Threading.Volatile.Write(ref _idRegex[i], r); }
                return r;
            }
        }

        internal Regex[] GetMetricRegex(int i)
        {
            Regex[] arr = System.Threading.Volatile.Read(ref _metricRegex[i]);
            if (arr != null) return arr;
            lock (_compileLock)
            {
                arr = _metricRegex[i];
                if (arr == null)
                {
                    string[] pats = Rules.Metrics[i].Patterns;
                    arr = new Regex[pats.Length];
                    for (int k = 0; k < pats.Length; k++) arr[k] = new Regex(pats[k], RxOpt, Timeout);
                    System.Threading.Volatile.Write(ref _metricRegex[i], arr);
                }
                return arr;
            }
        }

        internal Regex GetContinuationRegex()
        {
            Regex r = System.Threading.Volatile.Read(ref _continuation);
            if (r != null) return r;
            lock (_compileLock)
            {
                r = _continuation;
                if (r == null) { r = new Regex(Rules.ContinuationPattern, RxOpt, Timeout); System.Threading.Volatile.Write(ref _continuation, r); }
                return r;
            }
        }

        internal Regex GetExceptionRegex()
        {
            Regex r = System.Threading.Volatile.Read(ref _exceptionRegex);
            if (r != null) return r;
            lock (_compileLock)
            {
                r = _exceptionRegex;
                if (r == null) { r = new Regex(ExceptionPattern, RxOpt, Timeout); System.Threading.Volatile.Write(ref _exceptionRegex, r); }
                return r;
            }
        }

        internal Regex GetStatusRegex()
        {
            Regex r = System.Threading.Volatile.Read(ref _statusRegex);
            if (r != null) return r;
            lock (_compileLock)
            {
                r = _statusRegex;
                if (r == null) { r = new Regex(StatusPattern, RxOpt | RegexOptions.IgnoreCase, Timeout); System.Threading.Volatile.Write(ref _statusRegex, r); }
                return r;
            }
        }

        internal Regex GetAccessRegex()
        {
            Regex r = System.Threading.Volatile.Read(ref _accessRegex);
            if (r != null) return r;
            lock (_compileLock)
            {
                r = _accessRegex;
                if (r == null) { r = new Regex(AccessPattern, RxOpt, Timeout); System.Threading.Volatile.Write(ref _accessRegex, r); }
                return r;
            }
        }
    }

    public sealed class RecordEnricher
    {
        private struct FileMetricColumn { public int Column; public ushort Metric; public double Factor; public bool Assumed; public bool IsTime; }

        private readonly CompiledEnricherRules _c;
        private readonly RuleSet _rules;
        private readonly LevelDetector _levels;
        private readonly StreamNameParser _streams;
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
            foreach (IdRule r in rules.IdRules) if (r.Pattern.Length > 0) sets.Add(r.Hints);
            foreach (MetricRule r in rules.Metrics) if (r.Patterns.Length > 0) sets.Add(r.Hints);
            if (sets.Count > 64) throw new CwlException("CONFIG", "本文抽出を行う識別子規則と性能指標の合計は 64 件までです (現在 " + sets.Count + " 件)。");
            return new KeywordMatcher(sets);
        }

        public RecordEnricher(RuleSet rules, KeywordMatcher keywords, KeywordMatcher hints) : this(new CompiledEnricherRules(rules)) { }

        public RecordEnricher(CompiledEnricherRules compiled)
        {
            _c = compiled;
            _rules = compiled.Rules;
            _levels = new LevelDetector(compiled.Levels);
            _streams = new StreamNameParser(_rules);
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
                else if (role.Length == 0 && _c.IdNames.TryGetValue(n, out id) && _idColumns[id] < 0) _idColumns[id] = c;
                string unit;
                CompiledEnricherRules.MetricName mn;
                FileMetricColumn mc = new FileMetricColumn();
                mc.Column = c;
                if (spec.MetricColumns.TryGetValue(file.ColumnNames[c], out unit))
                {
                    for (int k = 0; k < _rules.Metrics.Count; k++)
                    {
                        if (_rules.Metrics[k].Id != "column:" + file.ColumnNames[c]) continue;
                        mc.Metric = (ushort)k;
                        double f;
                        mc.IsTime = TimeUnits.TryFactor(unit, out f);
                        mc.Factor = mc.IsTime ? f : 1;
                        _metricColumns.Add(mc);
                    }
                }
                else if (_c.MetricNames.TryGetValue(n, out mn) && !metricUsed[mn.Metric])
                {
                    metricUsed[mn.Metric] = true;
                    mc.Metric = mn.Metric;
                    mc.Factor = mn.Factor;
                    mc.IsTime = mn.IsTime;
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
                if (_json.TryParseWhole(msg, start))
                {
                    json = true;
                    ix.Flags |= RecFlags.Json;
                    _json.ExpandNested();
                }
                else if (_rules.ParseEmbeddedJson && _json.TryParse(msg, start))
                {
                    json = true;
                    ix.Flags |= RecFlags.EmbeddedJson;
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

            // --- 1 パス統合走査 (プリセット・ヒント・内蔵手掛かり・改行・置換文字・数字・引用符)
            MessageScanner.ScanResult scan = _c.Scanner.Scan(msg, start, end);
            ulong hints = scan.Hints | _c.AlwaysHints;

            // --- 識別子
            string[] ids = null;
            for (int i = 0; i < _rules.IdRules.Count; i++)
            {
                string v = Field(f, _idColumns[i]);
                if (Text.IsNullLike(v) && json) v = FindId(i);
                int hbit = _c.IdHintBit[i];
                if (Text.IsNullLike(v) && hbit >= 0 && (hints & (1UL << hbit)) != 0) v = Capture(_c.GetIdRegex(i), msg, "id");
                if (Text.IsNullLike(v)) continue;
                if (ids == null) ids = new string[_rules.IdRules.Count];
                ids[i] = Text.Left(v.Trim(), 512);
            }
            p.Ids = ids;
            if (ids != null) ix.Flags |= RecFlags.HasIds;

            // --- 内容の特徴
            if (scan.HasNewline) ix.Flags |= RecFlags.MultiLine;
            if (scan.HasReplacement) ix.Flags |= RecFlags.Replacement;
            if (msg.Length > 32000) ix.Flags |= RecFlags.LongMessage;
            if ((scan.BuiltIn & CompiledEnricherRules.BuiltInException) != 0 && Matches(_c.GetExceptionRegex(), msg)) ix.Flags |= RecFlags.HasException;
            if ((scan.BuiltIn & CompiledEnricherRules.BuiltInStack) != 0 && HasStackLine(msg)) ix.Flags |= RecFlags.HasStack;
            if (MaybeContinuation(msg) && Matches(_c.GetContinuationRegex(), msg)) ix.Flags |= RecFlags.Continuation;

            // --- HTTP ステータス
            int status = 0;
            if (file.ColHttpStatus >= 0) status = StatusOf(Field(f, file.ColHttpStatus));
            if (status == 0 && json) status = StatusOf(_json.Find("httpstatus", "httpstatuscode", "statuscode", "status", "responsecode", "responsestatus", "httpresponsestatuscode"));
            if (status != 0) ix.Flags |= RecFlags.AccessLog;
            else if (scan.HasDigit)
            {
                if (scan.HasQuote && (scan.BuiltIn & CompiledEnricherRules.BuiltInAccess) != 0)
                {
                    status = StatusOf(Capture(_c.GetAccessRegex(), msg, "s"));
                    if (status != 0) ix.Flags |= RecFlags.AccessLog;
                }
                if (status == 0 && (scan.BuiltIn & CompiledEnricherRules.BuiltInStatus) != 0)
                    status = StatusOf(Capture(_c.GetStatusRegex(), msg, "s"));
            }
            ix.HttpStatus = (short)status;

            // --- プリセット
            ulong cand = scan.Presets;
            ulong hit = 0;
            if (cand != 0)
            {
                int pn = _rules.Presets.Count;
                for (int i = 0; i < pn; i++)
                {
                    ulong bit = 1UL << i;
                    if ((cand & bit) == 0) continue;
                    if (_rules.Presets[i].Pattern.Length == 0 || Matches(_c.GetPresetRegex(i), msg)) hit |= bit;
                }
            }
            ix.PresetMask = hit;

            // --- 性能値
            ExtractMetrics(p, f, msg, json, wholeJson, hints, scan.HasDigit);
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

        private bool MaybeContinuation(string msg)
        {
            if (!_c.IsDefaultContinuation) return true;
            if (msg.Length < 4) return false;
            char c = msg[0];
            return c == ' ' || c == '\t' || c == '.' || c == 'C' || c == 'S' || c == '\r' || c == '\n';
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

        private void ExtractMetrics(ParsedRecord p, string[] f, string msg, bool json, bool wholeJson, ulong hints, bool hasDigit)
        {
            double v;
            bool explicitUnit;
            for (int i = 0; i < _metricColumns.Count; i++)
            {
                FileMetricColumn c = _metricColumns[i];
                string s = Field(f, c.Column);
                if (!Text.IsNullLike(s) && TryNumber(s, c.Factor, c.IsTime, out v, out explicitUnit)) AddMetric(p, c.Metric, v, c.Assumed && !explicitUnit);
            }
            if (json)
            {
                for (int i = 0; i < _json.Fields.Count; i++)
                {
                    JsonField jf = _json.Fields[i];
                    if (jf.Kind != 'n' && jf.Kind != 's') continue;
                    if (jf.Key.Length > 64) continue;
                    CompiledEnricherRules.MetricName mn;
                    string key = jf.Key;
                    if (!_c.MetricNames.TryGetValue(JsonDocument.NormalizeName(key), out mn))
                    {
                        int dot = key.LastIndexOf('.'); // 入れ子の場合は末端の名前でも照合する
                        if (dot < 0 || !_c.MetricNames.TryGetValue(JsonDocument.NormalizeName(key.Substring(dot + 1)), out mn)) continue;
                    }
                    if (TryNumber(jf.Value, mn.Factor, mn.IsTime, out v, out explicitUnit)) AddMetric(p, mn.Metric, v, mn.Assumed && !explicitUnit);
                }
            }
            if ((p.Metrics != null && wholeJson) || !hasDigit) return;
            int[] metricBits = _c.MetricHintBit;
            for (int i = 0; i < metricBits.Length; i++)
            {
                int hbit = metricBits[i];
                if (hbit < 0 || (hints & (1UL << hbit)) == 0) continue;
                Regex[] rxList = _c.GetMetricRegex(i);
                for (int k = 0; k < rxList.Length; k++)
                {
                    Match m;
                    try { m = rxList[k].Match(msg); }
                    catch (RegexMatchTimeoutException) { _timeouts++; continue; }
                    if (!m.Success) continue;
                    double factor = 1;
                    bool assumed = false;
                    if (_rules.Metrics[i].IsTime && !TimeUnits.TryFactor(m.Groups["unit"].Value, out factor))
                    {
                        TimeUnits.TryFactor(_rules.Metrics[i].DefaultUnit, out factor);
                        assumed = true;
                    }
                    if (TryNumber(m.Groups["value"].Value, factor, false, out v, out explicitUnit)) { AddMetric(p, (ushort)i, v, assumed); break; }
                }
            }
        }

        private static bool TryNumber(string s, double factor, bool allowUnitSuffix, out double v, out bool hadExplicitUnit)
        {
            v = 0;
            hadExplicitUnit = false;
            string t = s.Trim();
            double unit = factor;
            if (!double.TryParse(t, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out v))
            {
                if (!allowUnitSuffix) return false;
                // 「123ms」「1.5 s」のように単位が付いた値
                int e = 0;
                while (e < t.Length && ((t[e] >= '0' && t[e] <= '9') || t[e] == '.' || t[e] == ',')) e++;
                if (e == 0 || e == t.Length || !TimeUnits.TryFactor(t.Substring(e), out unit)) return false;
                if (!double.TryParse(t.Substring(0, e), NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out v)) return false;
                hadExplicitUnit = true;
            }
            v *= unit;
            return !double.IsNaN(v) && !double.IsInfinity(v);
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
                if (dot > 0 && _c.IdNames.TryGetValue(JsonDocument.NormalizeName(key.Substring(dot + 1)), out id) && id == rule && !Text.IsNullLike(_json.Fields[k].Value)) return _json.Fields[k].Value;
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
