// 分析エンジンの本体。CSV の読み込み・検索・分析と、表のデータの作成を行う。画面と System.Drawing には依存しない。
// 処理のまとまりごとに #region で区切り、名前順に並べている。Windows PowerShell 5.1 でコンパイルするため、C# 5 の構文だけを使う。
using System;
using System.Collections;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace Cwl
{
    #region AggregateTable

    // Logs Insights の集計結果 CSV。1 行は「集計済みの 1 区間」であり、ログ 1 件として数えない。

    /// <summary>集計列ごとのまとめ。再集計しても意味が保たれる値だけを算出する。</summary>
    public sealed class AggregateColumn
    {
        public string Name = "";
        public string Kind = "";
        public string KindLabel = "";
        public int Column;
        public int Numeric;
        public int Missing;
        public double? Total;
        public double? Max;
        public double? Min;
        public string TotalLabel = "";
        public string Note = "";
    }

    public sealed class AggregateTable
    {
        public ColumnInfo[] Columns;
        public readonly List<string[]> Rows = new List<string[]>();
        public readonly List<long> Ticks = new List<long>();
        public int TimeColumn = -1;
        /// <summary>集計区間の長さ。不明なら 0。</summary>
        public long BinTicks;
        public string BinBasis = "";
        public readonly List<AggregateColumn> Summary = new List<AggregateColumn>();

        public static bool TryNumber(string s, out double v)
        {
            v = 0;
            return !Text.IsNullLike(s) && double.TryParse(s.Trim(), NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out v) && !double.IsNaN(v) && !double.IsInfinity(v);
        }

        public static string LabelOf(string kind)
        {
            switch (kind)
            {
                case "timebin": return "集計区間 (時刻)";
                case "key": return "グループ化キー";
                case "count": return "件数";
                case "sum": return "合計";
                case "distinct": return "重複を除いた件数";
                case "avg": return "平均";
                case "min": return "最小値";
                case "max": return "最大値";
                case "pct": return "パーセンタイル";
                case "stddev": return "標準偏差";
                case "ratio": return "比率";
                default: return "数値 (意味は不明)";
            }
        }

        /// <summary>推移グラフの対象。日時不明の行を除き、同じ時刻では元の行順を保つ。</summary>
        public int[] TimeOrder()
        {
            List<int> order = new List<int>(Ticks.Count);
            for (int i = 0; i < Ticks.Count; i++) if (Ticks[i] != TimestampParser.Unknown) order.Add(i);
            order.Sort(delegate(int x, int y)
            {
                int result = Ticks[x].CompareTo(Ticks[y]);
                return result == 0 ? x.CompareTo(y) : result;
            });
            return order.ToArray();
        }

        // 数値に変換する前に機密列を伏せ、明細・再集計・グラフに同じ値を使う。
        public AggregateTable ForOutput(Masker masker, ProgressState progress)
        {
            if (masker == null) return this;
            AggregateTable output = null;
            for (int i = 0; i < Rows.Count; i++)
            {
                if ((i & 1023) == 0 && progress != null) progress.ThrowIfCancelled();
                string[] row = Rows[i];
                for (int c = 0; c < Columns.Length; c++)
                {
                    string value = masker.MaskField(Columns[c].Name, row[c]);
                    if (value == row[c]) continue;

                    // 再出力のために元の表を保ち、変更が必要な行だけを複製する。
                    if (output == null)
                    {
                        output = new AggregateTable();
                        output.Columns = Columns;
                        output.Rows.AddRange(Rows);
                        output.Ticks.AddRange(Ticks);
                    }
                    if (output.Rows[i] == row) output.Rows[i] = (string[])row.Clone();
                    output.Rows[i][c] = value;
                    if (c == TimeColumn) output.Ticks[i] = TimestampParser.Unknown;
                }
            }
            if (output == null) return this;
            output.Finish();
            return output;
        }

        public void Finish()
        {
            for (int c = 0; c < Columns.Length; c++)
            {
                if (Columns[c].AggKind == "timebin" && TimeColumn < 0) TimeColumn = c;
            }
            if (TimeColumn >= 0)
            {
                Match m = Regex.Match(Columns[TimeColumn].Name, @"\(\s*(?:@?\w+\s*,\s*)?(\d+)\s*(ms|s|m|h|d|w)\w*\s*\)", RegexOptions.IgnoreCase);
                long n;
                BinTicks = 0;
                if (m.Success && long.TryParse(m.Groups[1].Value, NumberStyles.None, CultureInfo.InvariantCulture, out n) && n > 0)
                {
                    long unit;
                    switch (m.Groups[2].Value.ToLowerInvariant())
                    {
                        case "ms": unit = TimeSpan.TicksPerMillisecond; break;
                        case "s": unit = TimeSpan.TicksPerSecond; break;
                        case "m": unit = TimeSpan.TicksPerMinute; break;
                        case "h": unit = TimeSpan.TicksPerHour; break;
                        case "d": unit = TimeSpan.TicksPerDay; break;
                        default: unit = 7 * TimeSpan.TicksPerDay; break;
                    }
                    if (n <= long.MaxValue / unit) BinTicks = n * unit;
                }
                if (BinTicks > 0) BinBasis = "列名の指定";
                else
                {
                    List<long> t = new List<long>();
                    foreach (long x in Ticks) if (x != TimestampParser.Unknown) t.Add(x);
                    t.Sort();
                    long best = 0;
                    for (int i = 1; i < t.Count; i++) { long d = t[i] - t[i - 1]; if (d > 0 && (best == 0 || d < best)) best = d; }
                    BinTicks = best;
                    BinBasis = best > 0 ? "行間隔からの推定" : "";
                }
            }
            for (int c = 0; c < Columns.Length; c++)
            {
                string kind = Columns[c].AggKind;
                if (kind == "timebin" || kind == "key") continue;
                AggregateColumn a = new AggregateColumn();
                a.Name = Columns[c].Name;
                a.Kind = kind;
                a.KindLabel = LabelOf(kind);
                a.Column = c;
                double sum = 0, max = double.MinValue, min = double.MaxValue;
                foreach (string[] r in Rows)
                {
                    double v;
                    if (c >= r.Length || !TryNumber(r[c], out v)) { a.Missing++; continue; }
                    a.Numeric++;
                    sum += v;
                    if (v > max) max = v;
                    if (v < min) min = v;
                }
                if (a.Numeric > 0) { a.Max = max; a.Min = min; }
                switch (kind)
                {
                    case "count":
                    case "sum":
                        if (a.Numeric > 0) a.Total = sum;
                        a.TotalLabel = "全区間の合計";
                        a.Note = "集計区間が重ならない前提で合計した値";
                        break;
                    case "max":
                        a.Total = a.Max;
                        a.TotalLabel = "全区間の最大値";
                        a.Note = "各区間の最大値のうち最大のもの";
                        break;
                    case "min":
                        a.Total = a.Min;
                        a.TotalLabel = "全区間の最小値";
                        a.Note = "各区間の最小値のうち最小のもの";
                        break;
                    case "avg":
                        a.TotalLabel = "算出不可";
                        a.Note = "全体の平均を求めるには、各区間の平均値に加えて測定件数が必要です。";
                        break;
                    case "pct":
                        a.TotalLabel = "算出不可";
                        a.Note = "パーセンタイルは区間ごとの値から全体の値を復元できない";
                        break;
                    case "stddev":
                        a.TotalLabel = "算出不可";
                        a.Note = "標準偏差は区間ごとの値だけから全体の値を復元できない";
                        break;
                    case "distinct":
                        a.TotalLabel = "算出不可";
                        a.Note = "同じ値が複数の区間に現れる可能性があり、合計すると過大になる";
                        break;
                    case "ratio":
                        a.TotalLabel = "算出不可";
                        a.Note = "全体の比率を求めるには、各区間の分子と分母が必要です。";
                        break;
                    default:
                        a.TotalLabel = "算出不可";
                        a.Note = "列の意味を特定できないため、合計・平均は算出しない";
                        break;
                }
                if (a.Missing > 0 && (kind == "count" || kind == "sum" || kind == "max" || kind == "min"))
                {
                    a.Total = null;
                    a.TotalLabel = "算出不可";
                    a.Note = "数値を確認できない行が " + Text.N0(a.Missing) + " 行あります。区間の最小・最大には、数値を確認できた行だけを使いました。";
                }
                Summary.Add(a);
            }
        }
    }

    #endregion

    #region AnalysisEngine

    // 分析全体の流れ。索引だけで済む集計を先に行い、本文が必要な処理 (エラー分類・識別子) は対象を絞って並列に読む。

    public static class AnalysisEngine
    {
        private const int Batch = 512;

        public static AnalysisResult Run(LoadResult load, FilterResult filter, AnalysisOptions o, ProgressState progress)
        {
            if (progress == null) progress = new ProgressState();
            Stopwatch sw = Stopwatch.StartNew();
            o.Normalization.Validate();
            AnalysisResult r = new AnalysisResult();
            r.Options = o;
            r.Load = load;
            r.Filter = filter;
            r.Displayed = filter.Displayed;
            LogStore store = load.Store;
            DisplayClock clock = new DisplayClock(o.DisplayZone);
            bool displayedOnly = o.Target == "displayed";
            if (!displayedOnly && o.Target != "population") throw new CwlException("CONFIG", "集計対象「" + o.Target + "」は指定できません (population / displayed)。");
            long count = displayedOnly ? filter.Displayed : filter.Population;
            r.Target = count == load.Order.Length ? (int[])load.Order.Clone() :
                FilterEngine.View(load, displayedOnly ? "displayed" : "population");

            progress.Begin("集計 (件数・時系列・出所)", r.Target.Length);
            SourceState[] sources = BasicPass(r, store, progress);
            BuildSeries(r, store, filter.Spec, clock, progress);
            BuildEntities(r, store, sources);
            progress.ThrowIfCancelled();
            Errors(r, store, progress);
            PerformanceAnalyzer.Run(r, store, progress);
            CorrelationAnalyzer.Run(r, store, progress);
            Gaps(r, store, progress);
            AnomalyDetector.Run(r);
            r.Seconds = sw.Elapsed.TotalSeconds;
            progress.SampleMemory();
            return r;
        }

        /// <summary>出所ごとの途中経過。</summary>
        private sealed class SourceState
        {
            public long Total, Matched, Error, Warn, Starts, Stops, PrevTicks = long.MinValue, MaxGap, MaxGapStart, First = long.MaxValue, Last = long.MinValue;
            public int ErrorRun;
            public long RunFrom;
            public int LastHead = -1, LastErrorHead = -1, LastSeq = -1;
            public long LastHeadTicks, LastErrorHeadTicks;
        }

        private static SourceState[] BasicPass(AnalysisResult r, LogStore store, ProgressState progress)
        {
            AnalysisOptions o = r.Options;
            SourceState[] src = new SourceState[store.Sources.Count];
            for (int i = 0; i < src.Length; i++) src[i] = new SourceState();
            r.BasisCounts = new long[store.LevelBasis.Count];
            for (int i = 0; i < Levels.Count; i++) { r.LevelFirst[i] = long.MaxValue; r.LevelLast[i] = long.MinValue; }
            List<PresetRule> presets = store.Rules.Presets;
            PresetStat[] ps = new PresetStat[presets.Count];
            ulong startMask = 0, stopMask = 0;
            for (int i = 0; i < ps.Length; i++)
            {
                ps[i] = new PresetStat();
                ps[i].Rule = presets[i];
                if (presets[i].Kind == "start") startMask |= 1UL << i;
                if (presets[i].Kind == "stop") stopMask |= 1UL << i;
            }
            Dictionary<string, PeriodStat> labels = new Dictionary<string, PeriodStat>(StringComparer.Ordinal);
            PeriodStat[] byFile = new PeriodStat[store.Files.Count];
            foreach (InputFile f in store.Files)
            {
                if (f.IsAggregated) continue;
                PeriodStat p;
                if (!labels.TryGetValue(f.Label, out p)) { p = new PeriodStat(); p.Name = f.Label; labels[f.Label] = p; r.Labels.Add(p); }
                p.Files++;
                byFile[f.Id] = p;
            }
            long gap = (long)(o.ContinuationGapSeconds * TimeSpan.TicksPerSecond);

            for (int k = 0; k < r.Target.Length; k++)
            {
                if ((k & 8191) == 0) { progress.ThrowIfCancelled(); progress.Report(k); }
                int seq = r.Target[k];
                RecIndex ix = store.Index[seq];
                LogLevel lv = (LogLevel)ix.Level;
                bool err = Levels.IsError(lv), warn = Levels.IsWarn(lv), matched = (ix.Flags & RecFlags.Matched) != 0, timed = ix.UtcTicks != TimestampParser.Unknown;
                long t = ix.UtcTicks;
                r.Total++;
                r.LevelCounts[ix.Level]++;
                r.BasisCounts[ix.LevelBasis]++;
                if (matched) { r.Matched++; r.LevelMatched[ix.Level]++; }
                if (err) r.Error++;
                if (warn) r.Warn++;
                if (timed)
                {
                    if (t < r.MinTicks) r.MinTicks = t;
                    if (t > r.MaxTicks) r.MaxTicks = t;
                    if (t < r.LevelFirst[ix.Level]) r.LevelFirst[ix.Level] = t;
                    if (t > r.LevelLast[ix.Level]) r.LevelLast[ix.Level] = t;
                    if (err) { if (t < r.FirstError) r.FirstError = t; if (t > r.LastError) r.LastError = t; }
                }
                else r.NoTime++;
                if (ix.HttpStatus > 0)
                {
                    long c;
                    r.HttpStatus.TryGetValue(ix.HttpStatus, out c);
                    r.HttpStatus[ix.HttpStatus] = c + 1;
                    r.HttpRecords++;
                }
                if ((ix.Flags & RecFlags.AccessLog) != 0) r.AccessLogRecords++;

                PeriodStat lab = byFile[ix.FileId];
                if (lab != null)
                {
                    lab.Total++;
                    if (matched) lab.Matched++;
                    if (err) lab.Error++;
                    if (warn) lab.Warn++;
                    if (timed) { if (t < lab.From) lab.From = t; if (t > lab.To) lab.To = t; }
                }

                SourceState s = src[ix.SourceId];
                s.Total++;
                if (matched) s.Matched++;
                if (err) s.Error++;
                if (warn) s.Warn++;
                if (timed)
                {
                    if (t < s.First) s.First = t;
                    if (t > s.Last) s.Last = t;
                    if (s.PrevTicks != long.MinValue && t - s.PrevTicks > s.MaxGap) { s.MaxGap = t - s.PrevTicks; s.MaxGapStart = s.PrevTicks; }
                    s.PrevTicks = t;
                }
                if ((ix.PresetMask & startMask) != 0) s.Starts++;
                if ((ix.PresetMask & stopMask) != 0) s.Stops++;

                // --- 分割されたスタックトレースの関連付け
                bool cont = (ix.Flags & RecFlags.Continuation) != 0;
                if (cont) Attach(r, store, s, ix.SourceId, seq, t, timed, gap);
                else
                {
                    s.LastHead = seq;
                    s.LastHeadTicks = t;
                    if (err || (ix.Flags & RecFlags.HasException) != 0) { s.LastErrorHead = seq; s.LastErrorHeadTicks = t; }
                    // --- ERROR 系の連続発生 (同一ストリーム内)。続きの行は数えず、途切れたともみなさない。
                    if (err && timed)
                    {
                        if (s.ErrorRun == 0) s.RunFrom = t;
                        s.ErrorRun++;
                        if (s.ErrorRun > r.MaxErrorRun) { r.MaxErrorRun = s.ErrorRun; r.MaxErrorRunFrom = s.RunFrom; r.MaxErrorRunTo = t; r.MaxErrorRunSource = ix.SourceId; }
                    }
                    else if (!err) s.ErrorRun = 0;
                }
                s.LastSeq = seq;

                ulong m = ix.PresetMask;
                for (int i = 0; m != 0; i++, m >>= 1)
                {
                    if ((m & 1) == 0) continue;
                    PresetStat p = ps[i];
                    p.Count++;
                    if (matched) p.Matched++;
                    if (err) p.ErrorLevel++;
                    if (timed) { if (t < p.First) p.First = t; if (t > p.Last) p.Last = t; }
                    if (p.Sources.Count < 10000) p.Sources.Add(ix.SourceId);
                    if (p.SampleSeq < 0) p.SampleSeq = seq;
                }
            }
            foreach (PresetStat p in ps) if (p.Count > 0) r.Presets.Add(p);
            return src;
        }

        private static void Attach(AnalysisResult r, LogStore store, SourceState s, int sourceId, int seq, long t, bool timed, long gap)
        {
            int head = -1;
            string confidence = "低";
            bool hasStream = store.Sources[sourceId].Stream.Length > 0;
            bool nearHead = s.LastHead >= 0 && timed && s.LastHeadTicks != TimestampParser.Unknown && t - s.LastHeadTicks <= gap;
            bool nearError = s.LastErrorHead >= 0 && timed && s.LastErrorHeadTicks != TimestampParser.Unknown && t - s.LastErrorHeadTicks <= gap;
            if (nearError && s.LastErrorHead == s.LastHead)
            {
                head = s.LastErrorHead;
                confidence = hasStream ? "高" : "中";
            }
            else if (nearError)
            {
                // 別スレッドのログが割り込んでいる。例外を含む直近のレコードの続きとみなすが、確度は下げる。
                head = s.LastErrorHead;
                confidence = hasStream ? "中" : "低";
            }
            else if (nearHead) head = s.LastHead;
            if (head < 0) { r.OrphanContinuations++; return; }
            List<int> list;
            if (!r.SplitTraces.TryGetValue(head, out list)) { list = new List<int>(); r.SplitTraces[head] = list; r.SplitHeads++; r.SplitConfidence[head] = confidence; }
            else if (Weaker(confidence, r.SplitConfidence[head])) r.SplitConfidence[head] = confidence;
            list.Add(seq);
            r.SplitRecords++;
            if (confidence == "高") r.SplitHigh++; else if (confidence == "中") r.SplitMedium++; else r.SplitLow++;
            // 続きの行が並ぶ間は先頭との時間差で打ち切られないよう、基準時刻を進める。
            if (head == s.LastErrorHead) s.LastErrorHeadTicks = t;
            if (head == s.LastHead) s.LastHeadTicks = t;
        }

        private static bool Weaker(string a, string b) { return Rank(a) < Rank(b); }
        private static int Rank(string c) { return c == "高" ? 2 : (c == "中" ? 1 : 0); }

        private static void BuildSeries(AnalysisResult r, LogStore store, FilterSpec spec, DisplayClock clock, ProgressState progress)
        {
            if (!r.HasTime) return;
            // 日時条件が指定されていれば、その範囲全体を対象にする (範囲内にログがない時間帯も 0 件として表す)。
            r.RangeStart = spec.StartUtc.HasValue ? Math.Min(spec.StartUtc.Value, r.MinTicks) : r.MinTicks;
            r.RangeEnd = spec.EndUtc.HasValue ? Math.Max(spec.EndInclusive ? spec.EndUtc.Value : spec.EndUtc.Value - 1, r.MaxTicks) : r.MaxTicks;
            AnalysisOptions o = r.Options;
            TimeSeries s = TimeSeriesAnalyzer.Create(r.RangeStart, r.RangeEnd, o.IntervalTicks, o.ChartPoints, o.MaxBuckets, clock);
            r.Series = s;
            long mid = r.RangeStart + (r.RangeEnd - r.RangeStart) / 2;
            r.FirstHalf = new PeriodStat(); r.FirstHalf.Name = "前半"; r.FirstHalf.From = r.RangeStart; r.FirstHalf.To = mid;
            r.SecondHalf = new PeriodStat(); r.SecondHalf.Name = "後半"; r.SecondHalf.From = mid; r.SecondHalf.To = r.RangeEnd;
            int b = 0;
            for (int k = 0; k < r.Target.Length; k++)
            {
                if ((k & 65535) == 0) progress.ThrowIfCancelled();
                RecIndex ix = store.Index[r.Target[k]];
                if (ix.UtcTicks == TimestampParser.Unknown) break; // 日時不明は末尾に並んでいる
                while (b + 1 < s.Buckets.Count && s.Buckets[b + 1].Start <= ix.UtcTicks) b++;
                Bucket q = s.Buckets[b];
                bool err = Levels.IsError((LogLevel)ix.Level), warn = Levels.IsWarn((LogLevel)ix.Level), matched = (ix.Flags & RecFlags.Matched) != 0;
                q.Total++;
                q.Levels[ix.Level]++;
                if (matched) q.Matched++;
                if (err) q.Error++;
                if (warn) q.Warn++;
                PeriodStat h = ix.UtcTicks < mid ? r.FirstHalf : r.SecondHalf;
                h.Total++;
                if (matched) h.Matched++;
                if (err) h.Error++;
                if (warn) h.Warn++;
            }
            TimeSeriesAnalyzer.Finish(s);
            r.ChartSeries = TimeSeriesAnalyzer.ForChart(s, r.RangeStart, r.RangeEnd, o.ChartPoints, clock);
        }

        private static void BuildEntities(AnalysisResult r, LogStore store, SourceState[] src)
        {
            List<Regex> roles = new List<Regex>();
            foreach (ContainerRole c in r.Options.ContainerRoles)
            {
                try { roles.Add(new Regex(c.Pattern, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1))); }
                catch (ArgumentException ex) { throw new CwlException("CONFIG", "コンテナの役割「" + c.Role + "」の正規表現が不正です: " + ex.Message, ex); }
            }
            Collect(r, store, src, r.Streams, delegate(SourceInfo s) { return s.Group + "\u0001" + s.Stream; }, delegate(SourceInfo s) { return s.Stream; }, true);
            Collect(r, store, src, r.Tasks, delegate(SourceInfo s) { return s.Task.Length == 0 ? null : s.Task; }, delegate(SourceInfo s) { return s.Task; }, false);
            Collect(r, store, src, r.Containers, delegate(SourceInfo s) { return s.Container.Length == 0 ? null : s.Container; }, delegate(SourceInfo s) { return s.Container; }, false);
            foreach (List<EntityStat> list in new[] { r.Streams, r.Tasks, r.Containers })
            {
                foreach (EntityStat e in list)
                {
                    for (int i = 0; i < roles.Count && e.Role.Length == 0; i++) if (e.Container.Length > 0 && roles[i].IsMatch(e.Container)) e.Role = r.Options.ContainerRoles[i].Role;
                }
            }
        }

        private static void Collect(AnalysisResult r, LogStore store, SourceState[] src, List<EntityStat> into, Func<SourceInfo, string> key, Func<SourceInfo, string> name, bool stream)
        {
            Dictionary<string, EntityStat> map = new Dictionary<string, EntityStat>(StringComparer.Ordinal);
            Dictionary<EntityStat, HashSet<string>> containers = new Dictionary<EntityStat, HashSet<string>>(), tasks = new Dictionary<EntityStat, HashSet<string>>(), streams = new Dictionary<EntityStat, HashSet<string>>();
            for (int i = 0; i < src.Length; i++)
            {
                SourceState s = src[i];
                if (s.Total == 0) continue;
                SourceInfo info = store.Sources[i];
                string k = key(info);
                if (k == null) continue;
                EntityStat e;
                if (!map.TryGetValue(k, out e))
                {
                    e = new EntityStat();
                    e.Name = name(info);
                    e.Basis = info.Basis;
                    map[k] = e;
                    into.Add(e);
                    containers[e] = new HashSet<string>(StringComparer.Ordinal);
                    tasks[e] = new HashSet<string>(StringComparer.Ordinal);
                    streams[e] = new HashSet<string>(StringComparer.Ordinal);
                }
                if (e.Group.Length == 0) e.Group = info.Group;
                if (info.Container.Length > 0) containers[e].Add(info.Container);
                if (info.Task.Length > 0) tasks[e].Add(info.Task);
                if (info.Stream.Length > 0) streams[e].Add(info.Group + "\u0001" + info.Stream);
                e.Total += s.Total; e.Matched += s.Matched; e.Error += s.Error; e.Warn += s.Warn; e.Starts += s.Starts; e.Stops += s.Stops;
                if (s.First < e.First) e.First = s.First;
                if (s.Last > e.Last) e.Last = s.Last;
                if (s.MaxGap > e.MaxGapTicks) { e.MaxGapTicks = s.MaxGap; e.MaxGapStart = s.MaxGapStart; }
            }
            foreach (EntityStat e in into)
            {
                e.Container = Join(containers[e]);
                e.Task = Join(tasks[e]);
                e.Streams = streams[e].Count;
                e.LogShare = r.Total == 0 ? 0 : (double)e.Total / r.Total;
                e.ErrorShare = r.Error == 0 ? (double?)null : (double)e.Error / r.Error;
            }
            into.Sort(delegate(EntityStat a, EntityStat b)
            {
                int c = b.Error.CompareTo(a.Error);
                if (c != 0) return c;
                c = b.Total.CompareTo(a.Total);
                return c != 0 ? c : string.CompareOrdinal(a.Name, b.Name);
            });
        }

        private static string Join(HashSet<string> set)
        {
            List<string> l = new List<string>(set);
            l.Sort(StringComparer.Ordinal);
            if (l.Count <= 5) return string.Join(", ", l.ToArray());
            return string.Join(", ", l.GetRange(0, 5).ToArray()) + " ほか " + (l.Count - 5) + " 件";
        }

        // ------------------------------------------------------------------ エラーと例外

        private sealed class ErrorItem
        {
            public int Seq;
            public bool Grouped;
            public string Head, Normalized, Exception, Deepest, Code, Logger;
            public List<KeyValuePair<string, string>> Classes; // クラス名 → 種別
            public List<string> Messages; // Classes と同じ並びの例外メッセージ
            public string[] Ids;
            public int Timeouts;
        }

        private sealed class ErrorLocal : IDisposable
        {
            public LogStore.Reader Reader;
            public MessageBody Body;
            public LogNormalizer Normalizer;
            public void Dispose() { Reader.Dispose(); }
        }

        /// <summary>種類別ランキングの対象か: ERROR 系レベル、スタックトレースを持つもの、レベル不明・WARN で例外クラス名を含むもの。</summary>
        private static bool IsErrorEvent(ref RecIndex ix, bool hasSplit)
        {
            LogLevel lv = (LogLevel)ix.Level;
            if (Levels.IsError(lv)) return true;
            if ((ix.Flags & RecFlags.Continuation) != 0) return false;
            if ((ix.Flags & RecFlags.HasStack) != 0 || hasSplit) return true;
            return (ix.Flags & RecFlags.HasException) != 0 && (lv == LogLevel.UNKNOWN || Levels.IsWarn(lv));
        }

        private static void Errors(AnalysisResult r, LogStore store, ProgressState progress)
        {
            AnalysisOptions o = r.Options;
            List<int> targets = new List<int>();
            for (int k = 0; k < r.Target.Length; k++)
            {
                RecIndex ix = store.Index[r.Target[k]];
                if ((ix.Flags & RecFlags.Continuation) != 0 && !Levels.IsError((LogLevel)ix.Level)) continue;
                bool split = r.SplitTraces.ContainsKey(r.Target[k]);
                if (IsErrorEvent(ref ix, split) || (ix.Flags & RecFlags.HasException) != 0) targets.Add(r.Target[k]);
            }
            progress.Begin("エラー・例外の分類", targets.Count);
            Dictionary<string, ErrorGroup> groups = new Dictionary<string, ErrorGroup>(StringComparer.Ordinal);
            Dictionary<string, ExceptionStat> classes = new Dictionary<string, ExceptionStat>(StringComparer.Ordinal);
            Dictionary<int, KeyValuePair<ErrorGroup, int>> runs = new Dictionary<int, KeyValuePair<ErrorGroup, int>>();
            CorrelationAnalyzer.Seeds seeds = new CorrelationAnalyzer.Seeds();
            CompiledLevelDetector compiledLevels = targets.Count > 0 ? new CompiledLevelDetector(store.Rules) : null;
            CompiledNormalizationRules compiledNorm = targets.Count > 0 ? new CompiledNormalizationRules(o.Normalization, o.RegexTimeoutMs) : null;
            List<ErrorLocal> locals = new List<ErrorLocal>();
            try
            {
                OrderedParallel.Run<int[], ErrorLocal, ErrorItem[]>(OrderedParallel.Chunks(targets, Batch, progress), o.Degree,
                    delegate
                    {
                        ErrorLocal l = new ErrorLocal();
                        l.Reader = store.OpenReader();
                        l.Body = new MessageBody(compiledLevels);
                        l.Normalizer = new LogNormalizer(compiledNorm);
                        lock (locals) locals.Add(l);
                        return l;
                    },
                    delegate(ErrorLocal l, int[] seqs)
                    {
                        ErrorItem[] items = new ErrorItem[seqs.Length];
                        for (int i = 0; i < seqs.Length; i++) items[i] = Analyze(r, l, seqs[i]);
                        return items;
                    },
                    delegate(ErrorItem[] items)
                    {
                        foreach (ErrorItem it in items) Merge(r, store, it, groups, classes, runs, seeds);
                        progress.Add(items.Length);
                    });
            }
            finally { foreach (ErrorLocal l in locals) l.Dispose(); }

            r.ErrorKinds = groups.Count - (r.UnclassifiedErrors > 0 ? 1 : 0);
            List<ErrorGroup> all = new List<ErrorGroup>(groups.Values);
            all.Sort(delegate(ErrorGroup a, ErrorGroup b)
            {
                int c = b.Count.CompareTo(a.Count);
                if (c != 0) return c;
                c = a.First.CompareTo(b.First);
                return c != 0 ? c : a.FirstSeq.CompareTo(b.FirstSeq);
            });
            for (int i = 0; i < all.Count; i++)
            {
                all[i].Rank = i + 1;
                if (i < o.TopErrors) r.Errors.Add(all[i]); else r.OtherErrorEvents += all[i].Count;
            }
            List<ExceptionStat> ex = new List<ExceptionStat>(classes.Values);
            ex.Sort(delegate(ExceptionStat a, ExceptionStat b) { int c = b.Records.CompareTo(a.Records); return c != 0 ? c : string.CompareOrdinal(a.ClassName, b.ClassName); });
            for (int i = 0; i < ex.Count && i < o.TopExceptions; i++) r.Exceptions.Add(ex[i]);
            r.CorrelationSeeds = seeds;
        }

        private static ErrorItem Analyze(AnalysisResult r, ErrorLocal l, int seq)
        {
            LogRecord rec = l.Reader.Read(seq);
            ErrorItem it = new ErrorItem();
            it.Seq = seq;
            it.Ids = rec.Ids;
            List<int> rest;
            bool split = r.SplitTraces.TryGetValue(seq, out rest);
            RecIndex ix = rec.Index;
            it.Grouped = IsErrorEvent(ref ix, split);
            l.Body.Extract(rec);
            string trace = l.Body.TraceText;
            if (split)
            {
                StringBuilder sb = new StringBuilder(trace.TrimEnd('\r', '\n'));
                foreach (int s in rest) sb.Append('\n').Append(l.Reader.Read(s).Message.TrimEnd('\r', '\n'));
                trace = sb.ToString();
            }
            StackTrace st = StackTrace.Parse(trace);
            it.Exception = "";
            it.Deepest = "";
            it.Classes = new List<KeyValuePair<string, string>>();
            it.Messages = new List<string>();
            bool structured = st.HasFrames || st.Nodes.Count > 1;
            foreach (ExceptionNode n in st.Nodes)
            {
                // スタックトレースを伴わず、ERROR 系でもない場合は「名前が書かれているだけ」とみなす。
                string kind = !structured && !Levels.IsError(rec.Level) && rec.Level != LogLevel.UNKNOWN ? "言及" : n.Kind;
                it.Classes.Add(new KeyValuePair<string, string>(n.ClassName, kind));
                it.Messages.Add(Text.Left(n.Message, 300));
            }
            if (st.First != null)
            {
                it.Exception = st.First.ClassName;
                ExceptionNode d = st.Deepest;
                if (d != null && d.Kind == StackTrace.CausedBy) it.Deepest = d.ClassName;
            }
            if (!it.Grouped) return it;
            string head = Text.FirstLine(l.Body.Body);
            if (head.Length == 0 && st.First != null) head = st.First.ClassName + (st.First.Message.Length > 0 ? ": " + st.First.Message : "");
            it.Head = Text.Left(head, 2000);
            l.Normalizer.Timeouts = 0;
            it.Normalized = l.Normalizer.Normalize(it.Head);
            it.Timeouts = l.Normalizer.Timeouts;
            it.Code = l.Body.MessageCode;
            it.Logger = l.Body.Logger;
            return it;
        }

        private static void Merge(AnalysisResult r, LogStore store, ErrorItem it, Dictionary<string, ErrorGroup> groups, Dictionary<string, ExceptionStat> classes,
            Dictionary<int, KeyValuePair<ErrorGroup, int>> runs, CorrelationAnalyzer.Seeds seeds)
        {
            RecIndex ix = store.Index[it.Seq];
            bool timed = ix.UtcTicks != TimestampParser.Unknown;
            long t = ix.UtcTicks;
            r.RegexTimeouts += it.Timeouts;
            HashSet<string> seen = null;
            string deepest = it.Deepest.Length > 0 ? it.Deepest : it.Exception;
            for (int q = 0; q < it.Classes.Count; q++)
            {
                KeyValuePair<string, string> c = it.Classes[q];
                ExceptionStat e;
                if (!classes.TryGetValue(c.Key, out e))
                {
                    if (classes.Count >= 5000) continue; // 誤検出で種類が際限なく増えることを防ぐ
                    e = new ExceptionStat();
                    e.ClassName = c.Key;
                    e.SampleSeq = it.Seq;
                    classes[c.Key] = e;
                }
                if (e.SampleMessage.Length == 0 && it.Messages[q].Length > 0) { e.SampleMessage = it.Messages[q]; e.SampleSeq = it.Seq; }
                if (seen == null) seen = new HashSet<string>(StringComparer.Ordinal);
                bool firstInRecord = seen.Add(c.Key);
                if (firstInRecord)
                {
                    e.Records++;
                    if (timed) { if (t < e.First) e.First = t; if (t > e.Last) e.Last = t; }
                    e.Sources.Add(ix.SourceId);
                    if (c.Value != "言及" && c.Key == deepest) e.Deepest++;
                }
                if (c.Value == "言及") e.Mention++;
                else if (c.Value == StackTrace.CausedBy) e.CausedBy++;
                else if (c.Value == StackTrace.Suppressed) e.Suppressed++;
                else e.Head++;
            }
            if (!it.Grouped) return;
            r.ErrorEvents++;
            string key = it.Normalized + "\u0001" + it.Exception + "\u0001" + it.Deepest;
            ErrorGroup g;
            if (!groups.TryGetValue(key, out g) && groups.Count >= r.Options.MaxErrorKinds)
            {
                r.UnclassifiedErrors++;
                key = "\u0001";
                groups.TryGetValue(key, out g);
                it.Normalized = "(種類が多いため、個別に分類していないエラー)";
                it.Exception = it.Deepest = it.Code = it.Logger = "";
            }
            if (g == null)
            {
                g = new ErrorGroup();
                g.Normalized = it.Normalized;
                g.Representative = it.Head;
                g.ExceptionClass = it.Exception;
                g.DeepestCause = it.Deepest;
                g.Code = it.Code;
                g.Logger = it.Logger;
                g.FirstSeq = it.Seq;
                groups[key] = g;
            }
            g.Count++;
            g.LastSeq = it.Seq;
            g.LevelCounts[ix.Level]++;
            if ((ix.Flags & RecFlags.Matched) != 0) g.Matched++;
            if (r.SplitTraces.ContainsKey(it.Seq)) g.SplitTraces++;
            long n;
            g.Sources.TryGetValue(ix.SourceId, out n);
            g.Sources[ix.SourceId] = n + 1;
            if (timed)
            {
                if (g.PrevTicks != long.MinValue)
                {
                    long d = t - g.PrevTicks;
                    if (d < g.MinInterval) g.MinInterval = d;
                    if (d > g.MaxInterval) g.MaxInterval = d;
                }
                g.PrevTicks = t;
                if (t < g.First) g.First = t;
                if (t > g.Last) g.Last = t;
            }
            else g.NoTime++;
            KeyValuePair<ErrorGroup, int> run;
            int len = runs.TryGetValue(ix.SourceId, out run) && ReferenceEquals(run.Key, g) ? run.Value + 1 : 1;
            runs[ix.SourceId] = new KeyValuePair<ErrorGroup, int>(g, len);
            if (len > g.MaxRun) g.MaxRun = len;
            if (Levels.IsError((LogLevel)ix.Level)) seeds.Add(it.Ids, it.Seq);
        }

        // ------------------------------------------------------------------ ログの間隔

        private static void AddGapIfLong(AnalysisResult r, SortedSet<Gap> top, long from, long to, string edge)
        {
            if (to <= from || (to - from) / (double)TimeSpan.TicksPerSecond < r.GapThresholdSeconds) return;
            r.GapCount++;
            if (top.Count == r.Options.MaxGaps)
            {
                // 長さが同じなら先に発生した区間を残す。掲載しない候補は保持しない。
                Gap last = top.Max;
                long difference = (to - from) - (last.To - last.From);
                if (difference < 0 || (difference == 0 && from >= last.From)) return;
                top.Remove(last);
            }
            top.Add(new Gap { From = from, To = to, Edge = edge });
        }

        private static void Gaps(AnalysisResult r, LogStore store, ProgressState progress)
        {
            int n = (int)(r.Total - r.NoTime);
            r.GapThresholdSeconds = r.Options.GapMinSeconds;
            if (n == 0) return;
            double limit = r.Options.GapMinSeconds;
            if (n >= 2)
            {
                double[] sorted = new double[n - 1];
                long prev = r.MinTicks;
                for (int k = 1; k < n; k++)
                {
                    if ((k & 8191) == 0) progress.ThrowIfCancelled();
                    long next = store.Index[r.Target[k]].UtcTicks;
                    sorted[k - 1] = (next - prev) / (double)TimeSpan.TicksPerSecond;
                    prev = next;
                }
                Array.Sort(sorted);
                r.IntervalMeanSeconds = Stats.Mean(sorted);
                r.IntervalMedianSeconds = Stats.Percentile(sorted, 0.5, PercentileMethod.Inclusive);
                r.IntervalP95Seconds = Stats.Percentile(sorted, 0.95, PercentileMethod.Inclusive);
                r.IntervalMaxSeconds = sorted[sorted.Length - 1];
                limit = Math.Max(limit, r.IntervalP95Seconds.Value * r.Options.GapFactor);
            }
            r.GapThresholdSeconds = limit;
            SortedSet<Gap> top = new SortedSet<Gap>(Comparer<Gap>.Create(delegate(Gap a, Gap b)
            {
                int c = (b.To - b.From).CompareTo(a.To - a.From);
                return c != 0 ? c : a.From.CompareTo(b.From);
            }));
            // 最長の間隔も閾値に達しない場合は、元の並びを再走査する必要がない。
            if (r.IntervalMaxSeconds >= limit)
            {
                long from = r.MinTicks;
                for (int k = 1; k < n; k++)
                {
                    if ((k & 8191) == 0) progress.ThrowIfCancelled();
                    long to = store.Index[r.Target[k]].UtcTicks;
                    AddGapIfLong(r, top, from, to, "");
                    from = to;
                }
            }
            // 利用者が期間を指定した場合は、期間の開始から最初のログまでと、最後のログから期間の終了までも調べる。
            AddGapIfLong(r, top, r.RangeStart, r.MinTicks, "期間の開始から最初のログまで");
            AddGapIfLong(r, top, r.MaxTicks, r.RangeEnd, "最後のログから期間の終了まで");
            r.Gaps.AddRange(top);
            r.Gaps.Sort(delegate(Gap a, Gap b) { return a.From.CompareTo(b.From); });
        }
    }

    #endregion

    #region AnalysisModel

    // 分析の設定と結果。

    public sealed class ContainerRole
    {
        public string Role = "";
        public string Pattern = "";
    }

    public sealed class AnalysisOptions
    {
        /// <summary>population = 検索条件に関係なく日時範囲内の全ログ (除外分を除く) / displayed = 検索に一致したログだけ</summary>
        public string Target = "population";
        public TimeZoneInfo DisplayZone = TimeZoneInfo.Utc;
        /// <summary>集計間隔。0 なら期間の長さから自動で決める。</summary>
        public long IntervalTicks;
        public int MaxBuckets = 50000;
        public int ChartPoints = 200;
        public int TopErrors = 50;
        /// <summary>区別して数えるエラーの種類数の上限。超えた分は 1 つにまとめる (メモリの使用量を抑えるため)。</summary>
        public int MaxErrorKinds = 100000;
        public int TopExceptions = 100;
        public double ContinuationGapSeconds = 2;
        public PercentileMethod Percentile = PercentileMethod.Inclusive;
        public NormalizationRuleSet Normalization = new NormalizationRuleSet();
        public readonly List<ContainerRole> ContainerRoles = new List<ContainerRole>();
        public int SlowRecords = 20;

        // 途絶候補
        public double GapMinSeconds = 60;
        public double GapFactor = 5;
        public int MaxGaps = 100;

        // 異常候補
        public int MovingWindow = 5;
        public double MovingRatio = 3;
        public double ZScore = 3;
        public double IqrFactor = 1.5;
        public int MinCount = 10;
        public int MinBuckets = 10;
        public double ErrorCountThreshold;
        public double ErrorRateThreshold;
        public double ConcentrationShare = 0.5;
        public int MaxAnomaliesPerMethod = 30;

        // 相関
        public int CorrelationGroups = 10;
        public int CorrelationRecords = 200;
        public readonly List<string> FocusIds = new List<string>();
        public readonly List<long> FocusTimes = new List<long>();
        public double FocusWindowSeconds = 60;
        public int FocusRecords = 2000;

        public int RegexTimeoutMs = 1000;
        public int Degree = Math.Max(1, Math.Min(8, Environment.ProcessorCount - 1));
    }

    public sealed class Bucket
    {
        public long Start;
        public long End;
        public int Total, Matched, Error, Warn;
        public int[] Levels = new int[Cwl.Levels.Count];
        /// <summary>分析対象期間の端にかかり、区間の一部しか含まない。</summary>
        public bool Partial;
        public double? ErrorRate { get { return Total == 0 ? (double?)null : (double)Error / Total; } }
    }

    public sealed class TimeSeries
    {
        public long IntervalTicks;
        public bool AutoInterval;
        /// <summary>指定された間隔では区間数が上限を超えるため、粗い間隔に変更した。</summary>
        public bool Coarsened;
        public long RequestedTicks;
        public readonly List<Bucket> Buckets = new List<Bucket>();
        public Bucket Peak, PeakError;
        public long EmptyBuckets, TotalErrors;
        public double MeanPerBucket;
        public string IntervalLabel { get { return TimeSeriesAnalyzer.IntervalName(IntervalTicks); } }
    }

    /// <summary>ログストリーム・タスク・コンテナなど、出所ごとの集計。</summary>
    public sealed class EntityStat
    {
        public string Name = "";
        public string Group = "";
        public string Container = "";
        public string Role = "";
        public string Task = "";
        public string Basis = "";
        public int Streams;
        public long Total, Matched, Error, Warn;
        public long First = long.MaxValue, Last = long.MinValue;
        public long MaxGapTicks, MaxGapStart;
        public long Starts, Stops;
        public double LogShare;
        public double? ErrorShare;
        public double? ErrorRate { get { return Total == 0 ? (double?)null : (double)Error / Total; } }
        /// <summary>偏り倍率 = エラー構成比 ÷ ログ構成比。1 を超えるほど、ログ量の割にエラーが多い。</summary>
        public double? Bias { get { return ErrorShare.HasValue && LogShare > 0 ? ErrorShare.Value / LogShare : (double?)null; } }
        public bool HasTime { get { return First != long.MaxValue; } }
    }

    public sealed class ErrorGroup
    {
        public int Rank;
        /// <summary>正規化後のメッセージ。</summary>
        public string Normalized = "";
        /// <summary>最初に現れたメッセージの原文 (先頭行)。</summary>
        public string Representative = "";
        public string ExceptionClass = "";
        public string DeepestCause = "";
        public string Code = "";
        public string Logger = "";
        public long Count, Matched;
        public long[] LevelCounts = new long[Levels.Count];
        public long First = long.MaxValue, Last = long.MinValue;
        public int FirstSeq = -1, LastSeq = -1;
        public long NoTime;
        public readonly Dictionary<int, long> Sources = new Dictionary<int, long>();
        /// <summary>同一ストリーム内のエラー系列で、この種類が連続した最大回数。</summary>
        public int MaxRun;
        public long MinInterval = long.MaxValue, MaxInterval;
        public long SplitTraces;
        internal long PrevTicks = long.MinValue;
        public double? MeanIntervalSeconds { get { return Count - NoTime < 2 ? (double?)null : (Last - First) / (double)(Count - NoTime - 1) / TimeSpan.TicksPerSecond; } }
        public string LevelLabel
        {
            get
            {
                List<string> l = new List<string>();
                for (int i = Levels.Count - 1; i >= 0; i--) if (LevelCounts[i] > 0) l.Add(Levels.Name(i));
                return string.Join(" / ", l.ToArray());
            }
        }
    }

    public sealed class ExceptionStat
    {
        public string ClassName = "";
        public long Records, Head, CausedBy, Suppressed, Deepest, Mention;
        public long First = long.MaxValue, Last = long.MinValue;
        public readonly HashSet<int> Sources = new HashSet<int>();
        public int SampleSeq = -1;
        /// <summary>最初に見つかった例外メッセージ。</summary>
        public string SampleMessage = "";
    }

    public sealed class PresetStat
    {
        public PresetRule Rule;
        public long Count, Matched, ErrorLevel;
        public long First = long.MaxValue, Last = long.MinValue;
        public readonly HashSet<int> Sources = new HashSet<int>();
        public int SampleSeq = -1;
    }

    public sealed class MetricBucket
    {
        public long Start;
        public int Count;
        public double Mean, P95, Max;
    }

    public sealed class MetricStat
    {
        public MetricRule Rule;
        public int MetricIndex;
        public Distribution All;
        public long UnitAssumed;
        public readonly List<MetricBucket> Buckets = new List<MetricBucket>();
        public List<HistogramBin> Histogram;
        /// <summary>値の大きいレコード (通し番号と値)。</summary>
        public readonly List<KeyValuePair<int, double>> Slowest = new List<KeyValuePair<int, double>>();
        public readonly Dictionary<string, Distribution> ByLabel = new Dictionary<string, Distribution>();
        public Distribution FirstHalf, SecondHalf;
    }

    public sealed class CorrelationGroup
    {
        public string IdType = "", IdName = "", Value = "";
        /// <summary>エラー起点 / 利用者指定</summary>
        public string Origin = "";
        public long Total, Errors;
        public long First = long.MaxValue, Last = long.MinValue;
        public readonly HashSet<int> Sources = new HashSet<int>();
        public readonly List<int> Seqs = new List<int>();
        public bool Truncated { get { return Total > Seqs.Count; } }
        public double? SpanSeconds { get { return First == long.MaxValue ? (double?)null : (Last - First) / (double)TimeSpan.TicksPerSecond; } }
    }

    public sealed class TimeFocus
    {
        public long Center;
        public double WindowSeconds;
        public long Total;
        public readonly List<int> Seqs = new List<int>();
    }

    public sealed class IdStat
    {
        public string Id = "", Name = "";
        public long Records;
        public long Distinct;
    }

    public sealed class Gap
    {
        public long From, To;
        /// <summary>期間の端にある空白の説明。両側にログがある通常の空白では空文字。</summary>
        public string Edge = "";
        public double Seconds { get { return (To - From) / (double)TimeSpan.TicksPerSecond; } }
    }

    public sealed class Anomaly
    {
        /// <summary>急増 / 集中 / 途絶 / 閾値以上</summary>
        public string Kind = "";
        public string Method = "";
        public string Metric = "";
        public long From, To;
        public string Subject = "";
        public double Value;
        public double? Baseline;
        public double? Limit;
        public string Unit = "件";
        public string Note = "";
        internal string Detail = "";
    }

    public sealed class MethodStatus
    {
        public string Method = "", Metric = "", Status = "", Detail = "", Unit = "";
        public int Candidates;
        /// <summary>判定に使った標本数 (区間数など)。</summary>
        public long Samples;
        public double? Baseline, Limit;
    }

    public sealed class PeriodStat
    {
        public string Name = "";
        public long From = long.MaxValue, To = long.MinValue;
        public int Files;
        public long Total, Matched, Error, Warn;
        public double? ErrorRate { get { return Total == 0 ? (double?)null : (double)Error / Total; } }
        public double? PerMinute { get { double m = To > From ? (To - From) / (double)TimeSpan.TicksPerMinute : 0; return m > 0 ? Total / m : (double?)null; } }
    }

    public sealed class AnalysisResult
    {
        public AnalysisOptions Options;
        public LoadResult Load;
        public FilterResult Filter;
        public int[] Target = new int[0];

        /// <summary>集計に含めた ERROR 系だけを集計対象と同じ順で返す。</summary>
        public int[] ErrorRows()
        {
            int[] rows = new int[Error];
            int at = 0;
            foreach (int seq in Target)
                if (Levels.IsError((LogLevel)Load.Store.Index[seq].Level)) rows[at++] = seq;
            return rows;
        }

        public long Total, Matched, NoTime, Error, Warn, Displayed;
        public long[] LevelCounts = new long[Levels.Count];
        public long[] LevelMatched = new long[Levels.Count];
        public long[] LevelFirst = new long[Levels.Count];
        public long[] LevelLast = new long[Levels.Count];
        public long[] BasisCounts = new long[0];
        /// <summary>対象ログの最初と最後の時刻。日時を持つログがなければ MinTicks = long.MaxValue。</summary>
        public long MinTicks = long.MaxValue, MaxTicks = long.MinValue;
        /// <summary>時系列の範囲 (日時条件があればその範囲)。</summary>
        public long RangeStart, RangeEnd;
        public long FirstError = long.MaxValue, LastError = long.MinValue;
        public bool HasTime { get { return MinTicks != long.MaxValue; } }
        public double? ErrorRate { get { return Total == 0 ? (double?)null : (double)Error / Total; } }

        public TimeSeries Series;
        public TimeSeries ChartSeries;
        public readonly List<EntityStat> Streams = new List<EntityStat>();
        public readonly List<EntityStat> Tasks = new List<EntityStat>();
        public readonly List<EntityStat> Containers = new List<EntityStat>();

        public long ErrorEvents;
        public int ErrorKinds;
        /// <summary>種類数の上限を超えたため、個別に分類しなかった件数。</summary>
        public long UnclassifiedErrors;
        public readonly List<ErrorGroup> Errors = new List<ErrorGroup>();
        public long OtherErrorEvents;
        public readonly List<ExceptionStat> Exceptions = new List<ExceptionStat>();
        public readonly List<PresetStat> Presets = new List<PresetStat>();
        public int MaxErrorRun;
        public long MaxErrorRunFrom, MaxErrorRunTo;
        public int MaxErrorRunSource = -1;
        public long SplitHeads, SplitRecords, SplitHigh, SplitMedium, SplitLow, OrphanContinuations;
        /// <summary>分割されたスタックトレースの関連付け: 先頭レコード → 続きのレコード。</summary>
        public readonly Dictionary<int, List<int>> SplitTraces = new Dictionary<int, List<int>>();
        public readonly Dictionary<int, string> SplitConfidence = new Dictionary<int, string>();

        public readonly List<MetricStat> Metrics = new List<MetricStat>();
        public MetricStat Ingestion;
        public readonly SortedDictionary<int, long> HttpStatus = new SortedDictionary<int, long>();
        public long HttpRecords, AccessLogRecords;
        public readonly List<IdStat> Ids = new List<IdStat>();
        public long GcRecords;

        internal CorrelationAnalyzer.Seeds CorrelationSeeds;
        public readonly List<CorrelationGroup> Correlations = new List<CorrelationGroup>();
        public readonly List<TimeFocus> Focuses = new List<TimeFocus>();

        public double? IntervalMedianSeconds, IntervalP95Seconds, IntervalMeanSeconds, IntervalMaxSeconds;
        public double GapThresholdSeconds;
        public long GapCount;
        public readonly List<Gap> Gaps = new List<Gap>();
        public readonly List<Anomaly> Anomalies = new List<Anomaly>();
        public readonly List<MethodStatus> AnomalyMethods = new List<MethodStatus>();
        public PeriodStat FirstHalf, SecondHalf;
        public readonly List<PeriodStat> Labels = new List<PeriodStat>();
        public long RegexTimeouts;
        public double Seconds;
    }

    #endregion

    #region AnalysisTables

    // 分析結果を表・グラフ用の 2 次元配列へ変換する (行数が多くなり得るものだけをここで処理する)。

    public static class AnalysisTables
    {
        private static object Date(DisplayClock clock, long ticks)
        {
            return ticks == long.MaxValue || ticks == long.MinValue || ticks == TimestampParser.Unknown ? null : (object)clock.ToLocal(ticks).ToOADate();
        }

        /// <summary>[区間開始, 区間終了, 件数, 検索一致, ERROR 系, WARN 系, エラー率, レベル別 (FATAL → UNKNOWN), 備考]</summary>
        public static object[,] Series(TimeSeries s, DisplayClock clock)
        {
            int n = s.Buckets.Count;
            object[,] a = new object[n, 8 + Levels.Count];
            for (int i = 0; i < n; i++)
            {
                Bucket b = s.Buckets[i];
                a[i, 0] = Date(clock, b.Start);
                a[i, 1] = Date(clock, b.End);
                a[i, 2] = (double)b.Total;
                a[i, 3] = (double)b.Matched;
                a[i, 4] = (double)b.Error;
                a[i, 5] = (double)b.Warn;
                a[i, 6] = b.ErrorRate.HasValue ? (object)b.ErrorRate.Value : null;
                for (int k = 0; k < Levels.Count; k++) a[i, 7 + k] = (double)b.Levels[Levels.Count - 1 - k];
                a[i, 7 + Levels.Count] = b.Total == 0 ? "ログなし" + (b.Partial ? "・期間の端" : "") : (b.Partial ? "期間の端 (区間の一部)" : null);
            }
            return a;
        }

        /// <summary>時刻ラベルの書式。期間と集計間隔に応じて必要な桁だけを表示する。</summary>
        public static string LabelFormat(long rangeTicks, long intervalTicks)
        {
            if (intervalTicks >= TimeSpan.TicksPerDay) return "yyyy/MM/dd";
            bool sec = intervalTicks % TimeSpan.TicksPerMinute != 0;
            string time = sec ? "HH:mm:ss" : "HH:mm";
            return rangeTicks > TimeSpan.TicksPerDay ? "MM/dd " + time : time;
        }

        /// <summary>[時刻, 件数, 検索一致, ERROR 系, WARN 系, その他]</summary>
        public static object[,] SeriesChart(TimeSeries s, DisplayClock clock, string format)
        {
            int n = s.Buckets.Count;
            object[,] a = new object[n, 6];
            for (int i = 0; i < n; i++)
            {
                Bucket b = s.Buckets[i];
                a[i, 0] = clock.Format(b.Start, format);
                a[i, 1] = (double)b.Total;
                a[i, 2] = (double)b.Matched;
                a[i, 3] = (double)b.Error;
                a[i, 4] = (double)b.Warn;
                a[i, 5] = (double)(b.Total - b.Error - b.Warn);
            }
            return a;
        }

        /// <summary>[区間開始, 件数, 平均, P95, 最大]</summary>
        public static object[,] MetricBuckets(MetricStat m, DisplayClock clock, string format)
        {
            int n = m.Buckets.Count;
            object[,] a = new object[n, 5];
            for (int i = 0; i < n; i++)
            {
                MetricBucket b = m.Buckets[i];
                a[i, 0] = string.IsNullOrEmpty(format) ? Date(clock, b.Start) : clock.Format(b.Start, format);
                a[i, 1] = (double)b.Count;
                a[i, 2] = b.Mean;
                a[i, 3] = b.P95;
                a[i, 4] = b.Max;
            }
            return a;
        }

        /// <summary>
        /// グラフ用の時間帯別の値。点数が多い場合は区間をまとめ、最大値は最大値同士、平均は件数による加重平均で合成する。
        /// P95 は合成できないため、まとめた区間では「各区間の P95 の最大」とし、結合したことを merged で返す。
        /// </summary>
        public static object[,] MetricChart(MetricStat m, DisplayClock clock, string format, int maxPoints, out bool merged)
        {
            int n = m.Buckets.Count;
            int step = Math.Max(1, (int)Math.Ceiling(n / (double)maxPoints));
            merged = step > 1;
            int rows = (n + step - 1) / step;
            object[,] a = new object[rows, 4];
            for (int r = 0; r < rows; r++)
            {
                double sum = 0, p95 = double.MinValue, max = double.MinValue;
                long count = 0;
                for (int i = r * step; i < Math.Min(n, (r + 1) * step); i++)
                {
                    MetricBucket b = m.Buckets[i];
                    sum += b.Mean * b.Count;
                    count += b.Count;
                    if (b.P95 > p95) p95 = b.P95;
                    if (b.Max > max) max = b.Max;
                }
                a[r, 0] = clock.Format(m.Buckets[r * step].Start, format);
                a[r, 1] = sum / count;
                a[r, 2] = p95;
                a[r, 3] = max;
            }
            return a;
        }

        /// <summary>関連ログの一覧: [組, 識別子, 値, 起点との差 (ms), 日時, レベル, メッセージ, 元ファイル, 元レコード番号, ストリーム]</summary>
        public static object[,] CorrelationRows(AnalysisResult r, RowSource src, DisplayClock clock)
        {
            int n = 0;
            foreach (CorrelationGroup g in r.Correlations) n += g.Seqs.Count;
            object[,] a = new object[n, 10];
            string[] cols = { "time", "level", "message", "file", "record", "stream" };
            int k = 0;
            for (int i = 0; i < r.Correlations.Count; i++)
            {
                CorrelationGroup g = r.Correlations[i];
                if (g.Seqs.Count == 0) continue;
                object[,] rows = src.Rows(g.Seqs, 0, g.Seqs.Count, cols, 1);
                string value = src.CellOf(g.IdType, g.Value);
                for (int j = 0; j < g.Seqs.Count; j++, k++)
                {
                    long t = r.Load.Store.Index[g.Seqs[j]].UtcTicks;
                    a[k, 0] = (double)(i + 1);
                    a[k, 1] = g.IdName;
                    a[k, 2] = value;
                    a[k, 3] = t == TimestampParser.Unknown || g.First == long.MaxValue ? null : (object)((t - g.First) / (double)TimeSpan.TicksPerMillisecond);
                    for (int c = 0; c < cols.Length; c++) a[k, 4 + c] = rows[j, c];
                }
            }
            return a;
        }
    }

    #endregion

    #region AnomalyDetector

    // 統計的な異常候補の抽出。いずれも「候補」であり、障害や原因の確定ではない。
    // 標本が足りない場合は判定せず、その旨を AnomalyMethods に残す。

    public static class AnomalyDetector
    {
        /// <summary>エラー率の急増候補とみなすために必要な、区間内の ERROR 系の最小件数。</summary>
        private const int MinRateErrors = 3;

        public static void Run(AnalysisResult r)
        {
            AnalysisOptions o = r.Options;
            if (r.Series == null || r.Series.Buckets.Count == 0)
            {
                Status(r, "全手法", "-", "判定不可", "日時を持つログがないため、時系列の判定はできません。", 0);
                return;
            }
            // 期間の端の区間は一部しか含まないため、平均やばらつきの基準には使わない。
            List<Bucket> b = new List<Bucket>();
            foreach (Bucket x in r.Series.Buckets) if (!x.Partial) b.Add(x);
            if (b.Count < o.MinBuckets) b = new List<Bucket>(r.Series.Buckets);

            Series(r, b, "ログ件数", "件", delegate(Bucket x) { return x.Total; }, 1);
            Series(r, b, "ERROR 系件数", "件", delegate(Bucket x) { return x.Error; }, 1);
            // 件数の少ない区間では率が大きく振れるため、一定件数以上の区間だけを基準に使い、ERROR 系が 3 件以上の区間だけを候補とする。
            List<Bucket> rated = new List<Bucket>();
            foreach (Bucket x in b) if (x.Total >= o.MinCount) rated.Add(x);
            Series(r, rated, "エラー率", "%", delegate(Bucket x) { return 100.0 * x.Error / x.Total; }, 0);

            Threshold(r);
            Concentration(r);
            foreach (Gap g in r.Gaps)
            {
                Anomaly a = New("途絶", "ログ間隔", "ログの観測間隔", g.From, g.To);
                a.Value = g.Seconds;
                a.Limit = r.GapThresholdSeconds;
                a.Baseline = r.IntervalP95Seconds;
                a.Unit = "秒";
                a.Note = (g.Edge.Length > 0 ? g.Edge + "。取得対象の期間が、指定した期間より短い可能性もあります" : "集計対象のログがない時間帯です。システムの停止や障害とは限りません") + " (収集範囲・出力頻度・転送遅延を確認してください)";
                r.Anomalies.Add(a);
            }
            long intervals = r.Total - r.NoTime - 1;
            long samples = intervals + (r.RangeStart < r.MinTicks ? 1 : 0) + (r.RangeEnd > r.MaxTicks ? 1 : 0);
            string detail = samples == 0 ? "比較できるログ間隔がありません" :
                "閾値 " + r.GapThresholdSeconds.ToString("#,##0.###", CultureInfo.InvariantCulture) + " 秒以上" +
                (intervals == 0 ? " (ログが 1 件のため、指定期間の端までを設定の下限で判定)" :
                " (設定の下限と、ログ間隔の P95 の " + o.GapFactor.ToString("0.###", CultureInfo.InvariantCulture) + " 倍のうち大きい方)");
            if (r.GapCount > r.Gaps.Count) detail += "。長い順に " + Text.N0(r.Gaps.Count) + " 件を掲載";
            Status(r, "ログ間隔", "ログの観測間隔", samples == 0 ? "判定不可" : "判定済み", detail,
                (int)Math.Min(int.MaxValue, r.GapCount), samples, r.IntervalP95Seconds, r.GapThresholdSeconds, "秒");
            r.Anomalies.Sort(delegate(Anomaly x, Anomaly y) { int c = x.From.CompareTo(y.From); if (c != 0) return c; c = string.CompareOrdinal(x.Metric, y.Metric); return c != 0 ? c : string.CompareOrdinal(x.Method, y.Method); });
        }

        private static Anomaly New(string kind, string method, string metric, long from, long to)
        {
            Anomaly a = new Anomaly();
            a.Kind = kind; a.Method = method; a.Metric = metric; a.From = from; a.To = to;
            return a;
        }

        private static void Status(AnalysisResult r, string method, string metric, string status, string detail, int candidates) { Status(r, method, metric, status, detail, candidates, 0, null, null, ""); }

        private static void Status(AnalysisResult r, string method, string metric, string status, string detail, int candidates, long samples, double? baseline, double? limit, string unit)
        {
            MethodStatus s = new MethodStatus();
            s.Samples = samples; s.Baseline = baseline; s.Limit = limit; s.Unit = unit;
            s.Method = method; s.Metric = metric; s.Status = status; s.Detail = detail; s.Candidates = candidates;
            r.AnomalyMethods.Add(s);
        }

        /// <summary>条件を満たした区間を、連続する範囲ごとに 1 件の候補へまとめる。値と説明は最大の区間のものを使う。</summary>
        private sealed class Runs
        {
            private readonly AnalysisResult _r;
            private readonly string _method, _metric, _unit;
            private Anomaly _open;
            private int _buckets, _openBuckets;
            public string Kind = "急増";
            public int Count;
            public Runs(AnalysisResult r, string method, string metric, string unit) { _r = r; _method = method; _metric = metric; _unit = unit; }
            public string Detail { get { return _buckets > Count ? " (該当 " + _buckets + " 区間を連続する範囲ごとに集約)" : ""; } }

            public void Add(Bucket b, double value, double? baseline, double limit, string note)
            {
                _buckets++;
                if (_open != null && _open.To == b.Start)
                {
                    _open.To = b.End;
                    _openBuckets++;
                    if (value > _open.Value) { _open.Value = value; _open.Baseline = baseline; _open.Limit = limit; _open.Detail = note; }
                    _open.Note = "連続 " + _openBuckets + " 区間。最大の区間: " + _open.Detail;
                    return;
                }
                Count++;
                _openBuckets = 1;
                _open = New(Kind, _method, _metric, b.Start, b.End);
                _open.Value = value; _open.Baseline = baseline; _open.Limit = limit; _open.Unit = _unit; _open.Detail = note; _open.Note = note;
                if (Count <= _r.Options.MaxAnomaliesPerMethod) _r.Anomalies.Add(_open);
            }
        }

        private static void Series(AnalysisResult r, List<Bucket> b, string metric, string unit, Func<Bucket, double> value, int useMinCount)
        {
            AnalysisOptions o = r.Options;
            int n = b.Count;
            double min = useMinCount == 1 ? o.MinCount : 0;
            int minErrors = useMinCount == 1 ? 0 : MinRateErrors;
            string floor = min > 0 ? "、かつ " + min.ToString("0", CultureInfo.InvariantCulture) + " 件以上" : "、かつ ERROR 系 " + MinRateErrors + " 件以上";
            string few = "区間数 " + n + " (必要数 " + o.MinBuckets + ")。標本不足のため判定していません";

            double[] v2 = new double[n];
            for (int i = 0; i < n; i++) v2[i] = value(b[i]);
            string unitSuffix = unit == "%" ? "%" : " " + unit;

            // --- 移動平均との比
            string name = "移動平均との比";
            int required = Math.Max(o.MinBuckets, o.MovingWindow + 1);
            if (n < required) Status(r, name, metric, "標本不足", "区間数 " + n + " (判定には " + required + " 区間以上が必要)", 0, n, null, null, unit);
            else
            {
                Runs run = new Runs(r, name, metric, unit);
                // 差分の加減算による浮動小数点誤差 (全区間 0 に戻った後に微小な正値が残る現象) を防ぐため、窓内を直接合計する。
                for (int i = o.MovingWindow; i < n; i++)
                {
                    double sum = 0;
                    for (int j = i - o.MovingWindow; j < i; j++) sum += v2[j];
                    double avg = sum / o.MovingWindow;
                    double v = v2[i];
                    if (avg > 0 && v >= avg * o.MovingRatio && v >= min && b[i].Error >= minErrors)
                    {
                        run.Add(b[i], v, avg, avg * o.MovingRatio, "直前 " + o.MovingWindow + " 区間の平均の " + (v / avg).ToString("#,##0.0", CultureInfo.InvariantCulture) + " 倍");
                    }
                }
                Status(r, name, metric, "判定済み", "直前 " + o.MovingWindow + " 区間の平均の " + o.MovingRatio.ToString("0.#", CultureInfo.InvariantCulture) + " 倍以上" + floor + run.Detail, run.Count, n, null, null, unit);
            }

            // --- 標準偏差 (z スコア)
            name = "標準偏差 (z スコア)";
            if (n < o.MinBuckets) Status(r, name, metric, "標本不足", few, 0, n, null, null, unit);
            else
            {
                double mean = Stats.Mean(v2);
                double sd = Stats.SampleStdDev(v2, mean) ?? 0;
                if (sd <= 0) Status(r, name, metric, "判定不可", "全区間の値が同じで、ばらつきがありません", 0, n, mean, null, unit);
                else
                {
                    Runs run = new Runs(r, name, metric, unit);
                    double limit = mean + o.ZScore * sd;
                    for (int i = 0; i < n; i++)
                    {
                        if (v2[i] <= limit || v2[i] < min || b[i].Error < minErrors) continue;
                        run.Add(b[i], v2[i], mean, limit, "z = " + ((v2[i] - mean) / sd).ToString("0.0", CultureInfo.InvariantCulture));
                    }
                    Status(r, name, metric, "判定済み", "平均 + " + o.ZScore.ToString("0.#", CultureInfo.InvariantCulture) + " × 標準偏差 = " + limit.ToString("#,##0.##", CultureInfo.InvariantCulture) + unitSuffix + " 超" + floor + run.Detail, run.Count, n, mean, limit, unit);
                }
            }

            // --- IQR
            name = "四分位範囲 (IQR)";
            if (n < o.MinBuckets) Status(r, name, metric, "標本不足", few, 0, n, null, null, unit);
            else
            {
                double[] s = (double[])v2.Clone();
                Array.Sort(s);
                double q1 = Stats.Percentile(s, 0.25, PercentileMethod.Inclusive), q3 = Stats.Percentile(s, 0.75, PercentileMethod.Inclusive);
                double iqr = q3 - q1;
                if (iqr <= 0) Status(r, name, metric, "判定不可", "四分位範囲が 0 のため基準を作れません (多くの区間が同じ値)", 0, n, Stats.Percentile(s, 0.5, PercentileMethod.Inclusive), null, unit);
                else
                {
                    Runs run = new Runs(r, name, metric, unit);
                    double median = Stats.Percentile(s, 0.5, PercentileMethod.Inclusive);
                    double limit = q3 + o.IqrFactor * iqr;
                    for (int i = 0; i < n; i++)
                    {
                        if (v2[i] <= limit || v2[i] < min || b[i].Error < minErrors) continue;
                        run.Add(b[i], v2[i], median, limit, "第 3 四分位数 " + q3.ToString("#,##0.##", CultureInfo.InvariantCulture) + "、IQR " + iqr.ToString("#,##0.##", CultureInfo.InvariantCulture));
                    }
                    Status(r, name, metric, "判定済み", "第 3 四分位数 + " + o.IqrFactor.ToString("0.#", CultureInfo.InvariantCulture) + " × IQR = " + limit.ToString("#,##0.##", CultureInfo.InvariantCulture) + unitSuffix + " 超" + floor + run.Detail, run.Count, n, median, limit, unit);
                }
            }
        }

        private static void Threshold(AnalysisResult r)
        {
            AnalysisOptions o = r.Options;
            if (o.ErrorCountThreshold <= 0 && o.ErrorRateThreshold <= 0) { Status(r, "閾値", "ERROR 系件数・エラー率", "未設定", "閾値を設定すると判定します", 0); return; }
            if (o.ErrorCountThreshold > 0)
            {
                Runs run = new Runs(r, "閾値", "ERROR 系件数", "件");
                run.Kind = "閾値以上";
                foreach (Bucket b in r.Series.Buckets) if (b.Error >= o.ErrorCountThreshold) run.Add(b, b.Error, null, o.ErrorCountThreshold, "利用者が設定した閾値以上");
                Status(r, "閾値", "ERROR 系件数", "判定済み", o.ErrorCountThreshold.ToString("#,##0.##", CultureInfo.InvariantCulture) + " 件以上" + run.Detail, run.Count, r.Series.Buckets.Count, null, o.ErrorCountThreshold, "件");
            }
            if (o.ErrorRateThreshold > 0)
            {
                Runs run = new Runs(r, "閾値", "エラー率", "%");
                run.Kind = "閾値以上";
                int samples = 0;
                foreach (Bucket b in r.Series.Buckets)
                {
                    if (b.Total < o.MinCount) continue;
                    samples++;
                    double rate = 100.0 * b.Error / b.Total;
                    if (rate >= o.ErrorRateThreshold) run.Add(b, rate, null, o.ErrorRateThreshold, "利用者が設定した閾値以上");
                }
                string detail = samples == 0 ? "ログが " + o.MinCount + " 件以上ある区間がないため、判定できません" :
                    "ログが " + o.MinCount + " 件以上ある区間で、エラー率が " + o.ErrorRateThreshold.ToString("0.##", CultureInfo.InvariantCulture) + "% 以上" + run.Detail;
                Status(r, "閾値", "エラー率", samples == 0 ? "標本不足" : "判定済み", detail, run.Count, samples, null, o.ErrorRateThreshold, "%");
            }
        }

        private static void Concentration(AnalysisResult r)
        {
            AnalysisOptions o = r.Options;
            // --- 特定ストリーム
            int streams = 0;
            foreach (EntityStat s in r.Streams) if (s.Name.Length > 0) streams++;
            if (r.Error < o.MinCount || streams < 2) Status(r, "集中度", "ストリーム別 ERROR", "標本不足", "ERROR 系 " + Text.N0(r.Error) + " 件、ストリーム " + streams + " 本 (必要数: " + o.MinCount + " 件以上かつ 2 本以上)", 0);
            else
            {
                int hits = 0;
                foreach (EntityStat s in r.Streams)
                {
                    if (s.Name.Length == 0 || !s.ErrorShare.HasValue || s.ErrorShare.Value < o.ConcentrationShare || !(s.Bias >= 1.5)) continue;
                    hits++;
                    Anomaly a = New("集中", "集中度", "ストリーム別 ERROR", s.HasTime ? s.First : r.MinTicks, s.HasTime ? s.Last : r.MaxTicks);
                    a.Subject = s.Name;
                    a.Value = 100 * s.ErrorShare.Value; a.Baseline = 100 * s.LogShare; a.Limit = 100 * o.ConcentrationShare; a.Unit = "%";
                    a.Note = "ERROR 系の " + (100 * s.ErrorShare.Value).ToString("0.0", CultureInfo.InvariantCulture) + "% が集中 (ログ件数の構成比は " + (100 * s.LogShare).ToString("0.0", CultureInfo.InvariantCulture) + "%)";
                    r.Anomalies.Add(a);
                }
                Status(r, "集中度", "ストリーム別 ERROR", "判定済み", "ERROR 系の構成比 " + (100 * o.ConcentrationShare).ToString("0", CultureInfo.InvariantCulture) + "% 以上、かつログ件数の構成比の 1.5 倍以上", hits, streams, null, 100 * o.ConcentrationShare, "%");
            }
            // --- 特定時間帯
            int n = r.Series.Buckets.Count;
            long timedErrors = r.Series.TotalErrors;
            if (timedErrors < o.MinCount || n < o.MinBuckets) Status(r, "集中度", "時間帯別 ERROR", "標本不足", "日時が判明した ERROR 系 " + Text.N0(timedErrors) + " 件、区間数 " + n + " (必要数: " + o.MinCount + " 件以上かつ " + o.MinBuckets + " 区間以上)", 0);
            else
            {
                Bucket p = r.Series.PeakError;
                double share = p == null || timedErrors == 0 ? 0 : (double)p.Error / timedErrors;
                int hits = 0;
                if (share >= Math.Max(0.3, 3.0 / n))
                {
                    hits = 1;
                    Anomaly a = New("集中", "集中度", "時間帯別 ERROR", p.Start, p.End);
                    a.Value = 100 * share; a.Baseline = 100.0 / n; a.Limit = 100 * Math.Max(0.3, 3.0 / n); a.Unit = "%";
                    a.Note = "日時が判明した ERROR 系 " + Text.N0(timedErrors) + " 件のうち " + Text.N0(p.Error) + " 件がこの区間に集中";
                    r.Anomalies.Add(a);
                }
                Status(r, "集中度", "時間帯別 ERROR", "判定済み", "1 区間に、日時が判明した ERROR 系の " + (100 * Math.Max(0.3, 3.0 / n)).ToString("0.##", CultureInfo.InvariantCulture) + "% 以上", hits, n, 100.0 / n, 100 * Math.Max(0.3, 3.0 / n), "%");
            }
        }
    }

    #endregion

    #region Common

    // AWS CloudWatch Logs Analysis Tool - 共通型
    // Windows PowerShell 5.1 の Add-Type (C# 5) でコンパイルするため、C# 6 以降の構文は使用しない。

    /// <summary>ログレベル。値の大小が重要度の順序と一致する。</summary>
    public enum LogLevel : byte
    {
        UNKNOWN = 0, TRACE = 1, DEBUG = 2, INFO = 3, NOTICE = 4, WARN = 5, WARNING = 6, ERROR = 7, CRITICAL = 8, FATAL = 9
    }

    public static class Levels
    {
        public const int Count = 10;

        private static readonly Dictionary<string, LogLevel> Map = new Dictionary<string, LogLevel>(StringComparer.OrdinalIgnoreCase)
        {
            { "TRACE", LogLevel.TRACE }, { "FINEST", LogLevel.TRACE }, { "FINER", LogLevel.TRACE }, { "VERBOSE", LogLevel.TRACE },
            { "DEBUG", LogLevel.DEBUG }, { "FINE", LogLevel.DEBUG },
            { "INFO", LogLevel.INFO }, { "INFORMATION", LogLevel.INFO }, { "INFORMATIONAL", LogLevel.INFO }, { "CONFIG", LogLevel.INFO },
            { "NOTICE", LogLevel.NOTICE }, { "NOTE", LogLevel.NOTICE },
            { "WARN", LogLevel.WARN }, { "WARNING", LogLevel.WARNING },
            { "ERROR", LogLevel.ERROR }, { "ERR", LogLevel.ERROR }, { "SEVERE", LogLevel.ERROR },
            { "CRITICAL", LogLevel.CRITICAL }, { "CRIT", LogLevel.CRITICAL }, { "ALERT", LogLevel.CRITICAL },
            { "FATAL", LogLevel.FATAL }, { "EMERG", LogLevel.FATAL }, { "EMERGENCY", LogLevel.FATAL }, { "PANIC", LogLevel.FATAL },
            // 日本語ロケールの java.util.logging (SEVERE / WARNING / INFO / CONFIG / FINE / FINER / FINEST)
            { "重大", LogLevel.ERROR }, { "警告", LogLevel.WARNING }, { "情報", LogLevel.INFO }, { "構成", LogLevel.INFO }, { "普通", LogLevel.DEBUG }, { "詳細", LogLevel.TRACE }, { "最も詳細", LogLevel.TRACE }
        };

        public static bool TryParse(string s, out LogLevel level)
        {
            level = LogLevel.UNKNOWN;
            if (string.IsNullOrEmpty(s) || s.Length > 24) return false;
            return Map.TryGetValue(s.Trim(), out level);
        }

        /// <summary>ERROR 系 (ERROR / CRITICAL / FATAL) かどうか。</summary>
        public static bool IsError(LogLevel l) { return l >= LogLevel.ERROR; }

        /// <summary>WARN 系 (WARN / WARNING) かどうか。</summary>
        public static bool IsWarn(LogLevel l) { return l == LogLevel.WARN || l == LogLevel.WARNING; }

        private static readonly string[] Names = Enum.GetNames(typeof(LogLevel));
        public static string Name(int level) { return level >= 0 && level < Names.Length ? Names[level] : ((LogLevel)(byte)level).ToString(); }
    }

    /// <summary>利用者へそのまま提示できるメッセージを持つ例外。</summary>
    public sealed class CwlException : Exception
    {
        public string Code { get; private set; }
        public CwlException(string code, string message) : base(message) { Code = code; }
        public CwlException(string code, string message, Exception inner) : base(message, inner) { Code = code; }
    }

    /// <summary>処理の進捗とキャンセル要求を GUI / CLI / 処理スレッドで共有する。</summary>
    public sealed class ProgressState
    {
        private volatile bool _cancel;
        private volatile string _stage = "";
        private volatile string _detail = "";
        private long _done;
        private long _total;
        private long _peakWorkingSet;

        public string Stage { get { return _stage; } }
        public string Detail { get { return _detail; } set { _detail = value ?? ""; } }
        public long Done { get { return Interlocked.Read(ref _done); } }
        public long Total { get { return Interlocked.Read(ref _total); } }
        public bool CancelRequested { get { return _cancel; } }
        public long PeakWorkingSet { get { return Interlocked.Read(ref _peakWorkingSet); } }

        public int Percent
        {
            get
            {
                long t = Total, d = Done;
                if (t <= 0) return 0;
                if (d >= t) return 100;
                return (int)(d * 100 / t);
            }
        }

        public void Begin(string stage, long total)
        {
            _stage = stage ?? "";
            _detail = "";
            Interlocked.Exchange(ref _done, 0);
            Interlocked.Exchange(ref _total, total);
            SampleMemory();
        }

        public void Report(long done) { Interlocked.Exchange(ref _done, done); }
        public void Add(long n) { Interlocked.Add(ref _done, n); }
        public void Cancel() { _cancel = true; }
        public void Reset() { _cancel = false; _stage = ""; _detail = ""; Interlocked.Exchange(ref _done, 0); Interlocked.Exchange(ref _total, 0); }

        public void ThrowIfCancelled()
        {
            if (_cancel) throw new OperationCanceledException("処理がキャンセルされました。");
        }

        /// <summary>現在のワーキングセットを採取し、最大値を保持する。</summary>
        public void SampleMemory()
        {
            long ws;
            using (System.Diagnostics.Process p = System.Diagnostics.Process.GetCurrentProcess()) { ws = p.WorkingSet64; }
            long cur;
            while (ws > (cur = Interlocked.Read(ref _peakWorkingSet)))
            {
                if (Interlocked.CompareExchange(ref _peakWorkingSet, ws, cur) == cur) break;
            }
        }
    }

    /// <summary>文字列を整数 ID に対応付ける表。ID 0 は空文字 (値なし)。</summary>
    public sealed class StringTable
    {
        private readonly List<string> _items = new List<string>();
        private readonly Dictionary<string, int> _map = new Dictionary<string, int>(StringComparer.Ordinal);

        public StringTable() { _items.Add(""); _map[""] = 0; }
        public int Count { get { return _items.Count; } }
        public string this[int id] { get { return _items[id]; } }

        public int Add(string s)
        {
            if (string.IsNullOrEmpty(s)) return 0;
            int id;
            if (_map.TryGetValue(s, out id)) return id;
            id = _items.Count;
            _items.Add(s);
            _map[s] = id;
            return id;
        }

        public int Find(string s)
        {
            int id;
            if (s != null && _map.TryGetValue(s, out id)) return id;
            return -1;
        }
    }

    /// <summary>再確保時のコピーを避けるための分割配列。要素を直接書き換えられる。</summary>
    public sealed class ChunkedArray<T>
    {
        private const int Shift = 14;
        private const int Size = 1 << Shift;
        private const int Mask = Size - 1;
        private readonly List<T[]> _chunks = new List<T[]>();
        private int _count;

        public int Count { get { return _count; } }

        public T this[int i]
        {
            get { return _chunks[i >> Shift][i & Mask]; }
            set { _chunks[i >> Shift][i & Mask] = value; }
        }

        public int Add(T item)
        {
            int i = _count;
            if ((i >> Shift) >= _chunks.Count) _chunks.Add(new T[Size]);
            _chunks[i >> Shift][i & Mask] = item;
            _count = i + 1;
            return i;
        }

        /// <summary>要素の属する配列。chunk[Offset(i)].Field = x の形で構造体の一部だけを書き換える。</summary>
        public T[] Chunk(int i) { return _chunks[i >> Shift]; }
        public static int Offset(int i) { return i & Mask; }
    }

    /// <summary>
    /// 入力順を保ったまま処理だけを並列化する。読み取りと集約は呼び出しスレッドで順番に行うため、
    /// 並列度を変えても結果は同一になる (再現性の確保)。
    /// </summary>
    public static class OrderedParallel
    {
        internal static IEnumerable<int[]> Chunks(List<int> list, int size, ProgressState progress)
        {
            for (int i = 0; i < list.Count; i += size)
            {
                progress.ThrowIfCancelled();
                int[] batch = new int[Math.Min(size, list.Count - i)];
                list.CopyTo(i, batch, 0, batch.Length);
                yield return batch;
            }
        }

        public static void Run<TIn, TLocal, TOut>(IEnumerable<TIn> source, int degree, Func<TLocal> createLocal,
            Func<TLocal, TIn, TOut> work, Action<TOut> sink)
        {
            if (degree < 1) degree = 1;
            ConcurrentBag<TLocal> pool = new ConcurrentBag<TLocal>();
            Queue<Task<TOut>> queue = new Queue<Task<TOut>>();
            int window = degree == 1 ? 1 : degree + 2;
            try
            {
                foreach (TIn item in source)
                {
                    TIn captured = item;
                    if (degree == 1)
                    {
                        TLocal one;
                        if (!pool.TryTake(out one)) one = createLocal();
                        TOut r = work(one, captured);
                        pool.Add(one);
                        sink(r);
                        continue;
                    }
                    queue.Enqueue(Task.Factory.StartNew(delegate
                    {
                        TLocal local;
                        if (!pool.TryTake(out local)) local = createLocal();
                        try { return work(local, captured); }
                        finally { pool.Add(local); }
                    }, CancellationToken.None, TaskCreationOptions.None, TaskScheduler.Default));
                    if (queue.Count >= window) sink(Take(queue));
                }
                while (queue.Count > 0) sink(Take(queue));
            }
            finally
            {
                // 例外・キャンセル時も実行中の処理が終わるまで待ち、呼び出し元が資源を安全に破棄できるようにする。
                while (queue.Count > 0)
                {
                    try { queue.Dequeue().Wait(); }
                    catch (AggregateException) { }
                }
            }
        }

        private static TOut Take<TOut>(Queue<Task<TOut>> queue)
        {
            Task<TOut> t = queue.Dequeue();
            try { return t.Result; }
            catch (AggregateException ex)
            {
                Exception inner = ex.Flatten().InnerExceptions[0];
                System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(inner).Throw();
                throw;
            }
        }
    }

    public static class Text
    {
        /// <summary>NULL 相当の値 (空文字、null、-、N/A など) かどうか。原文は変更しない。</summary>
        public static bool IsNullLike(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return true;
            if (s.Length > 9) return false;
            string t = s.Trim();
            return t == "-" || string.Equals(t, "null", StringComparison.OrdinalIgnoreCase) || string.Equals(t, "(null)", StringComparison.OrdinalIgnoreCase)
                || string.Equals(t, "N/A", StringComparison.OrdinalIgnoreCase) || string.Equals(t, "undefined", StringComparison.OrdinalIgnoreCase);
        }

        public static string FirstLine(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            int i = 0;
            while (i < s.Length && (s[i] == '\r' || s[i] == '\n')) i++;
            int e = i;
            while (e < s.Length && s[e] != '\r' && s[e] != '\n') e++;
            return s.Substring(i, e - i);
        }

        /// <summary>サロゲートペアを分断しない切り出し。</summary>
        public static string Left(string s, int max)
        {
            if (s == null || s.Length <= max) return s ?? "";
            int n = max;
            if (n > 0 && char.IsHighSurrogate(s[n - 1])) n--;
            return s.Substring(0, n);
        }

        public static string Ellipsis(string s, int max)
        {
            if (s == null) return "";
            if (s.Length <= max) return s;
            return Left(s, max - 1) + "…";
        }

        public static string N0(long v) { return v.ToString("#,##0", CultureInfo.InvariantCulture); }
    }

    /// <summary>重複検出用の 128 ビットハッシュ。暗号用途ではない。</summary>
    public struct Hash128 : IComparable<Hash128>, IEquatable<Hash128>
    {
        public ulong A;
        public ulong B;

        public static Hash128 Start() { Hash128 h; h.A = 14695981039346656037UL; h.B = 0x9E3779B97F4A7C15UL; return h; }

        public void Add(string s)
        {
            if (s != null)
            {
                for (int i = 0; i < s.Length; i++) Mix(s[i]);
            }
            Mix(0x1F1F1F1FUL); // 項目の区切り。("ab","c") と ("a","bc") を区別する。
        }

        public void Add(long v) { Mix((ulong)v); Mix(0x2E2E2E2EUL); }

        private void Mix(ulong v)
        {
            unchecked
            {
                A = (A ^ v) * 1099511628211UL;
                B = (B + v) * 0xC2B2AE3D27D4EB4FUL;
                B ^= B >> 29;
            }
        }

        public bool Equals(Hash128 o) { return A == o.A && B == o.B; }
        public override bool Equals(object obj) { return obj is Hash128 && Equals((Hash128)obj); }
        public override int GetHashCode() { return A.GetHashCode(); }
        public int CompareTo(Hash128 o) { int c = A.CompareTo(o.A); return c != 0 ? c : B.CompareTo(o.B); }
    }

    #endregion

    #region CorrelationAnalyzer

    // 識別子による関連ログの抽出。検索条件で絞り込んでいても、関連ログは日時範囲内の全ログ (除外分を除く) から探す。
    // 同じ識別子を持つこと、または時刻が近いことを示すだけであり、因果関係を示すものではない。

    public static class CorrelationAnalyzer
    {
        private const int Batch = 4096;
        private const int MaxSeeds = 300000;

        /// <summary>ERROR 系レコードが持つ識別子。</summary>
        public sealed class Seeds
        {
            internal sealed class Seed { public int Type; public string Value; public long Errors; public int FirstSeq; public List<int> Seqs = new List<int>(); }
            internal readonly Dictionary<string, Seed> Map = new Dictionary<string, Seed>(StringComparer.Ordinal);
            public bool Truncated;

            internal void Add(string[] ids, int seq)
            {
                for (int i = 0; i < ids.Length; i++)
                {
                    if (string.IsNullOrEmpty(ids[i])) continue;
                    string key = i + "\u0001" + ids[i];
                    Seed s;
                    if (!Map.TryGetValue(key, out s))
                    {
                        if (Map.Count >= MaxSeeds) { Truncated = true; continue; }
                        s = new Seed();
                        s.Type = i;
                        s.Value = ids[i];
                        s.FirstSeq = seq;
                        Map[key] = s;
                    }
                    s.Errors++;
                    if (s.Seqs.Count < 100) s.Seqs.Add(seq);
                }
            }
        }

        private static int Priority(string id)
        {
            switch (id)
            {
                case Roles.TraceId: return 0;
                case Roles.RequestId: return 1;
                case Roles.CorrelationId: return 2;
                case Roles.SessionId: return 4;
                case Roles.SpanId: return 9; // 1 処理内の一部だけを指すため、起点には使わない
                default: return 3;
            }
        }

        private sealed class Part
        {
            public List<KeyValuePair<int, int>> Hits = new List<KeyValuePair<int, int>>();
            public ulong[][] Hashes;
        }

        private sealed class Local : IDisposable
        {
            public LogStore.Reader Reader;
            public void Dispose() { Reader.Dispose(); }
        }

        public static void Run(AnalysisResult r, LogStore store, ProgressState progress)
        {
            AnalysisOptions o = r.Options;
            List<IdRule> rules = store.Rules.IdRules;
            int[] scope = o.Target == "population" ? r.Target : FilterEngine.View(r.Load, "population");
            Focus(r, store, scope);

            // --- 起点の選定
            List<Seeds.Seed> seeds = r.CorrelationSeeds == null ? new List<Seeds.Seed>() : new List<Seeds.Seed>(r.CorrelationSeeds.Map.Values);
            r.CorrelationSeeds = null;
            seeds.RemoveAll(delegate(Seeds.Seed s) { return Priority(rules[s.Type].Id) >= 9; });
            seeds.Sort(delegate(Seeds.Seed a, Seeds.Seed b)
            {
                int c = b.Errors.CompareTo(a.Errors);
                if (c != 0) return c;
                c = Priority(rules[a.Type].Id).CompareTo(Priority(rules[b.Type].Id));
                if (c != 0) return c;
                c = store.Index[a.FirstSeq].UtcTicks.CompareTo(store.Index[b.FirstSeq].UtcTicks);
                return c != 0 ? c : string.CompareOrdinal(a.Value, b.Value);
            });
            // グループ番号と識別子の番号を 1 つの int に詰める。識別子が 64 件を超えると、固定の 64 では隣のグループへ溢れる。
            int stride = Math.Max(1, rules.Count);
            // 全件走査で「種別 + 値」の文字列を毎回作らず、識別子の種類別に検索する。
            Dictionary<string, int>[] wanted = new Dictionary<string, int>[rules.Count];
            Dictionary<string, int> requested = new Dictionary<string, int>(StringComparer.Ordinal);
            HashSet<int> covered = new HashSet<int>();
            foreach (string v in o.FocusIds)
            {
                if (string.IsNullOrWhiteSpace(v)) continue;
                string value = v.Trim();
                if (requested.ContainsKey(value)) continue;
                CorrelationGroup g = new CorrelationGroup();
                g.Value = value;
                g.Origin = "利用者指定";
                requested.Add(value, r.Correlations.Count);
                r.Correlations.Add(g);
            }
            int picked = 0;
            foreach (Seeds.Seed s in seeds)
            {
                if (picked >= o.CorrelationGroups) break;
                if (requested.ContainsKey(s.Value)) { foreach (int q in s.Seqs) covered.Add(q); continue; } // 利用者指定の組として出力済み
                // 同じエラーが Trace ID と Request ID の両方で選ばれることを避ける。
                bool isNew = false;
                foreach (int q in s.Seqs) if (!covered.Contains(q)) { isNew = true; break; }
                if (!isNew) continue;
                foreach (int q in s.Seqs) covered.Add(q);
                CorrelationGroup g = new CorrelationGroup();
                g.IdType = rules[s.Type].Id;
                g.IdName = rules[s.Type].Name;
                g.Value = s.Value;
                g.Origin = "エラー起点";
                if (wanted[s.Type] == null) wanted[s.Type] = new Dictionary<string, int>(StringComparer.Ordinal);
                wanted[s.Type].Add(s.Value, r.Correlations.Count);
                r.Correlations.Add(g);
                picked++;
            }

            // --- 全体の走査
            HashSet<ulong>[] distinct = new HashSet<ulong>[rules.Count];
            long[] counts = new long[rules.Count];
            for (int i = 0; i < distinct.Length; i++) distinct[i] = new HashSet<ulong>();
            List<int> withIds = new List<int>();
            for (int k = 0; k < scope.Length; k++) if ((store.Index[scope[k]].Flags & RecFlags.HasIds) != 0) withIds.Add(scope[k]);
            progress.Begin("識別子による関連付け", withIds.Count);
            List<Local> locals = new List<Local>();
            try
            {
                OrderedParallel.Run<int[], Local, Part>(OrderedParallel.Chunks(withIds, Batch, progress), o.Degree,
                    delegate { Local l = new Local(); l.Reader = store.OpenReader(); lock (locals) locals.Add(l); return l; },
                    delegate(Local l, int[] seqs)
                    {
                        Part p = new Part();
                        List<ulong>[] h = new List<ulong>[rules.Count];
                        foreach (int seq in seqs)
                        {
                            string[] ids = l.Reader.ReadIds(seq);
                            HashSet<int> done = null;
                            for (int i = 0; i < ids.Length; i++)
                            {
                                if (ids[i].Length == 0) continue;
                                if (h[i] == null) h[i] = new List<ulong>();
                                Hash128 x = Hash128.Start();
                                x.Add(ids[i]);
                                h[i].Add(x.A ^ x.B);
                            int group;
                            if (wanted[i] != null && wanted[i].TryGetValue(ids[i], out group))
                                p.Hits.Add(new KeyValuePair<int, int>(checked(group * stride + i), seq));
                            // 利用者指定の値は複数の種類の ID に一致し得る。1 レコードにつき 1 回だけ数える。
                            if (requested.Count == 0 || !requested.TryGetValue(ids[i], out group)) continue;
                            if (done == null) done = new HashSet<int>();
                            if (done.Add(group)) p.Hits.Add(new KeyValuePair<int, int>(checked(group * stride + i), seq));
                            }
                        }
                        p.Hashes = new ulong[rules.Count][];
                        for (int i = 0; i < h.Length; i++) if (h[i] != null) p.Hashes[i] = h[i].ToArray();
                        return p;
                    },
                    delegate(Part p)
                    {
                        for (int i = 0; i < p.Hashes.Length; i++)
                        {
                            if (p.Hashes[i] == null) continue;
                            counts[i] += p.Hashes[i].Length;
                            foreach (ulong x in p.Hashes[i]) distinct[i].Add(x);
                        }
                        foreach (KeyValuePair<int, int> h in p.Hits)
                        {
                            CorrelationGroup g = r.Correlations[h.Key / stride];
                            if (g.IdName.Length == 0) { g.IdType = rules[h.Key % stride].Id; g.IdName = rules[h.Key % stride].Name; }
                            RecIndex ix = store.Index[h.Value];
                            g.Total++;
                            if (Levels.IsError((LogLevel)ix.Level)) g.Errors++;
                            if (ix.UtcTicks != TimestampParser.Unknown) { if (ix.UtcTicks < g.First) g.First = ix.UtcTicks; if (ix.UtcTicks > g.Last) g.Last = ix.UtcTicks; }
                            g.Sources.Add(ix.SourceId);
                            if (g.Seqs.Count < o.CorrelationRecords) g.Seqs.Add(h.Value);
                        }
                        progress.Add(Batch);
                    });
            }
            finally { foreach (Local l in locals) l.Dispose(); }
            for (int i = 0; i < rules.Count; i++)
            {
                if (counts[i] == 0) continue;
                IdStat s = new IdStat();
                s.Id = rules[i].Id;
                s.Name = rules[i].Name;
                s.Records = counts[i];
                s.Distinct = distinct[i].Count;
                r.Ids.Add(s);
            }
        }

        /// <summary>指定時刻の前後のログ。両端の時刻を含む。</summary>
        public static int[] Around(LogStore store, int[] timeOrdered, long center, double windowSeconds)
        {
            long w = (long)(windowSeconds * TimeSpan.TicksPerSecond);
            int a = LowerBound(store, timeOrdered, center - w), z = LowerBound(store, timeOrdered, center + w + 1);
            int[] s = new int[Math.Max(0, z - a)];
            Array.Copy(timeOrdered, a, s, 0, s.Length);
            return s;
        }

        private static int LowerBound(LogStore store, int[] order, long ticks)
        {
            int lo = 0, hi = order.Length;
            while (lo < hi)
            {
                int mid = lo + (hi - lo) / 2;
                long t = store.Index[order[mid]].UtcTicks;
                if (t == TimestampParser.Unknown) t = long.MaxValue;
                if (t < ticks) lo = mid + 1; else hi = mid;
            }
            return lo;
        }

        private static void Focus(AnalysisResult r, LogStore store, int[] scope)
        {
            foreach (long c in r.Options.FocusTimes)
            {
                TimeFocus f = new TimeFocus();
                f.Center = c;
                f.WindowSeconds = r.Options.FocusWindowSeconds;
                int[] s = Around(store, scope, c, f.WindowSeconds);
                f.Total = s.Length;
                for (int i = 0; i < s.Length && i < r.Options.FocusRecords; i++) f.Seqs.Add(s[i]);
                r.Focuses.Add(f);
            }
        }

        /// <summary>1 レコードを起点に、同じ識別子を持つログを時刻順に返す (GUI の関連ログ抽出用)。</summary>
        public static int[] Related(LoadResult load, int idIndex, string value, ProgressState progress)
        {
            LogStore store = load.Store;
            int[] scope = FilterEngine.View(load, "population");
            List<int> hit = new List<int>();
            using (LogStore.Reader rd = store.OpenReader())
            {
                if (progress != null) progress.Begin("関連ログの抽出", scope.Length);
                for (int i = 0; i < scope.Length; i++)
                {
                    if ((i & 4095) == 0 && progress != null) { progress.ThrowIfCancelled(); progress.Report(i); }
                    if ((store.Index[scope[i]].Flags & RecFlags.HasIds) == 0) continue;
                    string[] ids = rd.ReadIds(scope[i]);
                    if (idIndex < ids.Length && string.Equals(ids[idIndex], value, StringComparison.Ordinal)) hit.Add(scope[i]);
                }
            }
            return hit.ToArray();
        }
    }

    #endregion

    #region CsvFormatDetector

    // CSV 形式の自動判定と列の役割推定。
    // 判定は実際のヘッダー・値の内容に基づく推定であり、AWS が保証する固定形式ではない。根拠を Reasons に残す。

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
                int n;
                if (seen.TryGetValue(name, out n))
                {
                    do { unique = name + " (" + (++n).ToString(CultureInfo.InvariantCulture) + ")"; } while (seen.ContainsKey(unique));
                    if (warnings != null) warnings.Add("列名「" + name + "」が重複しているため、" + (i + 1).ToString(CultureInfo.InvariantCulture) + " 列目を「" + unique + "」として扱います。");
                    seen[name] = n;
                }
                seen[unique] = 1;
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
            // accountId や discount は count を含む。件数の別名は語頭・語尾を手掛かりにする。
            if (Regex.IsMatch(k, @"^count(?!ry|ries|down)|(?<!ac)(?<!dis)count$|cnt$|^num|hits$|invocations$|requests$|errors$|件数|回数")) return "count";
            if (Regex.IsMatch(k, @"^sum|sum$|^total|total$|合計")) return "sum";
            return "";
        }

        // 数字だけの識別子でも桁や先頭のゼロを保持し、Epoch や測定値には変換しない。
        internal static bool IsIdentifier(ColumnInfo column)
        {
            switch (column.Role)
            {
                case Roles.EventId: case Roles.Ptr: case Roles.RequestId: case Roles.TraceId:
                case Roles.SpanId: case Roles.CorrelationId: case Roles.SessionId: case Roles.Task: return true;
            }
            string key = JsonDocument.NormalizeName(column.Name);
            return key == "id" || key == "account" || key.EndsWith("accountid", StringComparison.Ordinal);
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
                        if (IsIdentifier(cols[i])) kind = "key";
                        else if (cols[i].NonEmpty > 0 && cols[i].TimeLike == cols[i].NonEmpty) kind = "timebin";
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
                    if (cols[i].Role.Length == 0 && cols[i].NonEmpty > 0 && cols[i].TimeLike * 10 >= cols[i].NonEmpty * 8 && !IsIdentifier(cols[i])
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

    #endregion

    #region CsvReader

    // CSV の逐次読み込みと文字コード判定。
    // TextFieldParser は引用符内の空行を黙って読み飛ばすため採用していない (docs/DesignDocument.md 参照)。

    public enum CsvStatus
    {
        Ok = 0,
        /// <summary>レコード間の空行。レコードとしては数えない。</summary>
        Blank = 1,
        /// <summary>閉じ引用符の直後に区切り文字以外がある。</summary>
        StrayAfterQuote = 2,
        /// <summary>引用符が閉じられないまま終端に達した。</summary>
        UnclosedQuote = 3,
        /// <summary>1 レコードの上限文字数を超えた (引用符の閉じ忘れの可能性が高い)。</summary>
        TooLong = 4
    }

    /// <summary>
    /// RFC 4180 準拠の逐次 CSV パーサー。引用符内の改行・空行・区切り文字を原文どおり保持する。
    /// 不正レコードを検出した場合は、次のレコード先頭と思われる物理行まで進んで解析を再開する。
    /// </summary>
    public sealed class CsvParser : IDisposable
    {
        private readonly TextReader _reader;
        private readonly char _delim;
        private readonly char _quote;
        private readonly int _capacity;
        private char[] _buf;
        private int _pos;
        private int _end;
        private int _recStart;
        private int _recEnd;
        private int _segStart;
        private bool _eof;
        private bool _skipLf;
        private bool _overflow;
        private string _pendingRaw;
        private long _line = 1;

        public CsvParser(TextReader reader, char delimiter, char quote, int maxRecordChars)
        {
            if (reader == null) throw new ArgumentNullException("reader");
            _reader = reader;
            _delim = delimiter;
            _quote = quote;
            // レコード末尾の区切り改行と EOF を見分けるため、上限の外に 1 文字だけ先読みできるようにする。
            _capacity = (int)Math.Min(int.MaxValue, (long)Math.Max(1024, maxRecordChars) + 1);
            _buf = new char[Math.Min(65537, _capacity)];
        }

        public CsvStatus Status { get; private set; }
        /// <summary>レコード先頭の物理行番号 (1 始まり)。</summary>
        public long RecordLine { get; private set; }
        /// <summary>レコード末尾の物理行番号。</summary>
        public long RecordEndLine { get; private set; }
        /// <summary>次に読む物理行番号。全件読了後は総行数 + 1 (末尾改行がない場合は総行数)。</summary>
        public long CurrentLine { get { return _line; } }
        /// <summary>引用符で囲まれていない項目の途中に引用符が現れた回数 (原文のまま受理する)。</summary>
        public long QuoteInsideUnquoted { get; private set; }
        /// <summary>レコード先頭の形 (数字=9, 英字=a)。不正レコードからの復帰位置の判定に使う。</summary>
        public string RecordStartShape { get; set; }

        public static string ShapeOf(string s, int max)
        {
            StringBuilder sb = new StringBuilder(max);
            for (int i = 0; i < s.Length && i < max; i++) sb.Append(ShapeChar(s[i]));
            return sb.ToString();
        }

        private static char ShapeChar(char c)
        {
            if (c >= '0' && c <= '9') return '9';
            if ((c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z')) return 'a';
            return c;
        }

        /// <summary>直前に読んだレコードの原文 (末尾の改行は含まない)。次の Read まで有効。</summary>
        public string GetRawText() { return _pendingRaw ?? new string(_buf, _recStart, _recEnd - _recStart); }

        /// <summary>1 レコード読む。入力の終端では false を返す。</summary>
        public bool Read(List<string> fields)
        {
            fields.Clear();
            Status = CsvStatus.Ok;
            _overflow = false;
            _pendingRaw = null;
            _recStart = _pos;
            RecordLine = _line;
            RecordEndLine = _line;
            if (_skipLf)
            {
                _skipLf = false;
                if (Fill() && _buf[_pos] == '\n') _pos++;
                _recStart = _pos;
            }
            if (_pos >= _end && !Fill()) { _recEnd = _recStart; return false; }

            bool firstUnquoted = _buf[_pos] != _quote;
            while (true)
            {
                if (_pos >= _end && !Fill())
                {
                    if (_overflow) { Resync(CsvStatus.TooLong, fields); return true; }
                    fields.Add(""); // 区切り文字の直後で終端
                    _recEnd = _end;
                    RecordEndLine = _line;
                    return true;
                }
                if (_buf[_pos] == _quote)
                {
                    CsvStatus st = ReadQuoted(fields);
                    if (st != CsvStatus.Ok) { Resync(st, fields); return true; }
                }
                else if (!ReadUnquoted(fields)) { Resync(CsvStatus.TooLong, fields); return true; }

                if (_pos >= _end && !Fill())
                {
                    if (_overflow) { Resync(CsvStatus.TooLong, fields); return true; }
                    _recEnd = _end;
                    RecordEndLine = _line;
                    return true;
                }
                char c = _buf[_pos];
                if (c == _delim) { _pos++; continue; }
                _recEnd = _pos;
                RecordEndLine = _line;
                ConsumeNewline();
                if (fields.Count == 1 && firstUnquoted && fields[0].Length == 0) Status = CsvStatus.Blank;
                return true;
            }
        }

        private bool ReadUnquoted(List<string> fields)
        {
            _segStart = _pos;
            while (true)
            {
                if (_pos >= _end)
                {
                    if (!Fill())
                    {
                        if (_overflow) return false;
                        break;
                    }
                }
                char c = _buf[_pos];
                if (c == _delim || c == '\n' || c == '\r') break;
                if (c == _quote) QuoteInsideUnquoted++;
                _pos++;
            }
            fields.Add(new string(_buf, _segStart, _pos - _segStart));
            return true;
        }

        private CsvStatus ReadQuoted(List<string> fields)
        {
            StringBuilder sb = null;
            _pos++;
            _segStart = _pos;
            while (true)
            {
                if (_pos >= _end && !Fill()) return _overflow ? CsvStatus.TooLong : CsvStatus.UnclosedQuote;
                char c = _buf[_pos];
                if (c == _quote)
                {
                    bool atEnd = false;
                    if (_pos + 1 >= _end)
                    {
                        // Fill は _pos を保ったまま後続を読み足す。
                        if (!FillKeep(1)) { if (_overflow) return CsvStatus.TooLong; atEnd = true; }
                    }
                    if (!atEnd && _buf[_pos + 1] == _quote)
                    {
                        if (sb == null) sb = new StringBuilder();
                        sb.Append(_buf, _segStart, _pos + 1 - _segStart);
                        _pos += 2;
                        _segStart = _pos;
                        continue;
                    }
                    if (sb == null) fields.Add(new string(_buf, _segStart, _pos - _segStart));
                    else { sb.Append(_buf, _segStart, _pos - _segStart); fields.Add(sb.ToString()); }
                    _pos++;
                    if (atEnd) return CsvStatus.Ok;
                    char n = _buf[_pos];
                    if (n == _delim || n == '\n' || n == '\r') return CsvStatus.Ok;
                    return CsvStatus.StrayAfterQuote;
                }
                if (c == '\n') _line++;
                else if (c == '\r')
                {
                    // CRLF は LF 側で数え、単独の CR はここで数える。
                    if (_pos + 1 >= _end) FillKeep(1);
                    if (_pos + 1 >= _end || _buf[_pos + 1] != '\n') _line++;
                }
                _pos++;
            }
        }

        private void ConsumeNewline()
        {
            char c = _buf[_pos++];
            // CR がバッファーの末尾なら、原文を返し終えてから次の Read で LF を消費する。
            if (c == '\r')
            {
                if (_pos == _end) _skipLf = true;
                else if (_buf[_pos] == '\n') _pos++;
            }
            _line++;
        }

        /// <summary>不正レコードの範囲を確定し、次のレコード先頭と思われる行へ移動する。</summary>
        private void Resync(CsvStatus status, List<string> fields)
        {
            fields.Clear();
            Status = status;
            _overflow = false;
            long line = RecordLine;
            int offset = 0; // _recStart からの相対位置。Fill がバッファを詰めても有効。
            while (true)
            {
                int p = _recStart + offset;
                while (p < _end && _buf[p] != '\n' && _buf[p] != '\r') p++;
                offset = p - _recStart;
                if (p >= _end)
                {
                    _pos = _end;
                    if (Fill()) continue;
                    if (_overflow)
                    {
                        // 1 レコードの上限を超える改行なしデータ。保持できた範囲を原文とし、残りの行は読み飛ばして後続レコードへ復帰する。
                        _overflow = false;
                        _recEnd = _end;
                        RecordEndLine = SkipOverflowRest(line);
                        return;
                    }
                    // 入力の終端。読めた範囲を 1 件の不正レコードとして確定する。
                    _recEnd = _end;
                    _pos = _end;
                    RecordEndLine = line;
                    _line = line;
                    return;
                }
                int newlineAt = offset;
                if (_buf[p] == '\r')
                {
                    if (p + 1 >= _end) { _pos = _end; Fill(); p = _recStart + offset; }
                    if (p + 1 >= _end) _skipLf = true;
                    offset += (p + 1 < _end && _buf[p + 1] == '\n') ? 2 : 1;
                }
                else offset += 1;

                if (_recStart + offset >= _end) { _pos = _end; Fill(); }
                if (LooksLikeRecordStart(offset))
                {
                    _recEnd = _recStart + newlineAt;
                    _pos = _recStart + offset;
                    RecordEndLine = line;
                    _line = line + 1;
                    _overflow = false;
                    return;
                }
                line++;
            }
        }

        /// <summary>上限を超えた不正レコードの残骸を次の改行まで読み飛ばし、後続レコードに混入しないようにする。</summary>
        private long SkipOverflowRest(long line)
        {
            // 読み越した次の行を PutBackSkipped で元のバッファーに戻せる長さに限る。
            char[] skip = new char[Math.Min(4096, _buf.Length)];
            bool prevCr = false;
            while (true)
            {
                int n = _reader.Read(skip, 0, skip.Length);
                if (n <= 0)
                {
                    _eof = true;
                    _pos = _end;
                    _line = line + (prevCr ? 1 : 0);
                    return line;
                }
                for (int i = 0; i < n; i++)
                {
                    char c = skip[i];
                    if (prevCr)
                    {
                        int nextStart = (c == '\n') ? i + 1 : i;
                        PutBackSkipped(skip, nextStart, n - nextStart);
                        _line = line + 1;
                        return line;
                    }
                    if (c == '\n')
                    {
                        PutBackSkipped(skip, i + 1, n - (i + 1));
                        _line = line + 1;
                        return line;
                    }
                    if (c == '\r') prevCr = true;
                }
            }
        }

        private void PutBackSkipped(char[] skip, int offset, int count)
        {
            // GetRawText が返す原文を退避してから、次のレコードをバッファーの先頭に戻す。
            if (count == 0) { _pos = _end; return; }
            _pendingRaw = new string(_buf, _recStart, _recEnd - _recStart);
            Array.Copy(skip, offset, _buf, 0, count);
            _recStart = 0;
            _recEnd = 0;
            _pos = 0;
            _end = count;
        }

        private bool LooksLikeRecordStart(int offset)
        {
            string shape = RecordStartShape;
            if (string.IsNullOrEmpty(shape)) return true;
            int p = _recStart + offset;
            if (p >= _end) return true; // 終端
            if (_buf[p] == _quote) { p++; offset++; }
            for (int i = 0; i < shape.Length; i++)
            {
                if (_recStart + offset + i >= _end)
                {
                    _pos = _end;
                    if (!Fill()) return false;
                }
                if (ShapeChar(_buf[_recStart + offset + i]) != shape[i]) return false;
            }
            return true;
        }

        private bool FillKeep(int ahead)
        {
            while (_pos + ahead >= _end) if (!FillCore()) return false;
            return true;
        }

        private bool Fill()
        {
            if (_pos < _end) return true;
            return FillCore();
        }

        private bool FillCore()
        {
            if (_eof) return false;
            if (_recStart > 0)
            {
                int keep = _end - _recStart;
                if (keep > 0) Array.Copy(_buf, _recStart, _buf, 0, keep);
                _pos -= _recStart;
                _segStart -= _recStart;
                _recEnd -= _recStart;
                _end = keep;
                _recStart = 0;
            }
            if (_end >= _buf.Length)
            {
                if (_buf.Length == _capacity) { _overflow = true; return false; }
                Array.Resize(ref _buf, (int)Math.Min((long)_buf.Length * 2, _capacity));
            }
            int n = _reader.Read(_buf, _end, _buf.Length - _end);
            if (n <= 0) { _eof = true; return false; }
            _end += n;
            return true;
        }

        public void Dispose() { _reader.Dispose(); }
    }

    /// <summary>ファイルの証跡情報 (サイズ・更新日時・SHA-256) と文字コード判定の結果。</summary>
    public sealed class FileProbe
    {
        public string Path;
        public long Size;
        public DateTime LastWriteUtc;
        public string Sha256;
        /// <summary>Encoding.GetEncoding に渡せる名前。</summary>
        public string EncodingName;
        public string EncodingLabel;
        public string EncodingBasis;
        /// <summary>高 / 中 / 低</summary>
        public string EncodingConfidence;
        public int BomLength;
        public bool IsFullScan;
        public long ScannedBytes;
        public long CrLf;
        public long Lf;
        public long Cr;
        public long InvalidUtf8;
        public long InvalidCp932;
        public bool NonAscii;

        public string NewlineLabel
        {
            get
            {
                int kinds = (CrLf > 0 ? 1 : 0) + (Lf > 0 ? 1 : 0) + (Cr > 0 ? 1 : 0);
                if (kinds == 0) return "改行なし";
                if (kinds > 1) return "混在 (CRLF " + Text.N0(CrLf) + " / LF " + Text.N0(Lf) + " / CR " + Text.N0(Cr) + ")";
                return CrLf > 0 ? "CRLF" : (Lf > 0 ? "LF" : "CR");
            }
        }

        public static Encoding GetEncoding(string name)
        {
            switch ((name ?? "").Trim().ToLowerInvariant())
            {
                case "utf-8": case "utf8": case "utf-8-bom": return new UTF8Encoding(false, false);
                case "utf-16": case "utf-16le": case "unicode": return new UnicodeEncoding(false, false, false);
                case "utf-16be": return new UnicodeEncoding(true, false, false);
                case "shift_jis": case "shift-jis": case "sjis": case "cp932": case "ms932": case "932": return Encoding.GetEncoding(932);
                default:
                    int cp;
                    try { return int.TryParse(name, out cp) ? Encoding.GetEncoding(cp) : Encoding.GetEncoding(name); }
                    catch (ArgumentException ex) { throw new CwlException("ENCODING", "文字コード「" + name + "」を認識できません。", ex); }
            }
        }

        public static string LabelOf(string name, bool bom)
        {
            switch (name)
            {
                case "utf-8": return bom ? "UTF-8 (BOMあり)" : "UTF-8 (BOMなし)";
                case "utf-16le": return bom ? "UTF-16 LE (BOMあり)" : "UTF-16 LE (BOMなし)";
                case "utf-16be": return bom ? "UTF-16 BE (BOMあり)" : "UTF-16 BE (BOMなし)";
                case "cp932": return "Shift_JIS / CP932";
                default: return name;
            }
        }

        /// <summary>指定した文字コードで本文 (BOM を除く) を読む TextReader を開く。入力ファイルは読み取り専用で開く。</summary>
        public static StreamReader OpenText(string path, Encoding encoding)
        {
            FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1 << 16, FileOptions.SequentialScan);
            byte[] head = new byte[4];
            int n = ReadFully(fs, head, 0, 4);
            fs.Position = BomLengthFor(head, n, encoding);
            return new StreamReader(fs, encoding, false, 1 << 16);
        }

        private static int BomLengthFor(byte[] b, int n, Encoding e)
        {
            if (n >= 3 && b[0] == 0xEF && b[1] == 0xBB && b[2] == 0xBF && e.CodePage == 65001) return 3;
            if (n >= 2 && b[0] == 0xFF && b[1] == 0xFE && e.CodePage == 1200) return 2;
            if (n >= 2 && b[0] == 0xFE && b[1] == 0xFF && e.CodePage == 1201) return 2;
            return 0;
        }

        private static int ReadFully(Stream s, byte[] b, int off, int count)
        {
            int total = 0;
            while (total < count)
            {
                int n = s.Read(b, off + total, count - total);
                if (n <= 0) break;
                total += n;
            }
            return total;
        }

        /// <summary>先頭部分だけを調べる (GUI でのファイル追加時など、素早い判定用)。</summary>
        public static FileProbe Sample(string path, int maxBytes) { return Scan(path, maxBytes, false, null); }

        /// <summary>全体を読み、SHA-256 と文字コードを確定する。</summary>
        public static FileProbe Full(string path, ProgressState progress) { return Scan(path, long.MaxValue, true, progress); }

        /// <summary>UTF-16 の改行を 2 バイト単位で数える。</summary>
        private sealed class WideNewlines
        {
            private readonly bool _bigEndian;
            private int _first = -1;
            private bool _prevCr;
            public long CrLf, Lf, Cr;
            public WideNewlines(bool bigEndian) { _bigEndian = bigEndian; }

            public void Feed(byte[] b, int n)
            {
                for (int i = 0; i < n; i++)
                {
                    if (_first < 0) { _first = b[i]; continue; }
                    int ch = _bigEndian ? (_first << 8) | b[i] : _first | (b[i] << 8);
                    _first = -1;
                    if (ch == 0x0A) { if (_prevCr) CrLf++; else Lf++; _prevCr = false; }
                    else { if (_prevCr) Cr++; _prevCr = ch == 0x0D; }
                }
            }

            public void CopyTo(FileProbe r) { r.CrLf = CrLf; r.Lf = Lf; r.Cr = Cr + (_prevCr ? 1 : 0); }
        }

        private static FileProbe Scan(string path, long maxBytes, bool full, ProgressState progress)
        {
            FileProbe r = new FileProbe();
            r.Path = path;
            FileInfo fi = new FileInfo(path);
            r.Size = fi.Length;
            r.LastWriteUtc = fi.LastWriteTimeUtc;
            r.IsFullScan = full;
            Utf8Checker u8 = new Utf8Checker();
            Cp932Checker sj = new Cp932Checker();
            long evenNul = 0, oddNul = 0, pos = 0;
            bool prevCr = false;
            byte[] head = new byte[4];
            int headLen = 0;
            WideNewlines le = null, be = null;
            using (SHA256CryptoServiceProvider sha = full ? new SHA256CryptoServiceProvider() : null)
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1, FileOptions.SequentialScan))
            {
                int capacity = (int)Math.Min(1 << 20, Math.Min(maxBytes, r.Size));
                byte[] buf = new byte[Math.Max(4096, capacity)];
                while (pos < maxBytes)
                {
                    if (progress != null) progress.ThrowIfCancelled();
                    int n = ReadFully(fs, buf, 0, (int)Math.Min(buf.Length, maxBytes - pos));
                    if (n <= 0) break;
                    if (headLen == 0) { headLen = Math.Min(4, n); Array.Copy(buf, head, headLen); }
                    Task hashing = full ? Task.Factory.StartNew(delegate { sha.TransformBlock(buf, 0, n, null, 0); }) : null;
                    long crLf = r.CrLf, lf = r.Lf, cr = r.Cr;
                    bool nonAscii = r.NonAscii;
                    for (int i = 0; i < n; i++)
                    {
                        byte b = buf[i];
                        if (b >= 0x20 && b < 0x80)
                        {
                            if (prevCr) { cr++; prevCr = false; }
                            if (u8.InSequence) u8.Next(b);
                            if (sj.InTrail) sj.Next(b);
                            continue;
                        }
                        if (b == 0) { if (((pos + i) & 1) == 0) evenNul++; else oddNul++; }
                        if (b == 0x0A) { if (prevCr) crLf++; else lf++; prevCr = false; }
                        else { if (prevCr) cr++; prevCr = b == 0x0D; }
                        if (b >= 0x80) nonAscii = true;
                        u8.Next(b);
                        sj.Next(b);
                    }
                    r.CrLf = crLf; r.Lf = lf; r.Cr = cr; r.NonAscii = nonAscii;
                    if (hashing != null) hashing.Wait();
                    if (pos == 0 && ((headLen >= 2 && ((head[0] == 0xFF && head[1] == 0xFE) || (head[0] == 0xFE && head[1] == 0xFF))) || evenNul + oddNul > n / 10))
                    {
                        le = new WideNewlines(false);
                        be = new WideNewlines(true);
                    }
                    if (le != null) { le.Feed(buf, n); be.Feed(buf, n); }
                    pos += n;
                    if (progress != null) progress.Add(n);
                }
                if (full)
                {
                    sha.TransformFinalBlock(new byte[0], 0, 0);
                    r.Sha256 = BitConverter.ToString(sha.Hash).Replace("-", "").ToLowerInvariant();
                }
            }
            if (prevCr) r.Cr++;
            r.ScannedBytes = pos;
            bool complete = pos >= r.Size;
            if (complete) { u8.Finish(); sj.Finish(); }
            r.InvalidUtf8 = u8.Invalid;
            r.InvalidCp932 = sj.Invalid;
            Decide(r, head, headLen, evenNul, oddNul, pos, complete);
            if (r.EncodingName == "utf-16le" && le != null) le.CopyTo(r);
            if (r.EncodingName == "utf-16be" && be != null) be.CopyTo(r);
            return r;
        }

        private static void Decide(FileProbe r, byte[] head, int n, long evenNul, long oddNul, long scanned, bool complete)
        {
            if (n >= 3 && head[0] == 0xEF && head[1] == 0xBB && head[2] == 0xBF) Set(r, "utf-8", 3, "UTF-8 の BOM を検出", "高");
            else if (n >= 2 && head[0] == 0xFF && head[1] == 0xFE) Set(r, "utf-16le", 2, "UTF-16 LE の BOM を検出", "高");
            else if (n >= 2 && head[0] == 0xFE && head[1] == 0xFF) Set(r, "utf-16be", 2, "UTF-16 BE の BOM を検出", "高");
            else if (scanned >= 4 && oddNul > scanned / 5 && evenNul < oddNul / 10) Set(r, "utf-16le", 0, "BOM なし。奇数位置の NUL の偏りから推定", "中");
            else if (scanned >= 4 && evenNul > scanned / 5 && oddNul < evenNul / 10) Set(r, "utf-16be", 0, "BOM なし。偶数位置の NUL の偏りから推定", "中");
            else if (!r.NonAscii) Set(r, "utf-8", 0, "ASCII 文字のみ (UTF-8 として読み込み)" + (complete ? "" : "。調査範囲は先頭のみ"), complete ? "高" : "中");
            else if (r.InvalidUtf8 == 0) Set(r, "utf-8", 0, "全バイト列が UTF-8 として妥当" + (complete ? "" : "。調査範囲は先頭のみ"), "高");
            else if (r.InvalidCp932 == 0) Set(r, "cp932", 0, "UTF-8 として不正、CP932 として妥当" + (complete ? "" : "。調査範囲は先頭のみ"), "中");
            else if (r.InvalidUtf8 <= r.InvalidCp932) Set(r, "utf-8", 0, "UTF-8 としての不正箇所 " + Text.N0(r.InvalidUtf8) + " 件。CP932 としての不正箇所より少ないため UTF-8 と推定", "低");
            else Set(r, "cp932", 0, "CP932 としての不正箇所 " + Text.N0(r.InvalidCp932) + " 件。UTF-8 としての不正箇所より少ないため CP932 と推定", "低");
        }

        private static void Set(FileProbe r, string name, int bom, string basis, string confidence)
        {
            r.EncodingName = name;
            r.BomLength = bom;
            r.EncodingLabel = LabelOf(name, bom > 0);
            r.EncodingBasis = basis;
            r.EncodingConfidence = confidence;
        }

        /// <summary>UTF-8 の妥当性検査 (冗長表現・サロゲート・範囲外も不正とする)。</summary>
        private sealed class Utf8Checker
        {
            private int _need;
            private byte _lo = 0x80, _hi = 0xBF;
            public long Invalid;
            public bool InSequence { get { return _need > 0; } }

            public void Next(byte b)
            {
                if (_need > 0)
                {
                    if (b >= _lo && b <= _hi) { _need--; _lo = 0x80; _hi = 0xBF; return; }
                    Invalid++;
                    _need = 0; _lo = 0x80; _hi = 0xBF;
                }
                if (b < 0x80) return;
                if (b >= 0xC2 && b <= 0xDF) _need = 1;
                else if (b >= 0xE0 && b <= 0xEF) { _need = 2; if (b == 0xE0) _lo = 0xA0; if (b == 0xED) _hi = 0x9F; }
                else if (b >= 0xF0 && b <= 0xF4) { _need = 3; if (b == 0xF0) _lo = 0x90; if (b == 0xF4) _hi = 0x8F; }
                else Invalid++;
            }

            public void Finish() { if (_need > 0) Invalid++; }
        }

        private sealed class Cp932Checker
        {
            private bool _trail;
            public long Invalid;
            public bool InTrail { get { return _trail; } }

            public void Next(byte b)
            {
                if (_trail)
                {
                    _trail = false;
                    if ((b >= 0x40 && b <= 0x7E) || (b >= 0x80 && b <= 0xFC)) return;
                    Invalid++;
                    if (b < 0x80) return;
                }
                if (b < 0x80 || (b >= 0xA1 && b <= 0xDF)) return;
                if ((b >= 0x81 && b <= 0x9F) || (b >= 0xE0 && b <= 0xFC)) _trail = true;
                else Invalid++;
            }

            public void Finish() { if (_trail) Invalid++; }
        }
    }

    #endregion

    #region ExcelCom

    // Excel の COM オブジェクトへの代入。
    // PowerShell の COM バインダーはプロパティ名ごとに最初に代入した型を記憶し、文字列のあとに配列や数値を代入すると失敗する。
    // そのため値の代入はここを経由する (Office の相互運用アセンブリには依存しない)。

    public static class ExcelCom
    {
        private static readonly CultureInfo EnUs = CultureInfo.GetCultureInfo("en-US");

        public static void Set(object target, string property, object value)
        {
            try { target.GetType().InvokeMember(property, BindingFlags.SetProperty, null, target, new object[] { value }, EnUs); }
            catch (TargetInvocationException ex) { throw ex.InnerException ?? ex; }
        }

        public static void Value(object range, object value) { Set(range, "Value2", value); }

        /// <summary>
        /// 秒までを表示する列の日時を、秒未満を切り捨てた値にする。
        /// Excel は表示の際に四捨五入するため、そのままでは文章中の時刻 (切り捨て) と 1 秒ずれることがある。
        /// </summary>
        public static void TruncateToSeconds(object[,] rows, int column)
        {
            for (int i = 0; i < rows.GetLength(0); i++)
                if (rows[i, column] is double) rows[i, column] = Math.Floor((double)rows[i, column] * 86400 + 0.0005) / 86400;
        }

        /// <summary>
        /// 行番号ごとの高さを、同じ高さの行をまとめた複数領域のアドレスに変換する。
        /// Range に渡せるアドレスは 255 文字までのため、超えないように分割する。
        /// </summary>
        public static List<KeyValuePair<double, string>> RowHeightPlan(int firstRow, double[] heights, double skip)
        {
            Dictionary<double, List<string>> byHeight = new Dictionary<double, List<string>>();
            List<double> order = new List<double>();
            int i = 0;
            while (i < heights.Length)
            {
                int j = i;
                while (j + 1 < heights.Length && heights[j + 1] == heights[i]) j++;
                if (heights[i] != skip)
                {
                    List<string> l;
                    if (!byHeight.TryGetValue(heights[i], out l)) { l = new List<string>(); byHeight[heights[i]] = l; order.Add(heights[i]); }
                    l.Add((firstRow + i).ToString(CultureInfo.InvariantCulture) + ":" + (firstRow + j).ToString(CultureInfo.InvariantCulture));
                }
                i = j + 1;
            }
            List<KeyValuePair<double, string>> plan = new List<KeyValuePair<double, string>>();
            foreach (double h in order)
            {
                StringBuilder sb = new StringBuilder();
                foreach (string a in byHeight[h])
                {
                    if (sb.Length > 0 && sb.Length + a.Length + 1 > 250) { plan.Add(new KeyValuePair<double, string>(h, sb.ToString())); sb.Length = 0; }
                    if (sb.Length > 0) sb.Append(',');
                    sb.Append(a);
                }
                if (sb.Length > 0) plan.Add(new KeyValuePair<double, string>(h, sb.ToString()));
            }
            return plan;
        }
    }

    #endregion

    #region ExceptionAnalyzer

    // スタックトレースの構造解析 (Java の Caused by / Suppressed / 共通フレームの省略、Python、Node.js)。

    public sealed class ExceptionNode
    {
        /// <summary>先頭の例外 / Caused by / Suppressed</summary>
        public string Kind = "";
        public string ClassName = "";
        public string Message = "";
        /// <summary>Suppressed の内側など、字下げの深さ。</summary>
        public int Depth;
        public int Frames;
        /// <summary>「... N more」で省略された共通フレーム数。</summary>
        public int OmittedFrames;
        public string TopFrame = "";
    }

    public sealed class StackTrace
    {
        public const string Head = "先頭の例外", CausedBy = "Caused by", Suppressed = "Suppressed";
        public readonly List<ExceptionNode> Nodes = new List<ExceptionNode>();
        public int Frames;
        public bool HasFrames { get { return Frames > 0; } }

        public ExceptionNode First { get { return Nodes.Count > 0 ? Nodes[0] : null; } }

        /// <summary>主系列 (Suppressed の内側を除く) で最も下に現れた Caused by。根本原因とは限らない。</summary>
        public ExceptionNode Deepest
        {
            get
            {
                ExceptionNode d = null;
                foreach (ExceptionNode n in Nodes) if (n.Kind == CausedBy && n.Depth == 0) d = n;
                return d ?? First;
            }
        }

        private const string Fqcn = @"(?:[A-Za-z_$][\w$]*\.)+[A-Za-z_$][\w$]*";
        private static readonly TimeSpan Limit = TimeSpan.FromSeconds(1);
        private static readonly Regex Cause = new Regex(@"^(?<indent>\s*)(?<kind>Caused by|Suppressed):\s*(?:\[CIRCULAR REFERENCE:\s*)?(?<cls>[A-Za-z_$][\w$.]*)(?::\s?(?<msg>.*))?", RegexOptions.CultureInvariant | RegexOptions.Compiled, Limit);
        private static readonly Regex More = new Regex(@"^\s*\.{3}\s+(?<n>\d+)\s+(?:more|common frames omitted)", RegexOptions.CultureInvariant | RegexOptions.Compiled, Limit);
        private static readonly Regex FrameLine = new Regex(@"^\s*at\s+(?<f>.+)$", RegexOptions.CultureInvariant | RegexOptions.Compiled, Limit);
        private static readonly Regex JavaClass = new Regex(@"(?<![\w$.])(?<cls>(?:[A-Za-z_$][\w$]*\.)+[A-Z][\w$]*(?:Exception|Error|Throwable))\b(?::\s?(?<msg>.*))?", RegexOptions.CultureInvariant | RegexOptions.Compiled, Limit);
        private static readonly Regex ShortClass = new Regex(@"(?:^|[\s:])(?<cls>[A-Z][A-Za-z0-9]*(?:Exception|Error))(?::\s?(?<msg>.*)|$)", RegexOptions.CultureInvariant | RegexOptions.Compiled, Limit);

        public static StackTrace Parse(string text)
        {
            StackTrace t = new StackTrace();
            if (string.IsNullOrEmpty(text)) return t;
            string[] lines = SplitLines(text);
            bool python = text.IndexOf("Traceback (most recent call last)", StringComparison.Ordinal) >= 0;
            string lastPlain = "";
            ExceptionNode cur = null;
            try
            {
                for (int i = 0; i < lines.Length; i++)
                {
                    string l = lines[i];
                    if (l.Length == 0) continue;
                    Match m = FrameLine.Match(l);
                    if (m.Success && (char.IsWhiteSpace(l[0]) || cur != null))
                    {
                        t.Frames++;
                        if (cur != null) { cur.Frames++; if (cur.TopFrame.Length == 0) cur.TopFrame = Text.Left(m.Groups["f"].Value.Trim(), 300); }
                        continue;
                    }
                    m = More.Match(l);
                    if (m.Success)
                    {
                        int n;
                        if (cur != null && int.TryParse(m.Groups["n"].Value, NumberStyles.None, CultureInfo.InvariantCulture, out n)) cur.OmittedFrames += n;
                        continue;
                    }
                    m = Cause.Match(l);
                    if (m.Success)
                    {
                        cur = new ExceptionNode();
                        cur.Kind = m.Groups["kind"].Value;
                        cur.ClassName = m.Groups["cls"].Value.TrimEnd('.', ':');
                        cur.Message = Text.Left(m.Groups["msg"].Value.Trim(), 2000);
                        int depth = 0;
                        foreach (char c in m.Groups["indent"].Value) depth += c == '\t' ? 1 : 0;
                        if (depth == 0 && m.Groups["indent"].Length >= 2) depth = m.Groups["indent"].Length / 4 + (m.Groups["indent"].Length % 4 > 0 ? 1 : 0);
                        cur.Depth = depth;
                        t.Nodes.Add(cur);
                        continue;
                    }
                    if (python && char.IsWhiteSpace(l[0])) { if (l.TrimStart().StartsWith("File \"", StringComparison.Ordinal)) t.Frames++; continue; }
                    if (python) { lastPlain = l; continue; }
                    if (t.Nodes.Count == 0)
                    {
                        // 「RuntimeException: javax.naming.NamingException: ...」のように入れ子の文字列表現があるため、行の最初に現れたクラスを採用する。
                        m = JavaClass.Match(l);
                        if (!m.Success) m = ShortClass.Match(l);
                        if (m.Success)
                        {
                            cur = new ExceptionNode();
                            cur.Kind = Head;
                            cur.ClassName = m.Groups["cls"].Value;
                            cur.Message = Text.Left(m.Groups["msg"].Value.Trim(), 2000);
                            t.Nodes.Add(cur);
                        }
                    }
                }
                if (python && lastPlain.Length > 0)
                {
                    Match m = Regex.Match(lastPlain, @"^(?<cls>[A-Za-z_][\w.]*)(?::\s?(?<msg>.*))?$", RegexOptions.CultureInvariant, Limit);
                    if (m.Success)
                    {
                        ExceptionNode n = new ExceptionNode();
                        n.Kind = Head;
                        n.ClassName = m.Groups["cls"].Value;
                        n.Message = Text.Left(m.Groups["msg"].Value.Trim(), 2000);
                        n.Frames = t.Frames;
                        t.Nodes.Insert(0, n);
                    }
                }
            }
            catch (RegexMatchTimeoutException) { }
            // 先頭の例外が見つからず Caused by だけがある場合 (途中から始まるレコード) もそのまま返す。
            return t;
        }

        public static string[] SplitLines(string s)
        {
            // JSON などで改行が「\n」という 2 文字に変換されているログにも対応する。
            if (s.IndexOf('\n') < 0 && s.IndexOf('\r') < 0 && (s.IndexOf("\\n\\tat ", StringComparison.Ordinal) >= 0 || s.IndexOf("\\n    at ", StringComparison.Ordinal) >= 0 || s.IndexOf("\\nCaused by", StringComparison.Ordinal) >= 0))
                s = s.Replace("\\r\\n", "\n").Replace("\\n", "\n").Replace("\\t", "\t");
            return s.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        }

        public static string ShortName(string cls)
        {
            int i = cls.LastIndexOf('.');
            return i >= 0 ? cls.Substring(i + 1) : cls;
        }
    }

    /// <summary>ログの本文 (日時・レベルなどのヘッダーを除いた部分) を取り出す。スレッドごとに生成する。</summary>
    public sealed class MessageBody
    {
        private readonly LevelDetector _levels;
        private readonly JsonDocument _json = new JsonDocument();
        private static readonly Regex Code = new Regex(@"\b(?:WFLY[A-Z]*\d{3,}|JBAS\d{6}|UT\d{6}|ARJUNA\d{6}|IJ\d{6}|HHH\d{6}|JBWEB\d{6}|MSC\d{6}|ISPN\d{6}|RESTEASY\d{6}|ORA-\d{5}|MY-\d{6}|AMQ\d{6}|ELY\d{5}|WELD-\d{6}|EJBCLIENT\d{6}|JBREM\d{6}|JNDI\d{4,})\b", RegexOptions.CultureInvariant | RegexOptions.Compiled, TimeSpan.FromSeconds(1));

        public string Body = "";
        /// <summary>例外の解析に使う文字列 (本文に、JSON の例外フィールドを加えたもの)。</summary>
        public string TraceText = "";
        public string Logger = "";
        public string MessageCode = "";

        public MessageBody(RuleSet rules) { _levels = new LevelDetector(rules); }
        public MessageBody(CompiledLevelDetector compiled) { _levels = new LevelDetector(compiled); }

        public void Extract(LogRecord r)
        {
            string msg = r.Message;
            Logger = "";
            MessageCode = "";
            Body = msg;
            TraceText = msg;
            int s = 0;
            while (s < msg.Length && char.IsWhiteSpace(msg[s])) s++;
            if ((r.Index.Flags & RecFlags.Json) != 0 && _json.TryParseWhole(msg, s))
            {
                _json.ExpandNested();
                string inner = _json.Find("message", "msg", "log", "body", "error", "errormessage", "exceptionmessage", "exceptionexceptionmessage");
                string trace = _json.Find("stacktrace", "exceptionstacktrace", "errorstack", "stack", "thrownextendedstacktrace", "throwable", "excinfo", "exception");
                Logger = _json.Find("loggername", "logger", "name") ?? "";
                if (!string.IsNullOrEmpty(inner)) { HeaderInfo h = _levels.Detect(inner); Body = h.BodyStart > 0 ? inner.Substring(h.BodyStart) : inner; if (Logger.Length == 0) Logger = h.Logger; }
                TraceText = string.IsNullOrEmpty(trace) ? Body : Body + "\n" + trace;
                if (string.IsNullOrEmpty(trace))
                {
                    // JBoss の JSON フォーマッターは例外を入れ子のオブジェクトで出力する。
                    string cls = _json.Find("exceptionexceptiontype", "exceptiontype", "exceptionclass", "errortype", "errorclass");
                    if (!string.IsNullOrEmpty(cls)) TraceText = Body + "\n" + cls + ": " + (_json.Find("exceptionmessage", "errormessage") ?? "");
                }
            }
            else
            {
                HeaderInfo h = _levels.Detect(msg);
                Logger = h.Logger;
                if (h.BodyStart > 0) { Body = msg.Substring(h.BodyStart); TraceText = Body; }
            }
            Match c = Code.Match(Body.Length > 2000 ? Body.Substring(0, 2000) : Body);
            if (c.Success) MessageCode = c.Value;
        }
    }

    #endregion

    #region FilterEngine

    // 重複・日時・検索・除外の適用と件数の集計。
    //
    // 適用順序: 重複の除外 → 日時範囲 → 検索条件 → 除外条件
    // 有効レコード = 重複除外 + 日時範囲外 + 日時不明による対象外 + 検索不一致 + 除外 + 最終表示   (必ず一致する)

    /// <summary>重複候補のうち、分析対象から外す範囲。既定の None は検出のみ。</summary>
    public enum DedupMode { None = 0, ById = 1, AcrossFiles = 2, All = 3 }

    public sealed class ExcludeRule
    {
        public string Name = "";
        /// <summary>contains / equals / startsWith / endsWith / regex / level / stream / expression</summary>
        public string Type = "contains";
        public string Field = "*";
        public string Value = "";
        public bool CaseSensitive;
        public bool Enabled = true;

        public string Describe() { return Describe(null); }

        public string Describe(Masker masker)
        {
            switch (Type)
            {
                case "level": return "ログレベル = " + Value;
                case "stream": return "ログストリーム = " + (masker == null ? Value : masker.Mask(Value));
                case "expression": return "条件式: " + (masker == null ? Value : masker.Mask(Value));
                default: return Term().Describe(masker);
            }
        }

        internal SearchTerm Term()
        {
            SearchTerm t = new SearchTerm();
            t.Field = string.IsNullOrWhiteSpace(Field) ? "*" : Field;
            t.Value = Value;
            t.CaseSensitive = CaseSensitive;
            switch (Type)
            {
                case "contains": t.Mode = MatchMode.Contains; break;
                case "equals": t.Mode = MatchMode.Equal; break;
                case "startsWith": t.Mode = MatchMode.StartsWith; break;
                case "endsWith": t.Mode = MatchMode.EndsWith; break;
                case "regex": t.Mode = MatchMode.Regex; break;
                default: throw new CwlException("FILTER", "除外条件の種類「" + Type + "」は使用できません。");
            }
            return t;
        }
    }

    public sealed class FilterSpec
    {
        public SearchExpression Search;
        /// <summary>開始日時 (UTC)。この時刻を含む。</summary>
        public long? StartUtc;
        /// <summary>終了日時 (UTC)。EndInclusive が true ならこの時刻を含む。</summary>
        public long? EndUtc;
        public bool EndInclusive = true;
        /// <summary>時刻だけの条件 (表示タイムゾーンの 1 日の中の Ticks)。開始 &gt; 終了 なら日をまたぐ時間帯とみなす。</summary>
        public long? TimeOfDayStart;
        public long? TimeOfDayEnd;
        // 日付だけの終了指定は当日の末尾を含める。毎日の時刻条件には元の指定を使う。
        public bool? TimeOfDayEndInclusive;
        public TimeZoneInfo DisplayZone = TimeZoneInfo.Utc;
        /// <summary>日時条件があるとき、日時を解析できなかったレコードも対象に含めるか。</summary>
        public bool IncludeUnknownTime;
        public readonly List<ExcludeRule> Excludes = new List<ExcludeRule>();
        /// <summary>false にすると除外条件をすべて一時的に無効にする。</summary>
        public bool ExcludesEnabled = true;
        public DedupMode Dedup = DedupMode.None;
        public int RegexTimeoutMs = 1000;
        /// <summary>正規表現のタイムアウトがこの回数に達したら処理を中断する。</summary>
        public int MaxRegexTimeouts = 20;
        public int Degree = Math.Max(1, Math.Min(8, Environment.ProcessorCount - 1));

        public bool HasTimeCondition { get { return StartUtc.HasValue || EndUtc.HasValue || TimeOfDayStart.HasValue || TimeOfDayEnd.HasValue; } }

        public static bool InTimeOfDay(long tod, long? start, long? end, bool endInclusive)
        {
            if (!start.HasValue && !end.HasValue) return true;
            long s = start ?? 0;
            if (!end.HasValue) return tod >= s;
            long e = end.Value;
            bool beforeEnd = endInclusive ? tod <= e : tod < e;
            return s <= e ? tod >= s && beforeEnd : tod >= s || beforeEnd;
        }
    }

    public sealed class TermStat
    {
        public SearchTerm Term;
        /// <summary>この条件に一致したレコード数 (複数回出現しても 1 件)。</summary>
        public long Records;
        /// <summary>検索文字列の出現回数。</summary>
        public long Occurrences;
        public long Timeouts;
    }

    public sealed class RuleStat
    {
        public ExcludeRule Rule;
        /// <summary>日時範囲内で、この規則に該当したレコード数 (検索の一致・不一致を問わない)。</summary>
        public long Hits;
        /// <summary>この規則を理由として除外したレコード数。複数の規則に該当した場合は先頭の規則に計上する。</summary>
        public long Applied;
    }

    public sealed class FilterResult
    {
        public FilterSpec Spec;
        public long Valid, Duplicate, OutOfRange, NoTimestamp, InRange, Matched, Unmatched, Excluded, Displayed;
        /// <summary>検索の一致・不一致に関係なく、除外条件に該当した件数。</summary>
        public long ExcludeHits;
        /// <summary>集計の母集団 = 日時範囲内 - 除外条件に該当した件数。</summary>
        public long Population;
        public readonly List<TermStat> Terms = new List<TermStat>();
        public readonly List<RuleStat> Rules = new List<RuleStat>();
        public readonly List<int> TimedOutRecords = new List<int>();
        public long RegexTimeouts;
        public double Seconds;

        /// <summary>検索一致率 = 検索一致件数 ÷ 日時範囲内の件数。</summary>
        public double? MatchRate { get { return InRange == 0 ? (double?)null : (double)Matched / InRange; } }
        /// <summary>件数の整合性。</summary>
        public bool IsConsistent { get { return Valid == Duplicate + OutOfRange + NoTimestamp + Unmatched + Excluded + Displayed && InRange == Matched + Unmatched && Matched == Excluded + Displayed; } }
    }

    public static class FilterEngine
    {
        private const int Batch = 4096;

        /// <summary>タイムアウト回数を全スレッドで共有し、上限に達した時点で処理を中断する。</summary>
        private sealed class TimeoutGuard
        {
            private readonly FilterSpec _spec;
            private int _count;
            public TimeoutGuard(FilterSpec spec) { _spec = spec; }

            public void Hit()
            {
                int n = System.Threading.Interlocked.Increment(ref _count);
                if (n >= _spec.MaxRegexTimeouts)
                    throw new CwlException("REGEX_TIMEOUT", "正規表現の照合が制限時間 (" + _spec.RegexTimeoutMs.ToString(CultureInfo.InvariantCulture) + " ミリ秒) を " + n.ToString(CultureInfo.InvariantCulture)
                        + " 回超えたため中断しました。「(a+)+」のような入れ子の繰り返しを避け、パターンを見直してください。");
            }
        }

        private sealed class Local : IDisposable
        {
            public LogStore.Reader Reader;
            public LogRecord Record;
            public bool NeedIds;
            public bool NeedLine;
            public TermMatcher[] Terms;
            public TermMatcher[] Rules;      // 文字列系の除外規則
            public TermMatcher[][] ExprTerms; // 条件式の除外規則
            public bool[] Hits;
            public DisplayClock Clock;
            private readonly List<TermMatcher> _payload = new List<TermMatcher>();
            private InputFile _file;
            private bool[] _fields;
            public bool NeedsPayload { get { return _payload.Count != 0; } }

            public void Include(TermMatcher term)
            {
                if (!term.RequiresPayload) return;
                _payload.Add(term);
                NeedIds |= term.RequiresIds;
                NeedLine |= term.RequiresLine;
            }

            // 読み込み順に走査するので、列の位置はファイルが変わったときだけ求める。
            public bool[] FieldsFor(InputFile file)
            {
                if (file == _file) return _fields;
                _file = file;
                _fields = new bool[file.ColumnNames.Length];
                foreach (TermMatcher term in _payload)
                {
                    if (!term.SelectFields(file, _fields)) { _fields = null; break; }
                }
                return _fields;
            }

            public void Dispose() { if (Reader != null) Reader.Dispose(); }
        }

        private sealed class Part
        {
            public int From;
            public byte[] Disposition;
            public RecFlags[] Flags;
            public short[] Rule;
            public long[] TermRecords, TermOccurrences, TermTimeouts, RuleHits, RuleApplied;
            public List<int> TimedOut;
        }

        /// <summary>除外条件の書式を確認する。読み込みに時間がかかるため、読み込みの前にも呼び出す。columns が null なら列の有無は調べない。</summary>
        public static void CheckRules(IEnumerable<ExcludeRule> rules, ICollection<string> columns, RuleSet set)
        {
            foreach (ExcludeRule x in rules)
            {
                if (!x.Enabled || string.IsNullOrEmpty(x.Value) || x.Type == "stream") continue;
                LogLevel lv;
                if (x.Type == "level") { if (!Levels.TryParse(x.Value, out lv) && !string.Equals(x.Value, "UNKNOWN", StringComparison.OrdinalIgnoreCase)) throw new CwlException("FILTER", "除外条件のログレベル「" + x.Value + "」は使用できません。"); }
                else if (x.Type == "expression") SearchExpression.Parse(x.Value, x.CaseSensitive, columns, set);
                else if (x.Term().Mode == MatchMode.Regex) SearchExpression.CheckRegex(x.Value);
            }
        }

        public static FilterResult Run(LoadResult load, FilterSpec spec, ProgressState progress)
        {
            if (progress == null) progress = new ProgressState();
            Stopwatch sw = Stopwatch.StartNew();
            LogStore store = load.Store;
            FilterResult r = new FilterResult();
            r.Spec = spec;
            r.Valid = store.Count;
            SearchExpression search = spec.Search;
            if (search != null) foreach (SearchTerm t in search.Terms) { TermStat s = new TermStat(); s.Term = t; r.Terms.Add(s); }

            List<ExcludeRule> rules = new List<ExcludeRule>();
            foreach (ExcludeRule x in spec.Excludes) if (spec.ExcludesEnabled && x.Enabled && !string.IsNullOrEmpty(x.Value)) rules.Add(x);
            if (rules.Count > short.MaxValue - 1) throw new CwlException("FILTER", "除外条件が多すぎます。");
            foreach (ExcludeRule x in rules) { RuleStat s = new RuleStat(); s.Rule = x; r.Rules.Add(s); }
            HashSet<string> columnSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (InputFile f in store.Files) foreach (string c in f.ColumnNames) columnSet.Add(c);
            CheckRules(rules, columnSet, store.Rules);
            SearchExpression[] ruleExpr = new SearchExpression[rules.Count];
            SearchTerm[] ruleTerms = new SearchTerm[rules.Count];
            byte[] ruleLevels = new byte[rules.Count];
            bool needMatcher = search != null;
            for (int i = 0; i < rules.Count; i++)
            {
                ExcludeRule x = rules[i];
                if (x.Type == "level") { LogLevel lv; Levels.TryParse(x.Value, out lv); ruleLevels[i] = (byte)lv; }
                else if (x.Type == "expression")
                {
                    ruleExpr[i] = SearchExpression.Parse(x.Value, x.CaseSensitive, columnSet, store.Rules);
                    needMatcher = true;
                }
                else if (x.Type != "stream")
                {
                    ruleTerms[i] = x.Term();
                    needMatcher = true;
                }
            }

            progress.Begin("検索・除外条件の適用", store.Count);
            List<Local> locals = new List<Local>();
            TimeoutGuard guard = new TimeoutGuard(spec);
            try
            {
                OrderedParallel.Run<int, Local, Part>(Ranges(store.Count, progress), spec.Degree,
                    delegate
                    {
                        // .NET Framework の Regex は内部ランナーのキャッシュ (1 スロット) を持つため、スレッドごとに独立したインスタンスを生成して競合を避ける。
                        Local l = new Local();
                        l.Clock = new DisplayClock(spec.DisplayZone);
                        l.Terms = new TermMatcher[search == null ? 0 : search.Terms.Count];
                        for (int i = 0; i < l.Terms.Length; i++)
                        {
                            l.Terms[i] = new TermMatcher(search.Terms[i], store, spec.RegexTimeoutMs);
                            l.Include(l.Terms[i]);
                        }
                        int maxTerms = l.Terms.Length;
                        l.Rules = new TermMatcher[rules.Count];
                        l.ExprTerms = new TermMatcher[rules.Count][];
                        for (int i = 0; i < rules.Count; i++)
                        {
                            if (ruleExpr[i] != null)
                            {
                                l.ExprTerms[i] = new TermMatcher[ruleExpr[i].Terms.Count];
                                maxTerms = Math.Max(maxTerms, l.ExprTerms[i].Length);
                                for (int k = 0; k < l.ExprTerms[i].Length; k++)
                                {
                                    l.ExprTerms[i][k] = new TermMatcher(ruleExpr[i].Terms[k], store, spec.RegexTimeoutMs);
                                    l.Include(l.ExprTerms[i][k]);
                                }
                            }
                            else if (ruleTerms[i] != null)
                            {
                                l.Rules[i] = new TermMatcher(ruleTerms[i], store, spec.RegexTimeoutMs);
                                l.Include(l.Rules[i]);
                            }
                        }
                        // 検索式と各除外式は順に評価し、式ごとに必要な範囲をすべて上書きする。
                        l.Hits = new bool[maxTerms];
                        if (l.NeedsPayload) { l.Reader = store.OpenReader(); l.Record = new LogRecord(); }
                        else if (needMatcher) l.Record = new LogRecord();
                        lock (locals) locals.Add(l);
                        return l;
                    },
                    delegate(Local l, int from) { return Work(store, spec, search, rules, ruleExpr, ruleLevels, l, from, guard, progress); },
                    delegate(Part p)
                    {
                        for (int i = 0; i < p.Disposition.Length; i++)
                        {
                            RecIndex[] c = store.Index.Chunk(p.From + i);
                            int o = ChunkedArray<RecIndex>.Offset(p.From + i);
                            c[o].Disposition = p.Disposition[i];
                            c[o].ExcludeRule = p.Rule[i];
                            c[o].Flags = (c[o].Flags & ~(RecFlags.Matched | RecFlags.ExcludeHit)) | p.Flags[i];
                            switch ((Disposition)p.Disposition[i])
                            {
                                case Disposition.Duplicate: r.Duplicate++; break;
                                case Disposition.OutOfRange: r.OutOfRange++; break;
                                case Disposition.NoTimestamp: r.NoTimestamp++; break;
                                case Disposition.Unmatched: r.Unmatched++; break;
                                case Disposition.Excluded: r.Excluded++; break;
                                default: r.Displayed++; break;
                            }
                            if ((p.Flags[i] & RecFlags.ExcludeHit) != 0) r.ExcludeHits++;
                        }
                        for (int i = 0; i < p.TermRecords.Length; i++) { r.Terms[i].Records += p.TermRecords[i]; r.Terms[i].Occurrences += p.TermOccurrences[i]; r.Terms[i].Timeouts += p.TermTimeouts[i]; }
                        for (int i = 0; i < p.RuleHits.Length; i++) { r.Rules[i].Hits += p.RuleHits[i]; r.Rules[i].Applied += p.RuleApplied[i]; }
                        if (p.TimedOut != null) { foreach (int s in p.TimedOut) if (r.TimedOutRecords.Count < 1000) r.TimedOutRecords.Add(s); r.RegexTimeouts += p.TimedOut.Count; }
                        progress.Report(p.From + p.Disposition.Length);
                    });
            }
            finally { foreach (Local l in locals) l.Dispose(); }
            r.InRange = r.Valid - r.Duplicate - r.OutOfRange - r.NoTimestamp;
            r.Matched = r.Excluded + r.Displayed;
            r.Population = r.InRange - r.ExcludeHits;
            r.Seconds = sw.Elapsed.TotalSeconds;
            progress.SampleMemory();
            return r;
        }

        private static IEnumerable<int> Ranges(int count, ProgressState progress)
        {
            for (int i = 0; i < count; i += Batch) { progress.ThrowIfCancelled(); yield return i; }
        }

        private static Part Work(LogStore store, FilterSpec spec, SearchExpression search, List<ExcludeRule> rules, SearchExpression[] ruleExpr, byte[] ruleLevels, Local l, int from, TimeoutGuard guard, ProgressState progress)
        {
            int n = Math.Min(Batch, store.Count - from);
            Part p = new Part();
            p.From = from;
            p.Disposition = new byte[n];
            p.Flags = new RecFlags[n];
            p.Rule = new short[n];
            p.TermRecords = new long[l.Terms.Length];
            p.TermOccurrences = new long[l.Terms.Length];
            p.TermTimeouts = new long[l.Terms.Length];
            p.RuleHits = new long[rules.Count];
            p.RuleApplied = new long[rules.Count];
            bool timeCondition = spec.HasTimeCondition;
            for (int i = 0; i < n; i++)
            {
                if ((i & 255) == 0) progress.ThrowIfCancelled();
                RecIndex ix = store.Index[from + i];
                p.Rule[i] = -1;
                if (IsRemovedDuplicate(ix.DupKind, spec.Dedup)) { p.Disposition[i] = (byte)Disposition.Duplicate; continue; }
                if (timeCondition)
                {
                    if (ix.UtcTicks == TimestampParser.Unknown) { if (!spec.IncludeUnknownTime) { p.Disposition[i] = (byte)Disposition.NoTimestamp; continue; } }
                    else if (!InRange(ix.UtcTicks, spec, l.Clock)) { p.Disposition[i] = (byte)Disposition.OutOfRange; continue; }
                }
                LogRecord rec = l.Record;
                if (l.Reader != null) l.Reader.ReadInto(from + i, rec, l.NeedIds, l.NeedLine, l.FieldsFor(store.Files[ix.FileId]));
                else if (rec != null) rec.SetIndex(store, from + i, ix);
                bool matched = true, timedOut = false;
                if (search != null)
                {
                    for (int t = 0; t < l.Terms.Length; t++)
                    {
                        int c = l.Terms[t].Count(rec);
                        if (l.Terms[t].TimedOut) { p.TermTimeouts[t]++; timedOut = true; guard.Hit(); }
                        l.Hits[t] = c > 0;
                        if (c > 0) { p.TermRecords[t]++; p.TermOccurrences[t] += c; }
                    }
                    matched = search.Root.Eval(l.Hits);
                }
                int applied = -1;
                for (int k = 0; k < rules.Count; k++)
                {
                    bool hit;
                    if (rules[k].Type == "level") hit = ix.Level == ruleLevels[k];
                    else if (rules[k].Type == "stream") hit = string.Equals(store.Sources[ix.SourceId].Stream, rules[k].Value, StringComparison.Ordinal);
                    else if (ruleExpr[k] != null)
                    {
                        TermMatcher[] tm = l.ExprTerms[k];
                        bool[] h = l.Hits;
                        for (int t = 0; t < tm.Length; t++) { h[t] = tm[t].Matches(rec); if (tm[t].TimedOut) { timedOut = true; guard.Hit(); } }
                        hit = ruleExpr[k].Root.Eval(h);
                    }
                    else { hit = l.Rules[k].Matches(rec); if (l.Rules[k].TimedOut) { timedOut = true; guard.Hit(); } }
                    if (!hit) continue;
                    p.RuleHits[k]++;
                    if (applied < 0) applied = k;
                }
                if (timedOut) { if (p.TimedOut == null) p.TimedOut = new List<int>(); p.TimedOut.Add(from + i); }
                if (matched) p.Flags[i] |= RecFlags.Matched;
                if (applied >= 0) { p.Flags[i] |= RecFlags.ExcludeHit; p.Rule[i] = (short)applied; }
                if (!matched) p.Disposition[i] = (byte)Disposition.Unmatched;
                else if (applied >= 0) { p.Disposition[i] = (byte)Disposition.Excluded; p.RuleApplied[applied]++; }
                else p.Disposition[i] = (byte)Disposition.Displayed;
            }
            return p;
        }

        public static bool IsRemovedDuplicate(byte dupKind, DedupMode mode)
        {
            switch (mode)
            {
                case DedupMode.ById: return dupKind == 1;
                case DedupMode.AcrossFiles: return dupKind == 1 || dupKind == 2;
                case DedupMode.All: return dupKind != 0;
                default: return false;
            }
        }

        public static bool InRange(long utc, FilterSpec s, DisplayClock clock)
        {
            if (s.StartUtc.HasValue && utc < s.StartUtc.Value) return false;
            if (s.EndUtc.HasValue && (s.EndInclusive ? utc > s.EndUtc.Value : utc >= s.EndUtc.Value)) return false;
            if (!s.TimeOfDayStart.HasValue && !s.TimeOfDayEnd.HasValue) return true;
            long tod = clock.ToLocalTicks(utc) % TimeSpan.TicksPerDay;
            return FilterSpec.InTimeOfDay(tod, s.TimeOfDayStart, s.TimeOfDayEnd, s.TimeOfDayEndInclusive ?? s.EndInclusive);
        }

        /// <summary>集計の母集団に含まれるか (重複除外・日時範囲外・除外該当を除いたもの)。検索の一致・不一致は問わない。</summary>
        public static bool InPopulation(ref RecIndex ix)
        {
            return ix.Disposition != (byte)Disposition.Duplicate && ix.Disposition != (byte)Disposition.OutOfRange && ix.Disposition != (byte)Disposition.NoTimestamp && (ix.Flags & RecFlags.ExcludeHit) == 0;
        }

        /// <summary>一覧表示用に、時刻順の通し番号を取り出す。kind: displayed / excluded / unmatched / outofrange / notime / duplicate / dupcandidate / population / errors / all</summary>
        public static int[] View(LoadResult load, string kind)
        {
            return View(load, kind, int.MaxValue);
        }

        /// <summary>マスキング前の確認など、先頭の一定件数だけが必要な場合に使う。</summary>
        public static int[] View(LoadResult load, string kind, int limit)
        {
            LogStore store = load.Store;
            int[] order = load.Order;
            List<int> v = new List<int>();
            for (int i = 0; i < order.Length && v.Count < limit; i++)
            {
                RecIndex ix = store.Index[order[i]];
                bool take;
                switch (kind)
                {
                    case "displayed": take = ix.Disposition == (byte)Disposition.Displayed; break;
                    case "excluded": take = ix.Disposition == (byte)Disposition.Excluded; break;
                    case "unmatched": take = ix.Disposition == (byte)Disposition.Unmatched; break;
                    case "outofrange": take = ix.Disposition == (byte)Disposition.OutOfRange; break;
                    case "notime": take = ix.UtcTicks == TimestampParser.Unknown; break;
                    case "duplicate": take = ix.Disposition == (byte)Disposition.Duplicate; break;
                    case "dupcandidate": take = ix.DupKind != 0; break;
                    case "population": take = InPopulation(ref ix); break;
                    case "errors": take = InPopulation(ref ix) && Levels.IsError((LogLevel)ix.Level); break;
                    case "all": take = true; break;
                    default: throw new ArgumentException("kind: " + kind);
                }
                if (take) v.Add(order[i]);
            }
            return v.ToArray();
        }
    }

    #endregion

    #region JsonLogParser

    // 軽量 JSON パーサー。入れ子を「a.b.0.c」形式のキーへ平坦化し、値は原文の文字列のまま保持する。
    // JavaScriptSerializer は長い数値の桁を失うため、識別子を扱う本ツールでは使用しない。

    public sealed class JsonField
    {
        public string Key;
        public string Value;
        /// <summary>s=文字列, n=数値, b=真偽, 0=null</summary>
        public char Kind;
    }

    /// <summary>1 件の JSON を平坦化した結果。スレッドごとに使い回す。</summary>
    public sealed class JsonDocument
    {
        private const int MaxDepth = 32;
        private const int MaxFields = 1000;
        private string _s;
        private int _i;
        private readonly StringBuilder _sb = new StringBuilder();
        public readonly List<JsonField> Fields = new List<JsonField>();
        /// <summary>項目数の上限に達し、以降の項目を平坦化しなかった場合に true (原文は保持される)。</summary>
        public bool Truncated;
        /// <summary>直前の TryParse が正常終了した直後の文字位置。</summary>
        public int EndIndex;

        /// <summary>start 位置から始まる JSON オブジェクトを解析する。</summary>
        public bool TryParse(string s, int start)
        {
            Fields.Clear();
            Truncated = false;
            EndIndex = start;
            _s = s;
            _i = start;
            if (s == null) return false;
            SkipWs();
            if (_i >= s.Length || s[_i] != '{') return false;
            if (!Value("", 0)) return false;
            EndIndex = _i;
            return true;
        }

        /// <summary>start 位置から末尾まで (末尾の空白・改行を除く) 全体が 1 つの JSON オブジェクトである場合に true。</summary>
        public bool TryParseWhole(string s, int start)
        {
            if (!TryParse(s, start)) return false;
            SkipWs();
            return _i == s.Length;
        }

        /// <summary>{"log":"{...}"} のように JSON が文字列として入れ子になっている場合、内側も平坦化して先頭へ追加する。</summary>
        public void ExpandNested()
        {
            for (int i = 0; i < Fields.Count && i < 50; i++)
            {
                JsonField f = Fields[i];
                if (f.Kind != 's' || f.Value.Length < 2 || f.Value[0] != '{') continue;
                if (!(NameEquals(f.Key, "log") || NameEquals(f.Key, "message") || NameEquals(f.Key, "msg"))) continue;
                JsonDocument inner = new JsonDocument();
                if (!inner.TryParseWhole(f.Value, 0)) continue;
                Fields.InsertRange(0, inner.Fields); // 内側のフィールドを優先して参照する
                return;
            }
        }

        /// <summary>大文字・小文字、記号 (_ - . @) の違いを無視してキーを探す。先に見つかったものを返す。</summary>
        public string Find(params string[] normalizedNames)
        {
            for (int n = 0; n < normalizedNames.Length; n++)
            {
                for (int i = 0; i < Fields.Count; i++)
                {
                    JsonField f = Fields[i];
                    if (f.Kind != '0' && NameEquals(f.Key, normalizedNames[n])) return f.Value;
                }
            }
            return null;
        }

        public JsonField FindField(string normalizedName)
        {
            for (int i = 0; i < Fields.Count; i++) if (Fields[i].Kind != '0' && NameEquals(Fields[i].Key, normalizedName)) return Fields[i];
            return null;
        }

        /// <summary>記号を除き小文字化した名前 (normalized) と一致するか。</summary>
        public static bool NameEquals(string key, string normalized)
        {
            int j = 0;
            for (int i = 0; i < key.Length; i++)
            {
                char c = key[i];
                if (c == '_' || c == '-' || c == '.' || c == '@' || c == ' ') continue;
                if (c >= 'A' && c <= 'Z') c = (char)(c + 32);
                if (j >= normalized.Length || normalized[j] != c) return false;
                j++;
            }
            return j == normalized.Length;
        }

        public static string NormalizeName(string key)
        {
            StringBuilder sb = new StringBuilder(key.Length);
            for (int i = 0; i < key.Length; i++)
            {
                char c = key[i];
                if (c == '_' || c == '-' || c == '.' || c == '@' || c == ' ') continue;
                sb.Append(char.ToLowerInvariant(c));
            }
            return sb.ToString();
        }

        private void SkipWs()
        {
            while (_i < _s.Length)
            {
                char c = _s[_i];
                if (c != ' ' && c != '\t' && c != '\r' && c != '\n') return;
                _i++;
            }
        }

        private void Emit(string key, string value, char kind)
        {
            if (Fields.Count >= MaxFields) { Truncated = true; return; }
            JsonField f = new JsonField();
            f.Key = key;
            f.Value = value;
            f.Kind = kind;
            Fields.Add(f);
        }

        private bool Value(string path, int depth)
        {
            SkipWs();
            if (_i >= _s.Length || depth > MaxDepth) return false;
            char c = _s[_i];
            if (c == '{') return Obj(path, depth);
            if (c == '[') return Arr(path, depth);
            if (c == '"')
            {
                string v;
                if (!Str(out v)) return false;
                Emit(path, v, 's');
                return true;
            }
            int st = _i;
            while (_i < _s.Length)
            {
                c = _s[_i];
                if (c == ',' || c == '}' || c == ']' || c == ' ' || c == '\t' || c == '\r' || c == '\n') break;
                _i++;
            }
            string lit = _s.Substring(st, _i - st);
            if (lit == "true" || lit == "false") { Emit(path, lit, 'b'); return true; }
            if (lit == "null") { Emit(path, "", '0'); return true; }
            double d;
            if (lit.Length > 0 && (lit[0] == '-' || (lit[0] >= '0' && lit[0] <= '9')) && double.TryParse(lit, NumberStyles.Float, CultureInfo.InvariantCulture, out d)) { Emit(path, lit, 'n'); return true; }
            return false;
        }

        private bool Obj(string path, int depth)
        {
            _i++;
            SkipWs();
            if (_i < _s.Length && _s[_i] == '}') { _i++; return true; }
            while (true)
            {
                SkipWs();
                if (_i >= _s.Length || _s[_i] != '"') return false;
                string k;
                if (!Str(out k)) return false;
                SkipWs();
                if (_i >= _s.Length || _s[_i] != ':') return false;
                _i++;
                if (!Value(path.Length == 0 ? k : path + "." + k, depth + 1)) return false;
                SkipWs();
                if (_i >= _s.Length) return false;
                char c = _s[_i++];
                if (c == ',') continue;
                return c == '}';
            }
        }

        private bool Arr(string path, int depth)
        {
            _i++;
            SkipWs();
            if (_i < _s.Length && _s[_i] == ']') { _i++; return true; }
            int n = 0;
            while (true)
            {
                if (!Value(path + "." + n.ToString(CultureInfo.InvariantCulture), depth + 1)) return false;
                n++;
                SkipWs();
                if (_i >= _s.Length) return false;
                char c = _s[_i++];
                if (c == ',') continue;
                return c == ']';
            }
        }

        private bool Str(out string value)
        {
            value = null;
            int st = ++_i;
            while (_i < _s.Length && _s[_i] != '"' && _s[_i] != '\\') _i++;
            if (_i >= _s.Length) return false;
            if (_s[_i] == '"') { value = _s.Substring(st, _i - st); _i++; return true; }
            _sb.Length = 0;
            _sb.Append(_s, st, _i - st);
            while (_i < _s.Length)
            {
                char c = _s[_i++];
                if (c == '"') { value = _sb.ToString(); return true; }
                if (c != '\\') { _sb.Append(c); continue; }
                if (_i >= _s.Length) return false;
                c = _s[_i++];
                switch (c)
                {
                    case 'n': _sb.Append('\n'); break;
                    case 'r': _sb.Append('\r'); break;
                    case 't': _sb.Append('\t'); break;
                    case 'b': _sb.Append('\b'); break;
                    case 'f': _sb.Append('\f'); break;
                    case '"': case '\\': case '/': _sb.Append(c); break;
                    case 'u':
                        int code;
                        if (_i + 4 > _s.Length || !int.TryParse(_s.Substring(_i, 4), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out code)) return false;
                        _sb.Append((char)code);
                        _i += 4;
                        break;
                    default: return false;
                }
            }
            return false;
        }
    }

    #endregion

    #region JsonTree

    // 設定ファイル・実行記録用の JSON 読み書き。
    // ConvertFrom-Json は PowerShell のバージョンによって日時文字列の扱いが異なるため、同じ結果になる独自実装を使う。

    public static class JsonTree
    {
        /// <summary>オブジェクトは Dictionary&lt;string, object&gt; (キーの大文字・小文字を区別しない)、配列は object[]、数値は long または double で返す。</summary>
        public static object Parse(string text, string source)
        {
            Reader r = new Reader(text ?? "", source);
            object v = r.Value(0);
            r.End();
            return v;
        }

        private sealed class Reader
        {
            private readonly string _s;
            private readonly string _src;
            private int _i;
            public Reader(string s, string src) { _s = s.Length > 0 && s[0] == '\uFEFF' ? s.Substring(1) : s; _src = src; }

            private CwlException Error(string why)
            {
                int line = 1, col = 1;
                for (int k = 0; k < _i && k < _s.Length; k++) { if (_s[k] == '\n') { line++; col = 1; } else col++; }
                return new CwlException("CONFIG", "設定ファイル「" + _src + "」の " + line + " 行 " + col + " 文字目: " + why);
            }

            private void Ws() { while (_i < _s.Length && (_s[_i] == ' ' || _s[_i] == '\t' || _s[_i] == '\r' || _s[_i] == '\n')) _i++; }
            public void End() { Ws(); if (_i < _s.Length) throw Error("JSON の終わりの後に余分な文字があります"); }

            public object Value(int depth)
            {
                if (depth > 64) throw Error("入れ子が深すぎます");
                Ws();
                if (_i >= _s.Length) throw Error("値がありません");
                char c = _s[_i];
                if (c == '{')
                {
                    Dictionary<string, object> d = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
                    _i++;
                    Ws();
                    if (_i < _s.Length && _s[_i] == '}') { _i++; return d; }
                    while (true)
                    {
                        Ws();
                        if (_i >= _s.Length || _s[_i] != '"') throw Error("項目名 (\"...\") が必要です");
                        string k = Str();
                        Ws();
                        if (_i >= _s.Length || _s[_i] != ':') throw Error("「:」が必要です");
                        _i++;
                        if (d.ContainsKey(k)) throw Error("項目「" + k + "」が重複しています");
                        d[k] = Value(depth + 1);
                        Ws();
                        if (_i < _s.Length && _s[_i] == ',') { _i++; continue; }
                        if (_i < _s.Length && _s[_i] == '}') { _i++; return d; }
                        throw Error("「,」または「}」が必要です");
                    }
                }
                if (c == '[')
                {
                    List<object> l = new List<object>();
                    _i++;
                    Ws();
                    if (_i < _s.Length && _s[_i] == ']') { _i++; return l.ToArray(); }
                    while (true)
                    {
                        l.Add(Value(depth + 1));
                        Ws();
                        if (_i < _s.Length && _s[_i] == ',') { _i++; continue; }
                        if (_i < _s.Length && _s[_i] == ']') { _i++; return l.ToArray(); }
                        throw Error("「,」または「]」が必要です");
                    }
                }
                if (c == '"') return Str();
                int st = _i;
                while (_i < _s.Length && ",]}\r\n\t ".IndexOf(_s[_i]) < 0) _i++;
                string t = _s.Substring(st, _i - st);
                if (t == "true") return true;
                if (t == "false") return false;
                if (t == "null") return null;
                long n;
                if (long.TryParse(t, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out n)) return n;
                double f;
                if (double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out f)) return f;
                _i = st;
                throw Error("値「" + Text.Ellipsis(t, 20) + "」を解釈できません");
            }

            private string Str()
            {
                StringBuilder sb = new StringBuilder();
                _i++;
                while (_i < _s.Length)
                {
                    char c = _s[_i++];
                    if (c == '"') return sb.ToString();
                    if (c != '\\') { if (c < ' ') throw Error("文字列の中に改行などの制御文字があります"); sb.Append(c); continue; }
                    if (_i >= _s.Length) break;
                    c = _s[_i++];
                    switch (c)
                    {
                        case 'n': sb.Append('\n'); break;
                        case 'r': sb.Append('\r'); break;
                        case 't': sb.Append('\t'); break;
                        case 'b': sb.Append('\b'); break;
                        case 'f': sb.Append('\f'); break;
                        case '"': case '\\': case '/': sb.Append(c); break;
                        case 'u':
                            int code;
                            if (_i + 4 > _s.Length || !int.TryParse(_s.Substring(_i, 4), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out code)) throw Error("\\u の指定が正しくありません");
                            sb.Append((char)code);
                            _i += 4;
                            break;
                        default: throw Error("「\\" + c + "」は使用できません。円記号自体は「\\\\」と書きます (Windows のパスなど)");
                    }
                }
                throw Error("文字列が閉じられていません");
            }
        }

        public static string Write(object value)
        {
            StringBuilder sb = new StringBuilder();
            Put(sb, value, 0);
            return sb.ToString();
        }

        private static void Put(StringBuilder sb, object v, int indent)
        {
            // PowerShell から渡された値は PSObject に包まれていることがある。
            if (v != null && v.GetType().FullName == "System.Management.Automation.PSObject") v = v.GetType().GetProperty("BaseObject").GetValue(v, null);
            if (v == null) { sb.Append("null"); return; }
            if (v is string || v is char) { Quote(sb, v.ToString()); return; }
            if (v is bool) { sb.Append((bool)v ? "true" : "false"); return; }
            if (v is double || v is float)
            {
                double d = Convert.ToDouble(v, CultureInfo.InvariantCulture);
                sb.Append(double.IsNaN(d) || double.IsInfinity(d) ? "null" : d.ToString("R", CultureInfo.InvariantCulture));
                return;
            }
            if (v is DateTime) { Quote(sb, ((DateTime)v).ToString("o", CultureInfo.InvariantCulture)); return; }
            if (v is Enum) { Quote(sb, v.ToString()); return; }
            IDictionary map = v as IDictionary;
            if (map != null)
            {
                if (map.Count == 0) { sb.Append("{}"); return; }
                sb.Append("{\n");
                bool first = true;
                foreach (object k in map.Keys)
                {
                    if (!first) sb.Append(",\n");
                    first = false;
                    sb.Append(' ', (indent + 1) * 2);
                    Quote(sb, k.ToString());
                    sb.Append(": ");
                    Put(sb, map[k], indent + 1);
                }
                sb.Append('\n').Append(' ', indent * 2).Append('}');
                return;
            }
            IEnumerable list = v as IEnumerable;
            if (list != null)
            {
                bool any = false;
                foreach (object x in list)
                {
                    sb.Append(any ? ",\n" : "[\n");
                    any = true;
                    sb.Append(' ', (indent + 1) * 2);
                    Put(sb, x, indent + 1);
                }
                if (!any) { sb.Append("[]"); return; }
                sb.Append('\n').Append(' ', indent * 2).Append(']');
                return;
            }
            IFormattable f = v as IFormattable;
            if (f != null && v.GetType().IsPrimitive || v is decimal) { sb.Append(((IFormattable)v).ToString(null, CultureInfo.InvariantCulture)); return; }
            Quote(sb, v.ToString());
        }

        private static void Quote(StringBuilder sb, string s)
        {
            sb.Append('"');
            foreach (char c in s)
            {
                switch (c)
                {
                    case '"': sb.Append("\\\""); break;
                    case '\\': sb.Append("\\\\"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\t': sb.Append("\\t"); break;
                    default: if (c < ' ' || c == '\u2028' || c == '\u2029') sb.Append("\\u").Append(((int)c).ToString("x4", CultureInfo.InvariantCulture)); else sb.Append(c); break;
                }
            }
            sb.Append('"');
        }
    }

    #endregion

    #region Loader

    // CSV の読み込み処理全体。読み取りと保存は 1 スレッドで順番に、レコードの解釈だけを並列に行う。

    public sealed class LoadOptions
    {
        public readonly List<InputFileSpec> Files = new List<InputFileSpec>();
        public RuleSet Rules = new RuleSet();
        public TimeZoneInfo InputTimeZone = TimeZoneInfo.Utc;
        /// <summary>入力タイムゾーンが利用者の指定ではなく既定値であることを示す。</summary>
        public bool InputTimeZoneAssumed = true;
        public string TempDirectory = Path.Combine(Path.GetTempPath(), "CwlAnalysisTool");
        public int Degree = Math.Max(1, Math.Min(8, Environment.ProcessorCount - 1));
        public int MaxRecordChars = 4 * 1024 * 1024;
        /// <summary>列数がヘッダーと異なるレコードの扱い: error=解析不能とする / lenient=補完して警告とする</summary>
        public string FieldCountPolicy = "error";
        public readonly Dictionary<string, string[]> ColumnAliases = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);
        public int SampleRecords = 500;
        public int MaxWarnings = 5000;
        public int MaxAggregateRows = 1000000;
    }

    public sealed class LoadResult : IDisposable
    {
        public LogStore Store;
        public LoadOptions Options;
        /// <summary>時刻順に並べた通し番号。</summary>
        public int[] Order = new int[0];
        public double Seconds;
        public long TotalRecords, ValidRecords, ErrorRecords, AggregateRows;
        public long TimestampFailures, WithoutZone, RegexTimeouts;
        public long DuplicateById, DuplicateAcrossFiles, RepeatInFile;
        // 全ログ・除外ログの列は、検索や集計から外れたレコードの値も含めて決める。
        public bool[] HasId;
        public bool HasHttpStatus;
        public int IngestionMetric = -1;

        public bool HasAggregates { get { foreach (InputFile f in Store.Files) if (f.IsAggregated && f.FatalError.Length == 0) return true; return false; } }
        public int FailedFiles { get { int n = 0; foreach (InputFile f in Store.Files) if (f.FatalError.Length > 0) n++; return n; } }
        public void Dispose() { if (Store != null) Store.Dispose(); }
    }

    public static class Loader
    {
        private const int BatchRecords = 1000;
        private const int BatchChars = 1 << 20;

        /// <summary>1 ファイルの形式を素早く調べる (GUI のファイル追加時に使用)。先頭 1MB の標本に基づく。</summary>
        public static InputFile Inspect(InputFileSpec spec, LoadOptions options)
        {
            InputFile f = NewFile(spec, 0);
            if (f.FatalError.Length > 0) return f;
            try
            {
                f.Probe = FileProbe.Sample(spec.Path, 1 << 20);
                DetectFormat(f, options);
            }
            catch (Exception ex) { if (!IsFileProblem(ex)) throw; f.FatalError = Describe(ex); }
            return f;
        }

        private static InputFile NewFile(InputFileSpec spec, int id)
        {
            InputFile f = new InputFile();
            f.Id = id;
            f.Spec = spec;
            f.Format = new FormatInfo();
            try
            {
                f.Path = Path.GetFullPath(spec.Path);
                f.Name = Path.GetFileName(f.Path);
            }
            catch (Exception ex)
            {
                if (!(ex is ArgumentException) && !IsFileProblem(ex)) throw;
                f.Path = spec.Path ?? "";
                f.Name = f.Path;
                f.FatalError = "ファイルのパスが不正です。";
            }
            f.Label = string.IsNullOrWhiteSpace(spec.Label) ? f.Name : spec.Label.Trim();
            return f;
        }

        private static bool IsFileProblem(Exception ex) { return ex is IOException || ex is UnauthorizedAccessException || ex is CwlException || ex is NotSupportedException || ex is System.Security.SecurityException; }

        private static string Describe(Exception ex)
        {
            if (ex is FileNotFoundException || ex is DirectoryNotFoundException) return "ファイルが見つかりません。";
            if (ex is UnauthorizedAccessException) return "ファイルを読み取る権限がありません。";
            if (ex is PathTooLongException) return "ファイルのパスが長すぎます。";
            return ex.Message;
        }

        private static void DetectFormat(InputFile f, LoadOptions o)
        {
            string enc = f.Spec.Encoding;
            f.EncodingOverridden = !string.IsNullOrWhiteSpace(enc) && !string.Equals(enc, "auto", StringComparison.OrdinalIgnoreCase);
            if (f.EncodingOverridden)
            {
                Encoding resolved = FileProbe.GetEncoding(enc);
                string canonical = CanonicalEncodingName(resolved, enc);
                f.Probe.EncodingName = canonical;
                f.Probe.EncodingLabel = FileProbe.LabelOf(canonical, f.Probe.BomLength > 0);
                f.Probe.EncodingBasis = "利用者が指定";
                f.Probe.EncodingConfidence = "指定";
            }
            if (f.Probe.Size == 0)
            {
                f.Format.IsEmptyFile = true;
                f.Format.PatternName = "空ファイル";
                f.Format.Reasons.Add("ファイルサイズが 0 バイトです");
                f.Warnings.Add("空ファイルのため、分析対象のレコードはありません。");
                return;
            }
            string delim = string.Equals(f.Spec.Delimiter, "auto", StringComparison.OrdinalIgnoreCase) ? null : f.Spec.Delimiter;
            f.Format = CsvFormatDetector.Detect(f.Path, FileProbe.GetEncoding(f.Probe.EncodingName), delim, f.Spec.HasHeader, o.ColumnAliases, o.SampleRecords, f.Spec.EpochUnit, f.Spec.TimestampFormat);
            foreach (string w in f.Format.Warnings) f.Warnings.Add(w);
            ApplyMapping(f);
        }

        private static string CanonicalEncodingName(Encoding enc, string raw)
        {
            switch (enc.CodePage)
            {
                case 65001: return "utf-8";
                case 1200: return "utf-16le";
                case 1201: return "utf-16be";
                case 932: return "cp932";
                default: return raw.Trim().ToLowerInvariant();
            }
        }

        private static void ApplyMapping(InputFile f)
        {
            ColumnInfo[] cols = f.Format.Columns;
            f.ColumnNames = new string[cols.Length];
            for (int i = 0; i < cols.Length; i++) f.ColumnNames[i] = cols[i].Name;
            foreach (KeyValuePair<string, string> m in f.Spec.Mapping)
            {
                string role = null;
                foreach (string r in Roles.All) if (string.Equals(r, m.Key, StringComparison.OrdinalIgnoreCase)) role = r;
                if (role == null)
                {
                    string all = string.Join(", ", Roles.All);
                    throw new CwlException("MAPPING", "列マッピングの項目名「" + m.Key + "」は使用できません。使用できる項目: " + all);
                }
                if (m.Value == null) continue;
                int target = -1;
                if (m.Value.Length > 0)
                {
                    target = f.FindColumn(m.Value);
                    // 書式の指定などでヘッダーなしに変わると、列名は「列1」などになる。1 行目を見出しとみなしていたときの列名でも、同じ位置の列を指せるようにする。
                    if (target < 0)
                        foreach (ColumnInfo c in CsvFormatDetector.BuildColumns(f.Format.FirstRow, null, true))
                            if (string.Equals(c.Name, m.Value, StringComparison.OrdinalIgnoreCase)) target = c.Index;
                    if (target < 0) throw new CwlException("MAPPING", "列「" + m.Value + "」が見つかりません (" + f.Name + ")。");
                }
                f.MappingOverridden = true;
                for (int i = 0; i < cols.Length; i++) if (cols[i].Role == role) cols[i].Role = "";
                if (target >= 0) cols[target].Role = role;
            }
            foreach (KeyValuePair<string, string> m in f.Spec.MetricColumns)
                if (f.FindColumn(m.Key) < 0) throw new CwlException("MAPPING", "分析対象の数値列「" + m.Key + "」が見つかりません (" + f.Name + ")。");

            string kind = (f.Spec.Kind ?? "auto").ToLowerInvariant();
            if (kind != "" && kind != "auto" && kind != "log" && kind != "aggregate") throw new CwlException("MAPPING", "データ種別「" + f.Spec.Kind + "」は指定できません (auto / log / aggregate)。");
            f.IsAggregated = kind == "aggregate" || (kind != "log" && f.Format.IsAggregated);
            if (kind == "aggregate" && !f.Format.IsAggregated)
            {
                for (int i = 0; i < cols.Length; i++)
                {
                    string k = CsvFormatDetector.ClassifyAggregate(cols[i].Name);
                    if (k.Length == 0) k = cols[i].Role == Roles.Timestamp ? "timebin" : (!CsvFormatDetector.IsIdentifier(cols[i]) && cols[i].NonEmpty > 0 && cols[i].Numeric == cols[i].NonEmpty ? "unknown" : "key");
                    cols[i].AggKind = k;
                }
                f.Format.IsAggregated = true;
            }
            f.ColTimestamp = f.Format.RoleIndex(Roles.Timestamp);
            f.ColMessage = f.Format.RoleIndex(Roles.Message);
            f.ColLevel = f.Format.RoleIndex(Roles.Level);
            f.ColGroup = f.Format.RoleIndex(Roles.LogGroup);
            f.ColStream = f.Format.RoleIndex(Roles.LogStream);
            f.ColIngestion = f.Format.RoleIndex(Roles.Ingestion);
            f.ColEventId = f.Format.RoleIndex(Roles.EventId);
            f.ColPtr = f.Format.RoleIndex(Roles.Ptr);
            f.ColContainer = f.Format.RoleIndex(Roles.Container);
            f.ColTask = f.Format.RoleIndex(Roles.Task);
            f.ColThread = f.Format.RoleIndex(Roles.Thread);
            f.ColHttpStatus = f.Format.RoleIndex(Roles.HttpStatus);
        }

        public static LoadResult Load(LoadOptions options, ProgressState progress)
        {
            if (options.Files.Count == 0) throw new CwlException("INPUT", "入力ファイルが指定されていません。");
            if (options.Files.Count > 60000) throw new CwlException("INPUT", "入力ファイルが多すぎます (上限 60,000 件)。");
            if (progress == null) progress = new ProgressState();
            Stopwatch sw = Stopwatch.StartNew();
            LoadResult result = new LoadResult();
            result.Options = options;
            RuleSet rules = BuildRules(options, result);
            result.HasId = new bool[rules.IdRules.Count];
            rules.Validate();

            long bytes = 0;
            foreach (InputFileSpec s in options.Files) { try { bytes += new FileInfo(s.Path).Length; } catch (Exception ex) { if (!IsFileProblem(ex) && !(ex is ArgumentException)) throw; } }
            EnsureTempSpace(options.TempDirectory, bytes);

            LogStore store = new LogStore(options.TempDirectory, rules);
            result.Store = store;
            bool ok = false;
            try
            {
                store.LevelBasis.AddRange(LevelDetector.BasisNames(rules));
                CompiledEnricherRules compiled = new CompiledEnricherRules(rules);
                progress.Begin("ファイルの確認 (ハッシュ計算・文字コード判定)", bytes);
                for (int i = 0; i < options.Files.Count; i++)
                {
                    InputFileSpec spec = options.Files[i];
                    if (spec.InputTimeZone == null)
                    {
                        spec.InputTimeZone = options.InputTimeZone;
                        spec.InputTimeZoneAssumed = options.InputTimeZoneAssumed;
                    }
                    InputFile f = NewFile(spec, i);
                    store.Files.Add(f);
                    progress.Detail = f.Name;
                    if (f.FatalError.Length > 0) continue;
                    try { f.Probe = FileProbe.Full(f.Path, progress); DetectFormat(f, options); }
                    catch (Exception ex) { if (!IsFileProblem(ex)) throw; f.FatalError = Describe(ex); }
                }

                HashCollector hashes = new HashCollector(store.Files.Exists(f => f.ColEventId >= 0 || f.ColPtr >= 0));
                progress.Begin("CSV の読み込みと解析", bytes);
                foreach (InputFile f in store.Files)
                {
                    progress.ThrowIfCancelled();
                    if (f.FatalError.Length > 0 || f.Format.IsEmptyFile) continue;
                    progress.Detail = f.Name;
                    Stopwatch fw = Stopwatch.StartNew();
                    long before = progress.Done;
                    try
                    {
                        if (f.IsAggregated) LoadAggregate(f, store, options, progress);
                        else LoadLogs(f, store, options, compiled, hashes, result, progress);
                        VerifyUnchanged(f);
                    }
                    catch (Exception ex)
                    {
                        if (!IsFileProblem(ex)) throw;
                        f.FatalError = "読み込みの途中で失敗しました: " + Describe(ex);
                    }
                    f.LoadSeconds = fw.Elapsed.TotalSeconds;
                    progress.Report(before + f.Probe.Size);
                    progress.SampleMemory();
                }
                store.Flush();
                foreach (InputFile f in store.Files)
                {
                    if (f.IsAggregated) { result.AggregateRows += f.ValidRecords; result.ErrorRecords += f.ErrorRecords; result.TotalRecords += f.ErrorRecords; continue; }
                    result.TotalRecords += f.TotalRecords;
                    result.ValidRecords += f.ValidRecords;
                    result.ErrorRecords += f.ErrorRecords;
                    result.TimestampFailures += f.TimestampFailures;
                    result.WithoutZone += f.TimestampWithoutZone;
                }
                progress.Begin("時刻順の並べ替えと重複候補の検出", 0);
                result.Order = store.SortByTime();
                progress.ThrowIfCancelled();
                hashes.Mark(store, result);
                progress.SampleMemory();
                ok = true;
            }
            finally { if (!ok) store.Dispose(); }
            result.Seconds = sw.Elapsed.TotalSeconds;
            return result;
        }

        private static RuleSet BuildRules(LoadOptions o, LoadResult result)
        {
            RuleSet r = new RuleSet();
            r.LevelRules.AddRange(o.Rules.LevelRules);
            r.IdRules.AddRange(o.Rules.IdRules);
            r.Metrics.AddRange(o.Rules.Metrics);
            r.Presets.AddRange(o.Rules.Presets);
            r.StreamPatterns.AddRange(o.Rules.StreamPatterns);
            r.ContinuationPattern = o.Rules.ContinuationPattern;
            r.ParseEmbeddedJson = o.Rules.ParseEmbeddedJson;
            r.RegexTimeoutMs = o.Rules.RegexTimeoutMs;
            Dictionary<string, bool> added = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
            foreach (InputFileSpec s in o.Files)
            {
                foreach (KeyValuePair<string, string> c in s.MetricColumns)
                {
                    if (added.ContainsKey(c.Key)) continue;
                    added[c.Key] = true;
                    double f;
                    MetricRule m = new MetricRule();
                    m.Id = "column:" + c.Key;
                    m.Name = c.Key;
                    m.Category = "利用者指定の数値列";
                    m.IsTime = TimeUnits.TryFactor(c.Value, out f);
                    m.Unit = m.IsTime ? "ms" : (c.Value ?? "");
                    m.Hints = new[] { "\u0000" }; // 本文からは抽出しない
                    r.Metrics.Add(m);
                }
            }
            MetricRule ing = new MetricRule();
            ing.Id = "ingestionDelay";
            ing.Name = "ログ取り込み遅延";
            ing.Category = "取り込み";
            ing.Hints = new[] { "\u0000" };
            result.IngestionMetric = r.Metrics.Count;
            r.Metrics.Add(ing);
            return r;
        }

        private static void EnsureTempSpace(string dir, long inputBytes)
        {
            try
            {
                Directory.CreateDirectory(dir);
                string root = Path.GetPathRoot(Path.GetFullPath(dir));
                if (root.StartsWith(@"\\", StringComparison.Ordinal)) return;
                long free = new DriveInfo(root).AvailableFreeSpace;
                long need = (long)(inputBytes * 1.6) + (64L << 20);
                if (free < need)
                    throw new CwlException("DISK", "一時ファイル用の空き容量が不足しています。必要量の目安 " + (need >> 20).ToString("#,##0", CultureInfo.InvariantCulture) + " MB に対し、空き " + (free >> 20).ToString("#,##0", CultureInfo.InvariantCulture) + " MB (" + dir + ")。設定 performance.tempDirectory で別のドライブを指定できます。");
            }
            catch (ArgumentException) { }
        }

        private static void VerifyUnchanged(InputFile f)
        {
            FileInfo now = new FileInfo(f.Path);
            if (now.Length != f.Probe.Size || now.LastWriteTimeUtc != f.Probe.LastWriteUtc)
                f.Warnings.Add("読み込みの途中でファイルが変更されました。記録したハッシュ値と分析内容が一致しない可能性があります。");
        }

        private static string ShapeHint(string firstField)
        {
            string shape = CsvParser.ShapeOf(firstField, 10);
            int digits = 0;
            foreach (char c in shape) if (c == '9') digits++;
            return digits >= 4 ? shape : null; // 数字を含まない列は行頭の手掛かりにならない
        }

        private static string DescribeCsvError(CsvStatus s)
        {
            switch (s)
            {
                case CsvStatus.StrayAfterQuote: return "閉じ引用符の直後に区切り文字以外の文字があります (引用符のエスケープ漏れの可能性)";
                case CsvStatus.UnclosedQuote: return "引用符が閉じられていません (ファイルの途中切れ、または引用符のエスケープ漏れの可能性)";
                case CsvStatus.TooLong: return "1 レコードの上限文字数を超えました (引用符の閉じ忘れの可能性)";
                default: return "";
            }
        }

        /// <summary>CSV を読み、正常なレコードを順に返す。不正なレコードは原文とともに記録する。</summary>
        private static IEnumerable<RawRecord> ReadRecords(InputFile f, LogStore store, LoadOptions o)
        {
            FileInfo now = new FileInfo(f.Path);
            if (now.Length != f.Probe.Size) f.Warnings.Add("ハッシュ計算後にファイルサイズが変化しました。");
            using (CsvParser p = new CsvParser(FileProbe.OpenText(f.Path, FileProbe.GetEncoding(f.Probe.EncodingName)), f.Format.Delimiter, '"', o.MaxRecordChars))
            {
                List<string> fields = new List<string>();
                int columns = f.Format.Columns.Length;
                bool header = f.Format.HasHeader;
                bool lenient = string.Equals(o.FieldCountPolicy, "lenient", StringComparison.OrdinalIgnoreCase);
                long no = 0, repeated = 0;
                string[] head = null;
                if (columns > 0 && f.Format.Columns[0].Sample.Length > 0) p.RecordStartShape = ShapeHint(f.Format.Columns[0].Sample);
                while (p.Read(fields))
                {
                    if (p.Status == CsvStatus.Blank || (p.Status == CsvStatus.Ok && columns > 1 && fields.Count == 1 && string.IsNullOrWhiteSpace(fields[0]))) { f.BlankLines++; continue; }
                    if (header && p.Status == CsvStatus.Ok) { header = false; head = fields.ToArray(); continue; }
                    // 「copy *.csv all.csv」のように複数の CSV を連結したファイルでは、途中に見出し行が現れる。ログとして数えず、位置を記録する。
                    if (head != null && p.Status == CsvStatus.Ok && fields.Count == head.Length && SameRow(fields, head))
                    {
                        repeated++;
                        AddIssue(store, f, o, false, "見出し行の繰り返し", "見出しと同じ内容の行です。複数の CSV を連結したものとみなし、ログとして数えていません", p.RecordLine, p.RecordEndLine, 0, p.GetRawText());
                        continue;
                    }
                    no++;
                    if (no > int.MaxValue - 1) throw new CwlException("INPUT", "1 ファイルのレコード数が上限 (約 21 億件) を超えました。");
                    f.TotalRecords++;
                    if (p.Status != CsvStatus.Ok)
                    {
                        AddIssue(store, f, o, true, "CSV 書式エラー", DescribeCsvError(p.Status), p.RecordLine, p.RecordEndLine, no, p.GetRawText());
                        GuardErrors(f);
                        continue;
                    }
                    if (fields.Count != columns)
                    {
                        string why = "列数がヘッダーと一致しません (期待 " + columns + " 列、実際 " + fields.Count + " 列)";
                        if (!lenient)
                        {
                            AddIssue(store, f, o, true, "列数不一致", why, p.RecordLine, p.RecordEndLine, no, p.GetRawText());
                            GuardErrors(f);
                            continue;
                        }
                        AddIssue(store, f, o, false, "列数不一致 (補完)", why + "。不足は空文字で補い、超過分は最終列に連結しました", p.RecordLine, p.RecordEndLine, no, p.GetRawText());
                        while (fields.Count < columns) fields.Add("");
                        if (fields.Count > columns)
                        {
                            string tail = string.Join(f.Format.Delimiter.ToString(), fields.GetRange(columns - 1, fields.Count - columns + 1).ToArray());
                            fields.RemoveRange(columns - 1, fields.Count - columns + 1);
                            fields.Add(tail);
                        }
                    }
                    if (p.RecordStartShape == null) p.RecordStartShape = ShapeHint(fields[0]) ?? "";
                    RawRecord r;
                    r.RecordNo = (int)no;
                    r.LineNo = p.RecordLine;
                    r.Fields = fields.ToArray();
                    yield return r;
                }
                if (repeated > 0) f.Warnings.Add("見出しと同じ内容の行が " + Text.N0(repeated) + " 行ありました。複数の CSV を連結したファイルとみなし、ログとして数えていません。");
                f.PhysicalLines = p.CurrentLine - 1;
                if (f.Probe.Size > 0 && !EndsWithNewline(f)) f.PhysicalLines++;
                f.QuoteInsideUnquoted = p.QuoteInsideUnquoted;
                if (f.QuoteInsideUnquoted > 0) f.Warnings.Add("引用符で囲まれていない項目の途中に引用符が " + Text.N0(f.QuoteInsideUnquoted) + " 個ありました。原文のまま読み込んでいます。");
            }
        }

        private static bool SameRow(List<string> fields, string[] head)
        {
            for (int i = 0; i < head.Length; i++) if (!string.Equals(fields[i].Trim(), head[i].Trim(), StringComparison.Ordinal)) return false;
            return true;
        }

        private static bool EndsWithNewline(InputFile f)
        {
            using (FileStream fs = new FileStream(f.Path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            {
                int n = (int)Math.Min(4, fs.Length);
                fs.Seek(-n, SeekOrigin.End);
                byte[] b = new byte[n];
                int got = fs.Read(b, 0, n);
                if (got <= 0) return false;
                int cp = FileProbe.GetEncoding(f.Probe.EncodingName).CodePage;
                if (cp == 1200) return got >= 2 && b[got - 1] == 0 && (b[got - 2] == 0x0A || b[got - 2] == 0x0D);
                if (cp == 1201) return got >= 2 && b[got - 2] == 0 && (b[got - 1] == 0x0A || b[got - 1] == 0x0D);
                return b[got - 1] == 0x0A || b[got - 1] == 0x0D;
            }
        }

        private static void GuardErrors(InputFile f)
        {
            if (f.ErrorRecords >= 200000 && f.ErrorRecords * 2 > f.TotalRecords)
                throw new CwlException("INPUT", "解析できないレコードが半数を超えたため中断しました (" + Text.N0(f.ErrorRecords) + " 件)。区切り文字・文字コード・ヘッダーの設定を確認してください。");
        }

        private static void AddIssue(LogStore store, InputFile f, LoadOptions o, bool isError, string kind, string reason, long from, long to, long recordNo, string raw)
        {
            if (isError) f.ErrorRecords++;
            else if (store.RecordedWarnings >= o.MaxWarnings) { store.SuppressedWarnings++; return; }
            ParseIssue i = new ParseIssue();
            i.FileId = f.Id;
            i.IsError = isError;
            i.Kind = kind;
            i.Reason = reason;
            i.LineFrom = from;
            i.LineTo = to;
            i.RecordNo = recordNo;
            if (raw != null) store.AppendRaw(i, raw);
            store.Issues.Add(i);
            if (!isError) store.RecordedWarnings++;
        }

        private static IEnumerable<List<RawRecord>> Batches(IEnumerable<RawRecord> source, ProgressState progress, InputFile f)
        {
            List<RawRecord> b = new List<RawRecord>(BatchRecords);
            long chars = 0, total = 0;
            double bytesPerChar = f.Probe.EncodingName.StartsWith("utf-16", StringComparison.Ordinal) ? 2 : 1.05;
            long start = progress.Done;
            foreach (RawRecord r in source)
            {
                b.Add(r);
                for (int i = 0; i < r.Fields.Length; i++) chars += r.Fields[i].Length + 1;
                if (b.Count >= BatchRecords || chars >= BatchChars)
                {
                    progress.ThrowIfCancelled();
                    yield return b;
                    total += chars;
                    progress.Report(start + (long)Math.Min(f.Probe.Size, total * bytesPerChar));
                    b = new List<RawRecord>(BatchRecords);
                    chars = 0;
                }
            }
            if (b.Count > 0) yield return b;
        }

        private sealed class ParsedBatch
        {
            public ParsedRecord[] Records;
            public byte[] Payload;
            public int[] Offsets;
            public int[] Lengths;
        }

        private static void LoadLogs(InputFile f, LogStore store, LoadOptions o, CompiledEnricherRules compiled, HashCollector hashes, LoadResult result, ProgressState progress)
        {
            int batchNo = 0;
            OrderedParallel.Run<List<RawRecord>, RecordEnricher, ParsedBatch>(
                Batches(ReadRecords(f, store, o), progress, f), o.Degree,
                delegate { RecordEnricher e = new RecordEnricher(compiled); e.IngestionMetric = (ushort)result.IngestionMetric; return e; },
                delegate(RecordEnricher e, List<RawRecord> batch)
                {
                    e.Bind(f);
                    int count = batch.Count;
                    ParsedRecord[] r = new ParsedRecord[count];
                    int[] offsets = new int[count];
                    int[] lengths = new int[count];
                    byte[] payload = new byte[Math.Max(4096, count * 256)];
                    int pos = 0;
                    for (int i = 0; i < count; i++)
                    {
                        ParsedRecord pr = e.Enrich(batch[i]);
                        r[i] = pr;
                        int start = pos;
                        LogStore.SerializeRecordInto(ref payload, ref pos, pr.Raw.Fields, pr.Ids, pr.Raw.LineNo);
                        offsets[i] = start;
                        lengths[i] = pos - start;
                    }
                    long amb = e.TakeAmbiguousLocalTimes();
                    if (amb > 0) System.Threading.Interlocked.Add(ref f.AmbiguousLocalTimes, amb);
                    ParsedBatch pb = new ParsedBatch();
                    pb.Records = r;
                    pb.Payload = payload;
                    pb.Offsets = offsets;
                    pb.Lengths = lengths;
                    return pb;
                },
                delegate(ParsedBatch pb)
                {
                    ParsedRecord[] batch = pb.Records;
                    byte[] payload = pb.Payload;
                    int[] offsets = pb.Offsets;
                    int[] lengths = pb.Lengths;
                    for (int i = 0; i < batch.Length; i++)
                    {
                        ParsedRecord p = batch[i];
                        RecIndex ix = p.Index;
                        ix.SourceId = store.AddSource(p.Group, p.Stream, p.Container, p.Task, p.SourceBasis);
                        ix.ThreadId = store.Threads.Add(p.Thread);
                        int seq = store.AppendSerialized(ref ix, payload, offsets[i], lengths[i]);
                        hashes.Add(p);
                        if (ix.HttpStatus > 0) result.HasHttpStatus = true;
                        if (p.Ids != null)
                            for (int k = 0; k < p.Ids.Length; k++) if (!string.IsNullOrEmpty(p.Ids[k])) result.HasId[k] = true;
                        if (p.Metrics != null)
                        {
                            for (int k = 0; k < p.Metrics.Count; k++) { MetricPoint m = p.Metrics[k]; m.Seq = seq; store.MetricPoints.Add(m); }
                        }
                        f.ValidRecords++;
                        LogLevel lv = (LogLevel)ix.Level;
                        if (Levels.IsError(lv)) f.ErrorLevelRecords++;
                        else if (Levels.IsWarn(lv)) f.WarnLevelRecords++;
                        if ((ix.Flags & RecFlags.MultiLine) != 0) f.MultiLineRecords++;
                        if ((ix.Flags & (RecFlags.Json | RecFlags.EmbeddedJson)) != 0) f.JsonRecords++;
                        if ((ix.Flags & RecFlags.Replacement) != 0) f.ReplacementRecords++;
                        if (p.RegexTimeouts > 0) result.RegexTimeouts += p.RegexTimeouts;
                        if (ix.UtcTicks == TimestampParser.Unknown)
                        {
                            if (f.ColTimestamp >= 0)
                            {
                                f.TimestampFailures++;
                                AddIssue(store, f, o, false, "日時解析失敗", (p.TimeError ?? "日時を解析できません") + "。時系列分析の対象外とし、その他の分析には含めています", p.Raw.LineNo, p.Raw.LineNo, p.Raw.RecordNo,
                                    Text.Left(p.Raw.Fields.Length > f.ColTimestamp ? p.Raw.Fields[f.ColTimestamp] : "", 200));
                            }
                            continue;
                        }
                        f.ObserveTime(ix.UtcTicks, p.TimeKind);
                    }
                    if ((++batchNo & 31) == 0) progress.SampleMemory();
                });
            if (f.ReplacementRecords > 0) f.Warnings.Add("文字コードの変換で置き換えられた文字 (U+FFFD) を含むレコードが " + Text.N0(f.ReplacementRecords) + " 件あります。文字コードの指定を確認してください。");
            if (f.AmbiguousLocalTimes > 0) f.Warnings.Add("夏時間の切り替えにより 2 通りに解釈できる日時が " + Text.N0(f.AmbiguousLocalTimes) + " 件あり、標準時として解釈しました。");
            if (f.Format.HeaderOnly && f.TotalRecords == 0 && !f.Warnings.Contains("ヘッダーのみで、データのレコードがありません。")) f.Warnings.Add("ヘッダーのみで、データのレコードがありません。");
        }

        private static void LoadAggregate(InputFile f, LogStore store, LoadOptions o, ProgressState progress)
        {
            AggregateTable t = new AggregateTable();
            t.Columns = f.Format.Columns;
            TimestampParser tp = new TimestampParser(f.Spec.InputTimeZone, f.Spec.EpochUnit, f.Spec.TimestampFormat);
            int timeCol = -1;
            for (int i = 0; i < t.Columns.Length; i++) if (t.Columns[i].AggKind == "timebin") { timeCol = i; break; }
            foreach (RawRecord r in ReadRecords(f, store, o))
            {
                if (t.Rows.Count >= o.MaxAggregateRows) throw new CwlException("INPUT", "集計結果 CSV の行数が上限 (" + Text.N0(o.MaxAggregateRows) + " 行) を超えました。");
                if ((t.Rows.Count & 1023) == 0) progress.ThrowIfCancelled();
                long ticks = TimestampParser.Unknown;
                if (timeCol >= 0)
                {
                    TsKind k; string why;
                    if (tp.TryParse(r.Fields[timeCol], out ticks, out k, out why))
                    {
                        f.ObserveTime(ticks, k);
                    }
                    else
                    {
                        ticks = TimestampParser.Unknown;
                        f.TimestampFailures++;
                        AddIssue(store, f, o, false, "日時解析失敗", why, r.LineNo, r.LineNo, r.RecordNo, Text.Left(r.Fields[timeCol], 200));
                    }
                }
                t.Rows.Add(r.Fields);
                t.Ticks.Add(ticks);
                f.ValidRecords++;
            }
            t.Finish();
            f.Aggregate = t;
            f.Warnings.Add("集計結果の CSV です。各行は集計済みの区間であり、ログ件数・エラー件数・パーセンタイルの算出対象には含めません。");
        }

        /// <summary>重複候補の検出。既定では印を付けるだけで、分析対象からは外さない。</summary>
        private sealed class HashCollector
        {
            private readonly ChunkedArray<ulong> _ca = new ChunkedArray<ulong>();
            private readonly ChunkedArray<ulong> _cb = new ChunkedArray<ulong>();
            private readonly ChunkedArray<ulong> _ia = new ChunkedArray<ulong>();
            private readonly ChunkedArray<ulong> _ib = new ChunkedArray<ulong>();
            private readonly ChunkedArray<byte> _kind = new ChunkedArray<byte>();
            private readonly bool _hasIdColumns;
            private int _withId;

            // 識別子の列がどのファイルにもなければ、1 件あたり 17 バイトの作業領域を省ける。
            public HashCollector(bool hasIdColumns) { _hasIdColumns = hasIdColumns; }

            public void Add(ParsedRecord p)
            {
                _ca.Add(p.ContentHash.A);
                _cb.Add(p.ContentHash.B);
                if (!_hasIdColumns) return;
                _ia.Add(p.IdHash.A);
                _ib.Add(p.IdHash.B);
                _kind.Add(p.IdHashKind);
                if (p.IdHashKind != 0) _withId++;
            }

            public void Mark(LogStore store, LoadResult result)
            {
                BySecond byIdB = new BySecond(_ib);
                // 1. イベント ID / @ptr の一致
                if (_withId > 1)
                {
                    ulong[] idKeys = new ulong[_withId];
                    int[] idSeqs = new int[_withId];
                    int w = 0;
                    for (int i = 0; i < _kind.Count; i++) if (_kind[i] != 0) { idKeys[w] = _ia[i]; idSeqs[w++] = i; }
                    Array.Sort(idKeys, idSeqs);
                    int a = 0;
                    while (a < w)
                    {
                        int z = a + 1;
                        while (z < w && idKeys[z] == idKeys[a]) z++;
                        if (z - a > 1)
                        {
                            // 前半 64 ビットが同じ組の中に、後半が異なるハッシュが混ざることがある。後半ごとに束ねないと、別の値の重複を取りこぼす。
                            Array.Sort(idSeqs, a, z - a, byIdB);
                            for (int i = a; i < z; )
                            {
                                int j = i + 1;
                                while (j < z && _ib[idSeqs[j]] == _ib[idSeqs[i]]) j++;
                                for (int k = i + 1; k < j; k++) { SetDup(store, idSeqs[k], 1); result.DuplicateById++; }
                                i = j;
                            }
                        }
                        a = z;
                    }
                }

                // 2. 内容 (ロググループ・ストリーム・時刻・メッセージ) の一致
                int n = _ca.Count;
                ulong[] keys = new ulong[n];
                int[] seqs = new int[n];
                for (int i = 0; i < n; i++) { keys[i] = _ca[i]; seqs[i] = i; }
                Array.Sort(keys, seqs);
                BySecond byContentB = new BySecond(_cb);
                List<int> group = new List<int>();
                int s = 0;
                while (s < n)
                {
                    int e = s + 1;
                    while (e < n && keys[e] == keys[s]) e++;
                    if (e - s > 1)
                    {
                        Array.Sort(seqs, s, e - s, byContentB);
                        for (int i = s; i < e;)
                        {
                            int j = i + 1;
                            while (j < e && _cb[seqs[j]] == _cb[seqs[i]]) j++;
                            group.Clear();
                            for (int k = i; k < j; k++) if (store.Index[seqs[k]].DupKind == 0) group.Add(seqs[k]);
                            if (group.Count > 1) MarkContentGroup(store, group, result);
                            i = j;
                        }
                    }
                    s = e;
                }
            }

            private void MarkContentGroup(LogStore store, List<int> group, LoadResult result)
            {
                // 同一内容の組は読み込み順なので、同じファイルのレコードは連続する。
                // ID の有無にかかわらずファイルごとに数え、異なる ID のイベントは必ず残す。
                int keep = -1, largest = 0, identified = 0;
                for (int i = 0; i < group.Count; )
                {
                    int file = store.Index[group[i]].FileId;
                    int start = i;
                    do
                    {
                        if (_hasIdColumns && _kind[group[i]] != 0) identified++;
                        i++;
                    } while (i < group.Count && store.Index[group[i]].FileId == file);
                    if (i - start > largest) { keep = file; largest = i - start; }
                }

                // 最大件数に足りない分だけ、最も多いファイルの ID なしの行で補う。
                int remaining = largest - identified;
                foreach (int seq in group)
                {
                    if (_hasIdColumns && _kind[seq] != 0) continue;
                    if (store.Index[seq].FileId != keep || remaining <= 0)
                    {
                        SetDup(store, seq, 2);
                        result.DuplicateAcrossFiles++;
                        continue;
                    }
                    bool first = remaining == largest;
                    remaining--;
                    if (first) continue; // ID がない組では先頭の 1 件を残す
                    RecIndex[] c = store.Index.Chunk(seq);
                    int o = ChunkedArray<RecIndex>.Offset(seq);
                    c[o].DupKind = 3;
                    c[o].Flags |= RecFlags.SameFileRepeat;
                    result.RepeatInFile++;
                }
            }

            /// <summary>ハッシュの後半 64 ビット、同じなら読み込み順 (通し番号) で並べる。</summary>
            private sealed class BySecond : IComparer<int>
            {
                private readonly ChunkedArray<ulong> _b;
                public BySecond(ChunkedArray<ulong> b) { _b = b; }
                public int Compare(int x, int y)
                {
                    int c = _b[x].CompareTo(_b[y]);
                    return c != 0 ? c : x.CompareTo(y);
                }
            }

            private static void SetDup(LogStore store, int seq, byte kind)
            {
                RecIndex[] c = store.Index.Chunk(seq);
                int o = ChunkedArray<RecIndex>.Offset(seq);
                c[o].DupKind = kind;
                c[o].Flags |= RecFlags.Duplicate;
            }
        }
    }

    #endregion

    #region LogNormalizer

    // エラーメッセージの正規化。可変部分を置き換え、同じ種類のエラーをまとめるためのキーを作る。

    public sealed class NormalizationRule
    {
        public string Id = "";
        public string Name = "";
        public string Pattern = "";
        public string Replacement = "";
        public bool IgnoreCase;
        public bool Enabled = true;
    }

    public sealed class NormalizationRuleSet
    {
        /// <summary>置き換えの対象にしない箇所 (HTTP ステータス、SQL エラーコード、JBoss のメッセージコードなど)。</summary>
        public readonly List<string> Protect = new List<string>();
        public readonly List<NormalizationRule> Rules = new List<NormalizationRule>();

        public void Validate()
        {
            foreach (string p in Protect) Check(p, "保護パターン");
            foreach (NormalizationRule r in Rules) Check(r.Pattern, "正規化規則「" + r.Name + "」");
        }

        private static void Check(string p, string what)
        {
            try { new Regex(p); }
            catch (ArgumentException ex) { throw new CwlException("CONFIG", what + " の正規表現が不正です: " + ex.Message, ex); }
        }
    }

    /// <summary>正規化規則の事前定義 (不変)。正規表現は初回使用時に 1 度だけコンパイルして複数スレッドで共有する。</summary>
    public sealed class CompiledNormalizationRules
    {
        internal sealed class Entry
        {
            public string Pattern;
            public RegexOptions Options;
            public string Replacement;
            public bool NeedsDigit;
            public char RequiredChar;
            public string RequiredLiteral;
            public bool LiteralIgnoreCase;
            public Regex Compiled;
        }

        private readonly object _compileLock = new object();
        internal readonly List<string> Protect = new List<string>();
        private readonly Regex[] _protectCompiled;
        internal readonly List<Entry> Rules = new List<Entry>();
        internal readonly TimeSpan Timeout;

        public CompiledNormalizationRules(NormalizationRuleSet set, int timeoutMs)
        {
            Timeout = TimeSpan.FromMilliseconds(timeoutMs);
            foreach (string p in set.Protect) Protect.Add(p);
            _protectCompiled = new Regex[Protect.Count];
            foreach (NormalizationRule r in set.Rules)
            {
                if (!r.Enabled) continue;
                Entry e = new Entry();
                e.Pattern = r.Pattern;
                e.Options = RegexOptions.CultureInvariant | RegexOptions.Compiled | (r.IgnoreCase ? RegexOptions.IgnoreCase : RegexOptions.None);
                e.Replacement = r.Replacement;
                AssignFastFilter(e, r);
                Rules.Add(e);
            }
        }

        internal Regex GetProtectRegex(int i)
        {
            Regex r = System.Threading.Volatile.Read(ref _protectCompiled[i]);
            if (r != null) return r;
            lock (_compileLock)
            {
                r = _protectCompiled[i];
                if (r == null) { r = new Regex(Protect[i], RegexOptions.CultureInvariant | RegexOptions.Compiled, Timeout); System.Threading.Volatile.Write(ref _protectCompiled[i], r); }
                return r;
            }
        }

        internal Regex GetRuleRegex(Entry e)
        {
            Regex r = System.Threading.Volatile.Read(ref e.Compiled);
            if (r != null) return r;
            lock (_compileLock)
            {
                r = e.Compiled;
                if (r == null) { r = new Regex(e.Pattern, e.Options, Timeout); System.Threading.Volatile.Write(ref e.Compiled, r); }
                return r;
            }
        }

        // 既定の正規化規則とパターンが一致する場合に限り、明らかに該当しない行を O(n) の軽量判定で省く。
        private static void AssignFastFilter(Entry e, NormalizationRule r)
        {
            string p = r.Pattern;
            if (p.IndexOf(@"\d", StringComparison.Ordinal) >= 0 && p.IndexOf('|') < 0 && p.IndexOf('?') < 0) e.NeedsDigit = true;
            switch (r.Id)
            {
                case "datetime": case "date": if (p.StartsWith(@"\b\d{4}[-/]", StringComparison.Ordinal)) e.NeedsDigit = true; break;
                case "time": if (p.StartsWith(@"\b\d{2}:", StringComparison.Ordinal)) { e.NeedsDigit = true; e.RequiredChar = ':'; } break;
                case "requestId": if (p.Contains("req")) { e.RequiredLiteral = "req"; e.LiteralIgnoreCase = true; } break;
                case "traceId": if (p.Contains("trace")) { e.RequiredLiteral = "trace"; e.LiteralIgnoreCase = true; } break;
                case "xray": if (p.StartsWith(@"\b1-[0-9a-f]{8}-", StringComparison.Ordinal)) e.RequiredLiteral = "1-"; break;
                case "spanId": if (p.Contains("span")) { e.RequiredLiteral = "span"; e.LiteralIgnoreCase = true; } break;
                case "correlationId": if (p.Contains("correlation")) { e.RequiredLiteral = "correlation"; e.LiteralIgnoreCase = true; } break;
                case "sessionId": if (p.Contains("session")) { e.RequiredLiteral = "session"; e.LiteralIgnoreCase = true; } break;
                case "uuid": if (p.Contains("[0-9a-f]{8}-")) e.RequiredChar = '-'; break;
                case "ipHost": if (p.StartsWith(@"\bip-", StringComparison.Ordinal)) { e.RequiredLiteral = "ip-"; e.NeedsDigit = true; } break;
                case "ipv4": if (p.Contains(@"\d{1,3}\.")) { e.RequiredChar = '.'; e.NeedsDigit = true; } break;
                case "ephemeralPort": if (p.StartsWith("(?<=<IP>):", StringComparison.Ordinal)) e.RequiredLiteral = "<IP>:"; break;
                case "ipv6": if (p.Contains(":")) e.RequiredChar = ':'; break;
                case "address": if (p.StartsWith(@"\b0x", StringComparison.Ordinal)) e.RequiredLiteral = "0x"; break;
                case "identityHash": if (p.Contains("@[0-9a-f]")) e.RequiredChar = '@'; break;
                case "duration": case "size": case "longNumber": if (p.Contains(@"\d")) e.NeedsDigit = true; break;
                case "threadNumber": if (p.Contains("-)\\d+")) { e.RequiredChar = '-'; e.NeedsDigit = true; } break;
                case "pathId": if (p.StartsWith("(?<=/)", StringComparison.Ordinal)) { e.RequiredChar = '/'; e.NeedsDigit = true; } break;
                case "hex": if (p.Contains("[0-9a-f]{16,}")) e.NeedsDigit = true; break;
            }
        }
    }

    /// <summary>スレッドごとに 1 つ生成して使用する。</summary>
    public sealed class LogNormalizer
    {
        private const char Open = '\uE000', Close = '\uE001';
        private readonly CompiledNormalizationRules _compiled;
        private readonly Dictionary<string, string> _cache = new Dictionary<string, string>(StringComparer.Ordinal);
        private readonly List<string> _saved = new List<string>();
        private readonly MatchEvaluator _save;
        public int Timeouts;

        public LogNormalizer(NormalizationRuleSet set, int timeoutMs) : this(new CompiledNormalizationRules(set, timeoutMs)) { }

        public LogNormalizer(CompiledNormalizationRules compiled)
        {
            _compiled = compiled;
            _save = Save;
        }

        private string Save(Match m)
        {
            _saved.Add(m.Value);
            return Open.ToString() + (char)('\uE100' + _saved.Count - 1) + Close;
        }

        public string Normalize(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            string r;
            if (_cache.TryGetValue(text, out r)) return r;
            r = Compute(text);
            if (_cache.Count >= 20000) _cache.Clear();
            if (text.Length <= 4096) _cache[text] = r;
            return r;
        }

        private static bool HasDigit(string s)
        {
            for (int i = 0; i < s.Length; i++) if (s[i] >= '0' && s[i] <= '9') return true;
            return false;
        }

        private string Compute(string text)
        {
            string s = text;
            _saved.Clear();
            bool hasDigit = HasDigit(s);
            try
            {
                if (s.IndexOf(Open) < 0)
                {
                    int pn = _compiled.Protect.Count;
                    for (int i = 0; i < pn && _saved.Count < 1000; i++) s = _compiled.GetProtectRegex(i).Replace(s, _save);
                }
                List<CompiledNormalizationRules.Entry> rules = _compiled.Rules;
                for (int i = 0; i < rules.Count; i++)
                {
                    CompiledNormalizationRules.Entry k = rules[i];
                    if (k.NeedsDigit && !hasDigit) continue;
                    if (k.RequiredChar != '\0' && s.IndexOf(k.RequiredChar) < 0) continue;
                    if (k.RequiredLiteral != null && s.IndexOf(k.RequiredLiteral, k.LiteralIgnoreCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal) < 0) continue;
                    s = _compiled.GetRuleRegex(k).Replace(s, k.Replacement);
                }
            }
            catch (RegexMatchTimeoutException) { Timeouts++; }
            // 後から保護した範囲が、先に保護した範囲を含むことがあるため、逆順に戻す。
            for (int i = _saved.Count - 1; i >= 0; i--) s = s.Replace(Open.ToString() + (char)('\uE100' + i) + Close, _saved[i]);
            return s.Trim();
        }
    }

    #endregion

    #region LogStore

    // 読み込んだレコードの保存領域。
    // 本文は一時ファイルに置き、メモリには 1 件あたり数十バイトの索引だけを保持する (大量ログ対策)。

    [Flags]
    public enum RecFlags
    {
        None = 0,
        MultiLine = 1,
        Json = 2,
        EmbeddedJson = 4,
        /// <summary>例外クラス名を含む。</summary>
        HasException = 8,
        /// <summary>スタックトレースの行 (at ...) を含む。</summary>
        HasStack = 16,
        /// <summary>前のレコードの続きと思われる行 (at ... / Caused by など) で始まる。</summary>
        Continuation = 32,
        /// <summary>文字コード変換で置換文字 U+FFFD が含まれる。</summary>
        Replacement = 64,
        /// <summary>タイムゾーン情報のない日時を、入力タイムゾーンの指定で解釈した。</summary>
        ZoneAssumed = 128,
        LongMessage = 256,
        /// <summary>同一ファイル内に同じ内容のレコードがある (正当な繰り返しの可能性)。</summary>
        SameFileRepeat = 512,
        /// <summary>重複候補。</summary>
        Duplicate = 1024,
        /// <summary>検索条件に一致した。</summary>
        Matched = 2048,
        /// <summary>除外条件に該当した (検索の一致・不一致に関係なく判定)。</summary>
        ExcludeHit = 4096,
        /// <summary>HTTP アクセスログの形式 (メソッド・パス・ステータス) を持つ。</summary>
        AccessLog = 8192,
        HasIds = 16384
    }

    /// <summary>フィルタ後のレコードの扱い。1 レコードは必ずいずれか 1 つに分類される。</summary>
    public enum Disposition : byte { Displayed = 0, Unmatched = 1, Excluded = 2, OutOfRange = 3, NoTimestamp = 4, Duplicate = 5 }

    public struct RecIndex
    {
        public long UtcTicks;
        public long Offset;
        public ulong PresetMask;
        public int Length;
        public int RecordNo;
        public int SourceId;
        public int ThreadId;
        public RecFlags Flags;
        public ushort FileId;
        public short HttpStatus;
        public short ExcludeRule;
        public byte Level;
        public byte LevelBasis;
        public byte Disposition;
        /// <summary>重複候補の根拠: 0=なし, 1=イベントID/ポインター一致, 2=別ファイル間で内容一致, 3=同一ファイル内で内容一致</summary>
        public byte DupKind;
    }

    /// <summary>ログの出所 (ロググループ・ストリーム・コンテナ・タスク)。</summary>
    public sealed class SourceInfo
    {
        public int Id;
        public string Group = "";
        public string Stream = "";
        public string Container = "";
        public string Task = "";
        /// <summary>コンテナ名・タスク ID の根拠 (列 / ストリーム名の書式)。</summary>
        public string Basis = "";
        public string Label { get { return Stream.Length > 0 ? Stream : (Task.Length > 0 ? Task : (Container.Length > 0 ? Container : "(ストリーム情報なし)")); } }
    }

    /// <summary>入力ファイルごとの設定 (GUI / CLI から指定)。null は自動判定。</summary>
    public sealed class InputFileSpec
    {
        public string Path;
        public string Label;
        public string Encoding;
        public string Delimiter;
        public string HasHeader;
        /// <summary>auto / log / aggregate</summary>
        public string Kind;
        /// <summary>役割 → 列名。値が空文字なら「割り当てなし」。</summary>
        public readonly Dictionary<string, string> Mapping = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        /// <summary>利用者が指定した分析対象の数値列: 列名 → 単位 (ms / s / us / ns / 空 = 換算しない)。</summary>
        public readonly Dictionary<string, string> MetricColumns = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        public TimeZoneInfo InputTimeZone;
        public bool InputTimeZoneAssumed;
        public string TimestampFormat;
        public EpochUnit EpochUnit = EpochUnit.Auto;
    }

    /// <summary>入力ファイル 1 つ分の読み込み結果と証跡情報。</summary>
    public sealed class InputFile
    {
        public int Id;
        public InputFileSpec Spec;
        public string Path;
        public string Name;
        public string Label;
        public FileProbe Probe;
        public FormatInfo Format;
        public bool EncodingOverridden;
        public bool MappingOverridden;
        public bool IsAggregated;
        public AggregateTable Aggregate;
        /// <summary>読み込めなかった場合の理由。空なら正常。</summary>
        public string FatalError = "";

        // 列の割り当て (-1 = なし)
        public int ColTimestamp = -1, ColMessage = -1, ColLevel = -1, ColGroup = -1, ColStream = -1, ColIngestion = -1, ColEventId = -1, ColPtr = -1,
            ColContainer = -1, ColTask = -1, ColThread = -1, ColHttpStatus = -1;
        public string[] ColumnNames = new string[0];

        // 件数。TotalRecords = ValidRecords + ErrorRecords が常に成り立つ。
        public long TotalRecords;
        public long ValidRecords;
        public long ErrorRecords;
        public long BlankLines;
        public long PhysicalLines;
        public long TimestampFailures;
        public long TimestampWithZone;
        public long TimestampWithoutZone;
        public long TimestampEpoch;
        public long AmbiguousLocalTimes;
        public long ErrorLevelRecords;
        public long WarnLevelRecords;
        public long MultiLineRecords;
        public long JsonRecords;
        public long ReplacementRecords;
        public long QuoteInsideUnquoted;
        public long MinTicks = long.MaxValue;
        public long MaxTicks = long.MinValue;
        public long AscendingPairs;
        public long DescendingPairs;
        public long EqualPairs;
        public double LoadSeconds;
        public readonly List<string> Warnings = new List<string>();

        private long _previousTime = TimestampParser.Unknown;

        internal void ObserveTime(long ticks, TsKind kind)
        {
            if (kind == TsKind.WithZone) TimestampWithZone++;
            else if (kind == TsKind.WithoutZone) TimestampWithoutZone++;
            else TimestampEpoch++;
            if (ticks < MinTicks) MinTicks = ticks;
            if (ticks > MaxTicks) MaxTicks = ticks;
            if (_previousTime != TimestampParser.Unknown)
            {
                if (ticks > _previousTime) AscendingPairs++;
                else if (ticks < _previousTime) DescendingPairs++;
                else EqualPairs++;
            }
            _previousTime = ticks;
        }

        public string OrderLabel
        {
            get
            {
                if (AscendingPairs == 0 && DescendingPairs == 0 && EqualPairs == 0) return "-";
                if (DescendingPairs == 0 && AscendingPairs == 0) return "同一時刻のみ";
                if (DescendingPairs == 0) return "昇順";
                if (AscendingPairs == 0) return "降順";
                return "混在";
            }
        }

        /// <summary>表示・検索に使うメッセージ。メッセージ列がない場合は「列名=値」を連結する。</summary>
        public string MessageOf(string[] fields) { return MessageOf(fields, null); }

        internal string MessageOf(string[] fields, Masker masker)
        {
            if (ColMessage >= 0) return ColMessage < fields.Length ? fields[ColMessage] : "";
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < fields.Length; i++)
            {
                if (i == ColTimestamp || i == ColPtr || fields[i].Length == 0) continue;
                string name = i < ColumnNames.Length ? ColumnNames[i] : "列" + (i + 1).ToString(CultureInfo.InvariantCulture);
                // 連結すると値に含まれる空白を項目の境界と区別できない。提出用の本文には機密列を含めない。
                if (masker != null && masker.IsSensitiveName(name)) continue;
                if (sb.Length > 0) sb.Append(' ');
                sb.Append(name).Append('=').Append(fields[i]);
            }
            return sb.ToString();
        }

        public int FindColumn(string name)
        {
            for (int i = 0; i < ColumnNames.Length; i++) if (string.Equals(ColumnNames[i], name, StringComparison.OrdinalIgnoreCase)) return i;
            for (int i = 0; i < Format.Columns.Length; i++) if (string.Equals(Format.Columns[i].Original, name, StringComparison.OrdinalIgnoreCase)) return i;
            return -1;
        }
    }

    /// <summary>解析できなかったレコード、または警告。</summary>
    public sealed class ParseIssue
    {
        public int FileId;
        /// <summary>true=解析不能 (分析対象外)、false=警告 (分析対象に含む)</summary>
        public bool IsError;
        public string Kind = "";
        public string Reason = "";
        public long LineFrom;
        public long LineTo;
        /// <summary>データレコードの通し番号 (1 始まり)。特定できない場合は 0。</summary>
        public long RecordNo;
        /// <summary>原文 (一時ファイル上の位置)。</summary>
        public long RawOffset;
        public int RawBytes;
        public int RawChars;
    }

    /// <summary>性能指標の測定値 1 つ。</summary>
    public struct MetricPoint
    {
        public int Seq;
        public ushort Metric;
        /// <summary>単位を仮定した値かどうか。</summary>
        public bool UnitAssumed;
        public double Value;
    }

    /// <summary>1 レコードの読み取り用ビュー。</summary>
    public sealed class LogRecord
    {
        public int Seq;
        public RecIndex Index;
        public InputFile File;
        public string[] Fields;
        /// <summary>識別子 (RuleSet.IdRules と同じ並び)。値がない場合は空文字。</summary>
        public string[] Ids;
        public long LineNo;
        public SourceInfo Source;
        public string Thread = "";
        private string _message;

        internal void SetIndex(LogStore store, int seq, RecIndex ix)
        {
            Seq = seq;
            Index = ix;
            File = store.Files[ix.FileId];
            Source = store.Sources[ix.SourceId];
            Thread = store.Threads[ix.ThreadId];
            _message = null;
        }

        public string Message { get { if (_message == null) _message = File.MessageOf(Fields); return _message; } }
        public LogLevel Level { get { return (LogLevel)Index.Level; } }
        public string TimestampText { get { return File.ColTimestamp >= 0 && File.ColTimestamp < Fields.Length ? Fields[File.ColTimestamp] : ""; } }
        public bool HasTime { get { return Index.UtcTicks != TimestampParser.Unknown; } }
    }

    /// <summary>レコードの追記と読み出し。追記は 1 スレッドで行い、読み出しは複数スレッドから行える (Reader を個別に開く)。</summary>
    public sealed class LogStore : IDisposable
    {
        private readonly string _path;
        private readonly FileStream _writer;
        private long _length;
        private byte[] _buf = new byte[1 << 16];
        private bool _disposed;

        public readonly ChunkedArray<RecIndex> Index = new ChunkedArray<RecIndex>();
        public readonly List<InputFile> Files = new List<InputFile>();
        public readonly List<SourceInfo> Sources = new List<SourceInfo>();
        private readonly Dictionary<string, int> _sourceMap = new Dictionary<string, int>(StringComparer.Ordinal);
        public readonly StringTable Threads = new StringTable();
        public readonly List<string> LevelBasis = new List<string>();
        public readonly List<ParseIssue> Issues = new List<ParseIssue>();
        /// <summary>Issues に載せきれなかった警告の件数 (エラーは全件を記録する)。</summary>
        public long SuppressedWarnings;
        internal int RecordedWarnings;
        public readonly ChunkedArray<MetricPoint> MetricPoints = new ChunkedArray<MetricPoint>();
        public readonly RuleSet Rules;

        public LogStore(string tempDirectory, RuleSet rules)
        {
            Rules = rules;
            Directory.CreateDirectory(tempDirectory);
            _path = System.IO.Path.Combine(tempDirectory, "cwl_" + Guid.NewGuid().ToString("N") + ".tmp");
            // DeleteOnClose により、異常終了時も OS が一時ファイルを削除する。
            // 使用中にほかのプロセスが消せないように、FileShare.Delete は指定しない。
            _writer = new FileStream(_path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.ReadWrite, 1 << 20,
                FileOptions.DeleteOnClose | FileOptions.SequentialScan);
        }

        public int Count { get { return Index.Count; } }
        public string SpoolPath { get { return _path; } }

        public int AddSource(string group, string stream, string container, string task, string basis)
        {
            string key = group + "\u0001" + stream + "\u0001" + container + "\u0001" + task;
            int id;
            if (_sourceMap.TryGetValue(key, out id)) return id;
            SourceInfo s = new SourceInfo();
            s.Id = Sources.Count;
            s.Group = group ?? "";
            s.Stream = stream ?? "";
            s.Container = container ?? "";
            s.Task = task ?? "";
            s.Basis = basis ?? "";
            Sources.Add(s);
            _sourceMap[key] = s.Id;
            return s.Id;
        }

        public int Append(ref RecIndex ix, string[] fields, string[] ids, long lineNo)
        {
            int p = 0;
            SerializeRecordInto(ref _buf, ref p, fields, ids, lineNo);
            return AppendSerialized(ref ix, _buf, 0, p);
        }

        /// <summary>事前にシリアライズ済みのレコードを追記する (並列読み込み時のメインスレッド負荷を軽減)。</summary>
        public int AppendSerialized(ref RecIndex ix, byte[] data, int offset, int length)
        {
            ix.Offset = _length;
            ix.Length = length;
            _writer.Write(data, offset, length);
            _length += length;
            return Index.Add(ix);
        }

        /// <summary>1 レコードをバイナリ形式で buf の pos 位置へ追記する。スレッドごとに専用バッファを渡して並列実行できる。</summary>
        public static void SerializeRecordInto(ref byte[] buf, ref int p, string[] fields, string[] ids, long lineNo)
        {
            PutLong(ref buf, ref p, fields.Length);
            for (int i = 0; i < fields.Length; i++) PutString(ref buf, ref p, fields[i]);
            int n = 0;
            if (ids != null) for (int i = 0; i < ids.Length; i++) if (!string.IsNullOrEmpty(ids[i])) n = i + 1;
            PutLong(ref buf, ref p, n);
            for (int i = 0; i < n; i++) PutString(ref buf, ref p, ids[i] ?? "");
            PutLong(ref buf, ref p, lineNo);
        }

        /// <summary>解析できなかった原文を保存する。</summary>
        public void AppendRaw(ParseIssue issue, string raw)
        {
            if (raw == null) raw = "";
            byte[] b = Encoding.UTF8.GetBytes(raw);
            issue.RawOffset = _length;
            issue.RawBytes = b.Length;
            issue.RawChars = raw.Length;
            _writer.Write(b, 0, b.Length);
            _length += b.Length;
        }

        public void Flush() { _writer.Flush(); }

        private static void Need(ref byte[] buf, int p, int n)
        {
            if (p + n <= buf.Length) return;
            Array.Resize(ref buf, (int)Math.Min(int.MaxValue - 64, Math.Max((long)buf.Length * 2, (long)p + n)));
        }

        private static void PutLong(ref byte[] buf, ref int p, long v)
        {
            Need(ref buf, p, 10);
            ulong u = (ulong)v;
            while (u >= 0x80) { buf[p++] = (byte)(u | 0x80); u >>= 7; }
            buf[p++] = (byte)u;
        }

        private static void PutString(ref byte[] buf, ref int p, string s)
        {
            int slen = s.Length;
            if (slen == 0) { Need(ref buf, p, 1); buf[p++] = 0; return; }
            // ASCII のみの文字列を 1 パスでエンコードし、非 ASCII が現れた場合のみ UTF-8 エンコーダへ切り替える。
            int max = Encoding.UTF8.GetMaxByteCount(slen);
            Need(ref buf, p, max + 10);
            int headerLen = slen < 128 ? 1 : (slen < 16384 ? 2 : (slen < 2097152 ? 3 : 4));
            if (max < 128)
            {
                int start = p + 1;
                int n = EncodeFast(s, buf, start);
                buf[p] = (byte)n;
                p = start + n;
                return;
            }
            // ASCII 仮定で先頭からエンコードを試み、非 ASCII がなければそのまま確定する。
            int dataStart = p + headerLen;
            int i = 0;
            for (; i < slen; i++)
            {
                char c = s[i];
                if (c >= 0x80) break;
                buf[dataStart + i] = (byte)c;
            }
            if (i == slen)
            {
                int hp = p;
                PutLong(ref buf, ref hp, slen);
                p = dataStart + slen;
                return;
            }
            // 非 ASCII を含む場合: 残りのバイト数を計算せずに直接エンコードし、必要なら長さに合わせて詰める。
            int actual = i + Encoding.UTF8.GetBytes(s, i, slen - i, buf, dataStart + i);
            int actualHeader = VarIntLength(actual);
            if (actualHeader != headerLen) Buffer.BlockCopy(buf, dataStart, buf, p + actualHeader, actual);
            int hp2 = p;
            PutLong(ref buf, ref hp2, actual);
            p = p + actualHeader + actual;
        }

        private static int EncodeFast(string s, byte[] buf, int offset)
        {
            int slen = s.Length;
            for (int i = 0; i < slen; i++)
            {
                char c = s[i];
                if (c >= 0x80) return i + Encoding.UTF8.GetBytes(s, i, slen - i, buf, offset + i);
                buf[offset + i] = (byte)c;
            }
            return slen;
        }

        private static int VarIntLength(int v)
        {
            uint u = (uint)v;
            int n = 1;
            while (u >= 0x80) { n++; u >>= 7; }
            return n;
        }

        public Reader OpenReader() { return new Reader(this); }

        /// <summary>時刻の昇順 (同時刻は読み込み順、日時不明は末尾) に並べた通し番号。</summary>
        public int[] SortByTime()
        {
            int n = Count;
            int[] order = new int[n];
            // 時系列に並んだ入力ではソート用のキー配列を作らない。日時不明は末尾に置く。
            long previous = long.MinValue;
            bool sorted = true, descending = true;
            for (int i = 0; i < n; i++)
            {
                order[i] = i;
                if (!sorted && !descending) continue;
                long t = Index[i].UtcTicks;
                if (t == TimestampParser.Unknown) t = long.MaxValue;
                if (t < previous) sorted = false;
                if (i > 0 && t > previous) descending = false;
                previous = t;
            }
            if (sorted) return order;
            if (descending)
            {
                // 同時刻のログは読み込み順を維持し、時刻のグループだけを逆順にする。
                int end = n, at = 0;
                while (end > 0)
                {
                    int start = end - 1;
                    long time = Index[start].UtcTicks;
                    while (start > 0 && Index[start - 1].UtcTicks == time) start--;
                    for (int i = start; i < end; i++) order[at++] = i;
                    end = start;
                }
                return order;
            }
            long[] keys = new long[n];
            for (int i = 0; i < n; i++)
            {
                long t = Index[i].UtcTicks;
                keys[i] = t == TimestampParser.Unknown ? long.MaxValue : t;
            }
            Array.Sort(keys, order);
            // Array.Sort は安定ソートではないため、同一時刻の範囲を読み込み順に並べ直す。
            int s = 0;
            while (s < n)
            {
                int e = s + 1;
                while (e < n && keys[e] == keys[s]) e++;
                if (e - s > 1) Array.Sort(order, s, e - s);
                s = e;
            }
            return order;
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            _writer.Dispose();
        }

        /// <summary>読み取り専用のカーソル。スレッドごとに 1 つ開く。</summary>
        public sealed class Reader : IDisposable
        {
            private const int BlockSize = 1 << 16;
            private readonly LogStore _store;
            private readonly FileStream _fs;
            private readonly Dictionary<long, byte[]> _blocks = new Dictionary<long, byte[]>();
            private readonly Queue<long> _fifo = new Queue<long>();
            private readonly int _maxBlocks;
            private long _lastBlock = -1;
            private byte[] _lastBuf;
            private byte[] _tmp = new byte[4096];

            internal Reader(LogStore store)
            {
                _store = store;
                _maxBlocks = 64;
                _fs = new FileStream(store._path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1, FileOptions.RandomAccess);
            }

            private void ReadBytes(long offset, byte[] dest, int count)
            {
                int done = 0;
                while (done < count)
                {
                    long at = offset + done;
                    long block = at >> 16;
                    byte[] b;
                    if (block == _lastBlock) b = _lastBuf;
                    else
                    {
                        if (!_blocks.TryGetValue(block, out b))
                        {
                            b = _blocks.Count >= _maxBlocks ? Evict() : new byte[BlockSize];
                            _fs.Position = block << 16;
                            int got = 0;
                            while (got < BlockSize) { int n = _fs.Read(b, got, BlockSize - got); if (n <= 0) break; got += n; }
                            _blocks[block] = b;
                            _fifo.Enqueue(block);
                        }
                        _lastBlock = block;
                        _lastBuf = b;
                    }
                    int from = (int)(at & (BlockSize - 1));
                    int take = Math.Min(BlockSize - from, count - done);
                    Buffer.BlockCopy(b, from, dest, done, take);
                    done += take;
                }
            }

            private byte[] Evict()
            {
                long k = _fifo.Dequeue();
                if (k == _lastBlock) { _lastBlock = -1; _lastBuf = null; }
                byte[] b = _blocks[k];
                _blocks.Remove(k);
                return b;
            }

            public LogRecord Read(int seq)
            {
                LogRecord r = new LogRecord();
                ReadInto(seq, r, true, true);
                return r;
            }

            /// <summary>既存の LogRecord インスタンスへ読み込む。不要な識別子・行番号の復元を省ける。</summary>
            public void ReadInto(int seq, LogRecord r, bool readIds, bool readLine)
            {
                ReadInto(seq, r, readIds, readLine, null);
            }

            internal void ReadInto(int seq, LogRecord r, bool readIds, bool readLine, bool[] fields)
            {
                RecIndex ix = _store.Index[seq];
                if (_tmp.Length < ix.Length) _tmp = new byte[Math.Max(ix.Length, _tmp.Length * 2)];
                ReadBytes(ix.Offset, _tmp, ix.Length);
                int p = 0;
                r.SetIndex(_store, seq, ix);
                int n = (int)GetLong(ref p);
                string[] f = r.Fields != null && r.Fields.Length == n ? r.Fields : new string[n];
                if (fields == null || fields.Length != n)
                {
                    for (int i = 0; i < n; i++) f[i] = GetField(ref p, f[i]);
                }
                else
                {
                    for (int i = 0; i < n; i++)
                    {
                        if (fields[i]) f[i] = GetString(ref p);
                        else { int len = (int)GetLong(ref p); p += len; f[i] = null; }
                    }
                }
                r.Fields = f;
                if (!readIds && !readLine) return;
                int m = (int)GetLong(ref p);
                if (readIds)
                {
                    int idLen = Math.Max(m, _store.Rules.IdRules.Count);
                    string[] ids = r.Ids != null && r.Ids.Length == idLen ? r.Ids : new string[idLen];
                    for (int i = 0; i < ids.Length; i++) ids[i] = i < m ? GetString(ref p) : "";
                    r.Ids = ids;
                }
                else
                {
                    for (int i = 0; i < m; i++) { int len = (int)GetLong(ref p); p += len; }
                }
                if (readLine) r.LineNo = GetLong(ref p);
            }

            /// <summary>識別子だけを読む。本文の文字列化を省くため Read より速い。</summary>
            public string[] ReadIds(int seq)
            {
                RecIndex ix = _store.Index[seq];
                if (_tmp.Length < ix.Length) _tmp = new byte[Math.Max(ix.Length, _tmp.Length * 2)];
                ReadBytes(ix.Offset, _tmp, ix.Length);
                int p = 0;
                int n = (int)GetLong(ref p);
                for (int i = 0; i < n; i++) { int len = (int)GetLong(ref p); p += len; }
                int m = (int)GetLong(ref p);
                string[] ids = new string[m];
                for (int i = 0; i < m; i++) ids[i] = GetString(ref p);
                return ids;
            }

            public string ReadRaw(ParseIssue issue)
            {
                if (issue.RawBytes == 0) return "";
                byte[] b = new byte[issue.RawBytes];
                ReadBytes(issue.RawOffset, b, b.Length);
                return Encoding.UTF8.GetString(b);
            }

            private long GetLong(ref int p)
            {
                ulong v = 0;
                int shift = 0;
                while (true)
                {
                    byte b = _tmp[p++];
                    v |= (ulong)(b & 0x7F) << shift;
                    if (b < 0x80) return (long)v;
                    shift += 7;
                }
            }

            // 全列検索では、ログレベルやストリーム名など同じ値が続く列が多い。
            // ASCII のみなら UTF-8 のバイト列と直接比較でき、同一の文字列を作り直さずに済む。
            private string GetField(ref int p, string previous)
            {
                int n = (int)GetLong(ref p);
                if (n == 0) return "";
                int start = p;
                p += n;
                if (previous != null && previous.Length == n)
                {
                    int i = 0;
                    while (i < n && _tmp[start + i] < 128 && _tmp[start + i] == previous[i]) i++;
                    if (i == n) return previous;
                }
                return Encoding.UTF8.GetString(_tmp, start, n);
            }

            private string GetString(ref int p)
            {
                int n = (int)GetLong(ref p);
                if (n == 0) return "";
                string s = Encoding.UTF8.GetString(_tmp, p, n);
                p += n;
                return s;
            }

            public void Dispose() { _fs.Dispose(); }
        }
    }

    #endregion

    #region PerformanceAnalyzer

    // 処理時間などの測定値の分析。全測定値をメモリに保持し、パーセンタイルは近似せずに計算する (1 値あたり 24 バイト)。

    public static class PerformanceAnalyzer
    {
        public static bool InTarget(AnalysisResult r, int seq)
        {
            RecIndex ix = r.Load.Store.Index[seq];
            return r.Options.Target == "displayed" ? ix.Disposition == (byte)Disposition.Displayed : FilterEngine.InPopulation(ref ix);
        }

        public static void Run(AnalysisResult r, LogStore store, ProgressState progress)
        {
            int metrics = store.Rules.Metrics.Count;
            List<double>[] values = new List<double>[metrics];
            List<int>[] seqs = new List<int>[metrics];
            long[] assumed = new long[metrics];
            progress.Begin("性能値の集計", store.MetricPoints.Count);
            for (int i = 0; i < store.MetricPoints.Count; i++)
            {
                if ((i & 65535) == 0) { progress.ThrowIfCancelled(); progress.Report(i); }
                MetricPoint m = store.MetricPoints[i];
                if (!InTarget(r, m.Seq)) continue;
                if (values[m.Metric] == null) { values[m.Metric] = new List<double>(); seqs[m.Metric] = new List<int>(); }
                values[m.Metric].Add(m.Value);
                seqs[m.Metric].Add(m.Seq);
                if (m.UnitAssumed) assumed[m.Metric]++;
            }
            for (int k = 0; k < metrics; k++)
            {
                if (values[k] == null) continue;
                progress.ThrowIfCancelled();
                MetricStat s = Build(r, store, k, values[k].ToArray(), seqs[k].ToArray());
                s.UnitAssumed = assumed[k];
                values[k] = null;
                seqs[k] = null;
                if (k == r.Load.IngestionMetric) r.Ingestion = s; else r.Metrics.Add(s);
                if (s.Rule.Id == "gcPause") r.GcRecords = s.All.Count;
            }
            // 測定件数の多い指標を先に示す。
            r.Metrics.Sort(delegate(MetricStat a, MetricStat b) { int c = b.All.Count.CompareTo(a.All.Count); return c != 0 ? c : a.MetricIndex.CompareTo(b.MetricIndex); });
        }

        private static MetricStat Build(AnalysisResult r, LogStore store, int metric, double[] v, int[] seq)
        {
            AnalysisOptions o = r.Options;
            MetricStat s = new MetricStat();
            s.MetricIndex = metric;
            s.Rule = store.Rules.Metrics[metric];
            double threshold = s.Rule.Threshold;

            // 値の大きい順の上位
            List<KeyValuePair<int, double>> top = new List<KeyValuePair<int, double>>();
            for (int i = 0; o.SlowRecords > 0 && i < v.Length; i++)
            {
                if (top.Count >= o.SlowRecords && v[i] <= top[top.Count - 1].Value) continue;
                int at = top.Count;
                while (at > 0 && top[at - 1].Value < v[i]) at--;
                top.Insert(at, new KeyValuePair<int, double>(seq[i], v[i]));
                if (top.Count > o.SlowRecords) top.RemoveAt(top.Count - 1);
            }
            s.Slowest.AddRange(top);

            // 試験ラベル別
            Dictionary<string, List<double>> byLabel = new Dictionary<string, List<double>>(StringComparer.Ordinal);
            List<double> h1 = new List<double>(), h2 = new List<double>();
            long mid = r.FirstHalf == null ? 0 : r.FirstHalf.To;
            List<Bucket> buckets = r.Series == null ? null : r.Series.Buckets;
            int nb = buckets == null ? 0 : buckets.Count;
            int[] bucketOf = new int[v.Length];
            int[] counts = new int[nb + 1];
            int lastBucket = -1;
            for (int i = 0; i < v.Length; i++)
            {
                RecIndex ix = store.Index[seq[i]];
                if (r.Labels.Count > 1)
                {
                    string label = store.Files[ix.FileId].Label;
                    List<double> l;
                    if (!byLabel.TryGetValue(label, out l)) { l = new List<double>(); byLabel[label] = l; }
                    l.Add(v[i]);
                }
                bucketOf[i] = -1;
                if (ix.UtcTicks == TimestampParser.Unknown || nb == 0) continue;
                if (ix.UtcTicks < mid) h1.Add(v[i]); else h2.Add(v[i]);
                int b;
                if (lastBucket >= 0 && ix.UtcTicks >= buckets[lastBucket].Start && ix.UtcTicks < buckets[lastBucket].End) b = lastBucket;
                else if (lastBucket >= 0 && lastBucket + 1 < nb && ix.UtcTicks >= buckets[lastBucket + 1].Start && ix.UtcTicks < buckets[lastBucket + 1].End) b = lastBucket + 1;
                else if (lastBucket > 0 && ix.UtcTicks >= buckets[lastBucket - 1].Start && ix.UtcTicks < buckets[lastBucket - 1].End) b = lastBucket - 1;
                else b = TimeSeriesAnalyzer.Locate(buckets, ix.UtcTicks);
                lastBucket = b;
                bucketOf[i] = b;
                if (b >= 0) counts[b]++;
            }
            foreach (KeyValuePair<string, List<double>> e in byLabel) s.ByLabel[e.Key] = Distribution.From(e.Value.ToArray(), o.Percentile, threshold);
            s.FirstHalf = Distribution.From(h1.ToArray(), o.Percentile, threshold);
            s.SecondHalf = Distribution.From(h2.ToArray(), o.Percentile, threshold);

            // 時間帯別
            double[][] parts = new double[nb][];
            for (int b = 0; b < nb; b++) if (counts[b] > 0) parts[b] = new double[counts[b]];
            for (int i = 0; i < v.Length; i++) if (bucketOf[i] >= 0) parts[bucketOf[i]][--counts[bucketOf[i]]] = v[i];
            for (int b = 0; b < nb; b++)
            {
                if (parts[b] == null) continue;
                Array.Sort(parts[b]);
                MetricBucket mb = new MetricBucket();
                mb.Start = r.Series.Buckets[b].Start;
                mb.Count = parts[b].Length;
                mb.Mean = Stats.Mean(parts[b]);
                mb.P95 = Stats.Percentile(parts[b], 0.95, o.Percentile);
                mb.Max = parts[b][parts[b].Length - 1];
                s.Buckets.Add(mb);
            }
            s.All = Distribution.From(v, o.Percentile, threshold); // v はここで並べ替えられる
            // 試験ラベルが 1 つだけなら全体と同じ分布。全件を複製して再度ソートする必要はない。
            if (r.Labels.Count == 1) s.ByLabel[r.Labels[0].Name] = s.All;
            s.Histogram = Stats.Histogram(v);
            return s;
        }
    }

    #endregion

    #region RecordEnricher

    // 1 レコードの解釈: ログレベル、識別子、出所、性能値、例外の有無、プリセットへの該当。
    // 正規表現オブジェクトを使い回すため、スレッドごとに 1 つ生成して使用する。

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
                        if (!string.Equals(_rules.Metrics[k].Id, "column:" + file.ColumnNames[c], StringComparison.OrdinalIgnoreCase)) continue;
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
                a.Add(idKind); a.Add(eid); a.Add(p.Group); a.Add(p.Stream);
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

    #endregion

    #region Rules

    // 設定 JSON から渡されるルール定義と、キーワードの一括検索。

    /// <summary>ログレベルの判定ルール。Pattern に名前付きグループ level があればその値を、なければ FixedLevel を使う。</summary>
    public sealed class LevelRule
    {
        public string Id = "";
        public string Name = "";
        public string Pattern = "";
        public bool IgnoreCase;
        public string FixedLevel = "";
        public string Confidence = "中";
    }

    /// <summary>識別子 (Request ID など) の抽出ルール。</summary>
    public sealed class IdRule
    {
        public string Id = "";
        public string Name = "";
        /// <summary>列名・JSON キーの候補。</summary>
        public string[] Names = new string[0];
        /// <summary>メッセージから取り出す正規表現。名前付きグループ id を使う。</summary>
        public string Pattern = "";
        /// <summary>Pattern を試す前に含まれているか確認する語 (小文字)。</summary>
        public string[] Hints = new string[0];
    }

    /// <summary>処理時間などの数値の抽出ルール。値はミリ秒にそろえて集計する。</summary>
    public sealed class MetricRule
    {
        public string Id = "";
        public string Name = "";
        public string Category = "";
        /// <summary>列名・JSON キーの候補 (単位を表す接尾辞は自動で判別する)。</summary>
        public string[] Names = new string[0];
        /// <summary>名前付きグループ value と、任意で unit を使う。</summary>
        public string[] Patterns = new string[0];
        /// <summary>Patterns を試す前に含まれているか確認する語。空なら常に試す。</summary>
        public string[] Hints = new string[0];
        /// <summary>単位が判別できないときに仮定する単位。</summary>
        public string DefaultUnit = "ms";
        /// <summary>ms に換算する時間の指標か (false ならメモリ量など、換算しない値)。</summary>
        public bool IsTime = true;
        public string Unit = "ms";
        /// <summary>閾値 (Unit 単位)。0 以下なら閾値超過の集計を行わない。</summary>
        public double Threshold;
        /// <summary>規則ファイルに書かれた閾値。分析のたびに、設定の指定がなければこの値を使う。</summary>
        public double DefaultThreshold;
    }

    /// <summary>事象の検出プリセット。Keywords のいずれかを含み、Pattern (任意) に一致したレコードを数える。</summary>
    public sealed class PresetRule
    {
        public string Id = "";
        public string Name = "";
        public string Category = "";
        public string[] Keywords = new string[0];
        public string Pattern = "";
        public string Note = "";
        /// <summary>事象の性質: error / lifecycle / info</summary>
        public string Kind = "error";
    }

    public sealed class RuleSet
    {
        public const int MaxPresets = 64;
        public readonly List<LevelRule> LevelRules = new List<LevelRule>();
        public readonly List<IdRule> IdRules = new List<IdRule>();
        public readonly List<MetricRule> Metrics = new List<MetricRule>();
        public readonly List<PresetRule> Presets = new List<PresetRule>();
        /// <summary>ログストリーム名からコンテナ名・タスク ID を取り出す正規表現 (グループ container / task)。</summary>
        public readonly List<string> StreamPatterns = new List<string>();
        /// <summary>前のレコードの続き (分割されたスタックトレースなど) とみなす行頭のパターン。</summary>
        public string ContinuationPattern = @"^(?:\s+at\s+[\w$.<>/@]+|\s*\.{3}\s+\d+\s+(?:more|common frames omitted)|Caused by:\s|\s*Suppressed:\s)";
        public bool ParseEmbeddedJson = true;
        public int RegexTimeoutMs = 1000;

        public void Validate()
        {
            if (Presets.Count > MaxPresets) throw new CwlException("CONFIG", "分析プリセットは " + MaxPresets + " 件までです (現在 " + Presets.Count + " 件)。config/analysis-presets.json を確認してください。");
            foreach (LevelRule r in LevelRules) Check(r.Pattern, "ログレベル規則「" + r.Name + "」");
            foreach (IdRule r in IdRules) if (r.Pattern.Length > 0) Check(r.Pattern, "識別子規則「" + r.Name + "」");
            foreach (MetricRule r in Metrics) foreach (string p in r.Patterns) Check(p, "性能指標「" + r.Name + "」");
            foreach (PresetRule r in Presets)
            {
                if (r.Pattern.Length > 0) Check(r.Pattern, "プリセット「" + r.Name + "」");
                if (r.Keywords.Length == 0) throw new CwlException("CONFIG", "プリセット「" + r.Name + "」に keywords がありません。");
            }
            foreach (string p in StreamPatterns) Check(p, "ログストリーム規則");
            Check(ContinuationPattern, "継続行パターン");
        }

        private static void Check(string pattern, string what)
        {
            try { new Regex(pattern); }
            catch (ArgumentException ex) { throw new CwlException("CONFIG", what + " の正規表現が不正です: " + ex.Message, ex); }
        }
    }

    /// <summary>
    /// 多数のキーワードを 1 回の走査で探す (Aho-Corasick 法)。ASCII の大文字・小文字は区別しない。
    /// 規則の数が増えても、1 レコードあたりの走査時間がほぼ変わらないようにするために使う。
    /// 生成後は状態を変更しないため、複数スレッドで共有できる。
    /// </summary>
    public sealed class KeywordMatcher
    {
        private readonly int[] _next;      // 状態 * 128 + ASCII → 状態
        private readonly ulong[] _output;  // 状態 → 一致したキーワード群 (プリセットのビット)
        private readonly Dictionary<long, int> _wide = new Dictionary<long, int>(); // ASCII 以外の遷移
        private readonly int[] _fail;

        public static KeywordMatcher ForPresets(IList<PresetRule> presets)
        {
            List<string[]> sets = new List<string[]>();
            foreach (PresetRule p in presets) sets.Add(p.Keywords);
            return new KeywordMatcher(sets);
        }

        /// <summary>sets[i] のいずれかの語が見つかると、結果の i ビット目が立つ (最大 64 組)。</summary>
        public KeywordMatcher(IList<string[]> sets)
        {
            if (sets.Count > 64) throw new ArgumentException("キーワード群は 64 組までです。");
            List<int[]> next = new List<int[]>();
            List<ulong> output = new List<ulong>();
            List<Dictionary<char, int>> wide = new List<Dictionary<char, int>>();
            next.Add(NewRow()); output.Add(0); wide.Add(null);
            for (int p = 0; p < sets.Count; p++)
            {
                foreach (string kw in sets[p])
                {
                    if (string.IsNullOrEmpty(kw)) continue;
                    int s = 0;
                    foreach (char raw in kw)
                    {
                        char c = Lower(raw);
                        int t = -1;
                        if (c < 128) t = next[s][c];
                        else if (wide[s] != null) { int w; if (wide[s].TryGetValue(c, out w)) t = w; }
                        if (t < 0)
                        {
                            t = next.Count;
                            next.Add(NewRow()); output.Add(0); wide.Add(null);
                            if (c < 128) next[s][c] = t;
                            else { if (wide[s] == null) wide[s] = new Dictionary<char, int>(); wide[s][c] = t; }
                        }
                        s = t;
                    }
                    output[s] |= 1UL << p;
                }
            }
            int n = next.Count;
            _fail = new int[n];
            Queue<int> q = new Queue<int>();
            for (int c = 0; c < 128; c++) { int t = next[0][c]; if (t < 0) next[0][c] = 0; else q.Enqueue(t); }
            if (wide[0] != null) foreach (KeyValuePair<char, int> e in wide[0]) q.Enqueue(e.Value);
            for (int s = 0; s < n; s++) if (wide[s] != null) foreach (KeyValuePair<char, int> e in wide[s]) _wide[((long)s << 16) | e.Key] = e.Value;
            while (q.Count > 0)
            {
                int s = q.Dequeue();
                output[s] |= output[_fail[s]];
                for (int c = 0; c < 128; c++)
                {
                    int t = next[s][c];
                    if (t < 0) next[s][c] = next[_fail[s]][c];
                    else { _fail[t] = next[_fail[s]][c]; q.Enqueue(t); }
                }
                if (wide[s] != null) foreach (KeyValuePair<char, int> e in wide[s]) { _fail[e.Value] = WideStep(_fail[s], e.Key); q.Enqueue(e.Value); }
            }
            _next = new int[n * 128];
            for (int s = 0; s < n; s++) Array.Copy(next[s], 0, _next, s * 128, 128);
            _output = output.ToArray();
        }

        private static int[] NewRow() { int[] r = new int[128]; for (int i = 0; i < 128; i++) r[i] = -1; return r; }
        private static char Lower(char c) { return c >= 'A' && c <= 'Z' ? (char)(c + 32) : c; }

        private int WideStep(int s, char c)
        {
            while (true)
            {
                int t;
                if (_wide.TryGetValue(((long)s << 16) | c, out t)) return t;
                if (s == 0) return 0;
                s = _fail[s];
            }
        }

        /// <summary>含まれるキーワードに対応するプリセットのビット集合を返す。</summary>
        public ulong Scan(string text)
        {
            int s = 0;
            ulong hit = 0;
            int[] next = _next;
            ulong[] output = _output;
            bool hasWide = _wide.Count > 0;
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (c >= 'A' && c <= 'Z') c = (char)(c + 32);
                s = c < 128 ? next[(s << 7) + c] : (hasWide ? WideStep(s, c) : 0);
                hit |= output[s];
            }
            return hit;
        }
    }

    /// <summary>
    /// プリセット (64 組) + ヒント (64 組) + 内蔵手掛かり (32 個) を 1 回の走査で同時に検出し、
    /// 併せて改行・置換文字・数字・引用符の有無も返す (Aho-Corasick 法)。
    /// 生成後は不変のため、複数スレッドで安全に共有できる。
    /// </summary>
    public sealed class MessageScanner
    {
        public struct ScanResult
        {
            public ulong Presets;
            public ulong Hints;
            public uint BuiltIn;
            public bool HasNewline;
            public bool HasReplacement;
            public bool HasDigit;
            public bool HasQuote;
        }

        private readonly int[] _next;
        private readonly ulong[] _outPresets;
        private readonly ulong[] _outHints;
        private readonly uint[] _outBuiltIn;
        private readonly Dictionary<long, int> _wide = new Dictionary<long, int>();
        private readonly int[] _fail;

        public MessageScanner(IList<string[]> presetSets, IList<string[]> hintSets, IList<string[]> builtInSets)
        {
            if (presetSets.Count > 64) throw new ArgumentException("プリセットは 64 組までです。");
            if (hintSets.Count > 64) throw new ArgumentException("ヒントは 64 組までです。");
            if (builtInSets.Count > 32) throw new ArgumentException("内蔵手掛かりは 32 組までです。");
            List<int[]> next = new List<int[]>();
            List<ulong> outP = new List<ulong>();
            List<ulong> outH = new List<ulong>();
            List<uint> outB = new List<uint>();
            List<Dictionary<char, int>> wide = new List<Dictionary<char, int>>();
            next.Add(NewRow()); outP.Add(0); outH.Add(0); outB.Add(0); wide.Add(null);

            AddAll(presetSets, next, outP, outH, outB, wide, 0);
            AddAll(hintSets, next, outP, outH, outB, wide, 1);
            AddAll(builtInSets, next, outP, outH, outB, wide, 2);

            int n = next.Count;
            _fail = new int[n];
            Queue<int> q = new Queue<int>();
            for (int c = 0; c < 128; c++) { int t = next[0][c]; if (t < 0) next[0][c] = 0; else q.Enqueue(t); }
            if (wide[0] != null) foreach (KeyValuePair<char, int> e in wide[0]) q.Enqueue(e.Value);
            for (int s = 0; s < n; s++) if (wide[s] != null) foreach (KeyValuePair<char, int> e in wide[s]) _wide[((long)s << 16) | e.Key] = e.Value;
            while (q.Count > 0)
            {
                int s = q.Dequeue();
                int f = _fail[s];
                outP[s] |= outP[f];
                outH[s] |= outH[f];
                outB[s] |= outB[f];
                for (int c = 0; c < 128; c++)
                {
                    int t = next[s][c];
                    if (t < 0) next[s][c] = next[f][c];
                    else { _fail[t] = next[f][c]; q.Enqueue(t); }
                }
                if (wide[s] != null) foreach (KeyValuePair<char, int> e in wide[s]) { _fail[e.Value] = WideStep(f, e.Key); q.Enqueue(e.Value); }
            }
            _next = new int[n * 128];
            for (int s = 0; s < n; s++) Array.Copy(next[s], 0, _next, s * 128, 128);
            _outPresets = outP.ToArray();
            _outHints = outH.ToArray();
            _outBuiltIn = outB.ToArray();
        }

        private static void AddAll(IList<string[]> sets, List<int[]> next, List<ulong> outP, List<ulong> outH, List<uint> outB, List<Dictionary<char, int>> wide, int lane)
        {
            for (int p = 0; p < sets.Count; p++)
            {
                string[] list = sets[p];
                if (list == null) continue;
                for (int k = 0; k < list.Length; k++)
                {
                    string kw = list[k];
                    if (string.IsNullOrEmpty(kw)) continue;
                    int s = 0;
                    for (int i = 0; i < kw.Length; i++)
                    {
                        char raw = kw[i];
                        char c = raw >= 'A' && raw <= 'Z' ? (char)(raw + 32) : raw;
                        int t = -1;
                        if (c < 128) t = next[s][c];
                        else if (wide[s] != null) { int w; if (wide[s].TryGetValue(c, out w)) t = w; }
                        if (t < 0)
                        {
                            t = next.Count;
                            next.Add(NewRow()); outP.Add(0); outH.Add(0); outB.Add(0); wide.Add(null);
                            if (c < 128) next[s][c] = t;
                            else { if (wide[s] == null) wide[s] = new Dictionary<char, int>(); wide[s][c] = t; }
                        }
                        s = t;
                    }
                    if (lane == 0) outP[s] |= 1UL << p;
                    else if (lane == 1) outH[s] |= 1UL << p;
                    else outB[s] |= 1U << p;
                }
            }
        }

        private static int[] NewRow() { int[] r = new int[128]; for (int i = 0; i < 128; i++) r[i] = -1; return r; }

        private int WideStep(int s, char c)
        {
            while (true)
            {
                int t;
                if (_wide.TryGetValue(((long)s << 16) | c, out t)) return t;
                if (s == 0) return 0;
                s = _fail[s];
            }
        }

        public ScanResult Scan(string text, int bodyStart, int bodyEnd)
        {
            ScanResult r = new ScanResult();
            int s = 0;
            int[] next = _next;
            ulong[] outP = _outPresets;
            ulong[] outH = _outHints;
            uint[] outB = _outBuiltIn;
            bool hasWide = _wide.Count > 0;
            ulong p = 0, h = 0;
            uint b = 0;
            bool nl = false, rep = false, dig = false, qt = false;
            int len = text.Length;
            for (int i = 0; i < len; i++)
            {
                char c = text[i];
                if (c < 128)
                {
                    if (c >= 'A' && c <= 'Z') c = (char)(c + 32);
                    else if (c >= '0' && c <= '9') dig = true;
                    else if (c == '"') qt = true;
                    else if ((c == '\n' || c == '\r') && i >= bodyStart && i < bodyEnd) nl = true;
                    s = next[(s << 7) + c];
                }
                else
                {
                    if (c == '\uFFFD') rep = true;
                    s = hasWide ? WideStep(s, c) : 0;
                }
                p |= outP[s];
                h |= outH[s];
                b |= outB[s];
            }
            r.Presets = p;
            r.Hints = h;
            r.BuiltIn = b;
            r.HasNewline = nl;
            r.HasReplacement = rep;
            r.HasDigit = dig;
            r.HasQuote = qt;
            return r;
        }
    }

    /// <summary>時間の単位をミリ秒へ換算する。</summary>
    public static class TimeUnits
    {
        private static readonly string[] Ms = { "ms", "msec", "msecs", "millis", "millisecond", "milliseconds", "ミリ秒" };
        private static readonly string[] Sec = { "s", "sec", "secs", "second", "seconds", "秒" };
        private static readonly string[] Us = { "us", "usec", "micros", "microsecond", "microseconds", "\u00B5s", "\u03BCs", "マイクロ秒" };
        private static readonly string[] Ns = { "ns", "nsec", "nanos", "nanosecond", "nanoseconds", "ナノ秒" };
        private static readonly string[] Min = { "min", "mins", "minute", "minutes", "分" };

        public static bool TryFactor(string unit, out double toMs)
        {
            toMs = 1;
            if (string.IsNullOrEmpty(unit)) return false;
            string u = unit.Trim();
            if (In(u, Ms)) return true;
            if (In(u, Sec)) { toMs = 1000; return true; }
            if (In(u, Us)) { toMs = 0.001; return true; }
            if (In(u, Ns)) { toMs = 0.000001; return true; }
            if (In(u, Min)) { toMs = 60000; return true; }
            return false;
        }

        private static bool In(string u, string[] list)
        {
            for (int i = 0; i < list.Length; i++) if (string.Equals(u, list[i], StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        /// <summary>名前の末尾に付く単位の表記と換算係数 (正規化済みの名前に対して使う)。</summary>
        internal static readonly KeyValuePair<string, double>[] NameSuffixes =
        {
            new KeyValuePair<string, double>("inmilliseconds", 1), new KeyValuePair<string, double>("milliseconds", 1), new KeyValuePair<string, double>("inmillis", 1),
            new KeyValuePair<string, double>("millis", 1), new KeyValuePair<string, double>("msec", 1), new KeyValuePair<string, double>("inms", 1), new KeyValuePair<string, double>("ms", 1),
            new KeyValuePair<string, double>("microseconds", 0.001), new KeyValuePair<string, double>("micros", 0.001), new KeyValuePair<string, double>("usec", 0.001), new KeyValuePair<string, double>("us", 0.001),
            new KeyValuePair<string, double>("nanoseconds", 0.000001), new KeyValuePair<string, double>("nanos", 0.000001), new KeyValuePair<string, double>("ns", 0.000001),
            new KeyValuePair<string, double>("inseconds", 1000), new KeyValuePair<string, double>("seconds", 1000), new KeyValuePair<string, double>("secs", 1000), new KeyValuePair<string, double>("sec", 1000), new KeyValuePair<string, double>("s", 1000)
        };
    }

    #endregion

    #region SearchEngine

    // 検索条件。条件式の文字列、または GUI の条件一覧から構文木を作り、レコードごとに評価する。
    // 条件式は自前の字句解析・構文解析で処理し、PowerShell のコードとして評価することはない。

    public enum MatchMode { Contains = 0, Equal = 1, StartsWith = 2, EndsWith = 3, Regex = 4, Greater = 5, GreaterOrEqual = 6, Less = 7, LessOrEqual = 8 }

    /// <summary>検索の最小単位 (1 つの語または正規表現)。</summary>
    public sealed class SearchTerm
    {
        /// <summary>"*" は CSV の全列。</summary>
        public string Field = "*";
        public MatchMode Mode = MatchMode.Contains;
        public string Value = "";
        public bool CaseSensitive;
        public bool Multiline;
        public bool Singleline;

        public string Describe() { return Describe(null); }

        /// <summary>masker を渡すと、検索文字列に含まれる機密情報を伏せた表記にする。</summary>
        public string Describe(Masker masker)
        {
            string value = masker == null ? Value : masker.MaskField(Field == "*" ? "" : Field, Value);
            string v;
            if (Mode == MatchMode.Regex)
            {
                v = "/" + EscapeSlash(value) + "/" + (CaseSensitive ? "c" : "i") + (Multiline ? "m" : "") + (Singleline ? "s" : "");
                return Field == "*" ? v : Quote(Field) + "~" + v;
            }
            v = "\"" + value.Replace("\\", "\\\\").Replace("\"", "\\\"").Replace("\n", "\\n").Replace("\r", "\\r").Replace("\t", "\\t") + "\"" + (CaseSensitive ? "c" : "");
            string op;
            switch (Mode)
            {
                case MatchMode.Contains: op = Field == "*" ? "" : ":"; break;
                case MatchMode.Equal: op = "="; break;
                case MatchMode.StartsWith: op = "^="; break;
                case MatchMode.EndsWith: op = "$="; break;
                case MatchMode.Greater: op = ">"; break;
                case MatchMode.GreaterOrEqual: op = ">="; break;
                case MatchMode.Less: op = "<"; break;
                default: op = "<="; break;
            }
            return (op.Length == 0 ? "" : Quote(Field) + op) + v;
        }

        /// <summary>区切りの「/」と紛れないようにする。すでに「\/」と書かれている部分は二重に処理しない。</summary>
        private static string EscapeSlash(string pattern)
        {
            StringBuilder sb = new StringBuilder(pattern.Length + 8);
            for (int i = 0; i < pattern.Length; i++)
            {
                if (pattern[i] == '\\' && i + 1 < pattern.Length) { sb.Append(pattern[i]).Append(pattern[++i]); continue; }
                if (pattern[i] == '/') sb.Append('\\');
                sb.Append(pattern[i]);
            }
            return sb.ToString();
        }

        private static string Quote(string f) { return !f.StartsWith("/", StringComparison.Ordinal) && Regex.IsMatch(f, @"^[^\s:=<>~^$!()""\[\]]+$") ? f : "[" + f + "]"; }

        public static string ModeLabel(MatchMode m)
        {
            switch (m)
            {
                case MatchMode.Contains: return "部分一致";
                case MatchMode.Equal: return "完全一致";
                case MatchMode.StartsWith: return "前方一致";
                case MatchMode.EndsWith: return "後方一致";
                case MatchMode.Regex: return "正規表現";
                case MatchMode.Greater: return "より大きい";
                case MatchMode.GreaterOrEqual: return "以上";
                case MatchMode.Less: return "より小さい";
                default: return "以下";
            }
        }
    }

    public enum NodeKind { Term, And, Or, Not }

    public sealed class SearchNode
    {
        public NodeKind Kind;
        public int Term = -1;
        public readonly List<SearchNode> Children = new List<SearchNode>();

        internal bool Eval(bool[] hits)
        {
            switch (Kind)
            {
                case NodeKind.Term: return hits[Term];
                case NodeKind.Not: return !Children[0].Eval(hits);
                case NodeKind.And: for (int i = 0; i < Children.Count; i++) if (!Children[i].Eval(hits)) return false; return true;
                default: for (int i = 0; i < Children.Count; i++) if (Children[i].Eval(hits)) return true; return false;
            }
        }
    }

    /// <summary>GUI の条件一覧 1 行分。</summary>
    public sealed class SearchCondition
    {
        public int Group = 1;
        public bool Not;
        public string Field = "*";
        public MatchMode Mode = MatchMode.Contains;
        public string Value = "";
        public bool CaseSensitive;
        public bool Multiline;
        public bool Singleline;
        public bool Enabled = true;
    }

    public sealed class SearchExpression
    {
        public SearchNode Root;
        public readonly List<SearchTerm> Terms = new List<SearchTerm>();
        public readonly List<string> Notes = new List<string>();

        private static readonly string[] VirtualFields = { "message", "level", "stream", "logstream", "group", "loggroup", "container", "task", "thread", "file", "label", "httpstatus", "record", "line" };

        /// <summary>検索対象として指定できる派生項目かどうか。</summary>
        public static bool IsVirtual(string f, RuleSet rules)
        {
            if (f.StartsWith("json.", StringComparison.OrdinalIgnoreCase)) return true;
            foreach (string v in VirtualFields) if (string.Equals(v, f, StringComparison.OrdinalIgnoreCase)) return true;
            if (rules != null) foreach (IdRule r in rules.IdRules) if (string.Equals(r.Id, f, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        // ---------------------------------------------------------------- GUI の条件一覧から作る

        /// <summary>同じグループの条件を groupJoin で、グループ同士を outerJoin で結合する。有効な条件がなければ null。</summary>
        public static SearchExpression FromConditions(IEnumerable<SearchCondition> conditions, bool orWithinGroup, bool andBetweenGroups)
        {
            SearchExpression e = new SearchExpression();
            SortedDictionary<int, SearchNode> groups = new SortedDictionary<int, SearchNode>();
            foreach (SearchCondition c in conditions)
            {
                if (!c.Enabled || string.IsNullOrEmpty(c.Value)) continue;
                SearchTerm t = new SearchTerm();
                t.Field = string.IsNullOrWhiteSpace(c.Field) ? "*" : c.Field;
                t.Mode = c.Mode;
                t.Value = c.Value;
                t.CaseSensitive = c.CaseSensitive;
                t.Multiline = c.Multiline;
                t.Singleline = c.Singleline;
                SearchNode n = e.TermNode(t);
                if (c.Not) { SearchNode not = new SearchNode(); not.Kind = NodeKind.Not; not.Children.Add(n); n = not; }
                SearchNode g;
                if (!groups.TryGetValue(c.Group, out g)) { g = new SearchNode(); g.Kind = orWithinGroup ? NodeKind.Or : NodeKind.And; groups[c.Group] = g; }
                g.Children.Add(n);
            }
            if (groups.Count == 0) return null;
            SearchNode root = new SearchNode();
            root.Kind = andBetweenGroups ? NodeKind.And : NodeKind.Or;
            foreach (SearchNode g in groups.Values) root.Children.Add(Simplify(g));
            e.Root = Simplify(root);
            e.CheckTerms();
            return e;
        }

        /// <summary>
        /// 複数の条件を、すべて満たすもの (AND) として 1 つにまとめる。
        /// 条件式の文字列を経由すると大文字・小文字の設定などが混ざるため、構文木を直接つなぐ。
        /// </summary>
        public static SearchExpression All(IEnumerable<SearchExpression> parts)
        {
            SearchExpression e = new SearchExpression();
            SearchNode root = new SearchNode();
            root.Kind = NodeKind.And;
            foreach (SearchExpression p in parts)
            {
                if (p == null || p.Root == null) continue;
                SearchNode n = Copy(p.Root, e.Terms.Count);
                if (n.Kind == NodeKind.And) root.Children.AddRange(n.Children); else root.Children.Add(n);
                e.Terms.AddRange(p.Terms);
                e.Notes.AddRange(p.Notes);
            }
            if (root.Children.Count == 0) return null;
            e.Root = Simplify(root);
            return e;
        }

        private static SearchNode Copy(SearchNode n, int termOffset)
        {
            SearchNode c = new SearchNode();
            c.Kind = n.Kind;
            c.Term = n.Kind == NodeKind.Term ? n.Term + termOffset : -1;
            foreach (SearchNode x in n.Children) c.Children.Add(Copy(x, termOffset));
            return c;
        }

        private static SearchNode Simplify(SearchNode n) { return (n.Kind == NodeKind.And || n.Kind == NodeKind.Or) && n.Children.Count == 1 ? n.Children[0] : n; }

        private SearchNode TermNode(SearchTerm t)
        {
            SearchNode n = new SearchNode();
            n.Kind = NodeKind.Term;
            n.Term = Terms.Count;
            Terms.Add(t);
            return n;
        }

        private void CheckTerms()
        {
            foreach (SearchTerm t in Terms)
            {
                if (t.Mode == MatchMode.Regex) CheckRegex(t.Value);
                if (t.Mode >= MatchMode.Greater)
                {
                    double d;
                    LogLevel lv;
                    bool level = string.Equals(t.Field, "level", StringComparison.OrdinalIgnoreCase);
                    if (t.Field == "*") throw new CwlException("SEARCH", "大小比較 (> >= < <=) には対象の列を指定してください。");
                    if (level ? !Levels.TryParse(t.Value, out lv) : !double.TryParse(t.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                        throw new CwlException("SEARCH", "大小比較の値「" + t.Value + "」を" + (level ? "ログレベル" : "数値") + "として解釈できません。");
                }
            }
        }

        public static void CheckRegex(string pattern)
        {
            try { new Regex(pattern, RegexOptions.CultureInvariant); }
            catch (ArgumentException ex)
            {
                string m = ex.Message;
                int i = m.IndexOf(" - ", StringComparison.Ordinal);
                throw new CwlException("REGEX", "正規表現「" + Text.Ellipsis(pattern, 80) + "」が正しくありません: " + ExplainRegexError(i > 0 ? m.Substring(i + 3) : m), ex);
            }
        }

        // .NET の言語パックがない環境では英語の説明になるため、代表的なものを日本語で補う。
        private static readonly string[,] RegexErrors =
        {
            { "Not enough )", "「(」に対応する「)」が足りません" }, { "Too many )", "「)」が多すぎます" }, { "Unterminated []", "「[」が「]」で閉じられていません" },
            { "following nothing", "「*」「+」「?」「{n}」の前に、繰り返す対象がありません" }, { "Nested quantifier", "「*」「+」「?」「{n}」が続けて書かれています" }, { "at end of pattern", "末尾の「\\」の後に文字がありません" },
            { "Unrecognized escape", "「\\」の後の文字が正しくありません" }, { "reverse order", "[ ] の中の文字の範囲が逆順です" }, { "grouping construct", "「(?」の後の書き方が正しくありません" },
            { "Invalid group name", "名前付きグループの名前が正しくありません" }, { "undefined group", "定義されていないグループを参照しています" }, { "with x > y", "{x,y} の x が y より大きくなっています" }
        };

        private static string ExplainRegexError(string message)
        {
            for (int i = 0; i < RegexErrors.GetLength(0); i++) if (message.IndexOf(RegexErrors[i, 0], StringComparison.Ordinal) >= 0) return RegexErrors[i, 1] + " (" + message.TrimEnd('.') + ")";
            return message;
        }

        /// <summary>条件式として再入力できる表記。証跡に記録し、CLI で同じ検索を再現するために使う。</summary>
        public string Describe() { return Describe(null); }

        public string Describe(Masker masker) { return Root == null ? "" : Describe(Root, true, masker); }

        private string Describe(SearchNode n, bool top, Masker masker)
        {
            switch (n.Kind)
            {
                case NodeKind.Term: return Terms[n.Term].Describe(masker);
                case NodeKind.Not: return "NOT " + Describe(n.Children[0], false, masker);
                default:
                    StringBuilder sb = new StringBuilder();
                    if (!top) sb.Append('(');
                    for (int i = 0; i < n.Children.Count; i++)
                    {
                        if (i > 0) sb.Append(n.Kind == NodeKind.And ? " AND " : " OR ");
                        sb.Append(Describe(n.Children[i], false, masker));
                    }
                    if (!top) sb.Append(')');
                    return sb.ToString();
            }
        }

        // ---------------------------------------------------------------- 条件式の解析

        /// <summary>
        /// 条件式を解析する。優先順位は NOT、AND (並べて書いた場合も AND)、OR の順。
        /// knownFields は「列名=値」の形を列の指定とみなすための列名一覧。null の場合 (列名が分かる前の書式確認) は、列の有無を調べない。
        /// </summary>
        public static SearchExpression Parse(string text, bool caseSensitive, ICollection<string> knownFields, RuleSet rules)
        {
            if (string.IsNullOrWhiteSpace(text)) return null;
            SearchExpression e = new SearchExpression();
            Parser p = new Parser(e, text, caseSensitive, knownFields, rules);
            e.Root = p.ParseAll();
            e.CheckTerms();
            return e;
        }

        private sealed class Parser
        {
            private readonly SearchExpression _e;
            private readonly string _s;
            private readonly bool _cs;
            private readonly Dictionary<string, string> _fields = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            private readonly RuleSet _rules;
            private readonly bool _checkFields;
            private int _i;
            private int _depth;

            public Parser(SearchExpression e, string s, bool cs, ICollection<string> fields, RuleSet rules)
            {
                _e = e; _s = s; _cs = cs; _rules = rules; _checkFields = fields != null;
                if (fields != null) foreach (string f in fields) _fields[f] = f;
            }

            public SearchNode ParseAll()
            {
                SearchNode n = Or();
                Ws();
                if (_i < _s.Length) throw Error(_s[_i] == ')' ? "対応する「(」がない「)」があります" : "解釈できない文字があります", _i);
                return n;
            }

            private CwlException Error(string why, int at)
            {
                int from = Math.Max(0, at - 12);
                return new CwlException("SEARCH", "検索条件式を解釈できません (" + (at + 1) + " 文字目): " + why + "。該当箇所: …" + _s.Substring(from, Math.Min(30, _s.Length - from)).Replace("\r", " ").Replace("\n", " ") + "…");
            }

            private void Ws() { while (_i < _s.Length && char.IsWhiteSpace(_s[_i])) _i++; }

            private bool Word(string w)
            {
                Ws();
                if (string.CompareOrdinal(_s, _i, w, 0, w.Length) != 0) return false;
                int e = _i + w.Length;
                if (e < _s.Length && !char.IsWhiteSpace(_s[e]) && _s[e] != '(' && _s[e] != ')') return false;
                return true;
            }

            private SearchNode Or()
            {
                SearchNode first = And();
                if (!Word("OR")) return first;
                SearchNode n = new SearchNode();
                n.Kind = NodeKind.Or;
                n.Children.Add(first);
                while (Word("OR")) { _i += 2; n.Children.Add(And()); }
                return n;
            }

            private SearchNode And()
            {
                SearchNode first = Not();
                SearchNode n = null;
                while (true)
                {
                    Ws();
                    if (_i >= _s.Length || _s[_i] == ')' || Word("OR")) break;
                    if (Word("AND")) _i += 3;
                    if (n == null) { n = new SearchNode(); n.Kind = NodeKind.And; n.Children.Add(first); }
                    n.Children.Add(Not());
                }
                return n ?? first;
            }

            private SearchNode Not()
            {
                if (++_depth > 200) throw Error("入れ子が深すぎます", _i);
                try
                {
                    if (Word("NOT"))
                    {
                        _i += 3;
                        SearchNode n = new SearchNode();
                        n.Kind = NodeKind.Not;
                        n.Children.Add(Not());
                        return n;
                    }
                    return Primary();
                }
                finally { _depth--; }
            }

            private SearchNode Primary()
            {
                Ws();
                if (_i >= _s.Length) throw Error("条件が途中で終わっています", Math.Max(0, _s.Length - 1));
                if (_s[_i] == '(')
                {
                    int open = _i++;
                    SearchNode n = Or();
                    Ws();
                    if (_i >= _s.Length || _s[_i] != ')') throw Error("「(」が閉じられていません", open);
                    _i++;
                    return n;
                }
                if (_s[_i] == ')') throw Error("条件がありません", _i);
                if (Word("AND") || Word("OR")) throw Error("演算子の前に条件がありません", _i);
                SearchTerm t = new SearchTerm();
                t.CaseSensitive = _cs;
                if (_s[_i] == '"') { Quoted(t); return _e.TermNode(t); }
                if (_s[_i] == '/')
                {
                    int slash = _i;
                    if (RegexLiteral(t)) return _e.TermNode(t);
                    SearchNode w = FieldOrWord(t);
                    _e.Notes.Add("「" + Text.Ellipsis(_s.Substring(slash, _i - slash), 40) + "」は /…/ の形で閉じられた正規表現ではないため、文字列として検索します。");
                    return w;
                }
                return FieldOrWord(t);
            }

            private void Quoted(SearchTerm t)
            {
                int open = _i++;
                StringBuilder sb = new StringBuilder();
                while (_i < _s.Length && _s[_i] != '"')
                {
                    char c = _s[_i];
                    if (c == '\\' && _i + 1 < _s.Length)
                    {
                        char n = _s[_i + 1];
                        if (n == '"' || n == '\\') { sb.Append(n); _i += 2; continue; }
                        if (n == 'n') { sb.Append('\n'); _i += 2; continue; }
                        if (n == 'r') { sb.Append('\r'); _i += 2; continue; }
                        if (n == 't') { sb.Append('\t'); _i += 2; continue; }
                    }
                    sb.Append(c);
                    _i++;
                }
                if (_i >= _s.Length) throw Error("引用符「\"」が閉じられていません", open);
                _i++;
                if (_i < _s.Length && (_s[_i] == 'c' || _s[_i] == 'i') && (_i + 1 >= _s.Length || char.IsWhiteSpace(_s[_i + 1]) || _s[_i + 1] == ')')) { t.CaseSensitive = _s[_i] == 'c'; _i++; }
                t.Value = sb.ToString();
                if (t.Value.Length == 0 && t.Mode != MatchMode.Equal) throw Error("検索文字列が空です", open);
            }

            /// <summary>/正規表現/フラグ。i=区別しない, c=区別する, m=複数行, s=単一行 (. が改行にも一致)。</summary>
            private bool RegexLiteral(SearchTerm t)
            {
                int e = _i + 1;
                StringBuilder sb = new StringBuilder();
                bool cls = false;
                while (e < _s.Length && (_s[e] != '/' || cls))
                {
                    if (_s[e] == '\\' && e + 1 < _s.Length)
                    {
                        if (_s[e + 1] == '/') { sb.Append('/'); e += 2; continue; }
                        sb.Append(_s[e]).Append(_s[e + 1]);
                        e += 2;
                        continue;
                    }
                    if (_s[e] == '[') cls = true;
                    else if (_s[e] == ']') cls = false;
                    sb.Append(_s[e]);
                    e++;
                }
                if (e >= _s.Length) return false; // 「/var/log」のようなパス。語として扱う。
                int f = e + 1;
                while (f < _s.Length && char.IsLetter(_s[f])) f++;
                string flags = _s.Substring(e + 1, f - e - 1);
                if (f < _s.Length && !char.IsWhiteSpace(_s[f]) && _s[f] != ')') return false;
                foreach (char c in flags) if (c != 'i' && c != 'c' && c != 'm' && c != 's') return false;
                if (sb.Length == 0) return false;
                t.Mode = MatchMode.Regex;
                t.Value = sb.ToString();
                if (flags.IndexOf('i') >= 0) t.CaseSensitive = false;
                if (flags.IndexOf('c') >= 0) t.CaseSensitive = true;
                t.Multiline = flags.IndexOf('m') >= 0;
                t.Singleline = flags.IndexOf('s') >= 0;
                _i = f;
                return true;
            }

            private static readonly string[] Operators = { ">=", "<=", "!=", "^=", "$=", "=", ":", "~", ">", "<" };

            private bool IsKnown(string f) { return _fields.ContainsKey(f) || SearchExpression.IsVirtual(f, _rules); }

            private string OperatorAt(int i)
            {
                foreach (string o in Operators) if (string.CompareOrdinal(_s, i, o, 0, o.Length) == 0) return o;
                return null;
            }

            private SearchNode FieldOrWord(SearchTerm t)
            {
                int start = _i;
                string field = null;
                int opAt = -1;
                if (_s[_i] == '[')
                {
                    int close = _s.IndexOf(']', _i), q = close + 1;
                    while (close > 0 && q < _s.Length && char.IsWhiteSpace(_s[q])) q++;
                    if (close > 0 && OperatorAt(q) != null) { field = _s.Substring(_i + 1, close - _i - 1); opAt = q; }
                }
                else
                {
                    int e = _i;
                    int par = 0;
                    while (e < _s.Length && !char.IsWhiteSpace(_s[e]) && _s[e] != '"')
                    {
                        // 「avg(@duration)>=100」のような集計列名の括弧は列名の一部とみなす。
                        if (_s[e] == '(') { if (e == _i) break; par++; }
                        else if (_s[e] == ')') { if (par == 0) break; par--; }
                        else if (par == 0 && OperatorAt(e) != null) break;
                        e++;
                    }
                    if (e > _i && e < _s.Length && par == 0 && OperatorAt(e) != null) { field = _s.Substring(_i, e - _i); opAt = e; }
                    else if (e > _i && par == 0 && (!_checkFields || IsKnown(_s.Substring(_i, e - _i))))
                    {
                        // 「level >= ERROR」のように、演算子の前に空白を入れた書き方。列名は読み込み後に検証する。
                        int q = e;
                        while (q < _s.Length && char.IsWhiteSpace(_s[q])) q++;
                        if (q > e && OperatorAt(q) != null) { field = _s.Substring(_i, e - _i); opAt = q; }
                    }
                }
                if (field != null)
                {
                    string actual = null;
                    bool known = field == "*" || _fields.TryGetValue(field, out actual) || SearchExpression.IsVirtual(field, _rules);
                    if (actual == null) actual = field;
                    // 読み込み前は、演算子の前に空白を置いた CSV 列も仮に受け付ける。
                    // 空白のない path=/var/log などは従来どおり文字列にもなり得る。
                    if (known || _s[start] == '[' || (!_checkFields && char.IsWhiteSpace(_s[opAt - 1])))
                    {
                        if (!known && _checkFields) throw Error("列「" + field + "」が見つかりません", start);
                        return FieldTerm(t, actual, opAt);
                    }
                    if (_checkFields) _e.Notes.Add("「" + field + "」は列名として認識できないため、文字列として検索します。");
                }
                int end = _i;
                int depth = 0;
                while (end < _s.Length && !char.IsWhiteSpace(_s[end]))
                {
                    if (_s[end] == '(') depth++;
                    else if (_s[end] == ')') { if (depth == 0) break; depth--; }
                    end++;
                }
                t.Value = _s.Substring(_i, end - _i);
                if (Array.IndexOf(Operators, t.Value) >= 0) throw Error("「" + t.Value + "」の前に、CSV の列名または項目名がありません。文字列として探す場合は引用符で囲んでください", _i);
                _i = end;
                return _e.TermNode(t);
            }

            private SearchNode FieldTerm(SearchTerm t, string field, int opAt)
            {
                string op = OperatorAt(opAt);
                _i = opAt + op.Length;
                Ws();
                if (_i >= _s.Length || _s[_i] == ')' || Word("AND") || Word("OR") || Word("NOT")) throw Error("「" + field + op + "」の値がありません", opAt);
                t.Field = field;
                bool negate = false;
                switch (op)
                {
                    case ":": t.Mode = MatchMode.Contains; break;
                    case "=": t.Mode = MatchMode.Equal; break;
                    case "!=": t.Mode = MatchMode.Equal; negate = true; break;
                    case "^=": t.Mode = MatchMode.StartsWith; break;
                    case "$=": t.Mode = MatchMode.EndsWith; break;
                    case "~": t.Mode = MatchMode.Regex; break;
                    case ">": t.Mode = MatchMode.Greater; break;
                    case ">=": t.Mode = MatchMode.GreaterOrEqual; break;
                    case "<": t.Mode = MatchMode.Less; break;
                    default: t.Mode = MatchMode.LessOrEqual; break;
                }
                if (_i < _s.Length && _s[_i] == '"') Quoted(t);
                else if (op == "~" && _i < _s.Length && _s[_i] == '/')
                {
                    if (!RegexLiteral(t)) throw Error("正規表現の指定が正しくありません", _i);
                }
                else
                {
                    int e = _i;
                    int depth = 0;
                    while (e < _s.Length && !char.IsWhiteSpace(_s[e]))
                    {
                        if (_s[e] == '(') depth++;
                        else if (_s[e] == ')') { if (depth == 0) break; depth--; }
                        e++;
                    }
                    t.Value = _s.Substring(_i, e - _i);
                    if (t.Value.Length == 0) throw Error("「" + field + op + "」の値がありません", opAt);
                    _i = e;
                }
                SearchNode n = _e.TermNode(t);
                if (!negate) return n;
                SearchNode not = new SearchNode();
                not.Kind = NodeKind.Not;
                not.Children.Add(n);
                return not;
            }
        }
    }

    /// <summary>検索語 1 つを評価する。正規表現を保持するため、スレッドごとに生成する。</summary>
    public sealed class TermMatcher
    {
        private enum Source { AllColumns, Column, Message, Level, Stream, Group, Container, Task, Thread, File, Label, Status, Record, Line, Id, Json }

        private readonly SearchTerm _t;
        private readonly Regex _r;
        private readonly StringComparison _cmp;
        private readonly Source _src;
        private readonly int[] _cols;
        private readonly int _id;
        private readonly string _jsonKey;
        private readonly double _number;
        private readonly LogLevel _level;
        private readonly JsonDocument _json;

        /// <summary>直前の評価がタイムアウトしたかどうか。</summary>
        public bool TimedOut;
        public SearchTerm Term { get { return _t; } }

        // 既定では本文を読む。索引・出所・ファイル情報だけで判定できる項目に限って省略する。
        internal bool RequiresPayload
        {
            get
            {
                switch (_src)
                {
                    case Source.Level: case Source.Stream: case Source.Group: case Source.Container:
                    case Source.Task: case Source.Thread: case Source.File: case Source.Label:
                    case Source.Status: case Source.Record: return false;
                    default: return true;
                }
            }
        }

        internal bool RequiresIds { get { return _src == Source.Id; } }
        internal bool RequiresLine { get { return _src == Source.Line; } }

        // 全列検索と、複数列から本文を組み立てる場合は列を絞らない。
        internal bool SelectFields(InputFile file, bool[] fields)
        {
            switch (_src)
            {
                case Source.AllColumns: return false;
                case Source.Message:
                case Source.Json:
                    if (file.ColMessage < 0) return false;
                    fields[file.ColMessage] = true;
                    break;
                case Source.Column:
                    int column = _cols[file.Id];
                    if (column >= 0) fields[column] = true;
                    break;
            }
            return true;
        }

        public TermMatcher(SearchTerm t, LogStore store, int timeoutMs)
        {
            _t = t;
            _cmp = t.CaseSensitive ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            if (t.Mode == MatchMode.Regex)
            {
                RegexOptions o = RegexOptions.CultureInvariant | RegexOptions.Compiled;
                if (!t.CaseSensitive) o |= RegexOptions.IgnoreCase;
                if (t.Multiline) o |= RegexOptions.Multiline;
                if (t.Singleline) o |= RegexOptions.Singleline;
                _r = new Regex(t.Value, o, TimeSpan.FromMilliseconds(Math.Max(10, timeoutMs)));
            }
            if (t.Mode >= MatchMode.Greater)
            {
                double.TryParse(t.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out _number);
                Levels.TryParse(t.Value, out _level);
            }
            string f = t.Field;
            string k = f.ToLowerInvariant();
            _src = Source.Column;
            if (f == "*") _src = Source.AllColumns;
            else if (k.StartsWith("json.", StringComparison.Ordinal)) { _src = Source.Json; _jsonKey = f.Substring(5); _json = new JsonDocument(); }
            else
            {
                switch (k)
                {
                    case "message": _src = Source.Message; break;
                    case "level": _src = Source.Level; break;
                    case "stream": case "logstream": _src = Source.Stream; break;
                    case "group": case "loggroup": _src = Source.Group; break;
                    case "container": _src = Source.Container; break;
                    case "task": _src = Source.Task; break;
                    case "thread": _src = Source.Thread; break;
                    case "file": _src = Source.File; break;
                    case "label": _src = Source.Label; break;
                    case "httpstatus": _src = Source.Status; break;
                    case "record": _src = Source.Record; break;
                    case "line": _src = Source.Line; break;
                    default:
                        for (int i = 0; i < store.Rules.IdRules.Count; i++) if (string.Equals(store.Rules.IdRules[i].Id, f, StringComparison.OrdinalIgnoreCase)) { _src = Source.Id; _id = i; }
                        break;
                }
            }
            if (_src == Source.Column)
            {
                _cols = new int[store.Files.Count];
                for (int i = 0; i < _cols.Length; i++) _cols[i] = store.Files[i].FindColumn(f);
            }
        }

        /// <summary>一致した回数を返す (0 = 不一致)。</summary>
        public int Count(LogRecord r)
        {
            TimedOut = false;
            switch (_src)
            {
                case Source.AllColumns:
                    int n = 0;
                    for (int i = 0; i < r.Fields.Length; i++) n += CountIn(r.Fields[i]);
                    return n;
                case Source.Column:
                    int c = _cols[r.Index.FileId];
                    return c < 0 || c >= r.Fields.Length ? 0 : CountIn(r.Fields[c]);
                case Source.Message: return CountIn(r.Message);
                case Source.Level: return CountLevel(r.Level);
                case Source.Stream: return CountIn(r.Source.Stream);
                case Source.Group: return CountIn(r.Source.Group);
                case Source.Container: return CountIn(r.Source.Container);
                case Source.Task: return CountIn(r.Source.Task);
                case Source.Thread: return CountIn(r.Thread);
                case Source.File: return CountIn(r.File.Name);
                case Source.Label: return CountIn(r.File.Label);
                case Source.Status: return r.Index.HttpStatus == 0 ? 0 : CountIn(r.Index.HttpStatus.ToString(CultureInfo.InvariantCulture));
                case Source.Record: return CountIn(r.Index.RecordNo.ToString(CultureInfo.InvariantCulture));
                case Source.Line: return CountIn(r.LineNo.ToString(CultureInfo.InvariantCulture));
                case Source.Id: return CountIn(r.Ids[_id]);
                default: return CountJson(r);
            }
        }

        /// <summary>1 回以上一致するかどうかを返す (出現回数が不要な除外条件向け。最初の一致で打ち切る)。</summary>
        public bool Matches(LogRecord r)
        {
            TimedOut = false;
            switch (_src)
            {
                case Source.AllColumns:
                    for (int i = 0; i < r.Fields.Length; i++) if (MatchesIn(r.Fields[i])) return true;
                    return false;
                case Source.Column:
                    int c = _cols[r.Index.FileId];
                    return c >= 0 && c < r.Fields.Length && MatchesIn(r.Fields[c]);
                case Source.Message: return MatchesIn(r.Message);
                case Source.Level: return CountLevel(r.Level) > 0;
                case Source.Stream: return MatchesIn(r.Source.Stream);
                case Source.Group: return MatchesIn(r.Source.Group);
                case Source.Container: return MatchesIn(r.Source.Container);
                case Source.Task: return MatchesIn(r.Source.Task);
                case Source.Thread: return MatchesIn(r.Thread);
                case Source.File: return MatchesIn(r.File.Name);
                case Source.Label: return MatchesIn(r.File.Label);
                case Source.Status: return r.Index.HttpStatus != 0 && MatchesIn(r.Index.HttpStatus.ToString(CultureInfo.InvariantCulture));
                case Source.Record: return MatchesIn(r.Index.RecordNo.ToString(CultureInfo.InvariantCulture));
                case Source.Line: return MatchesIn(r.LineNo.ToString(CultureInfo.InvariantCulture));
                case Source.Id: return MatchesIn(r.Ids[_id]);
                default: return MatchesJson(r);
            }
        }

        private bool ParseJson(LogRecord r)
        {
            string m = r.Message;
            if (string.IsNullOrEmpty(m)) return false;
            if ((r.Index.Flags & RecFlags.Json) != 0)
            {
                int s = 0;
                while (s < m.Length && char.IsWhiteSpace(m[s])) s++;
                if (_json.TryParseWhole(m, s)) { _json.ExpandNested(); return true; }
            }
            int b = m.IndexOf("{\"", StringComparison.Ordinal);
            for (int tries = 0; b >= 0 && tries < 8; tries++)
            {
                if (_json.TryParse(m, b)) { _json.ExpandNested(); return true; }
                b = m.IndexOf("{\"", b + 2, StringComparison.Ordinal);
            }
            b = m.IndexOf('{');
            for (int tries = 0; b >= 0 && tries < 8; tries++)
            {
                if (_json.TryParse(m, b)) { _json.ExpandNested(); return true; }
                b = m.IndexOf('{', b + 1);
            }
            return false;
        }

        private int CountJson(LogRecord r)
        {
            if (!ParseJson(r)) return 0;
            int n = 0;
            for (int i = 0; i < _json.Fields.Count; i++) if (string.Equals(_json.Fields[i].Key, _jsonKey, StringComparison.OrdinalIgnoreCase)) n += CountIn(_json.Fields[i].Value);
            return n;
        }

        private bool MatchesJson(LogRecord r)
        {
            if (!ParseJson(r)) return false;
            for (int i = 0; i < _json.Fields.Count; i++) if (string.Equals(_json.Fields[i].Key, _jsonKey, StringComparison.OrdinalIgnoreCase) && MatchesIn(_json.Fields[i].Value)) return true;
            return false;
        }

        private int CountLevel(LogLevel lv)
        {
            switch (_t.Mode)
            {
                case MatchMode.Greater: return lv != LogLevel.UNKNOWN && lv > _level ? 1 : 0;
                case MatchMode.GreaterOrEqual: return lv != LogLevel.UNKNOWN && lv >= _level ? 1 : 0;
                case MatchMode.Less: return lv != LogLevel.UNKNOWN && lv < _level ? 1 : 0;
                case MatchMode.LessOrEqual: return lv != LogLevel.UNKNOWN && lv <= _level ? 1 : 0;
                default: return CountIn(Levels.Name((int)lv));
            }
        }

        private bool MatchesIn(string s)
        {
            if (s == null) return false;
            switch (_t.Mode)
            {
                case MatchMode.Contains:
                    return s.Length > 0 && _t.Value.Length > 0 && s.IndexOf(_t.Value, _cmp) >= 0;
                case MatchMode.Equal: return string.Equals(s, _t.Value, _cmp) || (s.Length > 0 && string.Equals(s.TrimEnd('\r', '\n'), _t.Value, _cmp));
                case MatchMode.StartsWith: return s.StartsWith(_t.Value, _cmp);
                case MatchMode.EndsWith: return s.EndsWith(_t.Value, _cmp) || s.TrimEnd('\r', '\n').EndsWith(_t.Value, _cmp);
                case MatchMode.Regex:
                    try { return _r.IsMatch(s); }
                    catch (RegexMatchTimeoutException) { TimedOut = true; return false; }
                default:
                    double v;
                    if (!double.TryParse(s.Trim(), NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out v)) return false;
                    if (_t.Mode == MatchMode.Greater) return v > _number;
                    if (_t.Mode == MatchMode.GreaterOrEqual) return v >= _number;
                    if (_t.Mode == MatchMode.Less) return v < _number;
                    return v <= _number;
            }
        }

        private int CountIn(string s)
        {
            if (s == null) return 0;
            switch (_t.Mode)
            {
                case MatchMode.Contains:
                    if (s.Length == 0 || _t.Value.Length == 0) return 0;
                    int n = 0, i = 0;
                    while ((i = s.IndexOf(_t.Value, i, _cmp)) >= 0) { n++; i += _t.Value.Length; if (i >= s.Length) break; }
                    return n;
                case MatchMode.Equal: return string.Equals(s, _t.Value, _cmp) || (s.Length > 0 && string.Equals(s.TrimEnd('\r', '\n'), _t.Value, _cmp)) ? 1 : 0;
                case MatchMode.StartsWith: return s.StartsWith(_t.Value, _cmp) ? 1 : 0;
                case MatchMode.EndsWith: return s.EndsWith(_t.Value, _cmp) || s.TrimEnd('\r', '\n').EndsWith(_t.Value, _cmp) ? 1 : 0;
                case MatchMode.Regex:
                    try
                    {
                        int c = 0;
                        for (Match m = _r.Match(s); m.Success; m = m.NextMatch()) c++;
                        return c;
                    }
                    catch (RegexMatchTimeoutException) { TimedOut = true; return 0; }
                default:
                    double v;
                    if (!double.TryParse(s.Trim(), NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out v)) return 0;
                    if (_t.Mode == MatchMode.Greater) return v > _number ? 1 : 0;
                    if (_t.Mode == MatchMode.GreaterOrEqual) return v >= _number ? 1 : 0;
                    if (_t.Mode == MatchMode.Less) return v < _number ? 1 : 0;
                    return v <= _number ? 1 : 0;
            }
        }

        /// <summary>画面表示の強調用に、文字列内の一致箇所 (開始位置, 長さ) を返す。</summary>
        public void Locate(string s, List<KeyValuePair<int, int>> spans, int max)
        {
            if (string.IsNullOrEmpty(s) || _t.Mode >= MatchMode.Greater || _src == Source.Level) return;
            if (_t.Mode == MatchMode.Regex)
            {
                try { for (Match m = _r.Match(s); m.Success && spans.Count < max; m = m.NextMatch()) if (m.Length > 0) spans.Add(new KeyValuePair<int, int>(m.Index, m.Length)); }
                catch (RegexMatchTimeoutException) { }
                return;
            }
            if (_t.Value.Length == 0) return;
            int i = 0;
            while (i < s.Length && spans.Count < max && (i = s.IndexOf(_t.Value, i, _cmp)) >= 0)
            {
                spans.Add(new KeyValuePair<int, int>(i, _t.Value.Length));
                i += _t.Value.Length;
            }
        }
    }

    #endregion

    #region SecurityManager

    // 提出資料用のマスキング。出力する文字列だけに適用し、入力ファイルと一時保存データは変更しない。

    public sealed class MaskRule
    {
        public string Id = "";
        public string Name = "";
        /// <summary>名前付きグループ v があればその部分だけを、なければ一致箇所全体を置き換える。</summary>
        public string Pattern = "";
        public string Label = "";
        public bool Enabled = true;
        public long Hits;
    }

    /// <summary>1 つの出力スレッドで使用する。</summary>
    public sealed class Masker
    {
        private readonly List<MaskRule> _rules = new List<MaskRule>();
        private readonly List<Regex> _regex = new List<Regex>();
        private readonly bool _numbered;
        private readonly Dictionary<string, string> _tokens = new Dictionary<string, string>(StringComparer.Ordinal);
        private readonly Dictionary<string, int> _counters = new Dictionary<string, int>(StringComparer.Ordinal);
        private readonly HashSet<string> _emitted = new HashSet<string>(StringComparer.Ordinal);
        private readonly Dictionary<string, MaskRule> _byName = new Dictionary<string, MaskRule>(StringComparer.Ordinal);
        private readonly List<KeyValuePair<string, string>> _literals = new List<KeyValuePair<string, string>>();
        private bool _probing;
        private const string Probe = "Abcd1234Efgh5678Ijkl";
        public long Timeouts;

        /// <summary>numbered=true なら同じ値に同じ番号を振り ([IP-1] など)、値を伏せたまま対応関係を追えるようにする。</summary>
        public Masker(IEnumerable<MaskRule> rules, bool numbered, int timeoutMs)
        {
            _numbered = numbered;
            foreach (MaskRule r in rules)
            {
                if (!r.Enabled) continue;
                try { _regex.Add(new Regex(r.Pattern, RegexOptions.CultureInvariant | RegexOptions.Compiled, TimeSpan.FromMilliseconds(timeoutMs))); }
                catch (ArgumentException ex) { throw new CwlException("CONFIG", "マスキング規則「" + r.Name + "」の正規表現が不正です: " + ex.Message, ex); }
                r.Hits = 0;
                _rules.Add(r);
            }
        }

        public IList<MaskRule> Rules { get { return _rules; } }

        public string Mask(string s)
        {
            if (string.IsNullOrEmpty(s)) return s;
            for (int i = 0; i < _regex.Count; i++)
            {
                try
                {
                    if (!_regex[i].IsMatch(s)) continue;
                    MaskRule rule = _rules[i];
                    string cur = s;
                    s = _regex[i].Replace(cur, delegate(Match m) { return Replace(rule, m, cur); });
                }
                catch (RegexMatchTimeoutException)
                {
                    // 照合しきれなかった文字列をそのまま出力すると漏えいにつながるため、全体を伏せる。
                    if (!_probing) Timeouts++;
                    return "[MASKED: 判定できないため全体を非表示]";
                }
            }
            foreach (KeyValuePair<string, string> l in _literals) s = ReplaceLiteral(s, l.Key, l.Value);
            return s;
        }

        /// <summary>
        /// 項目名と値が別々のセルに分かれている場合のマスキング。
        /// 「sessionId=値」のように項目名を手掛かりとする規則は、値だけを渡しても働かない。項目名だけで機密と分かる場合は、値の全体を伏せる。
        /// </summary>
        public string MaskField(string name, string value)
        {
            if (string.IsNullOrEmpty(value)) return value;
            MaskRule rule = RuleForName(name);
            if (rule == null) return Mask(value);
            if (!_probing) rule.Hits++;
            return Token(rule, value.Trim());
        }

        /// <summary>項目名だけで値を機密とみなす場合に true。</summary>
        public bool IsSensitiveName(string name) { return RuleForName(name) != null; }

        // 正規化や切り出しの後では機密列の境界を復元できないため、該当する抜粋は全体を伏せる。
        public string MaskExcerpt(LoadResult load, int seq, string text)
        {
            if (string.IsNullOrEmpty(text)) return text;
            InputFile file = load.Store.Files[load.Store.Index[seq].FileId];
            for (int i = 0; i < file.ColumnNames.Length; i++)
            {
                if (file.ColMessage >= 0 ? i != file.ColMessage : i == file.ColTimestamp || i == file.ColPtr) continue;
                if (IsSensitiveName(file.ColumnNames[i])) return "[MASKED: 機密列を含む本文のため非表示]";
            }
            return Mask(text);
        }

        private MaskRule RuleForName(string name)
        {
            if (string.IsNullOrEmpty(name)) return null;
            MaskRule rule;
            if (_byName.TryGetValue(name, out rule)) return rule;
            string head = name + "=";
            for (int i = 0; i < _regex.Count && rule == null; i++)
            {
                try
                {
                    Match m = _regex[i].Match(head + Probe);
                    Group g = m.Groups["v"];
                    if (m.Success && g.Success && g.Index == head.Length && g.Length == Probe.Length && !_regex[i].IsMatch(Probe)) rule = _rules[i];
                }
                catch (RegexMatchTimeoutException) { rule = _rules[i]; }
            }
            // CSV の同名列を区別するために付けた「 (2)」などの連番は、機密列の判定から外す。
            if (rule == null && name.EndsWith(")", StringComparison.Ordinal))
            {
                string original = Regex.Replace(name, @"(?: \([0-9]+\))+\z", "", RegexOptions.RightToLeft);
                if (original.Length < name.Length) rule = RuleForName(original);
            }
            _byName[name] = rule;
            return rule;
        }

        /// <summary>
        /// 利用者が検索条件などに指定した値が機密情報に当たるかを、実際のログで確かめる。
        /// マスキングによってログからその値が必ず消えるなら機密とみなし、以後はどこに現れても伏せる。
        /// </summary>
        public void Learn(IEnumerable<string> values, LoadResult load, IEnumerable<int[]> views, int maxScan)
        {
            List<string> rest = new List<string>();
            int[] seen = null, hidden = null;
            _probing = true;
            try
            {
                foreach (string v in values) if (!string.IsNullOrEmpty(v) && v.Trim().Length >= 3 && Mask(v) == v && !rest.Contains(v.Trim())) rest.Add(v.Trim());
                if (rest.Count == 0) return;
                seen = new int[rest.Count];
                hidden = new int[rest.Count];
                using (LogStore.Reader rd = load.Store.OpenReader())
                {
                    foreach (int[] view in views)
                    {
                        for (int i = 0; i < view.Length && i < maxScan; i++)
                        {
                            LogRecord r = rd.Read(view[i]);
                            for (int k = 0; k < rest.Count; k++)
                            {
                                if (seen[k] >= 100) continue;
                                bool found = false, left = false;
                                for (int c = 0; c < r.Fields.Length; c++)
                                {
                                    if (r.Fields[c] == null || r.Fields[c].IndexOf(rest[k], StringComparison.OrdinalIgnoreCase) < 0) continue;
                                    found = true;
                                    if (MaskField(r.File.ColumnNames[c], r.Fields[c]).IndexOf(rest[k], StringComparison.OrdinalIgnoreCase) >= 0) { left = true; break; }
                                }
                                if (found) { seen[k]++; if (!left) hidden[k]++; }
                            }
                        }
                    }
                }
            }
            finally { _probing = false; }
            MaskRule literal = new MaskRule();
            literal.Id = "condition";
            literal.Name = "検索条件などに指定した機密情報";
            literal.Label = "SECRET";
            for (int k = 0; k < rest.Count; k++) if (seen[k] > 0 && seen[k] == hidden[k]) { literal.Hits++; _literals.Add(new KeyValuePair<string, string>(rest[k], Token(literal, rest[k]))); }
            if (literal.Hits > 0) _rules.Add(literal);
        }

        private static string ReplaceLiteral(string s, string find, string with)
        {
            int i = s.IndexOf(find, StringComparison.OrdinalIgnoreCase);
            if (i < 0) return s;
            StringBuilder sb = new StringBuilder(s.Length + 16);
            int from = 0;
            for (; i >= 0; i = s.IndexOf(find, from, StringComparison.OrdinalIgnoreCase)) { sb.Append(s, from, i - from).Append(with); from = i + find.Length; }
            return sb.Append(s, from, s.Length - from).ToString();
        }

        private bool IsEmittedToken(string secret, Group g, string source)
        {
            if (_emitted.Contains(secret)) return true;
            // 「password=[AWS-SECRET-1]」のように、正規表現の都合で末尾の「]」を含まずに一致した既発行トークンも二重置換しない。
            if (g.Success && secret[0] == '[' && g.Index + g.Length < source.Length && source[g.Index + g.Length] == ']' && _emitted.Contains(secret + "]")) return true;
            return false;
        }

        private string Replace(MaskRule rule, Match m, string source)
        {
            Group g = m.Groups["v"];
            string secret = g.Success ? g.Value : m.Value;
            if (secret.Length == 0 || IsEmittedToken(secret, g, source)) return m.Value;
            if (!_probing) rule.Hits++;
            string token = Token(rule, secret);
            if (!g.Success) return token;
            return m.Value.Substring(0, g.Index - m.Index) + token + m.Value.Substring(g.Index - m.Index + g.Length);
        }

        private string Token(MaskRule rule, string secret)
        {
            if (_probing) return "[MASKED:" + rule.Label + "]";
            string token;
            if (_numbered)
            {
                string key = rule.Label + "\u0001" + secret;
                if (!_tokens.TryGetValue(key, out token))
                {
                    int n;
                    _counters.TryGetValue(rule.Label, out n);
                    _counters[rule.Label] = ++n;
                    token = "[" + rule.Label + "-" + n.ToString(CultureInfo.InvariantCulture) + "]";
                    _tokens[key] = token;
                    _emitted.Add(token);
                }
            }
            else
            {
                token = "[MASKED:" + rule.Label + "]";
                _emitted.Add(token);
            }
            return token;
        }
    }

    #endregion

    #region SheetData

    // Excel / CSV へ書き出す行データの生成。数式化・制御文字・文字数上限・マスキングへの対策をここに集約する。

    /// <summary>セルに書き込む文字列の安全化。</summary>
    public static class CellText
    {
        /// <summary>Excel の 1 セルの上限 (32,767 文字)。先頭に付ける「'」も数えられるため、実際の上限は 32,766 文字とする。</summary>
        public const int ExcelLimit = 32766;

        /// <summary>
        /// Excel のセルに原文どおり表示できる形へ変換する。
        /// 制御文字は対応する記号 (ESC → ␛ など)、CRLF は LF、タブは空白 4 文字で表す。
        /// </summary>
        public static string Normalize(string s)
        {
            if (string.IsNullOrEmpty(s)) return s;
            int i = 0;
            for (; i < s.Length; i++)
            {
                char c = s[i];
                if (c < ' ' ? c != '\n' : (c == '\u007F' || c >= '\uD800' && (c <= '\uDFFF' || c >= '\uFFFE'))) break;
            }
            if (i == s.Length) return s;
            StringBuilder sb = new StringBuilder(s.Length + 16);
            sb.Append(s, 0, i);
            for (; i < s.Length; i++)
            {
                char c = s[i];
                if (c == '\r') { sb.Append('\n'); if (i + 1 < s.Length && s[i + 1] == '\n') i++; }
                else if (c == '\n') sb.Append(c);
                else if (c == '\t') sb.Append("    ");
                else if (c < ' ') sb.Append((char)(0x2400 + c));
                else if (c == '\u007F') sb.Append('\u2421');
                else if (char.IsHighSurrogate(c) && i + 1 < s.Length && char.IsLowSurrogate(s[i + 1])) { sb.Append(c).Append(s[i + 1]); i++; }
                else if (char.IsSurrogate(c) || c >= '\uFFFE') sb.Append('\uFFFD');
                else sb.Append(c);
            }
            return sb.ToString();
        }

        /// <summary>Excel が数式として解釈する文字で始まるか。先頭の空白・タブ・改行は読み飛ばす (CSV を開くとき Excel がそれらを除いて数式にする)。</summary>
        public static bool IsRisky(string s)
        {
            if (string.IsNullOrEmpty(s)) return false;
            int i = 0;
            while (i < s.Length && (s[i] == ' ' || s[i] == '\t' || s[i] == '\r' || s[i] == '\n')) i++;
            if (i >= s.Length) return false;
            char c = s[i];
            return c == '=' || c == '+' || c == '-' || c == '@' || c == '\'';
        }

        /// <summary>
        /// Value2 に渡す文字列。先頭の「'」は Excel が接頭辞として扱い、セルの値には含まれない。
        /// これにより「=」などで始まる文字列も数式にならず、原文のまま残る。
        /// </summary>
        public static string Guard(string s) { return !string.IsNullOrEmpty(s) && IsRisky(s) ? "'" + s : s; }

        /// <summary>
        /// 文字ごとの表示幅 (「0」の幅 = 1)。Excel の列幅と同じ単位で行数を見積もるために使う。
        /// 実際のフォントで測定した値が設定されていなければ、半角=1、全角=2 とみなす。
        /// </summary>
        public static float[] CharWidths;

        private static double WidthOf(char c)
        {
            float[] w = CharWidths;
            if (w != null && w[c] > 0) return w[c];
            return c < 0x80 || (c >= 0xFF61 && c <= 0xFF9F) ? 1 : 2;
        }

        private static bool IsWide(char c) { return c >= 0x2E80; }

        /// <summary>1 行で表示したときの幅 (Excel の列幅と同じ単位)。</summary>
        public static double DisplayWidth(string s)
        {
            double w = 0;
            if (s != null) foreach (char c in s) w += WidthOf(c);
            return w;
        }

        /// <summary>
        /// 列幅 columnWidth で折り返した場合の行数。英数字の単語は途中で切らずに次の行へ送り、日本語は文字単位で折り返す。
        /// </summary>
        public static int Lines(string s, double columnWidth, int max)
        {
            if (string.IsNullOrEmpty(s)) return 1;
            double usable = Math.Max(1, columnWidth);
            int lines = 1;
            double cur = 0, word = 0;
            for (int i = 0; i <= s.Length; i++)
            {
                char c = i < s.Length ? s[i] : '\n';
                bool newline = c == '\n';
                bool breakable = newline || c == ' ' || c == '-' || IsWide(c);
                if (!breakable) { word += WidthOf(c); continue; }
                double tail = newline || IsWide(c) ? 0 : WidthOf(c);
                // 直前までの単語を配置する。
                if (word > 0)
                {
                    if (cur > 0 && cur + word > usable) { lines++; cur = 0; }
                    while (word > usable) { lines++; word -= usable; }
                    cur += word;
                    word = 0;
                }
                if (newline)
                {
                    if (i == s.Length) break;
                    lines++;
                    cur = 0;
                }
                else if (IsWide(c))
                {
                    double w = WidthOf(c);
                    if (cur + w > usable) { lines++; cur = 0; }
                    cur += w;
                }
                else cur += tail; // 行末の空白は折り返しの原因にならない
                if (lines >= max) return max;
            }
            return Math.Min(max, lines);
        }
    }

    /// <summary>セルの文字数上限を超え、別シートへ分割して出力する文字列。</summary>
    public sealed class LongText
    {
        public int No;
        public string Origin = "";
        public string FileName = "";
        public long RecordNo;
        public string Column = "";
        public int Chars;
        public int Seq = -1;
        /// <summary>解析エラーの原文の場合。</summary>
        public ParseIssue Issue;
        public int Field = -1;
    }

    /// <summary>レコードを表の行へ変換する。1 つの出力スレッドで使用する。</summary>
    public sealed class RowSource : IDisposable
    {
        private readonly LoadResult _load;
        private readonly FilterResult _filter;
        private readonly LogStore.Reader _reader;
        private readonly DisplayClock _clock;
        private readonly Masker _masker;
        private readonly int _limit;
        private readonly string _longSheet;
        private readonly Dictionary<InputFile, Dictionary<string, int>> _extraColumns = new Dictionary<InputFile, Dictionary<string, int>>();
        private readonly Dictionary<string, LongText> _longMap = new Dictionary<string, LongText>(StringComparer.Ordinal);
        public readonly List<LongText> LongTexts = new List<LongText>();
        /// <summary>数式として解釈される文字で始まり、保護したセルの数。</summary>
        public long GuardedCells;

        public RowSource(LoadResult load, FilterResult filter, DisplayClock clock, Masker masker, int cellLimit, string longSheetName)
        {
            _load = load;
            _filter = filter;
            _reader = load.Store.OpenReader();
            _clock = clock;
            _masker = masker;
            _limit = Math.Min(CellText.ExcelLimit, Math.Max(200, cellLimit));
            _longSheet = longSheetName;
        }

        /// <summary>マスキングと安全化を行ったうえで、セルに書き込む値を返す。</summary>
        public string Cell(string s)
        {
            if (string.IsNullOrEmpty(s)) return null;
            return Finish(_masker == null ? s : _masker.Mask(s));
        }

        /// <summary>項目名を手掛かりとするマスキングも適用する (値だけを 1 つのセルに書く場合)。</summary>
        public string CellOf(string name, string s)
        {
            if (string.IsNullOrEmpty(s)) return null;
            return Finish(_masker == null ? s : _masker.MaskField(name, s));
        }

        private string Finish(string s)
        {
            string t = CellText.Normalize(s);
            if (t.Length > _limit) t = Text.Left(t, _limit - 1) + "…";
            if (CellText.IsRisky(t)) { GuardedCells++; return "'" + t; }
            return t;
        }

        // 解析できなかったレコードは列を区別できない。項目名だけで機密と分かる列を持つファイルでは、原文を載せない。
        private bool HidesRaw(ParseIssue x)
        {
            if (_masker == null) return false;
            foreach (string n in _load.Store.Files[x.FileId].ColumnNames) if (_masker.IsSensitiveName(n)) return true;
            return false;
        }

        private string RawOf(ParseIssue x) { return HidesRaw(x) ? "[MASKED: 機密情報の列を特定できないため原文を非表示]" : _reader.ReadRaw(x); }

        private string Hide(string s, string column, int field) { return _masker == null ? s : (field >= 0 ? _masker.MaskField(column, s) : _masker.Mask(s)); }

        /// <summary>利用者向けの文章 (所見など)。マスキングだけを行う。</summary>
        public string Mask(string s) { return _masker == null ? s : _masker.Mask(s); }

        public string MaskExcerpt(int seq, string text) { return _masker == null ? text : _masker.MaskExcerpt(_load, seq, text); }

        /// <summary>抜粋のマスキングとセル安全化を 1 回で行う (二重マスキングを防ぐ)。</summary>
        public string CellExcerpt(int seq, string text)
        {
            if (string.IsNullOrEmpty(text)) return null;
            return Finish(MaskExcerpt(seq, text));
        }

        public string CellExcerpt(int seq, string text, int maxChars, bool firstLine)
        {
            return CellExcerpt(seq, text, maxChars, firstLine, null, null);
        }

        public string CellExcerpt(int seq, string text, int maxChars, bool firstLine, string prefix, string suffix)
        {
            if (string.IsNullOrEmpty(text) && string.IsNullOrEmpty(prefix) && string.IsNullOrEmpty(suffix)) return null;
            string s = string.IsNullOrEmpty(text) ? "" : MaskExcerpt(seq, text);
            if (firstLine) s = Text.FirstLine(s);
            if (maxChars > 0) s = Text.Ellipsis(s, maxChars);
            if (!string.IsNullOrEmpty(prefix)) s = prefix + s;
            if (!string.IsNullOrEmpty(suffix)) s = s + suffix;
            return Finish(s);
        }

        // 元のレコードは検索・集計にも使うため、出力用の本文だけを組み直す。
        private string MessageForOutput(LogRecord r)
        {
            if (_masker == null) return r.Message;
            int i = r.File.ColMessage;
            if (i < 0) return r.File.MessageOf(r.Fields, _masker);
            string name = r.File.ColumnNames[i];
            return _masker.IsSensitiveName(name) ? _masker.MaskField(name, r.Message) : r.Message;
        }

        private string LongCell(string s, string origin, LogRecord r, ParseIssue issue, string column, int field)
        {
            if (string.IsNullOrEmpty(s)) return null;
            string t = CellText.Normalize(Hide(s, column, field).TrimEnd('\r', '\n'));
            if (t.Length > _limit)
            {
                string key = (r != null ? "r" + r.Seq : "i" + issue.RawOffset) + "\u0001" + column;
                LongText e;
                if (!_longMap.TryGetValue(key, out e))
                {
                    e = new LongText();
                    e.No = LongTexts.Count + 1;
                    e.Origin = origin;
                    e.Column = column;
                    e.Chars = t.Length;
                    e.Field = field;
                    if (r != null) { e.Seq = r.Seq; e.FileName = r.File.Name; e.RecordNo = r.Index.RecordNo; }
                    else { e.Issue = issue; e.FileName = _load.Store.Files[issue.FileId].Name; e.RecordNo = issue.RecordNo; }
                    LongTexts.Add(e);
                    _longMap[key] = e;
                }
                string note = "…【" + t.Length.ToString("#,##0", CultureInfo.InvariantCulture) + " 文字のため省略。全文は「" + _longSheet + "」の No." + e.No.ToString(CultureInfo.InvariantCulture) + "】";
                t = Text.Left(t, _limit - note.Length) + note;
            }
            if (CellText.IsRisky(t)) { GuardedCells++; return "'" + t; }
            return t;
        }

        /// <summary>長文への参照番号と掲載内容はブックごとに管理する。</summary>
        public void BeginWorkbook()
        {
            _longMap.Clear();
            LongTexts.Clear();
        }

        public LogRecord Record(int seq) { return _reader.Read(seq); }

        public string ExcludeReason(int seq)
        {
            RecIndex ix = _load.Store.Index[seq];
            if (ix.ExcludeRule < 0 || ix.ExcludeRule >= _filter.Rules.Count) return "";
            ExcludeRule x = _filter.Rules[ix.ExcludeRule].Rule;
            return (x.Name.Length > 0 ? x.Name + ": " : "") + x.Describe(_masker);
        }

        public static string DispositionLabel(byte d)
        {
            switch ((Disposition)d)
            {
                case Disposition.Displayed: return "表示";
                case Disposition.Unmatched: return "検索不一致";
                case Disposition.Excluded: return "除外";
                case Disposition.OutOfRange: return "日時範囲外";
                case Disposition.NoTimestamp: return "日時不明";
                default: return "重複";
            }
        }

        public static string DuplicateLabel(byte k)
        {
            switch (k) { case 1: return "ID 一致"; case 2: return "別ファイルと内容一致"; case 3: return "同一ファイル内で内容一致"; default: return ""; }
        }

        // ForOutput で準備した表を Excel へまとめて渡す。識別子の先頭の 0 は保持する。
        public object[,] AggregateRows(AggregateTable table, int from, int count, int shown)
        {
            object[,] cells = new object[count, shown];
            for (int i = 0; i < count; i++)
            {
                string[] row = table.Rows[from + i];
                long ticks = table.Ticks[from + i];
                for (int c = 0; c < shown; c++)
                {
                    double v;
                    if (c == table.TimeColumn && ticks != TimestampParser.Unknown)
                        cells[i, c] = _clock.ToLocal(ticks).ToOADate();
                    else if (c != table.TimeColumn && table.Columns[c].AggKind != "key" && AggregateTable.TryNumber(row[c], out v))
                        cells[i, c] = v;
                    else if (!string.IsNullOrEmpty(row[c]))
                        cells[i, c] = Finish(row[c]);
                }
            }
            return cells;
        }

        // 列順はファイルごとに異なる。FindColumn と同じく、重複を解消した名前を元の見出しより優先する。
        private int ExtraColumn(InputFile file, string column)
        {
            Dictionary<string, int> map;
            if (!_extraColumns.TryGetValue(file, out map))
            {
                map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int i = file.Format.Columns.Length - 1; i >= 0; i--) map["col:" + file.Format.Columns[i].Original] = i;
                for (int i = file.ColumnNames.Length - 1; i >= 0; i--) map["col:" + file.ColumnNames[i]] = i;
                _extraColumns.Add(file, map);
            }
            int index;
            return map.TryGetValue(column, out index) ? index : -1;
        }

        /// <summary>
        /// 指定した列の値を持つ 2 次元配列を作る。
        /// columns: seq / no / time / timeText / level / basis / message / group / stream / container / task / thread / id:N / status / file / label / record / line / state / reason / dup / event / ingestion / col:列名
        /// </summary>
        public object[,] Rows(IList<int> seqs, int from, int count, string[] columns, int firstNo)
        {
            object[,] a = new object[count, columns.Length];
            LogRecord r = new LogRecord();
            for (int i = 0; i < count; i++)
            {
                _reader.ReadInto(seqs[from + i], r, true, true);
                for (int c = 0; c < columns.Length; c++) a[i, c] = Value(r, columns[c], firstNo + i);
            }
            return a;
        }

        private object Value(LogRecord r, string column, int no)
        {
            switch (column)
            {
                case "no": return (double)no;
                case "seq": return (double)(r.Seq + 1);
                case "time": return r.HasTime ? (object)_clock.ToLocal(r.Index.UtcTicks).ToOADate() : null;
                case "timeText": return Cell(r.TimestampText);
                case "level": return Levels.Name(r.Index.Level);
                case "basis": return _load.Store.LevelBasis[r.Index.LevelBasis];
                case "message": return LongCell(MessageForOutput(r), "ログ", r, null, "メッセージ", -1);
                case "group": return Cell(r.Source.Group);
                case "stream": return Cell(r.Source.Stream);
                case "container": return Cell(r.Source.Container);
                case "task": return Cell(r.Source.Task);
                case "thread": return Cell(r.Thread);
                case "status": return r.Index.HttpStatus > 0 ? (object)(double)r.Index.HttpStatus : null;
                case "file": return Cell(r.File.Name);
                case "label": return Cell(r.File.Label);
                case "record": return (double)r.Index.RecordNo;
                case "line": return (double)r.LineNo;
                case "state": return DispositionLabel(r.Index.Disposition);
                case "reason": return Cell(ExcludeReason(r.Seq));
                case "dup": return DuplicateLabel(r.Index.DupKind);
                case "event": return Cell(RoleField(r, r.File.ColEventId));
                case "ingestion": return Cell(RoleField(r, r.File.ColIngestion));
            }
            if (column.StartsWith("id:", StringComparison.Ordinal))
            {
                int i = int.Parse(column.Substring(3), CultureInfo.InvariantCulture);
                return i < r.Ids.Length ? CellOf(_load.Store.Rules.IdRules[i].Id, r.Ids[i]) : null;
            }
            if (column.StartsWith("col:", StringComparison.Ordinal))
            {
                int i = ExtraColumn(r.File, column);
                return i >= 0 && i < r.Fields.Length ? LongCell(r.Fields[i], "ログ", r, null, r.File.ColumnNames[i], i) : null;
            }
            throw new ArgumentException("column: " + column);
        }

        private static string RoleField(LogRecord r, int column) { return column >= 0 && column < r.Fields.Length ? r.Fields[column] : null; }

        /// <summary>解析エラー・警告の一覧。</summary>
        public object[,] Issues(IList<ParseIssue> issues, int from, int count, int firstNo)
        {
            object[,] a = new object[count, 9];
            for (int i = 0; i < count; i++)
            {
                ParseIssue x = issues[from + i];
                a[i, 0] = (double)(firstNo + i);
                a[i, 1] = x.IsError ? "解析不能" : "警告";
                a[i, 2] = Cell(_load.Store.Files[x.FileId].Name);
                a[i, 3] = x.RecordNo > 0 ? (object)(double)x.RecordNo : null;
                a[i, 4] = (double)x.LineFrom;
                a[i, 5] = (double)x.LineTo;
                a[i, 6] = x.Kind;
                a[i, 7] = Mask(x.Reason);
                a[i, 8] = LongCell(RawOf(x), "解析エラー", null, x, "原文", -1);
            }
            return a;
        }

        /// <summary>長文ログを 1 セルに収まる長さへ分割した行。[No, 分割番号, 分割数, 内容]</summary>
        public List<object[]> LongTextParts(LongText t)
        {
            string s;
            if (t.Issue != null) s = RawOf(t.Issue);
            else { LogRecord r = _reader.Read(t.Seq); s = t.Field >= 0 ? r.Fields[t.Field] : MessageForOutput(r); }
            s = CellText.Normalize(Hide(s, t.Column, t.Field).TrimEnd('\r', '\n'));
            List<string> parts = new List<string>();
            int i = 0;
            while (i < s.Length)
            {
                string p = Text.Left(s.Substring(i, Math.Min(_limit, s.Length - i)), _limit);
                if (i + p.Length < s.Length && char.IsHighSurrogate(p[p.Length - 1])) p = p.Substring(0, p.Length - 1);
                parts.Add(p);
                i += p.Length;
            }
            List<object[]> rows = new List<object[]>();
            for (int k = 0; k < parts.Count; k++)
            {
                if (CellText.IsRisky(parts[k])) GuardedCells++;
                rows.Add(new object[] { (double)t.No, (double)(k + 1), (double)parts.Count, CellText.Guard(parts[k]) });
            }
            return rows;
        }

        /// <summary>行ごとの表示行数の見積もり (列 index の文字列を width 桁で折り返した場合)。</summary>
        public static int[] EstimateLines(object[,] rows, int[] wrapColumns, double[] widths, int maxLines)
        {
            int n = rows.GetLength(0);
            int[] r = new int[n];
            for (int i = 0; i < n; i++)
            {
                int m = 1;
                for (int k = 0; k < wrapColumns.Length; k++)
                {
                    string s = rows[i, wrapColumns[k]] as string;
                    if (s != null) m = Math.Max(m, CellText.Lines(s, widths[k], maxLines));
                }
                r[i] = m;
            }
            return r;
        }

        /// <summary>
        /// ログ一覧を CSV (UTF-8 BOM つき) へ書き出す。数式として解釈される文字で始まる値には先頭に「'」を付ける。
        /// 原本は入力ファイルとして残るため、この CSV は閲覧用の写しとして扱う。
        /// </summary>
        public long WriteCsv(string path, IList<int> seqs, string[] columns, string[] headers, ProgressState progress)
        {
            if (progress != null) progress.ThrowIfCancelled();
            string temp = Path.Combine(Path.GetDirectoryName(path), Path.GetRandomFileName());
            FileStream stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None, 1 << 20);
            try
            {
                using (stream)
                using (StreamWriter w = new StreamWriter(stream, new UTF8Encoding(true)))
                    WriteCsvRows(w, seqs, columns, headers, progress);
                if (progress != null) progress.ThrowIfCancelled();
                File.Move(temp, path);
            }
            catch
            {
                File.Delete(temp);
                throw;
            }
            return seqs.Count;
        }

        private void WriteCsvRows(StreamWriter w, IList<int> seqs, string[] columns, string[] headers, ProgressState progress)
        {
            w.NewLine = "\r\n";
            for (int c = 0; c < headers.Length; c++) { if (c > 0) w.Write(','); w.Write(Quote(CsvSafe(headers[c]))); }
            w.WriteLine();
            LogRecord r = new LogRecord();
            for (int i = 0; i < seqs.Count; i++)
            {
                if ((i & 4095) == 0 && progress != null) { progress.ThrowIfCancelled(); progress.Report(i); }
                _reader.ReadInto(seqs[i], r, true, true);
                for (int c = 0; c < columns.Length; c++)
                {
                    if (c > 0) w.Write(',');
                    string v;
                    if (columns[c] == "time") v = r.HasTime ? _clock.ToLocal(r.Index.UtcTicks).ToString("yyyy-MM-dd HH:mm:ss.fffffff", CultureInfo.InvariantCulture) : "";
                    else if (columns[c] == "message") v = CsvSafe(MessageForOutput(r));
                    else if (columns[c].StartsWith("col:", StringComparison.Ordinal))
                    {
                        int k = ExtraColumn(r.File, columns[c]);
                        v = k >= 0 && k < r.Fields.Length ? CellText.Guard(Hide(r.Fields[k], r.File.ColumnNames[k], k)) : "";
                    }
                    else
                    {
                        object o = Value(r, columns[c], i + 1);
                        v = o == null ? "" : (o is double ? ((double)o).ToString("0", CultureInfo.InvariantCulture) : (string)o);
                    }
                    w.Write(Quote(v));
                }
                w.WriteLine();
            }
        }

        private string CsvSafe(string s) { return CellText.Guard(_masker == null ? s : _masker.Mask(s)); }

        private static readonly char[] CsvSpecial = { ',', '"', '\r', '\n' };

        private static string Quote(string s)
        {
            if (s == null) return "";
            if (s.IndexOfAny(CsvSpecial) < 0) return s;
            return "\"" + s.Replace("\"", "\"\"") + "\"";
        }

        public void Dispose() { _reader.Dispose(); }
    }

    #endregion

    #region Statistics

    // 記述統計。計算方式の定義は docs/DesignDocument.md に記載する。

    public enum PercentileMethod
    {
        /// <summary>線形補間。Excel の PERCENTILE.INC と同じ (順位 = p × (n - 1))。</summary>
        Inclusive = 0,
        /// <summary>最近順位法。実在する測定値を返す (順位 = ceil(p × n))。</summary>
        NearestRank = 1
    }

    /// <summary>測定値の分布。値がない項目は null (算出不可)。</summary>
    public sealed class Distribution
    {
        public long Count;
        public double? Min, Max, Mean, Median, StdDev, P90, P95, P99;
        public double Threshold;
        public long OverThreshold;
        public double? OverRate;

        /// <summary>values は並べ替えて使用する。</summary>
        public static Distribution From(double[] values, PercentileMethod method, double threshold)
        {
            Distribution d = new Distribution();
            d.Count = values.Length;
            d.Threshold = threshold;
            if (values.Length == 0) return d;
            Array.Sort(values);
            d.Min = values[0];
            d.Max = values[values.Length - 1];
            d.Mean = Stats.Mean(values);
            d.Median = Stats.Percentile(values, 0.5, method);
            d.P90 = Stats.Percentile(values, 0.90, method);
            d.P95 = Stats.Percentile(values, 0.95, method);
            d.P99 = Stats.Percentile(values, 0.99, method);
            d.StdDev = Stats.SampleStdDev(values, d.Mean.Value);
            if (threshold > 0)
            {
                foreach (double v in values) if (v > threshold) d.OverThreshold++;
                d.OverRate = (double)d.OverThreshold / values.Length;
            }
            return d;
        }
    }

    public sealed class HistogramBin
    {
        public double From;
        public double To;
        public string Label = "";
        public long Count;
    }

    public static class Stats
    {
        /// <summary>sorted は昇順。p は 0～1。</summary>
        public static double Percentile(double[] sorted, double p, PercentileMethod method)
        {
            int n = sorted.Length;
            if (n == 0) throw new ArgumentException("値がありません。");
            if (method == PercentileMethod.NearestRank)
            {
                int k = (int)Math.Ceiling(p * n - 1e-9);
                return sorted[Math.Min(n - 1, Math.Max(0, k - 1))];
            }
            double pos = p * (n - 1);
            int i = (int)Math.Floor(pos);
            if (i >= n - 1) return sorted[n - 1];
            double frac = pos - i;
            return sorted[i] + (sorted[i + 1] - sorted[i]) * frac;
        }

        /// <summary>誤差補正つき加算 (Neumaier) による算術平均。</summary>
        public static double Mean(double[] v)
        {
            double sum = 0, c = 0;
            for (int i = 0; i < v.Length; i++)
            {
                double t = sum + v[i];
                if (Math.Abs(sum) >= Math.Abs(v[i])) c += (sum - t) + v[i]; else c += (v[i] - t) + sum;
                sum = t;
            }
            return (sum + c) / v.Length;
        }

        /// <summary>標本標準偏差 (n - 1 で割る。Excel の STDEV.S と同じ)。2 件未満は算出不可。</summary>
        public static double? SampleStdDev(double[] v, double mean)
        {
            if (v.Length < 2) return null;
            double s = 0, e = 0;
            for (int i = 0; i < v.Length; i++) { double d = v[i] - mean; s += d * d; e += d; }
            return Math.Sqrt(Math.Max(0, (s - e * e / v.Length) / (v.Length - 1)));
        }

        /// <summary>1-2-5 系列の区切りによる度数分布 (下限以上・上限未満)。両端の空区間は省く。</summary>
        public static List<HistogramBin> Histogram(double[] sorted)
        {
            List<HistogramBin> all = new List<HistogramBin>();
            if (sorted.Length == 0) return all;
            List<double> edges = new List<double>();
            edges.Add(double.NegativeInfinity);
            edges.Add(0);
            double[] steps = { 1, 2, 5 };
            for (double b = sorted[sorted.Length - 1] < 1 ? 0.001 : 1; b <= 1e9; b *= 10) foreach (double s in steps) edges.Add(b * s);
            edges.Add(double.PositiveInfinity);
            int i = 0;
            for (int k = 0; k + 1 < edges.Count; k++)
            {
                HistogramBin h = new HistogramBin();
                h.From = edges[k];
                h.To = edges[k + 1];
                while (i < sorted.Length && sorted[i] < h.To) { h.Count++; i++; }
                h.Label = double.IsNegativeInfinity(h.From) ? "0 未満" : (double.IsPositiveInfinity(h.To) ? Num(h.From) + " 以上" : Num(h.From) + "～" + Num(h.To));
                all.Add(h);
            }
            int a = 0, z = all.Count - 1;
            while (a < z && all[a].Count == 0) a++;
            while (z > a && all[z].Count == 0) z--;
            return all.GetRange(a, z - a + 1);
        }

        private static string Num(double v) { return v.ToString("#,##0.###", CultureInfo.InvariantCulture); }
    }

    #endregion

    #region TimeSeriesAnalyzer

    // 時系列の集計区間。区間は表示タイムゾーンの区切りのよい時刻にそろえ、ログのない区間も 0 件として残す。

    public static class TimeSeriesAnalyzer
    {
        private static readonly long[] Steps =
        {
            TimeSpan.TicksPerSecond, 10 * TimeSpan.TicksPerSecond, 30 * TimeSpan.TicksPerSecond, TimeSpan.TicksPerMinute, 5 * TimeSpan.TicksPerMinute, 10 * TimeSpan.TicksPerMinute,
            15 * TimeSpan.TicksPerMinute, 30 * TimeSpan.TicksPerMinute, TimeSpan.TicksPerHour, 3 * TimeSpan.TicksPerHour, 6 * TimeSpan.TicksPerHour, 12 * TimeSpan.TicksPerHour,
            TimeSpan.TicksPerDay, 7 * TimeSpan.TicksPerDay, 30 * TimeSpan.TicksPerDay
        };

        /// <summary>区間数が maxBuckets 以下になる、最も細かい標準間隔。</summary>
        public static long Suggest(long rangeTicks, int maxBuckets)
        {
            foreach (long s in Steps) if (rangeTicks / s + 1 <= maxBuckets) return s;
            long last = Steps[Steps.Length - 1];
            return ((rangeTicks / maxBuckets) / last + 1) * last;
        }

        public static string IntervalName(long ticks)
        {
            if (ticks <= 0) return "";
            if (ticks % TimeSpan.TicksPerDay == 0) return (ticks / TimeSpan.TicksPerDay).ToString(CultureInfo.InvariantCulture) + " 日";
            if (ticks % TimeSpan.TicksPerHour == 0) return (ticks / TimeSpan.TicksPerHour).ToString(CultureInfo.InvariantCulture) + " 時間";
            if (ticks % TimeSpan.TicksPerMinute == 0) return (ticks / TimeSpan.TicksPerMinute).ToString(CultureInfo.InvariantCulture) + " 分";
            return (ticks / (double)TimeSpan.TicksPerSecond).ToString("0.###", CultureInfo.InvariantCulture) + " 秒";
        }

        /// <summary>空の区間を作る。requested=0 なら自動で間隔を決める。</summary>
        public static TimeSeries Create(long start, long end, long requested, int autoBuckets, int maxBuckets, DisplayClock clock)
        {
            TimeSeries s = new TimeSeries();
            s.RequestedTicks = requested;
            s.AutoInterval = requested <= 0;
            s.IntervalTicks = requested > 0 ? requested : Suggest(end - start, autoBuckets);
            if ((end - start) / s.IntervalTicks + 1 > maxBuckets)
            {
                s.IntervalTicks = Suggest(end - start, maxBuckets);
                s.Coarsened = true;
            }
            long t = clock.BucketStart(start, s.IntervalTicks);
            while (t <= end)
            {
                // 期間の長さだけでは端の不完全な区間や夏時間の影響を数えられない。
                // 実際に上限に達しても未集計の期間が残る場合は、次の標準間隔で作り直す。
                if (s.Buckets.Count == maxBuckets && maxBuckets >= 2)
                {
                    s.Buckets.Clear();
                    s.IntervalTicks = Suggest(s.IntervalTicks * maxBuckets, maxBuckets);
                    s.Coarsened = true;
                    t = clock.BucketStart(start, s.IntervalTicks);
                    continue;
                }
                Bucket b = new Bucket();
                b.Start = t;
                long next = clock.BucketStart(t + s.IntervalTicks, s.IntervalTicks);
                // 夏時間の終わりに同じ区間へ戻ることがあるため、必ず前へ進める。
                for (long add = TimeSpan.TicksPerMinute * 30; next <= t; add += TimeSpan.TicksPerMinute * 30) next = clock.BucketStart(t + s.IntervalTicks + add, s.IntervalTicks);
                b.End = next;
                b.Partial = b.Start < start || b.End > end + 1;
                s.Buckets.Add(b);
                t = next;
            }
            return s;
        }

        public static int Locate(List<Bucket> buckets, long ticks)
        {
            int lo = 0, hi = buckets.Count - 1;
            while (lo < hi)
            {
                int mid = (lo + hi + 1) / 2;
                if (buckets[mid].Start <= ticks) lo = mid; else hi = mid - 1;
            }
            return buckets.Count > 0 && buckets[lo].Start <= ticks && ticks < buckets[lo].End ? lo : -1;
        }

        public static void Finish(TimeSeries s)
        {
            long total = 0;
            s.EmptyBuckets = s.TotalErrors = 0;
            s.Peak = s.PeakError = null;
            foreach (Bucket b in s.Buckets)
            {
                total += b.Total;
                s.TotalErrors += b.Error;
                if (b.Total == 0) s.EmptyBuckets++;
                if (b.Total > 0 && (s.Peak == null || b.Total > s.Peak.Total)) s.Peak = b;
                if (b.Error > 0 && (s.PeakError == null || b.Error > s.PeakError.Error)) s.PeakError = b;
            }
            s.MeanPerBucket = s.Buckets.Count == 0 ? 0 : (double)total / s.Buckets.Count;
        }

        /// <summary>グラフ用に、連続する区間を合算して点数を減らす (件数は加算できるため、合計は変わらない)。</summary>
        public static TimeSeries ForChart(TimeSeries s, long start, long end, int maxPoints, DisplayClock clock)
        {
            if (s.Buckets.Count <= maxPoints) return s;
            long interval = Suggest(end - start, maxPoints);
            if (interval % s.IntervalTicks != 0) interval = ((interval / s.IntervalTicks) + 1) * s.IntervalTicks;
            TimeSeries c = Create(start, end, interval, maxPoints, int.MaxValue, clock);
            int k = 0;
            foreach (Bucket b in s.Buckets)
            {
                while (k + 1 < c.Buckets.Count && c.Buckets[k + 1].Start <= b.Start) k++;
                Bucket t = c.Buckets[k];
                t.Total += b.Total; t.Matched += b.Matched; t.Error += b.Error; t.Warn += b.Warn;
                for (int i = 0; i < t.Levels.Length; i++) t.Levels[i] += b.Levels[i];
            }
            Finish(c);
            return c;
        }
    }

    #endregion

    #region TimestampParser

    // 日時文字列の解析。内部表現は UTC の Ticks (100 ナノ秒単位)。
    // タイムゾーン情報を持たない値は、利用者が指定した入力タイムゾーンで解釈し、その件数を数える。

    public enum TsKind
    {
        None = 0,
        /// <summary>タイムゾーン情報つき (Z、オフセット、JST など)。</summary>
        WithZone = 1,
        /// <summary>タイムゾーン情報なし。入力タイムゾーンの指定に従って解釈した。</summary>
        WithoutZone = 2,
        /// <summary>Unix Epoch (定義上 UTC)。</summary>
        Epoch = 3
    }

    public enum EpochUnit { Auto = 0, Seconds = 1, Milliseconds = 2, Microseconds = 3, Nanoseconds = 4 }

    /// <summary>スレッドごとに 1 つ生成して使用する (内部に変換キャッシュを持つ)。</summary>
    public sealed class TimestampParser
    {
        public const long Unknown = long.MinValue;
        private static readonly long EpochTicks = new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc).Ticks;
        private static readonly long MaxTicks = DateTime.MaxValue.Ticks;

        private readonly TimeZoneInfo _zone;
        private readonly bool _fixedOffset;
        private readonly long _baseOffset;
        private readonly string _customFormat;
        private readonly EpochUnit _epochUnit;
        private long _cacheHour = long.MinValue;
        private long _cacheOffset;

        /// <summary>夏時間の切り替えで 2 通りに解釈できた件数 (標準時として解釈)。</summary>
        public long AmbiguousLocalTimes;

        public TimestampParser(TimeZoneInfo inputZone, EpochUnit epochUnit, string customFormat)
        {
            _zone = inputZone ?? TimeZoneInfo.Utc;
            _fixedOffset = !_zone.SupportsDaylightSavingTime && _zone.GetAdjustmentRules().Length == 0;
            _baseOffset = _zone.BaseUtcOffset.Ticks;
            _epochUnit = epochUnit;
            _customFormat = string.IsNullOrWhiteSpace(customFormat) ? null : customFormat;
        }

        public bool TryParse(string text, out long utcTicks, out TsKind kind, out string reason)
        {
            utcTicks = Unknown;
            kind = TsKind.None;
            reason = null;
            if (string.IsNullOrWhiteSpace(text)) { reason = "日時が空です"; return false; }
            string s = text.Trim();

            if (_customFormat != null)
            {
                DateTimeOffset dto;
                if (!DateTimeOffset.TryParseExact(s, _customFormat, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.AssumeUniversal, out dto))
                {
                    reason = "指定された日時書式「" + _customFormat + "」に一致しません";
                    return false;
                }
                if (FormatHasZone(_customFormat)) { utcTicks = dto.UtcTicks; kind = TsKind.WithZone; return true; }
                kind = TsKind.WithoutZone;
                return LocalToUtc(dto.DateTime.Ticks, out utcTicks, out reason);
            }

            char c0 = s[0];
            if (c0 >= '0' && c0 <= '9')
            {
                if (IsNumeric(s)) return ParseNumeric(s, out utcTicks, out kind, out reason);
                if (TryParseIsoLike(s, out utcTicks, out kind, out reason)) return true;
                if (reason != null) return false;
            }
            return TryParseOther(s, out utcTicks, out kind, out reason);
        }

        private static bool FormatHasZone(string f)
        {
            char quote = '\0';
            for (int i = 0; i < f.Length; i++)
            {
                char c = f[i];
                if (quote != '\0') { if (c == quote) quote = '\0'; }
                else if (c == '\'' || c == '"') quote = c;
                else if (c == '\\') i++;
                else if (c == 'z' || c == 'K') return true;
            }
            return false;
        }

        private static bool IsNumeric(string s)
        {
            bool dot = false;
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (c >= '0' && c <= '9') continue;
                if (c == '.' && !dot && i > 0 && i < s.Length - 1) { dot = true; continue; }
                return false;
            }
            return true;
        }

        private bool ParseNumeric(string s, out long utcTicks, out TsKind kind, out string reason)
        {
            utcTicks = Unknown;
            kind = TsKind.None;
            reason = null;
            int dot = s.IndexOf('.');
            string ip = dot < 0 ? s : s.Substring(0, dot);
            string fp = dot < 0 ? "" : s.Substring(dot + 1);

            // yyyyMMdd / yyyyMMddHHmmss / yyyyMMddHHmmssfff。Epoch と桁数が重なるため、暦日として妥当な場合だけ採用する。
            if (_epochUnit == EpochUnit.Auto && (ip.Length == 8 || ip.Length == 14 || ip.Length == 17) && (ip.StartsWith("19", StringComparison.Ordinal) || ip.StartsWith("20", StringComparison.Ordinal)))
            {
                int y = Num(ip, 0, 4), mo = Num(ip, 4, 2), d = Num(ip, 6, 2);
                int h = 0, mi = 0, se = 0;
                long frac = 0;
                if (ip.Length >= 14) { h = Num(ip, 8, 2); mi = Num(ip, 10, 2); se = Num(ip, 12, 2); }
                if (ip.Length == 17) frac = Num(ip, 14, 3) * TimeSpan.TicksPerMillisecond;
                else if (fp.Length > 0) frac = Fraction(fp, 0, fp.Length);
                long local;
                if (Compose(y, mo, d, h, mi, se, frac, out local)) { kind = TsKind.WithoutZone; return LocalToUtc(local, out utcTicks, out reason); }
            }

            if (ip.Length > 20) { reason = "数値の桁数が日時として解釈できる範囲を超えています"; return false; }
            decimal v;
            if (!decimal.TryParse(s, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out v)) { reason = "数値として解釈できません"; return false; }
            EpochUnit u = _epochUnit;
            if (u == EpochUnit.Auto)
            {
                int n = ip.Length;
                if (n <= 8) { reason = "数値の桁数が少なく Unix Epoch と判断できません"; return false; }
                u = n <= 11 ? EpochUnit.Seconds : (n <= 14 ? EpochUnit.Milliseconds : (n <= 17 ? EpochUnit.Microseconds : EpochUnit.Nanoseconds));
            }
            decimal ticks;
            switch (u)
            {
                case EpochUnit.Seconds: ticks = v * TimeSpan.TicksPerSecond; break;
                case EpochUnit.Milliseconds: ticks = v * TimeSpan.TicksPerMillisecond; break;
                case EpochUnit.Microseconds: ticks = v * 10m; break;
                default: ticks = v / 100m; break;
            }
            if (ticks > (decimal)(MaxTicks - EpochTicks)) { reason = "Unix Epoch の値が日時の範囲を超えています"; return false; }
            utcTicks = EpochTicks + (long)Math.Floor(ticks);
            kind = TsKind.Epoch;
            return true;
        }

        private static int Num(string s, int i, int n)
        {
            int v = 0;
            for (int k = 0; k < n; k++)
            {
                if (i + k >= s.Length) return -1;
                int d = s[i + k] - '0';
                if (d < 0 || d > 9) return -1;
                v = v * 10 + d;
            }
            return v;
        }

        private static long Fraction(string s, int i, int n)
        {
            long v = 0;
            for (int k = 0; k < 7; k++) v = v * 10 + (k < n ? s[i + k] - '0' : 0); // 100 ナノ秒未満は切り捨て。原文は別に保持する。
            return v;
        }

        private static bool Compose(int y, int mo, int d, int h, int mi, int se, long frac, out long ticks)
        {
            ticks = 0;
            if (y < 1 || y > 9999 || mo < 1 || mo > 12 || d < 1 || d > DateTime.DaysInMonth(y, mo)) return false;
            if (h < 0 || h > 24 || mi < 0 || mi > 59 || se < 0 || se > 60) return false;
            if (h == 24 && (mi != 0 || se != 0 || frac != 0)) return false;
            ticks = new DateTime(y, mo, d).Ticks + h * TimeSpan.TicksPerHour + mi * TimeSpan.TicksPerMinute + se * TimeSpan.TicksPerSecond + frac;
            // 24:00:00 は翌日 0 時になる。9999-12-31 24:00:00 のように範囲を超える加算は、ここで拒否する。
            // 呼び出し側の new DateTime(ticks) が例外を投げると、1 件の不正な日時でファイル全体の読み込みが止まる。
            return ticks >= 0 && ticks <= MaxTicks;
        }

        /// <summary>yyyy-MM-dd[T ]HH:mm[:ss[.,fffffffff]][ ][Z|±HH[:]mm|UTC|GMT|JST] と、区切りが / の形式。</summary>
        private bool TryParseIsoLike(string s, out long utcTicks, out TsKind kind, out string reason)
        {
            utcTicks = Unknown;
            kind = TsKind.None;
            reason = null;
            int n = s.Length, i = 0;
            int y = Num(s, 0, 4);
            if (y < 0 || n < 8) return false;
            char sep = s[4];
            if (sep != '-' && sep != '/') return false;
            i = 5;
            int mo = Digits(s, ref i, 2);
            if (mo < 0 || i >= n || s[i] != sep) return false;
            i++;
            int d = Digits(s, ref i, 2);
            if (d < 0) return false;
            int h = 0, mi = 0, se = 0;
            long frac = 0;
            long local;
            if (i < n)
            {
                if (s[i] == 'T' || s[i] == 't' || s[i] == '_') i++;
                else if (s[i] == ' ') { while (i < n && s[i] == ' ') i++; }
                else return false;
                if (i < n && (s[i] < '0' || s[i] > '9')) return false; // 午前/午後・曜日つきなどは別の解析へ
                h = Digits(s, ref i, 2);
                if (h < 0 || i >= n || s[i] != ':') return false;
                i++;
                mi = Digits(s, ref i, 2);
                if (mi < 0) return false;
                if (i < n && s[i] == ':')
                {
                    i++;
                    se = Digits(s, ref i, 2);
                    if (se < 0) return false;
                    if (i < n && (s[i] == '.' || s[i] == ',' || s[i] == ':'))
                    {
                        int st = i + 1, e = st;
                        while (e < n && s[e] >= '0' && s[e] <= '9') e++;
                        if (e == st) return false;
                        frac = Fraction(s, st, e - st);
                        i = e;
                    }
                }
            }
            if (!Compose(y, mo, d, h, mi, se, frac, out local)) { reason = "存在しない日付または時刻です"; return false; }
            while (i < n && s[i] == ' ') i++;
            if (i >= n) { kind = TsKind.WithoutZone; return LocalToUtc(local, out utcTicks, out reason); }
            long off;
            if (!TryZone(s, i, out off)) return false;
            utcTicks = local - off;
            if (utcTicks < 0 || utcTicks > MaxTicks) { reason = "日時の範囲を超えています"; utcTicks = Unknown; return false; }
            kind = TsKind.WithZone;
            return true;
        }

        private static int Digits(string s, ref int i, int max)
        {
            int v = 0, k = 0;
            while (k < max && i < s.Length && s[i] >= '0' && s[i] <= '9') { v = v * 10 + (s[i] - '0'); i++; k++; }
            return k == 0 ? -1 : v;
        }

        private static bool TryZone(string s, int i, out long offset)
        {
            offset = 0;
            string z = s.Substring(i).Trim();
            if (z.Length == 0) return false;
            if (z == "Z" || z == "z" || string.Equals(z, "UTC", StringComparison.OrdinalIgnoreCase) || string.Equals(z, "GMT", StringComparison.OrdinalIgnoreCase)) return true;
            if (string.Equals(z, "JST", StringComparison.OrdinalIgnoreCase)) { offset = 9 * TimeSpan.TicksPerHour; return true; }
            if (z[0] != '+' && z[0] != '-') return false; // EST などの略称は地域によって意味が変わるため受理しない
            int p = 1;
            int h = Digits(z, ref p, 2);
            if (h < 0 || h > 14) return false;
            int m = 0;
            bool hasColon = p < z.Length && z[p] == ':';
            if (hasColon) p++;
            if (p < z.Length)
            {
                int mStart = p;
                m = Digits(z, ref p, 2);
                if (m < 0 || m > 59 || p - mStart != 2) return false;
            }
            else if (hasColon) return false;
            if (p != z.Length) return false;
            long totalMinutes = h * 60L + m;
            if (totalMinutes > 840) return false;
            offset = totalMinutes * TimeSpan.TicksPerMinute;
            if (z[0] == '-') offset = -offset;
            return true;
        }

        private static readonly Regex Japanese = new Regex(
            @"^(?:(?<era>令和|平成|昭和|[RHS])\s*(?<ey>\d{1,2}|元)|(?<y>\d{4}))\s*(?:年|[/.\-])\s*(?<mo>\d{1,2})\s*(?:月|[/.\-])\s*(?<d>\d{1,2})\s*日?\s*(?:[(（][月火水木金土日](?:曜日?)?[)）])?\s*(?:(?<ap>午前|午後|AM|PM)?\s*(?<h>\d{1,2})\s*(?:時|:)\s*(?:(?<mi>\d{1,2})\s*分?)?\s*(?::?\s*(?<se>\d{1,2})(?:[.,](?<f>\d{1,9}))?\s*秒?)?(?:\s*(?<ap2>AM|PM))?)?\s*(?<z>Z|UTC|GMT|JST|[+\-]\d{2}:?\d{2})?$",
            RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, TimeSpan.FromSeconds(1));

        private static readonly Regex Clf = new Regex(
            @"^\[?(?<d>\d{1,2})/(?<m>[A-Za-z]{3})/(?<y>\d{4}):(?<h>\d{2}):(?<mi>\d{2}):(?<se>\d{2})(?:\.(?<f>\d{1,9}))?(?:\s*(?<z>[+\-]\d{4}))?\]?$",
            RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

        private static readonly string[] ZonedFormats =
        {
            "ddd, d MMM yyyy H:mm:ss zzz", "ddd, dd MMM yyyy HH:mm:ss 'GMT'", "ddd MMM d HH:mm:ss 'UTC' yyyy", "ddd MMM dd HH:mm:ss 'UTC' yyyy", "MMM d, yyyy h:mm:ss tt 'UTC'", "MMM d, yyyy HH:mm:ss 'UTC'"
        };

        private static readonly string[] LocalFormats =
        {
            "MMM d, yyyy h:mm:ss tt", "MMM d, yyyy H:mm:ss", "MMM d, yyyy, h:mm:ss tt", "d MMM yyyy H:mm:ss", "d MMM yyyy H:mm:ss.fff", "d-MMM-yyyy H:mm:ss", "d-MMM-yyyy H:mm:ss.fff",
            "ddd MMM d HH:mm:ss yyyy", "ddd MMM dd HH:mm:ss yyyy", "M/d/yyyy h:mm:ss tt", "M/d/yyyy h:mm tt"
        };

        // 正規表現の数字には全角数字も含まれるが、数値化と小数秒の計算には ASCII が必要。
        public static string NormalizeDigits(string s)
        {
            if (string.IsNullOrEmpty(s)) return s;
            char[] chars = null;
            for (int i = 0; i < s.Length; i++)
            {
                if (s[i] < 128 || !char.IsDigit(s[i])) continue;
                if (chars == null) chars = s.ToCharArray();
                chars[i] = (char)('0' + CharUnicodeInfo.GetDecimalDigitValue(s[i]));
            }
            return chars == null ? s : new string(chars);
        }

        /// <summary>解析に成功した終了条件に時刻の指定がなかったかを調べる。</summary>
        public static bool IsDateOnly(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            string s = text.Trim();
            if (s.Length > 64) return false;
            if (s.Length == 8 && IsNumeric(NormalizeDigits(s)) && s.IndexOf('.') < 0) return true;
            Match m = Japanese.Match(s);
            return m.Success && !m.Groups["h"].Success && !m.Groups["z"].Success;
        }

        private bool TryParseOther(string s, out long utcTicks, out TsKind kind, out string reason)
        {
            utcTicks = Unknown;
            kind = TsKind.None;
            reason = null;
            if (s.Length > 64) { reason = "日時として解釈できません"; return false; }
            string normalized = NormalizeDigits(s);
            // 数字を変換した場合だけ、ISO 形式や yyyyMMdd の判定もやり直す。
            if (normalized != s) return TryParse(normalized, out utcTicks, out kind, out reason);

            if (Regex.IsMatch(s, @"^\d(?:\.\d+)?[Ee]\+\d{1,2}$"))
            {
                reason = "指数表記のため元の値を復元できません (Excel で開いて保存し直した CSV の可能性)";
                return false;
            }

            Match m = Japanese.Match(s);
            if (m.Success && (m.Groups["era"].Success || m.Groups["ap"].Success || m.Groups["ap2"].Success || s.IndexOf('年') >= 0 || s.IndexOf('曜') >= 0 || s.IndexOf('(') >= 0 || s.IndexOf('（') >= 0 || s.IndexOf('.') == 4))
            {
                int y;
                if (m.Groups["era"].Success)
                {
                    int ey = m.Groups["ey"].Value == "元" ? 1 : int.Parse(m.Groups["ey"].Value, CultureInfo.InvariantCulture);
                    string era = m.Groups["era"].Value.ToUpperInvariant();
                    y = ey + (era == "令和" || era == "R" ? 2018 : (era == "平成" || era == "H" ? 1988 : 1925));
                }
                else y = int.Parse(m.Groups["y"].Value, CultureInfo.InvariantCulture);
                int h = IntOf(m, "h");
                string ap = (m.Groups["ap"].Success ? m.Groups["ap"].Value : m.Groups["ap2"].Value).ToUpperInvariant();
                if (ap.Length > 0)
                {
                    if (h > 12) { reason = "午前/午後の指定と時刻が矛盾しています"; return false; }
                    if (ap == "午後" || ap == "PM") { if (h < 12) h += 12; }
                    else if (h == 12) h = 0;
                }
                string f = m.Groups["f"].Value;
                long local;
                if (!Compose(y, IntOf(m, "mo"), IntOf(m, "d"), h, IntOf(m, "mi"), IntOf(m, "se"), Fraction(f, 0, f.Length), out local)) { reason = "存在しない日付または時刻です"; return false; }
                return Finish(local, m.Groups["z"].Value, out utcTicks, out kind, out reason);
            }

            m = Clf.Match(s);
            if (m.Success)
            {
                DateTime dt;
                if (!DateTime.TryParseExact(m.Groups["d"].Value + " " + m.Groups["m"].Value + " " + m.Groups["y"].Value, "d MMM yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out dt)) { reason = "存在しない日付です"; return false; }
                string f = m.Groups["f"].Value;
                long local;
                if (!Compose(dt.Year, dt.Month, dt.Day, IntOf(m, "h"), IntOf(m, "mi"), IntOf(m, "se"), Fraction(f, 0, f.Length), out local)) { reason = "存在しない時刻です"; return false; }
                return Finish(local, m.Groups["z"].Value, out utcTicks, out kind, out reason);
            }

            DateTimeOffset dto;
            if (DateTimeOffset.TryParseExact(s, ZonedFormats, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AllowWhiteSpaces, out dto))
            {
                utcTicks = dto.UtcTicks;
                kind = TsKind.WithZone;
                return true;
            }
            DateTime ldt;
            if (DateTime.TryParseExact(s, LocalFormats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out ldt))
            {
                kind = TsKind.WithoutZone;
                return LocalToUtc(ldt.Ticks, out utcTicks, out reason);
            }
            if (Regex.IsMatch(s, @"^\d{1,2}/\d{1,2}/\d{4}")) reason = "月と日の順序を特定できません。列マッピングで日時書式を指定してください (例: MM/dd/yyyy HH:mm:ss)";
            else if (Regex.IsMatch(s, @"^[A-Za-z]{3}\s+\d{1,2}\s+\d{2}:\d{2}:\d{2}$")) reason = "年が含まれないため日時を特定できません";
            else if (Regex.IsMatch(s, @"^\d{1,2}:\d{2}(:\d{2})?")) reason = "日付が含まれないため日時を特定できません";
            else reason = "日時として解釈できません";
            return false;
        }

        private static int IntOf(Match m, string g)
        {
            Group x = m.Groups[g];
            return x.Success && x.Length > 0 ? int.Parse(x.Value, CultureInfo.InvariantCulture) : 0;
        }

        private bool Finish(long local, string zone, out long utcTicks, out TsKind kind, out string reason)
        {
            reason = null;
            if (string.IsNullOrEmpty(zone)) { kind = TsKind.WithoutZone; return LocalToUtc(local, out utcTicks, out reason); }
            long off;
            kind = TsKind.WithZone;
            if (!TryZone(zone, 0, out off)) { utcTicks = Unknown; reason = "タイムゾーンを解釈できません"; return false; }
            utcTicks = local - off;
            if (utcTicks < 0 || utcTicks > MaxTicks) { utcTicks = Unknown; reason = "日時の範囲を超えています"; return false; }
            return true;
        }

        private bool LocalToUtc(long local, out long utcTicks, out string reason)
        {
            reason = null;
            utcTicks = Unknown;
            if (_fixedOffset)
            {
                long v = local - _baseOffset;
                if (v < 0 || v > MaxTicks) { reason = "日時の範囲を超えています"; return false; }
                utcTicks = v;
                return true;
            }
            // 夏時間のある地域。1 時間単位でオフセットを保持し、切り替えのある時間帯だけ個別に判定する。
            if (local < 0 || local > MaxTicks) { reason = "日時の範囲を超えています"; return false; }
            long hour = local / TimeSpan.TicksPerHour;
            if (hour == _cacheHour) utcTicks = local - _cacheOffset;
            else
            {
                DateTime dt = new DateTime(local, DateTimeKind.Unspecified);
                if (_zone.IsInvalidTime(dt)) { reason = "夏時間への切り替えにより存在しない時刻です (" + _zone.Id + ")"; return false; }
                bool ambiguous = _zone.IsAmbiguousTime(dt);
                if (ambiguous) AmbiguousLocalTimes++;
                long off = ambiguous ? _zone.BaseUtcOffset.Ticks : _zone.GetUtcOffset(dt).Ticks;
                DateTime start = new DateTime(hour * TimeSpan.TicksPerHour, DateTimeKind.Unspecified);
                DateTime end = start.AddTicks(TimeSpan.TicksPerHour - 1);
                if (!ambiguous && !_zone.IsInvalidTime(start) && !_zone.IsInvalidTime(end) && !_zone.IsAmbiguousTime(start) && !_zone.IsAmbiguousTime(end)
                    && _zone.GetUtcOffset(start).Ticks == off && _zone.GetUtcOffset(end).Ticks == off)
                {
                    _cacheHour = hour;
                    _cacheOffset = off;
                }
                utcTicks = local - off;
            }
            if (utcTicks < 0 || utcTicks > MaxTicks) { utcTicks = Unknown; reason = "日時の範囲を超えています"; return false; }
            return true;
        }
    }

    /// <summary>UTC Ticks から表示タイムゾーンへの変換と書式化。スレッドごとに生成する。</summary>
    public sealed class DisplayClock
    {
        private readonly TimeZoneInfo _zone;
        private readonly bool _fixed;
        private readonly long _base;
        private long _hour = long.MinValue;
        private long _off;

        public DisplayClock(TimeZoneInfo zone)
        {
            _zone = zone ?? TimeZoneInfo.Utc;
            _fixed = !_zone.SupportsDaylightSavingTime && _zone.GetAdjustmentRules().Length == 0;
            _base = _zone.BaseUtcOffset.Ticks;
        }

        public TimeZoneInfo Zone { get { return _zone; } }

        public long OffsetAt(long utcTicks)
        {
            if (_fixed) return _base;
            utcTicks = Math.Max(0, Math.Min(utcTicks, DateTime.MaxValue.Ticks));
            // 15 分単位でキャッシュする。切り替えの瞬間をまたぐ枠は、先に見た側のオフセットを
            // 反対側へ流用すると現地時刻が 1 時間ずれるため、枠の両端が同じときだけ覚える。
            long quantum = TimeSpan.TicksPerMinute * 15;
            long q = utcTicks / quantum;
            if (q == _hour) return _off;
            long start = q * quantum;
            long end = start + quantum - 1;
            if (end > DateTime.MaxValue.Ticks) end = DateTime.MaxValue.Ticks;
            long offStart = _zone.GetUtcOffset(new DateTime(start, DateTimeKind.Utc)).Ticks;
            long offEnd = _zone.GetUtcOffset(new DateTime(end, DateTimeKind.Utc)).Ticks;
            if (offStart == offEnd)
            {
                _hour = q;
                _off = offStart;
                return offStart;
            }
            _hour = long.MinValue;
            return _zone.GetUtcOffset(new DateTime(utcTicks, DateTimeKind.Utc)).Ticks;
        }

        public long ToLocalTicks(long utcTicks) { return utcTicks + OffsetAt(utcTicks); }

        public DateTime ToLocal(long utcTicks)
        {
            long t = ToLocalTicks(utcTicks);
            if (t < 0) t = 0;
            if (t > DateTime.MaxValue.Ticks) t = DateTime.MaxValue.Ticks;
            return new DateTime(t, DateTimeKind.Unspecified);
        }

        public string Format(long utcTicks)
        {
            if (utcTicks == TimestampParser.Unknown) return "";
            return ToLocal(utcTicks).ToString("yyyy/MM/dd HH:mm:ss.fff", CultureInfo.InvariantCulture);
        }

        public string Format(long utcTicks, string format)
        {
            if (utcTicks == TimestampParser.Unknown) return "";
            return ToLocal(utcTicks).ToString(format, CultureInfo.InvariantCulture);
        }

        /// <summary>表示タイムゾーンの「区切りのよい時刻」にそろえた集計区間の開始 (UTC)。</summary>
        public long BucketStart(long utcTicks, long intervalTicks)
        {
            long off = OffsetAt(utcTicks);
            long local = utcTicks + off;
            long start = local - (local % intervalTicks) - off;
            // 区間内で夏時間が切り替わる場合、ログ時点のオフセットでは現地の区切りからずれる。
            // 同じ時刻が 2 回現れる場合は、ログと同じオフセットの区間を優先する。
            if (!_fixed && start >= 0)
            {
                long correction = off - OffsetAt(start);
                long adjusted = start + correction;
                if (correction != 0 && adjusted >= 0 && adjusted <= utcTicks && ToLocalTicks(adjusted) == start + off)
                    return adjusted;
            }
            return start;
        }

        public static string OffsetLabel(TimeZoneInfo zone)
        {
            TimeSpan b = zone.BaseUtcOffset;
            string s = "UTC" + (b < TimeSpan.Zero ? "-" : "+") + b.ToString("hh\\:mm", CultureInfo.InvariantCulture);
            return zone.SupportsDaylightSavingTime ? s + " (夏時間あり)" : s;
        }

        public static string Label(TimeZoneInfo zone)
        {
            if (zone.Id == "Tokyo Standard Time") return "JST (UTC+09:00)";
            if (zone.Id == "UTC") return "UTC";
            return zone.Id + " (" + OffsetLabel(zone) + ")";
        }
    }

    #endregion
}
