// 分析全体の流れ。索引だけで済む集計を先に行い、本文が必要な処理 (エラー分類・識別子) は対象を絞って並列に読む。
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;

namespace Cwl
{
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
            Gaps(r, store);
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

        private static IEnumerable<int[]> Chunks(List<int> list, ProgressState progress)
        {
            for (int i = 0; i < list.Count; i += Batch) { progress.ThrowIfCancelled(); yield return list.GetRange(i, Math.Min(Batch, list.Count - i)).ToArray(); }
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
                OrderedParallel.Run<int[], ErrorLocal, ErrorItem[]>(Chunks(targets, progress), o.Degree,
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

        private static void AddGapIfLong(List<Gap> all, double limit, long from, long to, string edge)
        {
            if (to <= from || (to - from) / (double)TimeSpan.TicksPerSecond < limit) return;
            Gap g = new Gap();
            g.From = from;
            g.To = to;
            g.Edge = edge;
            all.Add(g);
        }

        private static void Gaps(AnalysisResult r, LogStore store)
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
            List<Gap> all = new List<Gap>();
            // 最長の間隔も閾値に達しない場合は、元の並びを再走査する必要がない。
            if (r.IntervalMaxSeconds >= limit)
            {
                long from = r.MinTicks;
                for (int k = 1; k < n; k++)
                {
                    long to = store.Index[r.Target[k]].UtcTicks;
                    AddGapIfLong(all, limit, from, to, "");
                    from = to;
                }
            }
            // 利用者が期間を指定した場合は、期間の開始から最初のログまでと、最後のログから期間の終了までも調べる。
            AddGapIfLong(all, limit, r.RangeStart, r.MinTicks, "期間の開始から最初のログまで");
            AddGapIfLong(all, limit, r.MaxTicks, r.RangeEnd, "最後のログから期間の終了まで");
            r.GapCount = all.Count;
            all.Sort(delegate(Gap a, Gap b) { int c = b.Seconds.CompareTo(a.Seconds); return c != 0 ? c : a.From.CompareTo(b.From); });
            if (all.Count > r.Options.MaxGaps) all.RemoveRange(r.Options.MaxGaps, all.Count - r.Options.MaxGaps);
            all.Sort(delegate(Gap a, Gap b) { return a.From.CompareTo(b.From); });
            r.Gaps.AddRange(all);
        }
    }
}
