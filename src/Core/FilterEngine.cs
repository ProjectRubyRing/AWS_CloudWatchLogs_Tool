// 重複・日時・検索・除外の適用と件数の集計。
//
// 適用順序: 重複の除外 → 日時範囲 → 検索条件 → 除外条件
// 有効レコード = 重複除外 + 日時範囲外 + 日時不明による対象外 + 検索不一致 + 除外 + 最終表示   (必ず一致する)
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;

namespace Cwl
{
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
                        bool needPayload = false;
                        l.Terms = new TermMatcher[search == null ? 0 : search.Terms.Count];
                        for (int i = 0; i < l.Terms.Length; i++)
                        {
                            l.Terms[i] = new TermMatcher(search.Terms[i], store, spec.RegexTimeoutMs);
                            needPayload |= l.Terms[i].RequiresPayload;
                            l.NeedIds |= l.Terms[i].RequiresIds;
                            l.NeedLine |= l.Terms[i].RequiresLine;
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
                                    needPayload |= l.ExprTerms[i][k].RequiresPayload;
                                    l.NeedIds |= l.ExprTerms[i][k].RequiresIds;
                                    l.NeedLine |= l.ExprTerms[i][k].RequiresLine;
                                }
                            }
                            else if (ruleTerms[i] != null)
                            {
                                l.Rules[i] = new TermMatcher(ruleTerms[i], store, spec.RegexTimeoutMs);
                                needPayload |= l.Rules[i].RequiresPayload;
                                l.NeedIds |= l.Rules[i].RequiresIds;
                                l.NeedLine |= l.Rules[i].RequiresLine;
                            }
                        }
                        // 検索式と各除外式は順に評価し、式ごとに必要な範囲をすべて上書きする。
                        l.Hits = new bool[maxTerms];
                        if (needPayload) { l.Reader = store.OpenReader(); l.Record = new LogRecord(); }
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
                if (l.Reader != null) l.Reader.ReadInto(from + i, rec, l.NeedIds, l.NeedLine);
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
}
