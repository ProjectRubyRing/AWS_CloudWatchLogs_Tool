// 識別子による関連ログの抽出。検索条件で絞り込んでいても、関連ログは日時範囲内の全ログ (除外分を除く) から探す。
// 同じ識別子を持つこと、または時刻が近いことを示すだけであり、因果関係を示すものではない。
using System;
using System.Collections.Generic;

namespace Cwl
{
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
            List<Seeds.Seed> seeds = new List<Seeds.Seed>(r.CorrelationSeeds == null ? new List<Seeds.Seed>() : new List<Seeds.Seed>(r.CorrelationSeeds.Map.Values));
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
            Dictionary<string, List<int>> wanted = new Dictionary<string, List<int>>(StringComparer.Ordinal);
            HashSet<int> covered = new HashSet<int>();
            foreach (string v in o.FocusIds)
            {
                if (string.IsNullOrWhiteSpace(v)) continue;
                CorrelationGroup g = new CorrelationGroup();
                g.Value = v.Trim();
                g.Origin = "利用者指定";
                Want(wanted, "*\u0001" + g.Value, r.Correlations.Count);
                r.Correlations.Add(g);
            }
            int picked = 0;
            foreach (Seeds.Seed s in seeds)
            {
                if (picked >= o.CorrelationGroups) break;
                if (o.FocusIds.Contains(s.Value)) { foreach (int q in s.Seqs) covered.Add(q); continue; } // 利用者指定の組として出力済み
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
                Want(wanted, s.Type + "\u0001" + s.Value, r.Correlations.Count);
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
                OrderedParallel.Run<int[], Local, Part>(Chunks(withIds, progress), o.Degree,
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
                                List<int> gs;
                                for (int pass = 0; pass < 2 && wanted.Count > 0; pass++)
                                {
                                    if (!wanted.TryGetValue((pass == 0 ? i.ToString() : "*") + "\u0001" + ids[i], out gs)) continue;
                                    if (done == null) done = new HashSet<int>();
                                    foreach (int g in gs) if (done.Add(g)) p.Hits.Add(new KeyValuePair<int, int>(checked(g * stride + i), seq));
                                }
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

        private static void Want(Dictionary<string, List<int>> map, string key, int group)
        {
            List<int> l;
            if (!map.TryGetValue(key, out l)) { l = new List<int>(); map[key] = l; }
            l.Add(group);
        }

        private static IEnumerable<int[]> Chunks(List<int> list, ProgressState progress)
        {
            for (int i = 0; i < list.Count; i += Batch) { progress.ThrowIfCancelled(); yield return list.GetRange(i, Math.Min(Batch, list.Count - i)).ToArray(); }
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
}
