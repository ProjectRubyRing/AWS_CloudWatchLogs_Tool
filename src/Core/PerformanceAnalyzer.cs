// 処理時間などの測定値の分析。全測定値をメモリに保持し、パーセンタイルは近似せずに計算する (1 値あたり 24 バイト)。
using System;
using System.Collections.Generic;

namespace Cwl
{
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
}
