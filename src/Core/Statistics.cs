// 記述統計。計算方式の定義は docs/DesignDocument.md に記載する。
using System;
using System.Collections.Generic;
using System.Globalization;

namespace Cwl
{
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
}
