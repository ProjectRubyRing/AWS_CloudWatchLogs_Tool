// 統計的な異常候補の抽出。いずれも「候補」であり、障害や原因の確定ではない。
// 標本が足りない場合は判定せず、その旨を AnomalyMethods に残す。
using System;
using System.Collections.Generic;
using System.Globalization;

namespace Cwl
{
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
                a.Note = (g.Edge.Length > 0 ? g.Edge + "。取得対象の期間が、指定した期間より短い可能性もあります" : "ログが出力されなかった時間帯です。直ちに停止や障害を意味するものではありません") + " (収集範囲・出力頻度・転送遅延を確認してください)";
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
                run.Kind = "閾値超過";
                foreach (Bucket b in r.Series.Buckets) if (b.Error >= o.ErrorCountThreshold) run.Add(b, b.Error, null, o.ErrorCountThreshold, "利用者が設定した閾値以上");
                Status(r, "閾値", "ERROR 系件数", "判定済み", o.ErrorCountThreshold.ToString("#,##0.##", CultureInfo.InvariantCulture) + " 件以上" + run.Detail, run.Count, r.Series.Buckets.Count, null, o.ErrorCountThreshold, "件");
            }
            if (o.ErrorRateThreshold > 0)
            {
                Runs run = new Runs(r, "閾値", "エラー率", "%");
                run.Kind = "閾値超過";
                foreach (Bucket b in r.Series.Buckets) if (b.Total >= o.MinCount && 100.0 * b.Error / b.Total >= o.ErrorRateThreshold) run.Add(b, 100.0 * b.Error / b.Total, null, o.ErrorRateThreshold, "利用者が設定した閾値以上");
                Status(r, "閾値", "エラー率", "判定済み", o.ErrorRateThreshold.ToString("0.##", CultureInfo.InvariantCulture) + "% 以上 (" + o.MinCount + " 件以上の区間)" + run.Detail, run.Count, r.Series.Buckets.Count, null, o.ErrorRateThreshold, "%");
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
}
