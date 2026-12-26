// 分析結果を表・グラフ用の 2 次元配列へ変換する (行数が多くなり得るものだけをここで処理する)。
using System;
using System.Collections.Generic;
using System.Globalization;

namespace Cwl
{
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
}
