// 時系列の集計区間。区間は表示タイムゾーンの区切りのよい時刻にそろえ、ログのない区間も 0 件として残す。
using System;
using System.Collections.Generic;
using System.Globalization;

namespace Cwl
{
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
}
