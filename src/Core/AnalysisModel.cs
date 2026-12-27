// 分析の設定と結果。
using System;
using System.Collections.Generic;

namespace Cwl
{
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
        /// <summary>急増 / 集中 / 途絶 / 閾値超過</summary>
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
}
