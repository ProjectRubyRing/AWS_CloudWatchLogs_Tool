// Logs Insights の集計結果 CSV。1 行は「集計済みの 1 区間」であり、ログ 1 件として数えない。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;

namespace Cwl
{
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

        public void Finish()
        {
            for (int c = 0; c < Columns.Length; c++)
            {
                if (Columns[c].AggKind == "timebin" && TimeColumn < 0) TimeColumn = c;
            }
            if (TimeColumn >= 0)
            {
                Match m = Regex.Match(Columns[TimeColumn].Name, @"\(\s*(?:@?\w+\s*,\s*)?(\d+)\s*(ms|s|m|h|d|w)\w*\s*\)", RegexOptions.IgnoreCase);
                if (m.Success)
                {
                    long n = long.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
                    switch (m.Groups[2].Value.ToLowerInvariant())
                    {
                        case "ms": BinTicks = n * TimeSpan.TicksPerMillisecond; break;
                        case "s": BinTicks = n * TimeSpan.TicksPerSecond; break;
                        case "m": BinTicks = n * TimeSpan.TicksPerMinute; break;
                        case "h": BinTicks = n * TimeSpan.TicksPerHour; break;
                        case "d": BinTicks = n * TimeSpan.TicksPerDay; break;
                        case "w": BinTicks = n * 7 * TimeSpan.TicksPerDay; break;
                    }
                    BinBasis = "列名の指定";
                }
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
                        a.Note = "区間ごとの件数が異なるため、平均値の単純平均は全体の平均にならない。元のログから計算する必要がある";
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
                        a.Note = "分母が区間ごとに異なるため、比率の平均は全体の比率にならない";
                        break;
                    default:
                        a.TotalLabel = "算出不可";
                        a.Note = "列の意味を特定できないため、合計・平均は算出しない";
                        break;
                }
                Summary.Add(a);
            }
        }
    }
}
