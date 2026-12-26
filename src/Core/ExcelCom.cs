// Excel の COM オブジェクトへの代入。
// PowerShell の COM バインダーはプロパティ名ごとに最初に代入した型を記憶し、文字列のあとに配列や数値を代入すると失敗する。
// そのため値の代入はここを経由する (Office の相互運用アセンブリには依存しない)。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;
using System.Text;

namespace Cwl
{
    public static class ExcelCom
    {
        private static readonly CultureInfo EnUs = CultureInfo.GetCultureInfo("en-US");

        public static void Set(object target, string property, object value)
        {
            try { target.GetType().InvokeMember(property, BindingFlags.SetProperty, null, target, new object[] { value }, EnUs); }
            catch (TargetInvocationException ex) { throw ex.InnerException ?? ex; }
        }

        public static void Value(object range, object value) { Set(range, "Value2", value); }

        /// <summary>
        /// 秒までを表示する列の日時を、秒未満を切り捨てた値にする。
        /// Excel は表示の際に四捨五入するため、そのままでは文章中の時刻 (切り捨て) と 1 秒ずれることがある。
        /// </summary>
        public static void TruncateToSeconds(object[,] rows, int column)
        {
            for (int i = 0; i < rows.GetLength(0); i++)
                if (rows[i, column] is double) rows[i, column] = Math.Floor((double)rows[i, column] * 86400 + 0.0005) / 86400;
        }

        /// <summary>
        /// 行番号ごとの高さを、同じ高さの行をまとめた複数領域のアドレスに変換する。
        /// Range に渡せるアドレスは 255 文字までのため、超えないように分割する。
        /// </summary>
        public static List<KeyValuePair<double, string>> RowHeightPlan(int firstRow, double[] heights, double skip)
        {
            Dictionary<double, List<string>> byHeight = new Dictionary<double, List<string>>();
            List<double> order = new List<double>();
            int i = 0;
            while (i < heights.Length)
            {
                int j = i;
                while (j + 1 < heights.Length && heights[j + 1] == heights[i]) j++;
                if (heights[i] != skip)
                {
                    List<string> l;
                    if (!byHeight.TryGetValue(heights[i], out l)) { l = new List<string>(); byHeight[heights[i]] = l; order.Add(heights[i]); }
                    l.Add((firstRow + i).ToString(CultureInfo.InvariantCulture) + ":" + (firstRow + j).ToString(CultureInfo.InvariantCulture));
                }
                i = j + 1;
            }
            List<KeyValuePair<double, string>> plan = new List<KeyValuePair<double, string>>();
            foreach (double h in order)
            {
                StringBuilder sb = new StringBuilder();
                foreach (string a in byHeight[h])
                {
                    if (sb.Length > 0 && sb.Length + a.Length + 1 > 250) { plan.Add(new KeyValuePair<double, string>(h, sb.ToString())); sb.Length = 0; }
                    if (sb.Length > 0) sb.Append(',');
                    sb.Append(a);
                }
                if (sb.Length > 0) plan.Add(new KeyValuePair<double, string>(h, sb.ToString()));
            }
            return plan;
        }
    }
}
