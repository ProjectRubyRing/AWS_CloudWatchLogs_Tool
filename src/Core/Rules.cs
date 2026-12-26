// 設定 JSON から渡されるルール定義と、キーワードの一括検索。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace Cwl
{
    /// <summary>ログレベルの判定ルール。Pattern に名前付きグループ level があればその値を、なければ FixedLevel を使う。</summary>
    public sealed class LevelRule
    {
        public string Id = "";
        public string Name = "";
        public string Pattern = "";
        public bool IgnoreCase;
        public string FixedLevel = "";
        public string Confidence = "中";
    }

    /// <summary>識別子 (Request ID など) の抽出ルール。</summary>
    public sealed class IdRule
    {
        public string Id = "";
        public string Name = "";
        /// <summary>列名・JSON キーの候補。</summary>
        public string[] Names = new string[0];
        /// <summary>メッセージから取り出す正規表現。名前付きグループ id を使う。</summary>
        public string Pattern = "";
        /// <summary>Pattern を試す前に含まれているか確認する語 (小文字)。</summary>
        public string[] Hints = new string[0];
    }

    /// <summary>処理時間などの数値の抽出ルール。値はミリ秒にそろえて集計する。</summary>
    public sealed class MetricRule
    {
        public string Id = "";
        public string Name = "";
        public string Category = "";
        /// <summary>列名・JSON キーの候補 (単位を表す接尾辞は自動で判別する)。</summary>
        public string[] Names = new string[0];
        /// <summary>名前付きグループ value と、任意で unit を使う。</summary>
        public string[] Patterns = new string[0];
        /// <summary>Patterns を試す前に含まれているか確認する語。空なら常に試す。</summary>
        public string[] Hints = new string[0];
        /// <summary>単位が判別できないときに仮定する単位。</summary>
        public string DefaultUnit = "ms";
        /// <summary>ms に換算する時間の指標か (false ならメモリ量など、換算しない値)。</summary>
        public bool IsTime = true;
        public string Unit = "ms";
        /// <summary>閾値 (Unit 単位)。0 以下なら閾値超過の集計を行わない。</summary>
        public double Threshold;
        /// <summary>規則ファイルに書かれた閾値。分析のたびに、設定の指定がなければこの値を使う。</summary>
        public double DefaultThreshold;
    }

    /// <summary>事象の検出プリセット。Keywords のいずれかを含み、Pattern (任意) に一致したレコードを数える。</summary>
    public sealed class PresetRule
    {
        public string Id = "";
        public string Name = "";
        public string Category = "";
        public string[] Keywords = new string[0];
        public string Pattern = "";
        public string Note = "";
        /// <summary>事象の性質: error / lifecycle / info</summary>
        public string Kind = "error";
    }

    public sealed class RuleSet
    {
        public const int MaxPresets = 64;
        public readonly List<LevelRule> LevelRules = new List<LevelRule>();
        public readonly List<IdRule> IdRules = new List<IdRule>();
        public readonly List<MetricRule> Metrics = new List<MetricRule>();
        public readonly List<PresetRule> Presets = new List<PresetRule>();
        /// <summary>ログストリーム名からコンテナ名・タスク ID を取り出す正規表現 (グループ container / task)。</summary>
        public readonly List<string> StreamPatterns = new List<string>();
        /// <summary>前のレコードの続き (分割されたスタックトレースなど) とみなす行頭のパターン。</summary>
        public string ContinuationPattern = @"^(?:\s+at\s+[\w$.<>/@]+|\s*\.{3}\s+\d+\s+(?:more|common frames omitted)|Caused by:\s|\s*Suppressed:\s)";
        public bool ParseEmbeddedJson = true;
        public int RegexTimeoutMs = 1000;

        public void Validate()
        {
            if (Presets.Count > MaxPresets) throw new CwlException("CONFIG", "分析プリセットは " + MaxPresets + " 件までです (現在 " + Presets.Count + " 件)。config/analysis-presets.json を確認してください。");
            foreach (LevelRule r in LevelRules) Check(r.Pattern, "ログレベル規則「" + r.Name + "」");
            foreach (IdRule r in IdRules) if (r.Pattern.Length > 0) Check(r.Pattern, "識別子規則「" + r.Name + "」");
            foreach (MetricRule r in Metrics) foreach (string p in r.Patterns) Check(p, "性能指標「" + r.Name + "」");
            foreach (PresetRule r in Presets)
            {
                if (r.Pattern.Length > 0) Check(r.Pattern, "プリセット「" + r.Name + "」");
                if (r.Keywords.Length == 0) throw new CwlException("CONFIG", "プリセット「" + r.Name + "」に keywords がありません。");
            }
            foreach (string p in StreamPatterns) Check(p, "ログストリーム規則");
            Check(ContinuationPattern, "継続行パターン");
        }

        private static void Check(string pattern, string what)
        {
            try { new Regex(pattern); }
            catch (ArgumentException ex) { throw new CwlException("CONFIG", what + " の正規表現が不正です: " + ex.Message, ex); }
        }
    }

    /// <summary>
    /// 多数のキーワードを 1 回の走査で探す (Aho-Corasick 法)。ASCII の大文字・小文字は区別しない。
    /// 規則の数が増えても、1 レコードあたりの走査時間がほぼ変わらないようにするために使う。
    /// 生成後は状態を変更しないため、複数スレッドで共有できる。
    /// </summary>
    public sealed class KeywordMatcher
    {
        private readonly int[] _next;      // 状態 * 128 + ASCII → 状態
        private readonly ulong[] _output;  // 状態 → 一致したキーワード群 (プリセットのビット)
        private readonly Dictionary<long, int> _wide = new Dictionary<long, int>(); // ASCII 以外の遷移
        private readonly int[] _fail;

        public static KeywordMatcher ForPresets(IList<PresetRule> presets)
        {
            List<string[]> sets = new List<string[]>();
            foreach (PresetRule p in presets) sets.Add(p.Keywords);
            return new KeywordMatcher(sets);
        }

        /// <summary>sets[i] のいずれかの語が見つかると、結果の i ビット目が立つ (最大 64 組)。</summary>
        public KeywordMatcher(IList<string[]> sets)
        {
            if (sets.Count > 64) throw new ArgumentException("キーワード群は 64 組までです。");
            List<int[]> next = new List<int[]>();
            List<ulong> output = new List<ulong>();
            List<Dictionary<char, int>> wide = new List<Dictionary<char, int>>();
            next.Add(NewRow()); output.Add(0); wide.Add(null);
            for (int p = 0; p < sets.Count; p++)
            {
                foreach (string kw in sets[p])
                {
                    if (string.IsNullOrEmpty(kw)) continue;
                    int s = 0;
                    foreach (char raw in kw)
                    {
                        char c = Lower(raw);
                        int t = -1;
                        if (c < 128) t = next[s][c];
                        else if (wide[s] != null) { int w; if (wide[s].TryGetValue(c, out w)) t = w; }
                        if (t < 0)
                        {
                            t = next.Count;
                            next.Add(NewRow()); output.Add(0); wide.Add(null);
                            if (c < 128) next[s][c] = t;
                            else { if (wide[s] == null) wide[s] = new Dictionary<char, int>(); wide[s][c] = t; }
                        }
                        s = t;
                    }
                    output[s] |= 1UL << p;
                }
            }
            int n = next.Count;
            _fail = new int[n];
            Queue<int> q = new Queue<int>();
            for (int c = 0; c < 128; c++) { int t = next[0][c]; if (t < 0) next[0][c] = 0; else q.Enqueue(t); }
            if (wide[0] != null) foreach (KeyValuePair<char, int> e in wide[0]) q.Enqueue(e.Value);
            for (int s = 0; s < n; s++) if (wide[s] != null) foreach (KeyValuePair<char, int> e in wide[s]) _wide[((long)s << 16) | e.Key] = e.Value;
            while (q.Count > 0)
            {
                int s = q.Dequeue();
                output[s] |= output[_fail[s]];
                for (int c = 0; c < 128; c++)
                {
                    int t = next[s][c];
                    if (t < 0) next[s][c] = next[_fail[s]][c];
                    else { _fail[t] = next[_fail[s]][c]; q.Enqueue(t); }
                }
                if (wide[s] != null) foreach (KeyValuePair<char, int> e in wide[s]) { _fail[e.Value] = WideStep(_fail[s], e.Key); q.Enqueue(e.Value); }
            }
            _next = new int[n * 128];
            for (int s = 0; s < n; s++) Array.Copy(next[s], 0, _next, s * 128, 128);
            _output = output.ToArray();
        }

        private static int[] NewRow() { int[] r = new int[128]; for (int i = 0; i < 128; i++) r[i] = -1; return r; }
        private static char Lower(char c) { return c >= 'A' && c <= 'Z' ? (char)(c + 32) : c; }

        private int WideStep(int s, char c)
        {
            while (true)
            {
                int t;
                if (_wide.TryGetValue(((long)s << 16) | c, out t)) return t;
                if (s == 0) return 0;
                s = _fail[s];
            }
        }

        /// <summary>含まれるキーワードに対応するプリセットのビット集合を返す。</summary>
        public ulong Scan(string text)
        {
            int s = 0;
            ulong hit = 0;
            int[] next = _next;
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (c >= 'A' && c <= 'Z') c = (char)(c + 32);
                s = c < 128 ? next[s * 128 + c] : (_wide.Count == 0 ? 0 : WideStep(s, c));
                hit |= _output[s];
            }
            return hit;
        }
    }

    /// <summary>時間の単位をミリ秒へ換算する。</summary>
    public static class TimeUnits
    {
        private static readonly string[] Ms = { "ms", "msec", "msecs", "millis", "millisecond", "milliseconds", "ミリ秒" };
        private static readonly string[] Sec = { "s", "sec", "secs", "second", "seconds", "秒" };
        private static readonly string[] Us = { "us", "usec", "micros", "microsecond", "microseconds", "\u00B5s", "\u03BCs", "マイクロ秒" };
        private static readonly string[] Ns = { "ns", "nsec", "nanos", "nanosecond", "nanoseconds", "ナノ秒" };
        private static readonly string[] Min = { "min", "mins", "minute", "minutes", "分" };

        public static bool TryFactor(string unit, out double toMs)
        {
            toMs = 1;
            if (string.IsNullOrEmpty(unit)) return false;
            string u = unit.Trim();
            if (In(u, Ms)) return true;
            if (In(u, Sec)) { toMs = 1000; return true; }
            if (In(u, Us)) { toMs = 0.001; return true; }
            if (In(u, Ns)) { toMs = 0.000001; return true; }
            if (In(u, Min)) { toMs = 60000; return true; }
            return false;
        }

        private static bool In(string u, string[] list)
        {
            for (int i = 0; i < list.Length; i++) if (string.Equals(u, list[i], StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        /// <summary>名前の末尾に付く単位の表記と換算係数 (正規化済みの名前に対して使う)。</summary>
        internal static readonly KeyValuePair<string, double>[] NameSuffixes =
        {
            new KeyValuePair<string, double>("inmilliseconds", 1), new KeyValuePair<string, double>("milliseconds", 1), new KeyValuePair<string, double>("inmillis", 1),
            new KeyValuePair<string, double>("millis", 1), new KeyValuePair<string, double>("msec", 1), new KeyValuePair<string, double>("inms", 1), new KeyValuePair<string, double>("ms", 1),
            new KeyValuePair<string, double>("microseconds", 0.001), new KeyValuePair<string, double>("micros", 0.001), new KeyValuePair<string, double>("usec", 0.001), new KeyValuePair<string, double>("us", 0.001),
            new KeyValuePair<string, double>("nanoseconds", 0.000001), new KeyValuePair<string, double>("nanos", 0.000001), new KeyValuePair<string, double>("ns", 0.000001),
            new KeyValuePair<string, double>("inseconds", 1000), new KeyValuePair<string, double>("seconds", 1000), new KeyValuePair<string, double>("secs", 1000), new KeyValuePair<string, double>("sec", 1000), new KeyValuePair<string, double>("s", 1000)
        };
    }
}
