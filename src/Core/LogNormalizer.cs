// エラーメッセージの正規化。可変部分を置き換え、同じ種類のエラーをまとめるためのキーを作る。
using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace Cwl
{
    public sealed class NormalizationRule
    {
        public string Id = "";
        public string Name = "";
        public string Pattern = "";
        public string Replacement = "";
        public bool IgnoreCase;
        public bool Enabled = true;
    }

    public sealed class NormalizationRuleSet
    {
        /// <summary>置き換えの対象にしない箇所 (HTTP ステータス、SQL エラーコード、JBoss のメッセージコードなど)。</summary>
        public readonly List<string> Protect = new List<string>();
        public readonly List<NormalizationRule> Rules = new List<NormalizationRule>();

        public void Validate()
        {
            foreach (string p in Protect) Check(p, "保護パターン");
            foreach (NormalizationRule r in Rules) Check(r.Pattern, "正規化規則「" + r.Name + "」");
        }

        private static void Check(string p, string what)
        {
            try { new Regex(p); }
            catch (ArgumentException ex) { throw new CwlException("CONFIG", what + " の正規表現が不正です: " + ex.Message, ex); }
        }
    }

    /// <summary>スレッドごとに 1 つ生成して使用する。</summary>
    public sealed class LogNormalizer
    {
        private const char Open = '\uE000', Close = '\uE001';
        private readonly List<Regex> _protect = new List<Regex>();
        private readonly List<KeyValuePair<Regex, string>> _rules = new List<KeyValuePair<Regex, string>>();
        private readonly Dictionary<string, string> _cache = new Dictionary<string, string>(StringComparer.Ordinal);
        private readonly List<string> _saved = new List<string>();
        private readonly MatchEvaluator _save;
        public int Timeouts;

        public LogNormalizer(NormalizationRuleSet set, int timeoutMs)
        {
            TimeSpan limit = TimeSpan.FromMilliseconds(timeoutMs);
            foreach (string p in set.Protect) _protect.Add(new Regex(p, RegexOptions.CultureInvariant | RegexOptions.Compiled, limit));
            foreach (NormalizationRule r in set.Rules)
                if (r.Enabled) _rules.Add(new KeyValuePair<Regex, string>(new Regex(r.Pattern, RegexOptions.CultureInvariant | RegexOptions.Compiled | (r.IgnoreCase ? RegexOptions.IgnoreCase : RegexOptions.None), limit), r.Replacement));
            _save = Save;
        }

        private string Save(Match m)
        {
            _saved.Add(m.Value);
            return Open.ToString() + (char)('\uE100' + _saved.Count - 1) + Close;
        }

        public string Normalize(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            string r;
            if (_cache.TryGetValue(text, out r)) return r;
            r = Compute(text);
            if (_cache.Count >= 20000) _cache.Clear();
            if (text.Length <= 4096) _cache[text] = r;
            return r;
        }

        private string Compute(string text)
        {
            string s = text;
            _saved.Clear();
            try
            {
                if (s.IndexOf(Open) < 0) foreach (Regex p in _protect) if (_saved.Count < 1000) s = p.Replace(s, _save);
                foreach (KeyValuePair<Regex, string> k in _rules) s = k.Key.Replace(s, k.Value);
            }
            catch (RegexMatchTimeoutException) { Timeouts++; }
            // 後から保護した範囲が、先に保護した範囲を含むことがあるため、逆順に戻す。
            for (int i = _saved.Count - 1; i >= 0; i--) s = s.Replace(Open.ToString() + (char)('\uE100' + i) + Close, _saved[i]);
            return s.Trim();
        }
    }
}
