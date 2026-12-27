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

    /// <summary>正規化規則の事前定義 (不変)。正規表現は初回使用時に 1 度だけコンパイルして複数スレッドで共有する。</summary>
    public sealed class CompiledNormalizationRules
    {
        internal sealed class Entry
        {
            public string Pattern;
            public RegexOptions Options;
            public string Replacement;
            public bool NeedsDigit;
            public char RequiredChar;
            public string RequiredLiteral;
            public bool LiteralIgnoreCase;
            public Regex Compiled;
        }

        private readonly object _compileLock = new object();
        internal readonly List<string> Protect = new List<string>();
        private readonly Regex[] _protectCompiled;
        internal readonly List<Entry> Rules = new List<Entry>();
        internal readonly TimeSpan Timeout;

        public CompiledNormalizationRules(NormalizationRuleSet set, int timeoutMs)
        {
            Timeout = TimeSpan.FromMilliseconds(timeoutMs);
            foreach (string p in set.Protect) Protect.Add(p);
            _protectCompiled = new Regex[Protect.Count];
            foreach (NormalizationRule r in set.Rules)
            {
                if (!r.Enabled) continue;
                Entry e = new Entry();
                e.Pattern = r.Pattern;
                e.Options = RegexOptions.CultureInvariant | RegexOptions.Compiled | (r.IgnoreCase ? RegexOptions.IgnoreCase : RegexOptions.None);
                e.Replacement = r.Replacement;
                AssignFastFilter(e, r);
                Rules.Add(e);
            }
        }

        internal Regex GetProtectRegex(int i)
        {
            Regex r = System.Threading.Volatile.Read(ref _protectCompiled[i]);
            if (r != null) return r;
            lock (_compileLock)
            {
                r = _protectCompiled[i];
                if (r == null) { r = new Regex(Protect[i], RegexOptions.CultureInvariant | RegexOptions.Compiled, Timeout); System.Threading.Volatile.Write(ref _protectCompiled[i], r); }
                return r;
            }
        }

        internal Regex GetRuleRegex(Entry e)
        {
            Regex r = System.Threading.Volatile.Read(ref e.Compiled);
            if (r != null) return r;
            lock (_compileLock)
            {
                r = e.Compiled;
                if (r == null) { r = new Regex(e.Pattern, e.Options, Timeout); System.Threading.Volatile.Write(ref e.Compiled, r); }
                return r;
            }
        }

        // 既定の正規化規則とパターンが一致する場合に限り、明らかに該当しない行を O(n) の軽量判定で省く。
        private static void AssignFastFilter(Entry e, NormalizationRule r)
        {
            string p = r.Pattern;
            if (p.IndexOf(@"\d", StringComparison.Ordinal) >= 0 && p.IndexOf('|') < 0 && p.IndexOf('?') < 0) e.NeedsDigit = true;
            switch (r.Id)
            {
                case "datetime": case "date": if (p.StartsWith(@"\b\d{4}[-/]", StringComparison.Ordinal)) e.NeedsDigit = true; break;
                case "time": if (p.StartsWith(@"\b\d{2}:", StringComparison.Ordinal)) { e.NeedsDigit = true; e.RequiredChar = ':'; } break;
                case "requestId": if (p.Contains("req")) { e.RequiredLiteral = "req"; e.LiteralIgnoreCase = true; } break;
                case "traceId": if (p.Contains("trace")) { e.RequiredLiteral = "trace"; e.LiteralIgnoreCase = true; } break;
                case "xray": if (p.StartsWith(@"\b1-[0-9a-f]{8}-", StringComparison.Ordinal)) { e.RequiredLiteral = "1-"; e.NeedsDigit = true; } break;
                case "spanId": if (p.Contains("span")) { e.RequiredLiteral = "span"; e.LiteralIgnoreCase = true; } break;
                case "correlationId": if (p.Contains("correlation")) { e.RequiredLiteral = "correlation"; e.LiteralIgnoreCase = true; } break;
                case "sessionId": if (p.Contains("session")) { e.RequiredLiteral = "session"; e.LiteralIgnoreCase = true; } break;
                case "uuid": if (p.Contains("[0-9a-f]{8}-")) e.RequiredChar = '-'; break;
                case "ipHost": if (p.StartsWith(@"\bip-", StringComparison.Ordinal)) { e.RequiredLiteral = "ip-"; e.NeedsDigit = true; } break;
                case "ipv4": if (p.Contains(@"\d{1,3}\.")) { e.RequiredChar = '.'; e.NeedsDigit = true; } break;
                case "ephemeralPort": if (p.StartsWith("(?<=<IP>):", StringComparison.Ordinal)) e.RequiredLiteral = "<IP>:"; break;
                case "ipv6": if (p.Contains(":")) e.RequiredChar = ':'; break;
                case "address": if (p.StartsWith(@"\b0x", StringComparison.Ordinal)) e.RequiredLiteral = "0x"; break;
                case "identityHash": if (p.Contains("@[0-9a-f]")) e.RequiredChar = '@'; break;
                case "duration": case "size": case "longNumber": if (p.Contains(@"\d")) e.NeedsDigit = true; break;
                case "threadNumber": if (p.Contains("-)\\d+")) { e.RequiredChar = '-'; e.NeedsDigit = true; } break;
                case "pathId": if (p.StartsWith("(?<=/)", StringComparison.Ordinal)) { e.RequiredChar = '/'; e.NeedsDigit = true; } break;
                case "hex": if (p.Contains("[0-9a-f]{16,}")) e.NeedsDigit = true; break;
            }
        }
    }

    /// <summary>スレッドごとに 1 つ生成して使用する。</summary>
    public sealed class LogNormalizer
    {
        private const char Open = '\uE000', Close = '\uE001';
        private readonly CompiledNormalizationRules _compiled;
        private readonly Dictionary<string, string> _cache = new Dictionary<string, string>(StringComparer.Ordinal);
        private readonly List<string> _saved = new List<string>();
        private readonly MatchEvaluator _save;
        public int Timeouts;

        public LogNormalizer(NormalizationRuleSet set, int timeoutMs) : this(new CompiledNormalizationRules(set, timeoutMs)) { }

        public LogNormalizer(CompiledNormalizationRules compiled)
        {
            _compiled = compiled;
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

        private static bool HasDigit(string s)
        {
            for (int i = 0; i < s.Length; i++) if (s[i] >= '0' && s[i] <= '9') return true;
            return false;
        }

        private string Compute(string text)
        {
            string s = text;
            _saved.Clear();
            bool hasDigit = HasDigit(s);
            try
            {
                if (s.IndexOf(Open) < 0)
                {
                    int pn = _compiled.Protect.Count;
                    for (int i = 0; i < pn && _saved.Count < 1000; i++) s = _compiled.GetProtectRegex(i).Replace(s, _save);
                }
                List<CompiledNormalizationRules.Entry> rules = _compiled.Rules;
                for (int i = 0; i < rules.Count; i++)
                {
                    CompiledNormalizationRules.Entry k = rules[i];
                    if (k.NeedsDigit && !hasDigit) continue;
                    if (k.RequiredChar != '\0' && s.IndexOf(k.RequiredChar) < 0) continue;
                    if (k.RequiredLiteral != null && s.IndexOf(k.RequiredLiteral, k.LiteralIgnoreCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal) < 0) continue;
                    s = _compiled.GetRuleRegex(k).Replace(s, k.Replacement);
                }
            }
            catch (RegexMatchTimeoutException) { Timeouts++; }
            // 後から保護した範囲が、先に保護した範囲を含むことがあるため、逆順に戻す。
            for (int i = _saved.Count - 1; i >= 0; i--) s = s.Replace(Open.ToString() + (char)('\uE100' + i) + Close, _saved[i]);
            return s.Trim();
        }
    }
}
