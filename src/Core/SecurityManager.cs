// 提出資料用のマスキング。出力する文字列だけに適用し、入力ファイルと一時保存データは変更しない。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace Cwl
{
    public sealed class MaskRule
    {
        public string Id = "";
        public string Name = "";
        /// <summary>名前付きグループ v があればその部分だけを、なければ一致箇所全体を置き換える。</summary>
        public string Pattern = "";
        public string Label = "";
        public bool Enabled = true;
        public long Hits;
    }

    /// <summary>1 つの出力スレッドで使用する。</summary>
    public sealed class Masker
    {
        private readonly List<MaskRule> _rules = new List<MaskRule>();
        private readonly List<Regex> _regex = new List<Regex>();
        private readonly bool _numbered;
        private readonly Dictionary<string, string> _tokens = new Dictionary<string, string>(StringComparer.Ordinal);
        private readonly Dictionary<string, int> _counters = new Dictionary<string, int>(StringComparer.Ordinal);
        private readonly HashSet<string> _emitted = new HashSet<string>(StringComparer.Ordinal);
        private readonly Dictionary<string, MaskRule> _byName = new Dictionary<string, MaskRule>(StringComparer.OrdinalIgnoreCase);
        private readonly List<KeyValuePair<string, string>> _literals = new List<KeyValuePair<string, string>>();
        private bool _probing;
        private const string Probe = "Abcd1234Efgh5678Ijkl";
        public long Timeouts;

        /// <summary>numbered=true なら同じ値に同じ番号を振り ([IP-1] など)、値を伏せたまま対応関係を追えるようにする。</summary>
        public Masker(IEnumerable<MaskRule> rules, bool numbered, int timeoutMs)
        {
            _numbered = numbered;
            foreach (MaskRule r in rules)
            {
                if (!r.Enabled) continue;
                try { _regex.Add(new Regex(r.Pattern, RegexOptions.CultureInvariant | RegexOptions.Compiled, TimeSpan.FromMilliseconds(timeoutMs))); }
                catch (ArgumentException ex) { throw new CwlException("CONFIG", "マスキング規則「" + r.Name + "」の正規表現が不正です: " + ex.Message, ex); }
                r.Hits = 0;
                _rules.Add(r);
            }
        }

        public IList<MaskRule> Rules { get { return _rules; } }

        public string Mask(string s)
        {
            if (string.IsNullOrEmpty(s)) return s;
            for (int i = 0; i < _regex.Count; i++)
            {
                try
                {
                    if (!_regex[i].IsMatch(s)) continue;
                    MaskRule rule = _rules[i];
                    string cur = s;
                    s = _regex[i].Replace(cur, delegate(Match m) { return Replace(rule, m, cur); });
                }
                catch (RegexMatchTimeoutException)
                {
                    // 照合しきれなかった文字列をそのまま出力すると漏えいにつながるため、全体を伏せる。
                    if (!_probing) Timeouts++;
                    return "[MASKED: 判定できないため全体を非表示]";
                }
            }
            foreach (KeyValuePair<string, string> l in _literals) s = ReplaceLiteral(s, l.Key, l.Value);
            return s;
        }

        /// <summary>
        /// 項目名と値が別々のセルに分かれている場合のマスキング。
        /// 「sessionId=値」のように項目名を手掛かりとする規則は、値だけを渡しても働かない。項目名だけで機密と分かる場合は、値の全体を伏せる。
        /// </summary>
        public string MaskField(string name, string value)
        {
            if (string.IsNullOrEmpty(value)) return value;
            MaskRule rule = RuleForName(name);
            if (rule == null) return Mask(value);
            if (!_probing) rule.Hits++;
            return Token(rule, value.Trim());
        }

        /// <summary>項目名だけで値を機密とみなす場合に true。</summary>
        public bool IsSensitiveName(string name) { return RuleForName(name) != null; }

        // 正規化や切り出しの後では機密列の境界を復元できないため、該当する抜粋は全体を伏せる。
        public string MaskExcerpt(LoadResult load, int seq, string text)
        {
            if (string.IsNullOrEmpty(text)) return text;
            InputFile file = load.Store.Files[load.Store.Index[seq].FileId];
            for (int i = 0; i < file.ColumnNames.Length; i++)
            {
                if (file.ColMessage >= 0 ? i != file.ColMessage : i == file.ColTimestamp || i == file.ColPtr) continue;
                if (IsSensitiveName(file.ColumnNames[i])) return "[MASKED: 機密列を含む本文のため非表示]";
            }
            return Mask(text);
        }

        private MaskRule RuleForName(string name)
        {
            if (string.IsNullOrEmpty(name)) return null;
            MaskRule rule;
            if (_byName.TryGetValue(name, out rule)) return rule;
            string head = name + "=";
            for (int i = 0; i < _regex.Count && rule == null; i++)
            {
                try
                {
                    Match m = _regex[i].Match(head + Probe);
                    Group g = m.Groups["v"];
                    if (m.Success && g.Success && g.Index == head.Length && g.Length == Probe.Length && !_regex[i].IsMatch(Probe)) rule = _rules[i];
                }
                catch (RegexMatchTimeoutException) { rule = _rules[i]; }
            }
            _byName[name] = rule;
            return rule;
        }

        /// <summary>
        /// 利用者が検索条件などに指定した値が機密情報に当たるかを、実際のログで確かめる。
        /// マスキングによってログからその値が必ず消えるなら機密とみなし、以後はどこに現れても伏せる。
        /// </summary>
        public void Learn(IEnumerable<string> values, LoadResult load, IEnumerable<int[]> views, int maxScan)
        {
            List<string> rest = new List<string>();
            int[] seen = null, hidden = null;
            _probing = true;
            try
            {
                foreach (string v in values) if (!string.IsNullOrEmpty(v) && v.Trim().Length >= 3 && Mask(v) == v && !rest.Contains(v.Trim())) rest.Add(v.Trim());
                if (rest.Count == 0) return;
                seen = new int[rest.Count];
                hidden = new int[rest.Count];
                using (LogStore.Reader rd = load.Store.OpenReader())
                {
                    foreach (int[] view in views)
                    {
                        for (int i = 0; i < view.Length && i < maxScan; i++)
                        {
                            LogRecord r = rd.Read(view[i]);
                            for (int k = 0; k < rest.Count; k++)
                            {
                                if (seen[k] >= 100) continue;
                                bool found = false, left = false;
                                for (int c = 0; c < r.Fields.Length; c++)
                                {
                                    if (r.Fields[c] == null || r.Fields[c].IndexOf(rest[k], StringComparison.OrdinalIgnoreCase) < 0) continue;
                                    found = true;
                                    if (MaskField(r.File.ColumnNames[c], r.Fields[c]).IndexOf(rest[k], StringComparison.OrdinalIgnoreCase) >= 0) { left = true; break; }
                                }
                                if (found) { seen[k]++; if (!left) hidden[k]++; }
                            }
                        }
                    }
                }
            }
            finally { _probing = false; }
            MaskRule literal = new MaskRule();
            literal.Id = "condition";
            literal.Name = "検索条件などに指定した機密情報";
            literal.Label = "SECRET";
            for (int k = 0; k < rest.Count; k++) if (seen[k] > 0 && seen[k] == hidden[k]) { literal.Hits++; _literals.Add(new KeyValuePair<string, string>(rest[k], Token(literal, rest[k]))); }
            if (literal.Hits > 0) _rules.Add(literal);
        }

        private static string ReplaceLiteral(string s, string find, string with)
        {
            int i = s.IndexOf(find, StringComparison.OrdinalIgnoreCase);
            if (i < 0) return s;
            StringBuilder sb = new StringBuilder(s.Length + 16);
            int from = 0;
            for (; i >= 0; i = s.IndexOf(find, from, StringComparison.OrdinalIgnoreCase)) { sb.Append(s, from, i - from).Append(with); from = i + find.Length; }
            return sb.Append(s, from, s.Length - from).ToString();
        }

        private bool IsEmittedToken(string secret, Group g, string source)
        {
            if (secret.StartsWith("[MASKED:", StringComparison.Ordinal)) return true;
            if (_emitted.Contains(secret)) return true;
            // 「password=[AWS-SECRET-1]」のように、正規表現の都合で末尾の「]」を含まずに一致した既発行トークンも二重置換しない。
            if (g.Success && secret[0] == '[' && g.Index + g.Length < source.Length && source[g.Index + g.Length] == ']' && _emitted.Contains(secret + "]")) return true;
            return false;
        }

        private string Replace(MaskRule rule, Match m, string source)
        {
            Group g = m.Groups["v"];
            string secret = g.Success ? g.Value : m.Value;
            if (secret.Length == 0 || IsEmittedToken(secret, g, source)) return m.Value;
            if (!_probing) rule.Hits++;
            string token = Token(rule, secret);
            if (!g.Success) return token;
            return m.Value.Substring(0, g.Index - m.Index) + token + m.Value.Substring(g.Index - m.Index + g.Length);
        }

        private string Token(MaskRule rule, string secret)
        {
            if (_probing) return "[MASKED:" + rule.Label + "]";
            string token;
            if (_numbered)
            {
                string key = rule.Label + "\u0001" + secret;
                if (!_tokens.TryGetValue(key, out token))
                {
                    int n;
                    _counters.TryGetValue(rule.Label, out n);
                    _counters[rule.Label] = ++n;
                    token = "[" + rule.Label + "-" + n.ToString(CultureInfo.InvariantCulture) + "]";
                    _tokens[key] = token;
                    _emitted.Add(token);
                }
            }
            else
            {
                token = "[MASKED:" + rule.Label + "]";
                _emitted.Add(token);
            }
            return token;
        }
    }
}
