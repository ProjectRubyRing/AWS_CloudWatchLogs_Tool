// 検索条件。条件式の文字列、または GUI の条件一覧から構文木を作り、レコードごとに評価する。
// 条件式は自前の字句解析・構文解析で処理し、PowerShell のコードとして評価することはない。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace Cwl
{
    public enum MatchMode { Contains = 0, Equal = 1, StartsWith = 2, EndsWith = 3, Regex = 4, Greater = 5, GreaterOrEqual = 6, Less = 7, LessOrEqual = 8 }

    /// <summary>検索の最小単位 (1 つの語または正規表現)。</summary>
    public sealed class SearchTerm
    {
        /// <summary>"*" は CSV の全列。</summary>
        public string Field = "*";
        public MatchMode Mode = MatchMode.Contains;
        public string Value = "";
        public bool CaseSensitive;
        public bool Multiline;
        public bool Singleline;

        public string Describe() { return Describe(null); }

        /// <summary>masker を渡すと、検索文字列に含まれる機密情報を伏せた表記にする。</summary>
        public string Describe(Masker masker)
        {
            string value = masker == null ? Value : masker.MaskField(Field == "*" ? "" : Field, Value);
            string v;
            if (Mode == MatchMode.Regex)
            {
                v = "/" + EscapeSlash(value) + "/" + (CaseSensitive ? "c" : "i") + (Multiline ? "m" : "") + (Singleline ? "s" : "");
                return Field == "*" ? v : Quote(Field) + "~" + v;
            }
            v = "\"" + value.Replace("\\", "\\\\").Replace("\"", "\\\"").Replace("\n", "\\n").Replace("\r", "\\r").Replace("\t", "\\t") + "\"" + (CaseSensitive ? "c" : "");
            string op;
            switch (Mode)
            {
                case MatchMode.Contains: op = Field == "*" ? "" : ":"; break;
                case MatchMode.Equal: op = "="; break;
                case MatchMode.StartsWith: op = "^="; break;
                case MatchMode.EndsWith: op = "$="; break;
                case MatchMode.Greater: op = ">"; break;
                case MatchMode.GreaterOrEqual: op = ">="; break;
                case MatchMode.Less: op = "<"; break;
                default: op = "<="; break;
            }
            return (op.Length == 0 ? "" : Quote(Field) + op) + v;
        }

        /// <summary>区切りの「/」と紛れないようにする。すでに「\/」と書かれている部分は二重に処理しない。</summary>
        private static string EscapeSlash(string pattern)
        {
            StringBuilder sb = new StringBuilder(pattern.Length + 8);
            for (int i = 0; i < pattern.Length; i++)
            {
                if (pattern[i] == '\\' && i + 1 < pattern.Length) { sb.Append(pattern[i]).Append(pattern[++i]); continue; }
                if (pattern[i] == '/') sb.Append('\\');
                sb.Append(pattern[i]);
            }
            return sb.ToString();
        }

        private static string Quote(string f) { return !f.StartsWith("/", StringComparison.Ordinal) && Regex.IsMatch(f, @"^[^\s:=<>~^$!()""\[\]]+$") ? f : "[" + f + "]"; }

        public static string ModeLabel(MatchMode m)
        {
            switch (m)
            {
                case MatchMode.Contains: return "部分一致";
                case MatchMode.Equal: return "完全一致";
                case MatchMode.StartsWith: return "前方一致";
                case MatchMode.EndsWith: return "後方一致";
                case MatchMode.Regex: return "正規表現";
                case MatchMode.Greater: return "より大きい";
                case MatchMode.GreaterOrEqual: return "以上";
                case MatchMode.Less: return "より小さい";
                default: return "以下";
            }
        }
    }

    public enum NodeKind { Term, And, Or, Not }

    public sealed class SearchNode
    {
        public NodeKind Kind;
        public int Term = -1;
        public readonly List<SearchNode> Children = new List<SearchNode>();

        internal bool Eval(bool[] hits)
        {
            switch (Kind)
            {
                case NodeKind.Term: return hits[Term];
                case NodeKind.Not: return !Children[0].Eval(hits);
                case NodeKind.And: for (int i = 0; i < Children.Count; i++) if (!Children[i].Eval(hits)) return false; return true;
                default: for (int i = 0; i < Children.Count; i++) if (Children[i].Eval(hits)) return true; return false;
            }
        }
    }

    /// <summary>GUI の条件一覧 1 行分。</summary>
    public sealed class SearchCondition
    {
        public int Group = 1;
        public bool Not;
        public string Field = "*";
        public MatchMode Mode = MatchMode.Contains;
        public string Value = "";
        public bool CaseSensitive;
        public bool Multiline;
        public bool Singleline;
        public bool Enabled = true;
    }

    public sealed class SearchExpression
    {
        public SearchNode Root;
        public readonly List<SearchTerm> Terms = new List<SearchTerm>();
        public readonly List<string> Notes = new List<string>();

        private static readonly string[] VirtualFields = { "message", "level", "stream", "logstream", "group", "loggroup", "container", "task", "thread", "file", "label", "httpstatus", "record", "line" };

        /// <summary>検索対象として指定できる派生項目かどうか。</summary>
        public static bool IsVirtual(string f, RuleSet rules)
        {
            if (f.StartsWith("json.", StringComparison.OrdinalIgnoreCase)) return true;
            foreach (string v in VirtualFields) if (string.Equals(v, f, StringComparison.OrdinalIgnoreCase)) return true;
            if (rules != null) foreach (IdRule r in rules.IdRules) if (string.Equals(r.Id, f, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        // ---------------------------------------------------------------- GUI の条件一覧から作る

        /// <summary>同じグループの条件を groupJoin で、グループ同士を outerJoin で結合する。有効な条件がなければ null。</summary>
        public static SearchExpression FromConditions(IEnumerable<SearchCondition> conditions, bool orWithinGroup, bool andBetweenGroups)
        {
            SearchExpression e = new SearchExpression();
            SortedDictionary<int, SearchNode> groups = new SortedDictionary<int, SearchNode>();
            foreach (SearchCondition c in conditions)
            {
                if (!c.Enabled || string.IsNullOrEmpty(c.Value)) continue;
                SearchTerm t = new SearchTerm();
                t.Field = string.IsNullOrWhiteSpace(c.Field) ? "*" : c.Field;
                t.Mode = c.Mode;
                t.Value = c.Value;
                t.CaseSensitive = c.CaseSensitive;
                t.Multiline = c.Multiline;
                t.Singleline = c.Singleline;
                SearchNode n = e.TermNode(t);
                if (c.Not) { SearchNode not = new SearchNode(); not.Kind = NodeKind.Not; not.Children.Add(n); n = not; }
                SearchNode g;
                if (!groups.TryGetValue(c.Group, out g)) { g = new SearchNode(); g.Kind = orWithinGroup ? NodeKind.Or : NodeKind.And; groups[c.Group] = g; }
                g.Children.Add(n);
            }
            if (groups.Count == 0) return null;
            SearchNode root = new SearchNode();
            root.Kind = andBetweenGroups ? NodeKind.And : NodeKind.Or;
            foreach (SearchNode g in groups.Values) root.Children.Add(Simplify(g));
            e.Root = Simplify(root);
            e.CheckTerms();
            return e;
        }

        /// <summary>
        /// 複数の条件を、すべて満たすもの (AND) として 1 つにまとめる。
        /// 条件式の文字列を経由すると大文字・小文字の設定などが混ざるため、構文木を直接つなぐ。
        /// </summary>
        public static SearchExpression All(IEnumerable<SearchExpression> parts)
        {
            SearchExpression e = new SearchExpression();
            SearchNode root = new SearchNode();
            root.Kind = NodeKind.And;
            foreach (SearchExpression p in parts)
            {
                if (p == null || p.Root == null) continue;
                SearchNode n = Copy(p.Root, e.Terms.Count);
                if (n.Kind == NodeKind.And) root.Children.AddRange(n.Children); else root.Children.Add(n);
                e.Terms.AddRange(p.Terms);
                e.Notes.AddRange(p.Notes);
            }
            if (root.Children.Count == 0) return null;
            e.Root = Simplify(root);
            return e;
        }

        private static SearchNode Copy(SearchNode n, int termOffset)
        {
            SearchNode c = new SearchNode();
            c.Kind = n.Kind;
            c.Term = n.Kind == NodeKind.Term ? n.Term + termOffset : -1;
            foreach (SearchNode x in n.Children) c.Children.Add(Copy(x, termOffset));
            return c;
        }

        private static SearchNode Simplify(SearchNode n) { return (n.Kind == NodeKind.And || n.Kind == NodeKind.Or) && n.Children.Count == 1 ? n.Children[0] : n; }

        private SearchNode TermNode(SearchTerm t)
        {
            SearchNode n = new SearchNode();
            n.Kind = NodeKind.Term;
            n.Term = Terms.Count;
            Terms.Add(t);
            return n;
        }

        private void CheckTerms()
        {
            foreach (SearchTerm t in Terms)
            {
                if (t.Mode == MatchMode.Regex) CheckRegex(t.Value);
                if (t.Mode >= MatchMode.Greater)
                {
                    double d;
                    LogLevel lv;
                    bool level = string.Equals(t.Field, "level", StringComparison.OrdinalIgnoreCase);
                    if (t.Field == "*") throw new CwlException("SEARCH", "大小比較 (> >= < <=) には対象の列を指定してください。");
                    if (level ? !Levels.TryParse(t.Value, out lv) : !double.TryParse(t.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                        throw new CwlException("SEARCH", "大小比較の値「" + t.Value + "」を" + (level ? "ログレベル" : "数値") + "として解釈できません。");
                }
            }
        }

        public static void CheckRegex(string pattern)
        {
            try { new Regex(pattern, RegexOptions.CultureInvariant); }
            catch (ArgumentException ex)
            {
                string m = ex.Message;
                int i = m.IndexOf(" - ", StringComparison.Ordinal);
                throw new CwlException("REGEX", "正規表現「" + Text.Ellipsis(pattern, 80) + "」が正しくありません: " + ExplainRegexError(i > 0 ? m.Substring(i + 3) : m), ex);
            }
        }

        // .NET の言語パックがない環境では英語の説明になるため、代表的なものを日本語で補う。
        private static readonly string[,] RegexErrors =
        {
            { "Not enough )", "「(」に対応する「)」が足りません" }, { "Too many )", "「)」が多すぎます" }, { "Unterminated []", "「[」が「]」で閉じられていません" },
            { "following nothing", "「*」「+」「?」「{n}」の前に、繰り返す対象がありません" }, { "Nested quantifier", "「*」「+」「?」「{n}」が続けて書かれています" }, { "at end of pattern", "末尾の「\\」の後に文字がありません" },
            { "Unrecognized escape", "「\\」の後の文字が正しくありません" }, { "reverse order", "[ ] の中の文字の範囲が逆順です" }, { "grouping construct", "「(?」の後の書き方が正しくありません" },
            { "Invalid group name", "名前付きグループの名前が正しくありません" }, { "undefined group", "定義されていないグループを参照しています" }, { "with x > y", "{x,y} の x が y より大きくなっています" }
        };

        private static string ExplainRegexError(string message)
        {
            for (int i = 0; i < RegexErrors.GetLength(0); i++) if (message.IndexOf(RegexErrors[i, 0], StringComparison.Ordinal) >= 0) return RegexErrors[i, 1] + " (" + message.TrimEnd('.') + ")";
            return message;
        }

        /// <summary>条件式として再入力できる表記。証跡に記録し、CLI で同じ検索を再現するために使う。</summary>
        public string Describe() { return Describe(null); }

        public string Describe(Masker masker) { return Root == null ? "" : Describe(Root, true, masker); }

        private string Describe(SearchNode n, bool top, Masker masker)
        {
            switch (n.Kind)
            {
                case NodeKind.Term: return Terms[n.Term].Describe(masker);
                case NodeKind.Not: return "NOT " + Describe(n.Children[0], false, masker);
                default:
                    StringBuilder sb = new StringBuilder();
                    if (!top) sb.Append('(');
                    for (int i = 0; i < n.Children.Count; i++)
                    {
                        if (i > 0) sb.Append(n.Kind == NodeKind.And ? " AND " : " OR ");
                        sb.Append(Describe(n.Children[i], false, masker));
                    }
                    if (!top) sb.Append(')');
                    return sb.ToString();
            }
        }

        // ---------------------------------------------------------------- 条件式の解析

        /// <summary>
        /// 条件式を解析する。優先順位は NOT、AND (並べて書いた場合も AND)、OR の順。
        /// knownFields は「列名=値」の形を列の指定とみなすための列名一覧。null の場合 (列名が分かる前の書式確認) は、列の有無を調べない。
        /// </summary>
        public static SearchExpression Parse(string text, bool caseSensitive, ICollection<string> knownFields, RuleSet rules)
        {
            if (string.IsNullOrWhiteSpace(text)) return null;
            SearchExpression e = new SearchExpression();
            Parser p = new Parser(e, text, caseSensitive, knownFields, rules);
            e.Root = p.ParseAll();
            e.CheckTerms();
            return e;
        }

        private sealed class Parser
        {
            private readonly SearchExpression _e;
            private readonly string _s;
            private readonly bool _cs;
            private readonly Dictionary<string, string> _fields = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            private readonly RuleSet _rules;
            private readonly bool _checkFields;
            private int _i;
            private int _depth;

            public Parser(SearchExpression e, string s, bool cs, ICollection<string> fields, RuleSet rules)
            {
                _e = e; _s = s; _cs = cs; _rules = rules; _checkFields = fields != null;
                if (fields != null) foreach (string f in fields) _fields[f] = f;
            }

            public SearchNode ParseAll()
            {
                SearchNode n = Or();
                Ws();
                if (_i < _s.Length) throw Error(_s[_i] == ')' ? "対応する「(」がない「)」があります" : "解釈できない文字があります", _i);
                return n;
            }

            private CwlException Error(string why, int at)
            {
                int from = Math.Max(0, at - 12);
                return new CwlException("SEARCH", "検索条件式を解釈できません (" + (at + 1) + " 文字目): " + why + "。該当箇所: …" + _s.Substring(from, Math.Min(30, _s.Length - from)).Replace("\r", " ").Replace("\n", " ") + "…");
            }

            private void Ws() { while (_i < _s.Length && char.IsWhiteSpace(_s[_i])) _i++; }

            private bool Word(string w)
            {
                Ws();
                if (string.CompareOrdinal(_s, _i, w, 0, w.Length) != 0) return false;
                int e = _i + w.Length;
                if (e < _s.Length && !char.IsWhiteSpace(_s[e]) && _s[e] != '(' && _s[e] != ')') return false;
                return true;
            }

            private SearchNode Or()
            {
                SearchNode first = And();
                if (!Word("OR")) return first;
                SearchNode n = new SearchNode();
                n.Kind = NodeKind.Or;
                n.Children.Add(first);
                while (Word("OR")) { _i += 2; n.Children.Add(And()); }
                return n;
            }

            private SearchNode And()
            {
                SearchNode first = Not();
                SearchNode n = null;
                while (true)
                {
                    Ws();
                    if (_i >= _s.Length || _s[_i] == ')' || Word("OR")) break;
                    if (Word("AND")) _i += 3;
                    if (n == null) { n = new SearchNode(); n.Kind = NodeKind.And; n.Children.Add(first); }
                    n.Children.Add(Not());
                }
                return n ?? first;
            }

            private SearchNode Not()
            {
                if (++_depth > 200) throw Error("入れ子が深すぎます", _i);
                try
                {
                    if (Word("NOT"))
                    {
                        _i += 3;
                        SearchNode n = new SearchNode();
                        n.Kind = NodeKind.Not;
                        n.Children.Add(Not());
                        return n;
                    }
                    return Primary();
                }
                finally { _depth--; }
            }

            private SearchNode Primary()
            {
                Ws();
                if (_i >= _s.Length) throw Error("条件が途中で終わっています", Math.Max(0, _s.Length - 1));
                if (_s[_i] == '(')
                {
                    int open = _i++;
                    SearchNode n = Or();
                    Ws();
                    if (_i >= _s.Length || _s[_i] != ')') throw Error("「(」が閉じられていません", open);
                    _i++;
                    return n;
                }
                if (_s[_i] == ')') throw Error("条件がありません", _i);
                if (Word("AND") || Word("OR")) throw Error("演算子の前に条件がありません", _i);
                SearchTerm t = new SearchTerm();
                t.CaseSensitive = _cs;
                if (_s[_i] == '"') { Quoted(t); return _e.TermNode(t); }
                if (_s[_i] == '/')
                {
                    int slash = _i;
                    if (RegexLiteral(t)) return _e.TermNode(t);
                    SearchNode w = FieldOrWord(t);
                    _e.Notes.Add("「" + Text.Ellipsis(_s.Substring(slash, _i - slash), 40) + "」は /…/ の形で閉じられた正規表現ではないため、文字列として検索します。");
                    return w;
                }
                return FieldOrWord(t);
            }

            private void Quoted(SearchTerm t)
            {
                int open = _i++;
                StringBuilder sb = new StringBuilder();
                while (_i < _s.Length && _s[_i] != '"')
                {
                    char c = _s[_i];
                    if (c == '\\' && _i + 1 < _s.Length)
                    {
                        char n = _s[_i + 1];
                        if (n == '"' || n == '\\') { sb.Append(n); _i += 2; continue; }
                        if (n == 'n') { sb.Append('\n'); _i += 2; continue; }
                        if (n == 'r') { sb.Append('\r'); _i += 2; continue; }
                        if (n == 't') { sb.Append('\t'); _i += 2; continue; }
                    }
                    sb.Append(c);
                    _i++;
                }
                if (_i >= _s.Length) throw Error("引用符「\"」が閉じられていません", open);
                _i++;
                if (_i < _s.Length && (_s[_i] == 'c' || _s[_i] == 'i') && (_i + 1 >= _s.Length || char.IsWhiteSpace(_s[_i + 1]) || _s[_i + 1] == ')')) { t.CaseSensitive = _s[_i] == 'c'; _i++; }
                t.Value = sb.ToString();
                if (t.Value.Length == 0 && t.Mode != MatchMode.Equal) throw Error("検索文字列が空です", open);
            }

            /// <summary>/正規表現/フラグ。i=区別しない, c=区別する, m=複数行, s=単一行 (. が改行にも一致)。</summary>
            private bool RegexLiteral(SearchTerm t)
            {
                int e = _i + 1;
                StringBuilder sb = new StringBuilder();
                bool cls = false;
                while (e < _s.Length && (_s[e] != '/' || cls))
                {
                    if (_s[e] == '\\' && e + 1 < _s.Length)
                    {
                        if (_s[e + 1] == '/') { sb.Append('/'); e += 2; continue; }
                        sb.Append(_s[e]).Append(_s[e + 1]);
                        e += 2;
                        continue;
                    }
                    if (_s[e] == '[') cls = true;
                    else if (_s[e] == ']') cls = false;
                    sb.Append(_s[e]);
                    e++;
                }
                if (e >= _s.Length) return false; // 「/var/log」のようなパス。語として扱う。
                int f = e + 1;
                while (f < _s.Length && char.IsLetter(_s[f])) f++;
                string flags = _s.Substring(e + 1, f - e - 1);
                if (f < _s.Length && !char.IsWhiteSpace(_s[f]) && _s[f] != ')') return false;
                foreach (char c in flags) if (c != 'i' && c != 'c' && c != 'm' && c != 's') return false;
                if (sb.Length == 0) return false;
                t.Mode = MatchMode.Regex;
                t.Value = sb.ToString();
                if (flags.IndexOf('i') >= 0) t.CaseSensitive = false;
                if (flags.IndexOf('c') >= 0) t.CaseSensitive = true;
                t.Multiline = flags.IndexOf('m') >= 0;
                t.Singleline = flags.IndexOf('s') >= 0;
                _i = f;
                return true;
            }

            private static readonly string[] Operators = { ">=", "<=", "!=", "^=", "$=", "=", ":", "~", ">", "<" };

            private bool IsKnown(string f) { return _fields.ContainsKey(f) || SearchExpression.IsVirtual(f, _rules); }

            private string OperatorAt(int i)
            {
                foreach (string o in Operators) if (string.CompareOrdinal(_s, i, o, 0, o.Length) == 0) return o;
                return null;
            }

            private SearchNode FieldOrWord(SearchTerm t)
            {
                int start = _i;
                string field = null;
                int opAt = -1;
                if (_s[_i] == '[')
                {
                    int close = _s.IndexOf(']', _i), q = close + 1;
                    while (close > 0 && q < _s.Length && char.IsWhiteSpace(_s[q])) q++;
                    if (close > 0 && OperatorAt(q) != null) { field = _s.Substring(_i + 1, close - _i - 1); opAt = q; }
                }
                else
                {
                    int e = _i;
                    int par = 0;
                    while (e < _s.Length && !char.IsWhiteSpace(_s[e]) && _s[e] != '"')
                    {
                        // 「avg(@duration)>=100」のような集計列名の括弧は列名の一部とみなす。
                        if (_s[e] == '(') { if (e == _i) break; par++; }
                        else if (_s[e] == ')') { if (par == 0) break; par--; }
                        else if (par == 0 && OperatorAt(e) != null) break;
                        e++;
                    }
                    if (e > _i && e < _s.Length && par == 0 && OperatorAt(e) != null) { field = _s.Substring(_i, e - _i); opAt = e; }
                    else if (e > _i && par == 0 && IsKnown(_s.Substring(_i, e - _i)))
                    {
                        // 「level >= ERROR」のように、演算子の前に空白を入れた書き方。既知の項目名の場合だけ受け付ける。
                        int q = e;
                        while (q < _s.Length && char.IsWhiteSpace(_s[q])) q++;
                        if (q > e && OperatorAt(q) != null) { field = _s.Substring(_i, e - _i); opAt = q; }
                    }
                }
                if (field != null)
                {
                    string actual = null;
                    bool known = field == "*" || _fields.TryGetValue(field, out actual) || SearchExpression.IsVirtual(field, _rules);
                    if (actual == null) actual = field;
                    if (known || _s[start] == '[')
                    {
                        if (!known && _checkFields) throw Error("列「" + field + "」が見つかりません", start);
                        return FieldTerm(t, actual, opAt);
                    }
                    if (_checkFields) _e.Notes.Add("「" + field + "」は列名として認識できないため、文字列として検索します。");
                }
                int end = _i;
                int depth = 0;
                while (end < _s.Length && !char.IsWhiteSpace(_s[end]))
                {
                    if (_s[end] == '(') depth++;
                    else if (_s[end] == ')') { if (depth == 0) break; depth--; }
                    end++;
                }
                t.Value = _s.Substring(_i, end - _i);
                if (Array.IndexOf(Operators, t.Value) >= 0) throw Error("「" + t.Value + "」の前に、CSV の列名または項目名がありません。文字列として探す場合は引用符で囲んでください", _i);
                _i = end;
                return _e.TermNode(t);
            }

            private SearchNode FieldTerm(SearchTerm t, string field, int opAt)
            {
                string op = OperatorAt(opAt);
                _i = opAt + op.Length;
                Ws();
                if (_i >= _s.Length || _s[_i] == ')' || Word("AND") || Word("OR") || Word("NOT")) throw Error("「" + field + op + "」の値がありません", opAt);
                t.Field = field;
                bool negate = false;
                switch (op)
                {
                    case ":": t.Mode = MatchMode.Contains; break;
                    case "=": t.Mode = MatchMode.Equal; break;
                    case "!=": t.Mode = MatchMode.Equal; negate = true; break;
                    case "^=": t.Mode = MatchMode.StartsWith; break;
                    case "$=": t.Mode = MatchMode.EndsWith; break;
                    case "~": t.Mode = MatchMode.Regex; break;
                    case ">": t.Mode = MatchMode.Greater; break;
                    case ">=": t.Mode = MatchMode.GreaterOrEqual; break;
                    case "<": t.Mode = MatchMode.Less; break;
                    default: t.Mode = MatchMode.LessOrEqual; break;
                }
                if (_i < _s.Length && _s[_i] == '"') Quoted(t);
                else if (op == "~" && _i < _s.Length && _s[_i] == '/')
                {
                    if (!RegexLiteral(t)) throw Error("正規表現の指定が正しくありません", _i);
                }
                else
                {
                    int e = _i;
                    int depth = 0;
                    while (e < _s.Length && !char.IsWhiteSpace(_s[e]))
                    {
                        if (_s[e] == '(') depth++;
                        else if (_s[e] == ')') { if (depth == 0) break; depth--; }
                        e++;
                    }
                    t.Value = _s.Substring(_i, e - _i);
                    if (t.Value.Length == 0) throw Error("「" + field + op + "」の値がありません", opAt);
                    _i = e;
                }
                SearchNode n = _e.TermNode(t);
                if (!negate) return n;
                SearchNode not = new SearchNode();
                not.Kind = NodeKind.Not;
                not.Children.Add(n);
                return not;
            }
        }
    }

    /// <summary>検索語 1 つを評価する。正規表現を保持するため、スレッドごとに生成する。</summary>
    public sealed class TermMatcher
    {
        private enum Source { AllColumns, Column, Message, Level, Stream, Group, Container, Task, Thread, File, Label, Status, Record, Line, Id, Json }

        private readonly SearchTerm _t;
        private readonly Regex _r;
        private readonly StringComparison _cmp;
        private readonly Source _src;
        private readonly int[] _cols;
        private readonly int _id;
        private readonly string _jsonKey;
        private readonly double _number;
        private readonly LogLevel _level;
        private readonly JsonDocument _json;

        /// <summary>直前の評価がタイムアウトしたかどうか。</summary>
        public bool TimedOut;
        public SearchTerm Term { get { return _t; } }

        // 既定では本文を読む。索引・出所・ファイル情報だけで判定できる項目に限って省略する。
        internal bool RequiresPayload
        {
            get
            {
                switch (_src)
                {
                    case Source.Level: case Source.Stream: case Source.Group: case Source.Container:
                    case Source.Task: case Source.Thread: case Source.File: case Source.Label:
                    case Source.Status: case Source.Record: return false;
                    default: return true;
                }
            }
        }

        internal bool RequiresIds { get { return _src == Source.Id; } }
        internal bool RequiresLine { get { return _src == Source.Line; } }

        public TermMatcher(SearchTerm t, LogStore store, int timeoutMs)
        {
            _t = t;
            _cmp = t.CaseSensitive ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            if (t.Mode == MatchMode.Regex)
            {
                RegexOptions o = RegexOptions.CultureInvariant | RegexOptions.Compiled;
                if (!t.CaseSensitive) o |= RegexOptions.IgnoreCase;
                if (t.Multiline) o |= RegexOptions.Multiline;
                if (t.Singleline) o |= RegexOptions.Singleline;
                _r = new Regex(t.Value, o, TimeSpan.FromMilliseconds(Math.Max(10, timeoutMs)));
            }
            if (t.Mode >= MatchMode.Greater)
            {
                double.TryParse(t.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out _number);
                Levels.TryParse(t.Value, out _level);
            }
            string f = t.Field;
            string k = f.ToLowerInvariant();
            _src = Source.Column;
            if (f == "*") _src = Source.AllColumns;
            else if (k.StartsWith("json.", StringComparison.Ordinal)) { _src = Source.Json; _jsonKey = f.Substring(5); _json = new JsonDocument(); }
            else
            {
                switch (k)
                {
                    case "message": _src = Source.Message; break;
                    case "level": _src = Source.Level; break;
                    case "stream": case "logstream": _src = Source.Stream; break;
                    case "group": case "loggroup": _src = Source.Group; break;
                    case "container": _src = Source.Container; break;
                    case "task": _src = Source.Task; break;
                    case "thread": _src = Source.Thread; break;
                    case "file": _src = Source.File; break;
                    case "label": _src = Source.Label; break;
                    case "httpstatus": _src = Source.Status; break;
                    case "record": _src = Source.Record; break;
                    case "line": _src = Source.Line; break;
                    default:
                        for (int i = 0; i < store.Rules.IdRules.Count; i++) if (string.Equals(store.Rules.IdRules[i].Id, f, StringComparison.OrdinalIgnoreCase)) { _src = Source.Id; _id = i; }
                        break;
                }
            }
            if (_src == Source.Column)
            {
                _cols = new int[store.Files.Count];
                for (int i = 0; i < _cols.Length; i++) _cols[i] = store.Files[i].FindColumn(f);
            }
        }

        /// <summary>一致した回数を返す (0 = 不一致)。</summary>
        public int Count(LogRecord r)
        {
            TimedOut = false;
            switch (_src)
            {
                case Source.AllColumns:
                    int n = 0;
                    for (int i = 0; i < r.Fields.Length; i++) n += CountIn(r.Fields[i]);
                    return n;
                case Source.Column:
                    int c = _cols[r.Index.FileId];
                    return c < 0 || c >= r.Fields.Length ? 0 : CountIn(r.Fields[c]);
                case Source.Message: return CountIn(r.Message);
                case Source.Level: return CountLevel(r.Level);
                case Source.Stream: return CountIn(r.Source.Stream);
                case Source.Group: return CountIn(r.Source.Group);
                case Source.Container: return CountIn(r.Source.Container);
                case Source.Task: return CountIn(r.Source.Task);
                case Source.Thread: return CountIn(r.Thread);
                case Source.File: return CountIn(r.File.Name);
                case Source.Label: return CountIn(r.File.Label);
                case Source.Status: return r.Index.HttpStatus == 0 ? 0 : CountIn(r.Index.HttpStatus.ToString(CultureInfo.InvariantCulture));
                case Source.Record: return CountIn(r.Index.RecordNo.ToString(CultureInfo.InvariantCulture));
                case Source.Line: return CountIn(r.LineNo.ToString(CultureInfo.InvariantCulture));
                case Source.Id: return CountIn(r.Ids[_id]);
                default: return CountJson(r);
            }
        }

        /// <summary>1 回以上一致するかどうかを返す (出現回数が不要な除外条件向け。最初の一致で打ち切る)。</summary>
        public bool Matches(LogRecord r)
        {
            TimedOut = false;
            switch (_src)
            {
                case Source.AllColumns:
                    for (int i = 0; i < r.Fields.Length; i++) if (MatchesIn(r.Fields[i])) return true;
                    return false;
                case Source.Column:
                    int c = _cols[r.Index.FileId];
                    return c >= 0 && c < r.Fields.Length && MatchesIn(r.Fields[c]);
                case Source.Message: return MatchesIn(r.Message);
                case Source.Level: return CountLevel(r.Level) > 0;
                case Source.Stream: return MatchesIn(r.Source.Stream);
                case Source.Group: return MatchesIn(r.Source.Group);
                case Source.Container: return MatchesIn(r.Source.Container);
                case Source.Task: return MatchesIn(r.Source.Task);
                case Source.Thread: return MatchesIn(r.Thread);
                case Source.File: return MatchesIn(r.File.Name);
                case Source.Label: return MatchesIn(r.File.Label);
                case Source.Status: return r.Index.HttpStatus != 0 && MatchesIn(r.Index.HttpStatus.ToString(CultureInfo.InvariantCulture));
                case Source.Record: return MatchesIn(r.Index.RecordNo.ToString(CultureInfo.InvariantCulture));
                case Source.Line: return MatchesIn(r.LineNo.ToString(CultureInfo.InvariantCulture));
                case Source.Id: return MatchesIn(r.Ids[_id]);
                default: return MatchesJson(r);
            }
        }

        private bool ParseJson(LogRecord r)
        {
            string m = r.Message;
            if (string.IsNullOrEmpty(m)) return false;
            if ((r.Index.Flags & RecFlags.Json) != 0)
            {
                int s = 0;
                while (s < m.Length && char.IsWhiteSpace(m[s])) s++;
                if (_json.TryParseWhole(m, s)) { _json.ExpandNested(); return true; }
            }
            int b = m.IndexOf("{\"", StringComparison.Ordinal);
            for (int tries = 0; b >= 0 && tries < 8; tries++)
            {
                if (_json.TryParse(m, b)) { _json.ExpandNested(); return true; }
                b = m.IndexOf("{\"", b + 2, StringComparison.Ordinal);
            }
            b = m.IndexOf('{');
            for (int tries = 0; b >= 0 && tries < 8; tries++)
            {
                if (_json.TryParse(m, b)) { _json.ExpandNested(); return true; }
                b = m.IndexOf('{', b + 1);
            }
            return false;
        }

        private int CountJson(LogRecord r)
        {
            if (!ParseJson(r)) return 0;
            int n = 0;
            for (int i = 0; i < _json.Fields.Count; i++) if (string.Equals(_json.Fields[i].Key, _jsonKey, StringComparison.OrdinalIgnoreCase)) n += CountIn(_json.Fields[i].Value);
            return n;
        }

        private bool MatchesJson(LogRecord r)
        {
            if (!ParseJson(r)) return false;
            for (int i = 0; i < _json.Fields.Count; i++) if (string.Equals(_json.Fields[i].Key, _jsonKey, StringComparison.OrdinalIgnoreCase) && MatchesIn(_json.Fields[i].Value)) return true;
            return false;
        }

        private int CountLevel(LogLevel lv)
        {
            switch (_t.Mode)
            {
                case MatchMode.Greater: return lv != LogLevel.UNKNOWN && lv > _level ? 1 : 0;
                case MatchMode.GreaterOrEqual: return lv != LogLevel.UNKNOWN && lv >= _level ? 1 : 0;
                case MatchMode.Less: return lv != LogLevel.UNKNOWN && lv < _level ? 1 : 0;
                case MatchMode.LessOrEqual: return lv != LogLevel.UNKNOWN && lv <= _level ? 1 : 0;
                default: return CountIn(Levels.Name((int)lv));
            }
        }

        private bool MatchesIn(string s)
        {
            if (s == null) return false;
            switch (_t.Mode)
            {
                case MatchMode.Contains:
                    return s.Length > 0 && _t.Value.Length > 0 && s.IndexOf(_t.Value, _cmp) >= 0;
                case MatchMode.Equal: return string.Equals(s, _t.Value, _cmp) || (s.Length > 0 && string.Equals(s.TrimEnd('\r', '\n'), _t.Value, _cmp));
                case MatchMode.StartsWith: return s.StartsWith(_t.Value, _cmp);
                case MatchMode.EndsWith: return s.EndsWith(_t.Value, _cmp) || s.TrimEnd('\r', '\n').EndsWith(_t.Value, _cmp);
                case MatchMode.Regex:
                    try { return _r.IsMatch(s); }
                    catch (RegexMatchTimeoutException) { TimedOut = true; return false; }
                default:
                    double v;
                    if (!double.TryParse(s.Trim(), NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out v)) return false;
                    if (_t.Mode == MatchMode.Greater) return v > _number;
                    if (_t.Mode == MatchMode.GreaterOrEqual) return v >= _number;
                    if (_t.Mode == MatchMode.Less) return v < _number;
                    return v <= _number;
            }
        }

        private int CountIn(string s)
        {
            if (s == null) return 0;
            switch (_t.Mode)
            {
                case MatchMode.Contains:
                    if (s.Length == 0 || _t.Value.Length == 0) return 0;
                    int n = 0, i = 0;
                    while ((i = s.IndexOf(_t.Value, i, _cmp)) >= 0) { n++; i += _t.Value.Length; if (i >= s.Length) break; }
                    return n;
                case MatchMode.Equal: return string.Equals(s, _t.Value, _cmp) || (s.Length > 0 && string.Equals(s.TrimEnd('\r', '\n'), _t.Value, _cmp)) ? 1 : 0;
                case MatchMode.StartsWith: return s.StartsWith(_t.Value, _cmp) ? 1 : 0;
                case MatchMode.EndsWith: return s.EndsWith(_t.Value, _cmp) || s.TrimEnd('\r', '\n').EndsWith(_t.Value, _cmp) ? 1 : 0;
                case MatchMode.Regex:
                    try
                    {
                        int c = 0;
                        for (Match m = _r.Match(s); m.Success; m = m.NextMatch()) c++;
                        return c;
                    }
                    catch (RegexMatchTimeoutException) { TimedOut = true; return 0; }
                default:
                    double v;
                    if (!double.TryParse(s.Trim(), NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out v)) return 0;
                    if (_t.Mode == MatchMode.Greater) return v > _number ? 1 : 0;
                    if (_t.Mode == MatchMode.GreaterOrEqual) return v >= _number ? 1 : 0;
                    if (_t.Mode == MatchMode.Less) return v < _number ? 1 : 0;
                    return v <= _number ? 1 : 0;
            }
        }

        /// <summary>画面表示の強調用に、文字列内の一致箇所 (開始位置, 長さ) を返す。</summary>
        public void Locate(string s, List<KeyValuePair<int, int>> spans, int max)
        {
            if (string.IsNullOrEmpty(s) || _t.Mode >= MatchMode.Greater || _src == Source.Level) return;
            if (_t.Mode == MatchMode.Regex)
            {
                try { for (Match m = _r.Match(s); m.Success && spans.Count < max; m = m.NextMatch()) if (m.Length > 0) spans.Add(new KeyValuePair<int, int>(m.Index, m.Length)); }
                catch (RegexMatchTimeoutException) { }
                return;
            }
            if (_t.Value.Length == 0) return;
            int i = 0;
            while (i < s.Length && spans.Count < max && (i = s.IndexOf(_t.Value, i, _cmp)) >= 0)
            {
                spans.Add(new KeyValuePair<int, int>(i, _t.Value.Length));
                i += _t.Value.Length;
            }
        }
    }
}
