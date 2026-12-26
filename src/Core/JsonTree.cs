// 設定ファイル・実行記録用の JSON 読み書き。
// ConvertFrom-Json は PowerShell のバージョンによって日時文字列の扱いが異なるため、同じ結果になる独自実装を使う。
using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace Cwl
{
    public static class JsonTree
    {
        /// <summary>オブジェクトは Dictionary&lt;string, object&gt; (キーの大文字・小文字を区別しない)、配列は object[]、数値は long または double で返す。</summary>
        public static object Parse(string text, string source)
        {
            Reader r = new Reader(text ?? "", source);
            object v = r.Value(0);
            r.End();
            return v;
        }

        private sealed class Reader
        {
            private readonly string _s;
            private readonly string _src;
            private int _i;
            public Reader(string s, string src) { _s = s.Length > 0 && s[0] == '\uFEFF' ? s.Substring(1) : s; _src = src; }

            private CwlException Error(string why)
            {
                int line = 1, col = 1;
                for (int k = 0; k < _i && k < _s.Length; k++) { if (_s[k] == '\n') { line++; col = 1; } else col++; }
                return new CwlException("CONFIG", "設定ファイル「" + _src + "」の " + line + " 行 " + col + " 文字目: " + why);
            }

            private void Ws() { while (_i < _s.Length && (_s[_i] == ' ' || _s[_i] == '\t' || _s[_i] == '\r' || _s[_i] == '\n')) _i++; }
            public void End() { Ws(); if (_i < _s.Length) throw Error("JSON の終わりの後に余分な文字があります"); }

            public object Value(int depth)
            {
                if (depth > 64) throw Error("入れ子が深すぎます");
                Ws();
                if (_i >= _s.Length) throw Error("値がありません");
                char c = _s[_i];
                if (c == '{')
                {
                    Dictionary<string, object> d = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
                    _i++;
                    Ws();
                    if (_i < _s.Length && _s[_i] == '}') { _i++; return d; }
                    while (true)
                    {
                        Ws();
                        if (_i >= _s.Length || _s[_i] != '"') throw Error("項目名 (\"...\") が必要です");
                        string k = Str();
                        Ws();
                        if (_i >= _s.Length || _s[_i] != ':') throw Error("「:」が必要です");
                        _i++;
                        if (d.ContainsKey(k)) throw Error("項目「" + k + "」が重複しています");
                        d[k] = Value(depth + 1);
                        Ws();
                        if (_i < _s.Length && _s[_i] == ',') { _i++; continue; }
                        if (_i < _s.Length && _s[_i] == '}') { _i++; return d; }
                        throw Error("「,」または「}」が必要です");
                    }
                }
                if (c == '[')
                {
                    List<object> l = new List<object>();
                    _i++;
                    Ws();
                    if (_i < _s.Length && _s[_i] == ']') { _i++; return l.ToArray(); }
                    while (true)
                    {
                        l.Add(Value(depth + 1));
                        Ws();
                        if (_i < _s.Length && _s[_i] == ',') { _i++; continue; }
                        if (_i < _s.Length && _s[_i] == ']') { _i++; return l.ToArray(); }
                        throw Error("「,」または「]」が必要です");
                    }
                }
                if (c == '"') return Str();
                int st = _i;
                while (_i < _s.Length && ",]}\r\n\t ".IndexOf(_s[_i]) < 0) _i++;
                string t = _s.Substring(st, _i - st);
                if (t == "true") return true;
                if (t == "false") return false;
                if (t == "null") return null;
                long n;
                if (long.TryParse(t, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out n)) return n;
                double f;
                if (double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out f)) return f;
                _i = st;
                throw Error("値「" + Text.Ellipsis(t, 20) + "」を解釈できません");
            }

            private string Str()
            {
                StringBuilder sb = new StringBuilder();
                _i++;
                while (_i < _s.Length)
                {
                    char c = _s[_i++];
                    if (c == '"') return sb.ToString();
                    if (c != '\\') { if (c < ' ') throw Error("文字列の中に改行などの制御文字があります"); sb.Append(c); continue; }
                    if (_i >= _s.Length) break;
                    c = _s[_i++];
                    switch (c)
                    {
                        case 'n': sb.Append('\n'); break;
                        case 'r': sb.Append('\r'); break;
                        case 't': sb.Append('\t'); break;
                        case 'b': sb.Append('\b'); break;
                        case 'f': sb.Append('\f'); break;
                        case '"': case '\\': case '/': sb.Append(c); break;
                        case 'u':
                            int code;
                            if (_i + 4 > _s.Length || !int.TryParse(_s.Substring(_i, 4), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out code)) throw Error("\\u の指定が正しくありません");
                            sb.Append((char)code);
                            _i += 4;
                            break;
                        default: throw Error("「\\" + c + "」は使用できません。円記号自体は「\\\\」と書きます (Windows のパスなど)");
                    }
                }
                throw Error("文字列が閉じられていません");
            }
        }

        public static string Write(object value)
        {
            StringBuilder sb = new StringBuilder();
            Put(sb, value, 0);
            return sb.ToString();
        }

        private static void Put(StringBuilder sb, object v, int indent)
        {
            // PowerShell から渡された値は PSObject に包まれていることがある。
            if (v != null && v.GetType().FullName == "System.Management.Automation.PSObject") v = v.GetType().GetProperty("BaseObject").GetValue(v, null);
            if (v == null) { sb.Append("null"); return; }
            if (v is string || v is char) { Quote(sb, v.ToString()); return; }
            if (v is bool) { sb.Append((bool)v ? "true" : "false"); return; }
            if (v is double || v is float)
            {
                double d = Convert.ToDouble(v, CultureInfo.InvariantCulture);
                sb.Append(double.IsNaN(d) || double.IsInfinity(d) ? "null" : d.ToString("R", CultureInfo.InvariantCulture));
                return;
            }
            if (v is DateTime) { Quote(sb, ((DateTime)v).ToString("o", CultureInfo.InvariantCulture)); return; }
            if (v is Enum) { Quote(sb, v.ToString()); return; }
            IDictionary map = v as IDictionary;
            if (map != null)
            {
                if (map.Count == 0) { sb.Append("{}"); return; }
                sb.Append("{\n");
                bool first = true;
                foreach (object k in map.Keys)
                {
                    if (!first) sb.Append(",\n");
                    first = false;
                    sb.Append(' ', (indent + 1) * 2);
                    Quote(sb, k.ToString());
                    sb.Append(": ");
                    Put(sb, map[k], indent + 1);
                }
                sb.Append('\n').Append(' ', indent * 2).Append('}');
                return;
            }
            IEnumerable list = v as IEnumerable;
            if (list != null)
            {
                bool any = false;
                foreach (object x in list)
                {
                    sb.Append(any ? ",\n" : "[\n");
                    any = true;
                    sb.Append(' ', (indent + 1) * 2);
                    Put(sb, x, indent + 1);
                }
                if (!any) { sb.Append("[]"); return; }
                sb.Append('\n').Append(' ', indent * 2).Append(']');
                return;
            }
            IFormattable f = v as IFormattable;
            if (f != null && v.GetType().IsPrimitive || v is decimal) { sb.Append(((IFormattable)v).ToString(null, CultureInfo.InvariantCulture)); return; }
            Quote(sb, v.ToString());
        }

        private static void Quote(StringBuilder sb, string s)
        {
            sb.Append('"');
            foreach (char c in s)
            {
                switch (c)
                {
                    case '"': sb.Append("\\\""); break;
                    case '\\': sb.Append("\\\\"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\t': sb.Append("\\t"); break;
                    default: if (c < ' ' || c == '\u2028' || c == '\u2029') sb.Append("\\u").Append(((int)c).ToString("x4", CultureInfo.InvariantCulture)); else sb.Append(c); break;
                }
            }
            sb.Append('"');
        }
    }
}
