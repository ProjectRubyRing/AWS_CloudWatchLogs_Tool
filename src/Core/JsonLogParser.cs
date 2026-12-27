// 軽量 JSON パーサー。入れ子を「a.b.0.c」形式のキーへ平坦化し、値は原文の文字列のまま保持する。
// JavaScriptSerializer は長い数値の桁を失うため、識別子を扱う本ツールでは使用しない。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace Cwl
{
    public sealed class JsonField
    {
        public string Key;
        public string Value;
        /// <summary>s=文字列, n=数値, b=真偽, 0=null</summary>
        public char Kind;
    }

    /// <summary>1 件の JSON を平坦化した結果。スレッドごとに使い回す。</summary>
    public sealed class JsonDocument
    {
        private const int MaxDepth = 32;
        private const int MaxFields = 1000;
        private string _s;
        private int _i;
        private readonly StringBuilder _sb = new StringBuilder();
        public readonly List<JsonField> Fields = new List<JsonField>();
        /// <summary>項目数の上限に達し、以降の項目を平坦化しなかった場合に true (原文は保持される)。</summary>
        public bool Truncated;
        /// <summary>直前の TryParse が正常終了した直後の文字位置。</summary>
        public int EndIndex;

        /// <summary>start 位置から始まる JSON オブジェクトを解析する。</summary>
        public bool TryParse(string s, int start)
        {
            Fields.Clear();
            Truncated = false;
            EndIndex = start;
            _s = s;
            _i = start;
            if (s == null) return false;
            SkipWs();
            if (_i >= s.Length || s[_i] != '{') return false;
            if (!Value("", 0)) return false;
            EndIndex = _i;
            return true;
        }

        /// <summary>start 位置から末尾まで (末尾の空白・改行を除く) 全体が 1 つの JSON オブジェクトである場合に true。</summary>
        public bool TryParseWhole(string s, int start)
        {
            if (!TryParse(s, start)) return false;
            SkipWs();
            return _i == s.Length;
        }

        /// <summary>{"log":"{...}"} のように JSON が文字列として入れ子になっている場合、内側も平坦化して先頭へ追加する。</summary>
        public void ExpandNested()
        {
            for (int i = 0; i < Fields.Count && i < 50; i++)
            {
                JsonField f = Fields[i];
                if (f.Kind != 's' || f.Value.Length < 2 || f.Value[0] != '{') continue;
                if (!(NameEquals(f.Key, "log") || NameEquals(f.Key, "message") || NameEquals(f.Key, "msg"))) continue;
                JsonDocument inner = new JsonDocument();
                if (!inner.TryParseWhole(f.Value, 0)) continue;
                Fields.InsertRange(0, inner.Fields); // 内側のフィールドを優先して参照する
                return;
            }
        }

        /// <summary>大文字・小文字、記号 (_ - . @) の違いを無視してキーを探す。先に見つかったものを返す。</summary>
        public string Find(params string[] normalizedNames)
        {
            for (int n = 0; n < normalizedNames.Length; n++)
            {
                for (int i = 0; i < Fields.Count; i++)
                {
                    JsonField f = Fields[i];
                    if (f.Kind != '0' && NameEquals(f.Key, normalizedNames[n])) return f.Value;
                }
            }
            return null;
        }

        public JsonField FindField(string normalizedName)
        {
            for (int i = 0; i < Fields.Count; i++) if (Fields[i].Kind != '0' && NameEquals(Fields[i].Key, normalizedName)) return Fields[i];
            return null;
        }

        /// <summary>記号を除き小文字化した名前 (normalized) と一致するか。</summary>
        public static bool NameEquals(string key, string normalized)
        {
            int j = 0;
            for (int i = 0; i < key.Length; i++)
            {
                char c = key[i];
                if (c == '_' || c == '-' || c == '.' || c == '@' || c == ' ') continue;
                if (c >= 'A' && c <= 'Z') c = (char)(c + 32);
                if (j >= normalized.Length || normalized[j] != c) return false;
                j++;
            }
            return j == normalized.Length;
        }

        public static string NormalizeName(string key)
        {
            StringBuilder sb = new StringBuilder(key.Length);
            for (int i = 0; i < key.Length; i++)
            {
                char c = key[i];
                if (c == '_' || c == '-' || c == '.' || c == '@' || c == ' ') continue;
                sb.Append(char.ToLowerInvariant(c));
            }
            return sb.ToString();
        }

        private void SkipWs()
        {
            while (_i < _s.Length)
            {
                char c = _s[_i];
                if (c != ' ' && c != '\t' && c != '\r' && c != '\n') return;
                _i++;
            }
        }

        private void Emit(string key, string value, char kind)
        {
            if (Fields.Count >= MaxFields) { Truncated = true; return; }
            JsonField f = new JsonField();
            f.Key = key;
            f.Value = value;
            f.Kind = kind;
            Fields.Add(f);
        }

        private bool Value(string path, int depth)
        {
            SkipWs();
            if (_i >= _s.Length || depth > MaxDepth) return false;
            char c = _s[_i];
            if (c == '{') return Obj(path, depth);
            if (c == '[') return Arr(path, depth);
            if (c == '"')
            {
                string v;
                if (!Str(out v)) return false;
                Emit(path, v, 's');
                return true;
            }
            int st = _i;
            while (_i < _s.Length)
            {
                c = _s[_i];
                if (c == ',' || c == '}' || c == ']' || c == ' ' || c == '\t' || c == '\r' || c == '\n') break;
                _i++;
            }
            string lit = _s.Substring(st, _i - st);
            if (lit == "true" || lit == "false") { Emit(path, lit, 'b'); return true; }
            if (lit == "null") { Emit(path, "", '0'); return true; }
            double d;
            if (lit.Length > 0 && (lit[0] == '-' || (lit[0] >= '0' && lit[0] <= '9')) && double.TryParse(lit, NumberStyles.Float, CultureInfo.InvariantCulture, out d)) { Emit(path, lit, 'n'); return true; }
            return false;
        }

        private bool Obj(string path, int depth)
        {
            _i++;
            SkipWs();
            if (_i < _s.Length && _s[_i] == '}') { _i++; return true; }
            while (true)
            {
                SkipWs();
                if (_i >= _s.Length || _s[_i] != '"') return false;
                string k;
                if (!Str(out k)) return false;
                SkipWs();
                if (_i >= _s.Length || _s[_i] != ':') return false;
                _i++;
                if (!Value(path.Length == 0 ? k : path + "." + k, depth + 1)) return false;
                SkipWs();
                if (_i >= _s.Length) return false;
                char c = _s[_i++];
                if (c == ',') continue;
                return c == '}';
            }
        }

        private bool Arr(string path, int depth)
        {
            _i++;
            SkipWs();
            if (_i < _s.Length && _s[_i] == ']') { _i++; return true; }
            int n = 0;
            while (true)
            {
                if (!Value(path + "." + n.ToString(CultureInfo.InvariantCulture), depth + 1)) return false;
                n++;
                SkipWs();
                if (_i >= _s.Length) return false;
                char c = _s[_i++];
                if (c == ',') continue;
                return c == ']';
            }
        }

        private bool Str(out string value)
        {
            value = null;
            int st = ++_i;
            while (_i < _s.Length && _s[_i] != '"' && _s[_i] != '\\') _i++;
            if (_i >= _s.Length) return false;
            if (_s[_i] == '"') { value = _s.Substring(st, _i - st); _i++; return true; }
            _sb.Length = 0;
            _sb.Append(_s, st, _i - st);
            while (_i < _s.Length)
            {
                char c = _s[_i++];
                if (c == '"') { value = _sb.ToString(); return true; }
                if (c != '\\') { _sb.Append(c); continue; }
                if (_i >= _s.Length) return false;
                c = _s[_i++];
                switch (c)
                {
                    case 'n': _sb.Append('\n'); break;
                    case 'r': _sb.Append('\r'); break;
                    case 't': _sb.Append('\t'); break;
                    case 'b': _sb.Append('\b'); break;
                    case 'f': _sb.Append('\f'); break;
                    case '"': case '\\': case '/': _sb.Append(c); break;
                    case 'u':
                        int code;
                        if (_i + 4 > _s.Length || !int.TryParse(_s.Substring(_i, 4), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out code)) return false;
                        _sb.Append((char)code);
                        _i += 4;
                        break;
                    default: return false;
                }
            }
            return false;
        }
    }
}
