// Excel / CSV へ書き出す行データの生成。数式化・制御文字・文字数上限・マスキングへの対策をここに集約する。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace Cwl
{
    /// <summary>セルに書き込む文字列の安全化。</summary>
    public static class CellText
    {
        /// <summary>Excel の 1 セルの上限 (32,767 文字)。先頭に付ける「'」も数えられるため、実際の上限は 32,766 文字とする。</summary>
        public const int ExcelLimit = 32766;

        /// <summary>
        /// Excel のセルに原文どおり表示できる形へ変換する。
        /// 制御文字は対応する記号 (ESC → ␛ など)、CRLF は LF、タブは空白 4 文字で表す。
        /// </summary>
        public static string Normalize(string s)
        {
            if (string.IsNullOrEmpty(s)) return s;
            int i = 0;
            for (; i < s.Length; i++)
            {
                char c = s[i];
                if (c < ' ' ? c != '\n' : (c == '\u007F' || c >= '\uD800' && (c <= '\uDFFF' || c >= '\uFFFE'))) break;
            }
            if (i == s.Length) return s;
            StringBuilder sb = new StringBuilder(s.Length + 16);
            sb.Append(s, 0, i);
            for (; i < s.Length; i++)
            {
                char c = s[i];
                if (c == '\r') { sb.Append('\n'); if (i + 1 < s.Length && s[i + 1] == '\n') i++; }
                else if (c == '\n') sb.Append(c);
                else if (c == '\t') sb.Append("    ");
                else if (c < ' ') sb.Append((char)(0x2400 + c));
                else if (c == '\u007F') sb.Append('\u2421');
                else if (char.IsHighSurrogate(c) && i + 1 < s.Length && char.IsLowSurrogate(s[i + 1])) { sb.Append(c).Append(s[i + 1]); i++; }
                else if (char.IsSurrogate(c) || c >= '\uFFFE') sb.Append('\uFFFD');
                else sb.Append(c);
            }
            return sb.ToString();
        }

        /// <summary>Excel が数式として解釈する文字で始まるか。先頭の空白・タブ・改行は読み飛ばす (CSV を開くとき Excel がそれらを除いて数式にする)。</summary>
        public static bool IsRisky(string s)
        {
            if (string.IsNullOrEmpty(s)) return false;
            int i = 0;
            while (i < s.Length && (s[i] == ' ' || s[i] == '\t' || s[i] == '\r' || s[i] == '\n')) i++;
            if (i >= s.Length) return false;
            char c = s[i];
            return c == '=' || c == '+' || c == '-' || c == '@' || c == '\'';
        }

        /// <summary>
        /// Value2 に渡す文字列。先頭の「'」は Excel が接頭辞として扱い、セルの値には含まれない。
        /// これにより「=」などで始まる文字列も数式にならず、原文のまま残る。
        /// </summary>
        public static string Guard(string s) { return !string.IsNullOrEmpty(s) && IsRisky(s) ? "'" + s : s; }

        /// <summary>
        /// 文字ごとの表示幅 (「0」の幅 = 1)。Excel の列幅と同じ単位で行数を見積もるために使う。
        /// 実際のフォントで測定した値が設定されていなければ、半角=1、全角=2 とみなす。
        /// </summary>
        public static float[] CharWidths;

        private static double WidthOf(char c)
        {
            float[] w = CharWidths;
            if (w != null && w[c] > 0) return w[c];
            return c < 0x80 || (c >= 0xFF61 && c <= 0xFF9F) ? 1 : 2;
        }

        private static bool IsWide(char c) { return c >= 0x2E80; }

        /// <summary>1 行で表示したときの幅 (Excel の列幅と同じ単位)。</summary>
        public static double DisplayWidth(string s)
        {
            double w = 0;
            if (s != null) foreach (char c in s) w += WidthOf(c);
            return w;
        }

        /// <summary>
        /// 列幅 columnWidth で折り返した場合の行数。英数字の単語は途中で切らずに次の行へ送り、日本語は文字単位で折り返す。
        /// </summary>
        public static int Lines(string s, double columnWidth, int max)
        {
            if (string.IsNullOrEmpty(s)) return 1;
            double usable = Math.Max(1, columnWidth);
            int lines = 1;
            double cur = 0, word = 0;
            for (int i = 0; i <= s.Length; i++)
            {
                char c = i < s.Length ? s[i] : '\n';
                bool newline = c == '\n';
                bool breakable = newline || c == ' ' || c == '-' || IsWide(c);
                if (!breakable) { word += WidthOf(c); continue; }
                double tail = newline || IsWide(c) ? 0 : WidthOf(c);
                // 直前までの単語を配置する。
                if (word > 0)
                {
                    if (cur > 0 && cur + word > usable) { lines++; cur = 0; }
                    while (word > usable) { lines++; word -= usable; }
                    cur += word;
                    word = 0;
                }
                if (newline)
                {
                    if (i == s.Length) break;
                    lines++;
                    cur = 0;
                }
                else if (IsWide(c))
                {
                    double w = WidthOf(c);
                    if (cur + w > usable) { lines++; cur = 0; }
                    cur += w;
                }
                else cur += tail; // 行末の空白は折り返しの原因にならない
                if (lines >= max) return max;
            }
            return Math.Min(max, lines);
        }
    }

    /// <summary>セルの文字数上限を超え、別シートへ分割して出力する文字列。</summary>
    public sealed class LongText
    {
        public int No;
        public string Origin = "";
        public string FileName = "";
        public long RecordNo;
        public string Column = "";
        public int Chars;
        public int Seq = -1;
        /// <summary>解析エラーの原文の場合。</summary>
        public ParseIssue Issue;
        public int Field = -1;
    }

    /// <summary>レコードを表の行へ変換する。1 つの出力スレッドで使用する。</summary>
    public sealed class RowSource : IDisposable
    {
        private readonly LoadResult _load;
        private readonly FilterResult _filter;
        private readonly LogStore.Reader _reader;
        private readonly DisplayClock _clock;
        private readonly Masker _masker;
        private readonly int _limit;
        private readonly string _longSheet;
        private readonly Dictionary<string, LongText> _longMap = new Dictionary<string, LongText>(StringComparer.Ordinal);
        public readonly List<LongText> LongTexts = new List<LongText>();
        /// <summary>数式として解釈される文字で始まり、保護したセルの数。</summary>
        public long GuardedCells;

        public RowSource(LoadResult load, FilterResult filter, DisplayClock clock, Masker masker, int cellLimit, string longSheetName)
        {
            _load = load;
            _filter = filter;
            _reader = load.Store.OpenReader();
            _clock = clock;
            _masker = masker;
            _limit = Math.Min(CellText.ExcelLimit, Math.Max(200, cellLimit));
            _longSheet = longSheetName;
        }

        /// <summary>マスキングと安全化を行ったうえで、セルに書き込む値を返す。</summary>
        public string Cell(string s)
        {
            if (string.IsNullOrEmpty(s)) return null;
            return Finish(_masker == null ? s : _masker.Mask(s));
        }

        /// <summary>項目名を手掛かりとするマスキングも適用する (値だけを 1 つのセルに書く場合)。</summary>
        public string CellOf(string name, string s)
        {
            if (string.IsNullOrEmpty(s)) return null;
            return Finish(_masker == null ? s : _masker.MaskField(name, s));
        }

        private string Finish(string s)
        {
            string t = CellText.Normalize(s);
            if (t.Length > _limit) t = Text.Left(t, _limit - 1) + "…";
            if (CellText.IsRisky(t)) { GuardedCells++; return "'" + t; }
            return t;
        }

        // 解析できなかったレコードは列を区別できない。項目名だけで機密と分かる列を持つファイルでは、原文を載せない。
        private bool HidesRaw(ParseIssue x)
        {
            if (_masker == null) return false;
            foreach (string n in _load.Store.Files[x.FileId].ColumnNames) if (_masker.IsSensitiveName(n)) return true;
            return false;
        }

        private string RawOf(ParseIssue x) { return HidesRaw(x) ? "[MASKED: 機密情報の列を特定できないため原文を非表示]" : _reader.ReadRaw(x); }

        private string Hide(string s, string column, int field) { return _masker == null ? s : (field >= 0 ? _masker.MaskField(column, s) : _masker.Mask(s)); }

        /// <summary>利用者向けの文章 (所見など)。マスキングだけを行う。</summary>
        public string Mask(string s) { return _masker == null ? s : _masker.Mask(s); }

        public string MaskExcerpt(int seq, string text) { return _masker == null ? text : _masker.MaskExcerpt(_load, seq, text); }

        /// <summary>抜粋のマスキングとセル安全化を 1 回で行う (二重マスキングを防ぐ)。</summary>
        public string CellExcerpt(int seq, string text)
        {
            if (string.IsNullOrEmpty(text)) return null;
            return Finish(MaskExcerpt(seq, text));
        }

        public string CellExcerpt(int seq, string text, int maxChars, bool firstLine)
        {
            return CellExcerpt(seq, text, maxChars, firstLine, null, null);
        }

        public string CellExcerpt(int seq, string text, int maxChars, bool firstLine, string prefix, string suffix)
        {
            if (string.IsNullOrEmpty(text) && string.IsNullOrEmpty(prefix) && string.IsNullOrEmpty(suffix)) return null;
            string s = string.IsNullOrEmpty(text) ? "" : MaskExcerpt(seq, text);
            if (firstLine) s = Text.FirstLine(s);
            if (maxChars > 0) s = Text.Ellipsis(s, maxChars);
            if (!string.IsNullOrEmpty(prefix)) s = prefix + s;
            if (!string.IsNullOrEmpty(suffix)) s = s + suffix;
            return Finish(s);
        }

        // 元のレコードは検索・集計にも使うため、出力用の本文だけを組み直す。
        private string MessageForOutput(LogRecord r)
        {
            if (_masker == null) return r.Message;
            int i = r.File.ColMessage;
            if (i < 0) return r.File.MessageOf(r.Fields, _masker);
            string name = r.File.ColumnNames[i];
            return _masker.IsSensitiveName(name) ? _masker.MaskField(name, r.Message) : r.Message;
        }

        private string LongCell(string s, string origin, LogRecord r, ParseIssue issue, string column, int field)
        {
            if (string.IsNullOrEmpty(s)) return null;
            string t = CellText.Normalize(Hide(s, column, field).TrimEnd('\r', '\n'));
            if (t.Length > _limit)
            {
                string key = (r != null ? "r" + r.Seq : "i" + issue.RawOffset) + "\u0001" + column;
                LongText e;
                if (!_longMap.TryGetValue(key, out e))
                {
                    e = new LongText();
                    e.No = LongTexts.Count + 1;
                    e.Origin = origin;
                    e.Column = column;
                    e.Chars = t.Length;
                    e.Field = field;
                    if (r != null) { e.Seq = r.Seq; e.FileName = r.File.Name; e.RecordNo = r.Index.RecordNo; }
                    else { e.Issue = issue; e.FileName = _load.Store.Files[issue.FileId].Name; e.RecordNo = issue.RecordNo; }
                    LongTexts.Add(e);
                    _longMap[key] = e;
                }
                string note = "…【" + t.Length.ToString("#,##0", CultureInfo.InvariantCulture) + " 文字のため省略。全文は「" + _longSheet + "」の No." + e.No.ToString(CultureInfo.InvariantCulture) + "】";
                t = Text.Left(t, _limit - note.Length) + note;
            }
            if (CellText.IsRisky(t)) { GuardedCells++; return "'" + t; }
            return t;
        }

        /// <summary>長文への参照番号と掲載内容はブックごとに管理する。</summary>
        public void BeginWorkbook()
        {
            _longMap.Clear();
            LongTexts.Clear();
        }

        public LogRecord Record(int seq) { return _reader.Read(seq); }

        public string ExcludeReason(int seq)
        {
            RecIndex ix = _load.Store.Index[seq];
            if (ix.ExcludeRule < 0 || ix.ExcludeRule >= _filter.Rules.Count) return "";
            ExcludeRule x = _filter.Rules[ix.ExcludeRule].Rule;
            return (x.Name.Length > 0 ? x.Name + ": " : "") + x.Describe(_masker);
        }

        public static string DispositionLabel(byte d)
        {
            switch ((Disposition)d)
            {
                case Disposition.Displayed: return "表示";
                case Disposition.Unmatched: return "検索不一致";
                case Disposition.Excluded: return "除外";
                case Disposition.OutOfRange: return "日時範囲外";
                case Disposition.NoTimestamp: return "日時不明";
                default: return "重複";
            }
        }

        public static string DuplicateLabel(byte k)
        {
            switch (k) { case 1: return "ID 一致"; case 2: return "別ファイルと内容一致"; case 3: return "同一ファイル内で内容一致"; default: return ""; }
        }

        /// <summary>
        /// 指定した列の値を持つ 2 次元配列を作る。
        /// columns: seq / no / time / timeText / level / basis / message / group / stream / container / task / thread / id:N / status / file / label / record / line / state / reason / dup / event / ingestion / col:列名
        /// </summary>
        public object[,] Rows(IList<int> seqs, int from, int count, string[] columns, int firstNo)
        {
            object[,] a = new object[count, columns.Length];
            for (int i = 0; i < count; i++)
            {
                LogRecord r = _reader.Read(seqs[from + i]);
                for (int c = 0; c < columns.Length; c++) a[i, c] = Value(r, columns[c], firstNo + i);
            }
            return a;
        }

        private object Value(LogRecord r, string column, int no)
        {
            switch (column)
            {
                case "no": return (double)no;
                case "seq": return (double)(r.Seq + 1);
                case "time": return r.HasTime ? (object)_clock.ToLocal(r.Index.UtcTicks).ToOADate() : null;
                case "timeText": return Cell(r.TimestampText);
                case "level": return Levels.Name(r.Index.Level);
                case "basis": return _load.Store.LevelBasis[r.Index.LevelBasis];
                case "message": return LongCell(MessageForOutput(r), "ログ", r, null, "メッセージ", -1);
                case "group": return Cell(r.Source.Group);
                case "stream": return Cell(r.Source.Stream);
                case "container": return Cell(r.Source.Container);
                case "task": return Cell(r.Source.Task);
                case "thread": return Cell(r.Thread);
                case "status": return r.Index.HttpStatus > 0 ? (object)(double)r.Index.HttpStatus : null;
                case "file": return Cell(r.File.Name);
                case "label": return Cell(r.File.Label);
                case "record": return (double)r.Index.RecordNo;
                case "line": return (double)r.LineNo;
                case "state": return DispositionLabel(r.Index.Disposition);
                case "reason": return Cell(ExcludeReason(r.Seq));
                case "dup": return DuplicateLabel(r.Index.DupKind);
                case "event": return Cell(RoleField(r, r.File.ColEventId));
                case "ingestion": return Cell(RoleField(r, r.File.ColIngestion));
            }
            if (column.StartsWith("id:", StringComparison.Ordinal))
            {
                int i = int.Parse(column.Substring(3), CultureInfo.InvariantCulture);
                return i < r.Ids.Length ? CellOf(_load.Store.Rules.IdRules[i].Id, r.Ids[i]) : null;
            }
            if (column.StartsWith("col:", StringComparison.Ordinal))
            {
                int i = r.File.FindColumn(column.Substring(4));
                return i >= 0 && i < r.Fields.Length ? LongCell(r.Fields[i], "ログ", r, null, column.Substring(4), i) : null;
            }
            throw new ArgumentException("column: " + column);
        }

        private static string RoleField(LogRecord r, int column) { return column >= 0 && column < r.Fields.Length ? r.Fields[column] : null; }

        /// <summary>解析エラー・警告の一覧。</summary>
        public object[,] Issues(IList<ParseIssue> issues, int from, int count, int firstNo)
        {
            object[,] a = new object[count, 9];
            for (int i = 0; i < count; i++)
            {
                ParseIssue x = issues[from + i];
                a[i, 0] = (double)(firstNo + i);
                a[i, 1] = x.IsError ? "解析不能" : "警告";
                a[i, 2] = Cell(_load.Store.Files[x.FileId].Name);
                a[i, 3] = x.RecordNo > 0 ? (object)(double)x.RecordNo : null;
                a[i, 4] = (double)x.LineFrom;
                a[i, 5] = (double)x.LineTo;
                a[i, 6] = x.Kind;
                a[i, 7] = Mask(x.Reason);
                a[i, 8] = LongCell(RawOf(x), "解析エラー", null, x, "原文", -1);
            }
            return a;
        }

        /// <summary>長文ログを 1 セルに収まる長さへ分割した行。[No, 分割番号, 分割数, 内容]</summary>
        public List<object[]> LongTextParts(LongText t)
        {
            string s;
            if (t.Issue != null) s = RawOf(t.Issue);
            else { LogRecord r = _reader.Read(t.Seq); s = t.Field >= 0 ? r.Fields[t.Field] : MessageForOutput(r); }
            s = CellText.Normalize(Hide(s, t.Column, t.Field).TrimEnd('\r', '\n'));
            List<string> parts = new List<string>();
            int i = 0;
            while (i < s.Length)
            {
                string p = Text.Left(s.Substring(i, Math.Min(_limit, s.Length - i)), _limit);
                if (i + p.Length < s.Length && char.IsHighSurrogate(p[p.Length - 1])) p = p.Substring(0, p.Length - 1);
                parts.Add(p);
                i += p.Length;
            }
            List<object[]> rows = new List<object[]>();
            for (int k = 0; k < parts.Count; k++)
            {
                if (CellText.IsRisky(parts[k])) GuardedCells++;
                rows.Add(new object[] { (double)t.No, (double)(k + 1), (double)parts.Count, CellText.Guard(parts[k]) });
            }
            return rows;
        }

        /// <summary>行ごとの表示行数の見積もり (列 index の文字列を width 桁で折り返した場合)。</summary>
        public static int[] EstimateLines(object[,] rows, int[] wrapColumns, double[] widths, int maxLines)
        {
            int n = rows.GetLength(0);
            int[] r = new int[n];
            for (int i = 0; i < n; i++)
            {
                int m = 1;
                for (int k = 0; k < wrapColumns.Length; k++)
                {
                    string s = rows[i, wrapColumns[k]] as string;
                    if (s != null) m = Math.Max(m, CellText.Lines(s, widths[k], maxLines));
                }
                r[i] = m;
            }
            return r;
        }

        /// <summary>
        /// ログ一覧を CSV (UTF-8 BOM つき) へ書き出す。数式として解釈される文字で始まる値には先頭に「'」を付ける。
        /// 原本は入力ファイルとして残るため、この CSV は閲覧用の写しとして扱う。
        /// </summary>
        public long WriteCsv(string path, IList<int> seqs, string[] columns, string[] headers, ProgressState progress)
        {
            if (progress != null) progress.ThrowIfCancelled();
            string temp = Path.Combine(Path.GetDirectoryName(path), Path.GetRandomFileName());
            FileStream stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None, 1 << 20);
            try
            {
                using (stream)
                using (StreamWriter w = new StreamWriter(stream, new UTF8Encoding(true)))
                    WriteCsvRows(w, seqs, columns, headers, progress);
                if (progress != null) progress.ThrowIfCancelled();
                File.Move(temp, path);
            }
            catch
            {
                File.Delete(temp);
                throw;
            }
            return seqs.Count;
        }

        private void WriteCsvRows(StreamWriter w, IList<int> seqs, string[] columns, string[] headers, ProgressState progress)
        {
            w.NewLine = "\r\n";
            for (int c = 0; c < headers.Length; c++) { if (c > 0) w.Write(','); w.Write(Quote(CsvSafe(headers[c]))); }
            w.WriteLine();
            for (int i = 0; i < seqs.Count; i++)
            {
                if ((i & 4095) == 0 && progress != null) { progress.ThrowIfCancelled(); progress.Report(i); }
                LogRecord r = _reader.Read(seqs[i]);
                for (int c = 0; c < columns.Length; c++)
                {
                    if (c > 0) w.Write(',');
                    string v;
                    if (columns[c] == "time") v = r.HasTime ? _clock.ToLocal(r.Index.UtcTicks).ToString("yyyy-MM-dd HH:mm:ss.fffffff", CultureInfo.InvariantCulture) : "";
                    else if (columns[c] == "message") v = CsvSafe(MessageForOutput(r));
                    else if (columns[c].StartsWith("col:", StringComparison.Ordinal)) { int k = r.File.FindColumn(columns[c].Substring(4)); v = k >= 0 && k < r.Fields.Length ? CellText.Guard(Hide(r.Fields[k], columns[c].Substring(4), k)) : ""; }
                    else
                    {
                        object o = Value(r, columns[c], i + 1);
                        v = o == null ? "" : (o is double ? ((double)o).ToString("0", CultureInfo.InvariantCulture) : (string)o);
                    }
                    w.Write(Quote(v));
                }
                w.WriteLine();
            }
        }

        private string CsvSafe(string s) { return CellText.Guard(_masker == null ? s : _masker.Mask(s)); }

        private static readonly char[] CsvSpecial = { ',', '"', '\r', '\n' };

        private static string Quote(string s)
        {
            if (s == null) return "";
            if (s.IndexOfAny(CsvSpecial) < 0) return s;
            return "\"" + s.Replace("\"", "\"\"") + "\"";
        }

        public void Dispose() { _reader.Dispose(); }
    }
}
