// 分析エンジンのうち、System.Drawing と Windows Forms を使う部品。
// PowerShell 7 での互換性確認では読み込まないため、本体 (CwlCore.cs) と分けている。
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Text;
using System.Globalization;
using System.Text;
using System.Windows.Forms;

namespace Cwl
{
    #region FontMetrics

    // 実際のフォントで文字幅を測定する (行の高さの見積もり用)。System.Drawing を使うため、Windows PowerShell でのみ読み込む。

    public static class FontMetrics
    {
        /// <summary>指定フォントの文字幅を測定し、CellText に設定する。測定できない場合は既定の概算値のまま動作する。</summary>
        public static bool Apply(string fontName, float size)
        {
            try
            {
                float[] w = new float[65536];
                using (Bitmap bmp = new Bitmap(8, 8))
                using (Graphics g = Graphics.FromImage(bmp))
                using (Font f = new Font(fontName, size * 8, FontStyle.Regular, GraphicsUnit.Pixel))
                using (StringFormat sf = new StringFormat(StringFormat.GenericTypographic))
                {
                    if (!string.Equals(f.Name, fontName, StringComparison.OrdinalIgnoreCase)) return false; // 別のフォントで代替された
                    sf.FormatFlags |= StringFormatFlags.MeasureTrailingSpaces;
                    g.TextRenderingHint = TextRenderingHint.AntiAlias;
                    float zero = Measure(g, f, sf, "0000000000") / 10f;
                    if (zero <= 0) return false;
                    Range(w, g, f, sf, zero, 0x20, 0x7E);
                    Range(w, g, f, sf, zero, 0x2010, 0x203F);
                    Range(w, g, f, sf, zero, 0x2190, 0x21FF);
                    Range(w, g, f, sf, zero, 0x3000, 0x30FF);
                    Range(w, g, f, sf, zero, 0xFF01, 0xFF9F);
                    float kanji = Measure(g, f, sf, "漢字日本語分析時刻件数") / 11f / zero; // 漢字は等幅のため代表値を使う
                    for (int c = 0x3400; c <= 0x9FFF; c++) w[c] = kanji;
                    for (int c = 0xF900; c <= 0xFAFF; c++) w[c] = kanji;
                }
                CellText.CharWidths = w;
                return true;
            }
            catch (ArgumentException) { return false; }
            catch (System.Runtime.InteropServices.ExternalException) { return false; }
        }

        private static float Measure(Graphics g, Font f, StringFormat sf, string s) { return g.MeasureString(s, f, 100000, sf).Width; }

        private static void Range(float[] w, Graphics g, Font f, StringFormat sf, float zero, int from, int to)
        {
            for (int c = from; c <= to; c++) w[c] = Measure(g, f, sf, ((char)c).ToString()) / zero;
        }
    }

    #endregion

    #region LogGridView

    // GUI 用の部品。大量のログを仮想表示する一覧と、モノトーンのタブ。
    // 描画のたびに呼ばれる処理は PowerShell では遅いため、C# で実装する。

    public static class MonoTheme
    {
        public static readonly Color Dark = Color.FromArgb(0x33, 0x33, 0x33), Title = Color.FromArgb(0x22, 0x22, 0x22), Light = Color.FromArgb(0xF5, 0xF5, 0xF5), Sub = Color.FromArgb(0xE5, 0xE5, 0xE5),
            Border = Color.FromArgb(0xC8, 0xC8, 0xC8), Muted = Color.FromArgb(0x66, 0x66, 0x66), Selection = Color.FromArgb(0xD6, 0xD6, 0xD6), Text = Color.FromArgb(0x22, 0x22, 0x22);
    }

    /// <summary>
    /// ログ一覧。表示中の行だけを一時ファイルから読み、直近の行を保持する。
    /// 検索に一致した箇所は反転表示し、ERROR 系は太字と記号でも区別する。
    /// </summary>
    public sealed class LogGridView : DataGridView
    {
        private const int CacheSize = 600;
        private LoadResult _load;
        private FilterResult _filter;
        private LogStore.Reader _reader;
        private DisplayClock _clock;
        private int[] _view = new int[0];
        private readonly List<string> _keys = new List<string>();
        private TermMatcher[] _terms = new TermMatcher[0];
        private readonly Dictionary<int, LogRecord> _cache = new Dictionary<int, LogRecord>();
        private readonly Queue<int> _fifo = new Queue<int>();
        private Font _bold;

        public LogGridView()
        {
            DoubleBuffered = true;
            VirtualMode = true;
            ReadOnly = true;
            AllowUserToAddRows = false;
            AllowUserToDeleteRows = false;
            AllowUserToResizeRows = false;
            AllowUserToOrderColumns = true;
            RowHeadersVisible = false;
            SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            BackgroundColor = Color.White;
            BorderStyle = BorderStyle.None;
            CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            GridColor = MonoTheme.Sub;
            EnableHeadersVisualStyles = false;
            ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single;
            ColumnHeadersDefaultCellStyle.BackColor = MonoTheme.Dark;
            ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            ColumnHeadersDefaultCellStyle.SelectionBackColor = MonoTheme.Dark;
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            AlternatingRowsDefaultCellStyle.BackColor = MonoTheme.Light;
            DefaultCellStyle.ForeColor = MonoTheme.Text;
            DefaultCellStyle.SelectionBackColor = MonoTheme.Selection;
            DefaultCellStyle.SelectionForeColor = Color.Black;
            AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None;
            ClipboardCopyMode = DataGridViewClipboardCopyMode.Disable;
        }

        /// <summary>列を定義する。key は RowSource と同じ列名 (time / level / message など)。</summary>
        public void AddLogColumn(string key, string header, int width, bool visible)
        {
            DataGridViewTextBoxColumn c = new DataGridViewTextBoxColumn();
            c.Name = key;
            c.HeaderText = header;
            c.Width = width;
            c.Visible = visible;
            c.SortMode = DataGridViewColumnSortMode.Programmatic;
            c.MinimumWidth = 30;
            if (key == "no" || key == "record" || key == "status") c.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            if (key == "level" || key == "state") c.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            Columns.Add(c);
            _keys.Add(key);
        }

        /// <summary>表示するデータを切り替える。load に null を渡すと空にする。</summary>
        public void Bind(LoadResult load, FilterResult filter, int[] view, TimeZoneInfo zone)
        {
            RowCount = 0;
            _cache.Clear();
            _fifo.Clear();
            if (!ReferenceEquals(_load, load))
            {
                if (_reader != null) { _reader.Dispose(); _reader = null; }
                if (load != null) _reader = load.Store.OpenReader();
            }
            _load = load;
            _filter = filter;
            _clock = new DisplayClock(zone);
            _view = view ?? new int[0];
            List<TermMatcher> t = new List<TermMatcher>();
            if (load != null && filter != null && filter.Spec.Search != null)
                foreach (SearchTerm s in filter.Spec.Search.Terms) t.Add(new TermMatcher(s, load.Store, 200));
            _terms = t.ToArray();
            foreach (DataGridViewColumn c in Columns) c.HeaderCell.SortGlyphDirection = SortOrder.None;
            RowCount = load == null ? 0 : _view.Length;
            Invalidate();
        }

        /// <summary>並び順だけを差し替える。</summary>
        public void Reorder(int[] view)
        {
            _view = view;
            if (RowCount != view.Length) RowCount = view.Length;
            if (view.Length > 0) FirstDisplayedScrollingRowIndex = 0;
            Invalidate();
        }

        public int[] View { get { return _view; } }
        public int SeqAt(int row) { return row >= 0 && row < _view.Length ? _view[row] : -1; }

        public LogRecord RecordAt(int row)
        {
            int seq = SeqAt(row);
            if (seq < 0 || _reader == null) return null;
            LogRecord r;
            if (_cache.TryGetValue(seq, out r)) return r;
            r = _reader.Read(seq);
            if (_cache.Count >= CacheSize) _cache.Remove(_fifo.Dequeue());
            _cache[seq] = r;
            _fifo.Enqueue(seq);
            return r;
        }

        public static string OneLine(string s, int max)
        {
            if (string.IsNullOrEmpty(s)) return "";
            StringBuilder sb = new StringBuilder(Math.Min(s.Length, max) + 8);
            for (int i = 0; i < s.Length && sb.Length < max; i++)
            {
                char c = s[i];
                if (c == '\r') continue;
                if (c == '\n') { if (i < s.Length - 1) sb.Append(" ⏎ "); }
                else if (c == '\t') sb.Append(' ');
                else if (c < ' ') sb.Append((char)(0x2400 + c));
                else sb.Append(c);
            }
            return sb.ToString();
        }

        private string TextOf(int row, string key)
        {
            LogRecord r = RecordAt(row);
            if (r == null) return "";
            switch (key)
            {
                case "no": return (row + 1).ToString("#,##0", CultureInfo.InvariantCulture);
                case "time": return r.HasTime ? _clock.Format(r.Index.UtcTicks) : "(日時不明)";
                case "timeText": return r.TimestampText;
                case "level": return (Levels.IsError(r.Level) ? "● " : (Levels.IsWarn(r.Level) ? "▲ " : "")) + r.Level;
                case "message": return OneLine(r.Message, 600);
                case "stream": return r.Source.Stream;
                case "group": return r.Source.Group;
                case "container": return r.Source.Container;
                case "task": return r.Source.Task;
                case "thread": return r.Thread;
                case "file": return r.File.Name;
                case "record": return r.Index.RecordNo.ToString(CultureInfo.InvariantCulture);
                case "status": return r.Index.HttpStatus > 0 ? r.Index.HttpStatus.ToString(CultureInfo.InvariantCulture) : "";
                case "state": return RowSource.DispositionLabel(r.Index.Disposition);
                case "dup": return RowSource.DuplicateLabel(r.Index.DupKind);
                case "reason":
                    int x = r.Index.ExcludeRule;
                    return _filter != null && x >= 0 && x < _filter.Rules.Count ? _filter.Rules[x].Rule.Describe() : "";
            }
            if (key.StartsWith("id:", StringComparison.Ordinal))
            {
                int i = int.Parse(key.Substring(3), CultureInfo.InvariantCulture);
                return i < r.Ids.Length ? r.Ids[i] : "";
            }
            return "";
        }

        protected override void OnCellValueNeeded(DataGridViewCellValueEventArgs e)
        {
            if (e.RowIndex >= 0 && e.RowIndex < _view.Length && e.ColumnIndex >= 0 && e.ColumnIndex < _keys.Count) e.Value = TextOf(e.RowIndex, _keys[e.ColumnIndex]);
        }

        protected override void OnCellFormatting(DataGridViewCellFormattingEventArgs e)
        {
            int seq = e.RowIndex >= 0 ? SeqAt(e.RowIndex) : -1;
            if (seq >= 0 && _load != null)
            {
                RecIndex ix = _load.Store.Index[seq];
                if (Levels.IsError((LogLevel)ix.Level))
                {
                    if (_bold == null) _bold = new Font(Font, FontStyle.Bold);
                    e.CellStyle.Font = _bold;
                }
                if (ix.Disposition != (byte)Disposition.Displayed) e.CellStyle.ForeColor = Color.Gray;
            }
            base.OnCellFormatting(e);
        }

        /// <summary>一致箇所の位置。GUI の全文表示でも同じ判定を使う。</summary>
        public List<KeyValuePair<int, int>> FindMatches(string text, int max)
        {
            List<KeyValuePair<int, int>> spans = new List<KeyValuePair<int, int>>();
            foreach (TermMatcher t in _terms) t.Locate(text, spans, max);
            return Merge(spans);
        }

        private static List<KeyValuePair<int, int>> Merge(List<KeyValuePair<int, int>> spans)
        {
            spans.Sort(delegate(KeyValuePair<int, int> a, KeyValuePair<int, int> b) { return a.Key.CompareTo(b.Key); });
            List<KeyValuePair<int, int>> r = new List<KeyValuePair<int, int>>();
            foreach (KeyValuePair<int, int> s in spans)
            {
                if (r.Count > 0 && s.Key <= r[r.Count - 1].Key + r[r.Count - 1].Value)
                {
                    KeyValuePair<int, int> l = r[r.Count - 1];
                    r[r.Count - 1] = new KeyValuePair<int, int>(l.Key, Math.Max(l.Value, s.Key + s.Value - l.Key));
                }
                else r.Add(s);
            }
            return r;
        }

        protected override void OnCellPainting(DataGridViewCellPaintingEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0 || _terms.Length == 0 || e.Value == null) { base.OnCellPainting(e); return; }
            string key = _keys[e.ColumnIndex];
            if (key == "no" || key == "time" || key == "level" || key == "state" || key == "record") { base.OnCellPainting(e); return; }
            string text = e.Value.ToString();
            List<KeyValuePair<int, int>> spans = text.Length == 0 ? null : FindMatches(text, 20);
            if (spans == null || spans.Count == 0) { base.OnCellPainting(e); return; }
            e.Paint(e.CellBounds, DataGridViewPaintParts.All & ~DataGridViewPaintParts.ContentForeground);
            const TextFormatFlags flags = TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter | TextFormatFlags.PreserveGraphicsClipping;
            Region old = e.Graphics.Clip;
            Rectangle area = Rectangle.Inflate(e.CellBounds, -4, 0);
            e.Graphics.SetClip(area, System.Drawing.Drawing2D.CombineMode.Intersect);
            Color fore = (e.State & DataGridViewElementStates.Selected) != 0 ? e.CellStyle.SelectionForeColor : e.CellStyle.ForeColor;
            int x = area.Left, pos = 0;
            foreach (KeyValuePair<int, int> s in spans)
            {
                if (x > area.Right) break;
                x = Segment(e.Graphics, text.Substring(pos, s.Key - pos), e.CellStyle.Font, x, area, fore, Color.Empty, flags);
                x = Segment(e.Graphics, text.Substring(s.Key, s.Value), e.CellStyle.Font, x, area, Color.White, MonoTheme.Dark, flags);
                pos = s.Key + s.Value;
            }
            if (x <= area.Right && pos < text.Length) Segment(e.Graphics, text.Substring(pos), e.CellStyle.Font, x, area, fore, Color.Empty, flags);
            e.Graphics.Clip = old;
            e.Handled = true;
        }

        private static int Segment(Graphics g, string s, Font f, int x, Rectangle area, Color fore, Color back, TextFormatFlags flags)
        {
            if (s.Length == 0) return x;
            Size z = TextRenderer.MeasureText(g, s, f, new Size(int.MaxValue, area.Height), flags);
            Rectangle r = new Rectangle(x, area.Top, z.Width, area.Height);
            if (back != Color.Empty)
            {
                using (SolidBrush b = new SolidBrush(back)) g.FillRectangle(b, r.Left, r.Top + 2, r.Width, r.Height - 5);
            }
            TextRenderer.DrawText(g, s, f, r, fore, flags);
            return x + z.Width;
        }

        /// <summary>列の値で並べ替えた表示順を返す。時刻順を基準とし、同じ値の中では時刻順を保つ。</summary>
        public static int[] SortView(LoadResult load, int[] view, string key, bool descending, TimeZoneInfo zone, ProgressState progress)
        {
            LogStore store = load.Store;
            int n = view.Length;
            int[] result = new int[n];
            int[] idx = new int[n];
            for (int i = 0; i < n; i++) idx[i] = i;
            Comparison<int> cmp;
            if (key == "time" || key == "no")
            {
                cmp = delegate(int a, int b)
                {
                    long ta = store.Index[view[a]].UtcTicks;
                    long tb = store.Index[view[b]].UtcTicks;
                    if (ta == TimestampParser.Unknown) ta = long.MaxValue;
                    if (tb == TimestampParser.Unknown) tb = long.MaxValue;
                    return ta.CompareTo(tb);
                };
            }
            else if (key == "level") cmp = delegate(int a, int b) { return store.Index[view[a]].Level.CompareTo(store.Index[view[b]].Level); };
            else if (key == "status") cmp = delegate(int a, int b) { return store.Index[view[a]].HttpStatus.CompareTo(store.Index[view[b]].HttpStatus); };
            else if (key == "record") cmp = delegate(int a, int b) { RecIndex x = store.Index[view[a]], y = store.Index[view[b]]; int c = x.FileId.CompareTo(y.FileId); return c != 0 ? c : x.RecordNo.CompareTo(y.RecordNo); };
            else if (key == "state") cmp = delegate(int a, int b) { return store.Index[view[a]].Disposition.CompareTo(store.Index[view[b]].Disposition); };
            else if (key == "dup") cmp = delegate(int a, int b) { return store.Index[view[a]].DupKind.CompareTo(store.Index[view[b]].DupKind); };
            else if (key == "reason") cmp = delegate(int a, int b) { return store.Index[view[a]].ExcludeRule.CompareTo(store.Index[view[b]].ExcludeRule); };
            else if (key == "stream") cmp = delegate(int a, int b) { return string.CompareOrdinal(store.Sources[store.Index[view[a]].SourceId].Stream, store.Sources[store.Index[view[b]].SourceId].Stream); };
            else if (key == "group") cmp = delegate(int a, int b) { return string.CompareOrdinal(store.Sources[store.Index[view[a]].SourceId].Group, store.Sources[store.Index[view[b]].SourceId].Group); };
            else if (key == "container") cmp = delegate(int a, int b) { return string.CompareOrdinal(store.Sources[store.Index[view[a]].SourceId].Container, store.Sources[store.Index[view[b]].SourceId].Container); };
            else if (key == "task") cmp = delegate(int a, int b) { return string.CompareOrdinal(store.Sources[store.Index[view[a]].SourceId].Task, store.Sources[store.Index[view[b]].SourceId].Task); };
            else if (key == "thread") cmp = delegate(int a, int b) { return string.CompareOrdinal(store.Threads[store.Index[view[a]].ThreadId], store.Threads[store.Index[view[b]].ThreadId]); };
            else if (key == "file") cmp = delegate(int a, int b) { return string.CompareOrdinal(store.Files[store.Index[view[a]].FileId].Name, store.Files[store.Index[view[b]].FileId].Name); };
            else
            {
                // 本文・識別子の列は先頭 200 文字を取り出して比較する。
                string[] keys = new string[n];
                int idIndex = -1;
                bool isId = key.StartsWith("id:", StringComparison.Ordinal) && int.TryParse(key.Substring(3), out idIndex);
                if (progress != null) progress.Begin("並べ替え", n);
                using (LogStore.Reader rd = store.OpenReader())
                {
                    LogRecord rec = new LogRecord();
                    for (int i = 0; i < n; i++)
                    {
                        if ((i & 4095) == 0 && progress != null) { progress.ThrowIfCancelled(); progress.Report(i); }
                        string s;
                        if (isId)
                        {
                            RecIndex ix = store.Index[view[i]];
                            if ((ix.Flags & RecFlags.HasIds) == 0) s = "";
                            else { string[] ids = rd.ReadIds(view[i]); s = idIndex >= 0 && idIndex < ids.Length ? ids[idIndex] : ""; }
                        }
                        else
                        {
                            rd.ReadInto(view[i], rec, false, false);
                            s = key == "message" ? rec.Message : (key == "timeText" ? rec.TimestampText : "");
                        }
                        keys[i] = Cwl.Text.Left(s ?? "", 200);
                    }
                }
                cmp = delegate(int a, int b) { return string.CompareOrdinal(keys[a], keys[b]); };
            }
            int sign = descending ? -1 : 1;
            Array.Sort(idx, delegate(int a, int b) { int c = sign * cmp(a, b); return c != 0 ? c : a.CompareTo(b); });
            for (int i = 0; i < n; i++) result[i] = view[idx[i]];
            return result;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_reader != null) { _reader.Dispose(); _reader = null; }
                if (_bold != null) { _bold.Dispose(); _bold = null; }
            }
            base.Dispose(disposing);
        }
    }

    /// <summary>モノトーンのタブ。選択中のタブは白地に太字と上線で示す。</summary>
    public sealed class MonoTabControl : TabControl
    {
        public MonoTabControl()
        {
            DrawMode = TabDrawMode.OwnerDrawFixed;
            SizeMode = TabSizeMode.Normal;
            Padding = new Point(9, 5);
            SetStyle(ControlStyles.OptimizedDoubleBuffer, true);
        }

        protected override void OnDrawItem(DrawItemEventArgs e)
        {
            if (e.Index < 0 || e.Index >= TabPages.Count) return;
            bool on = e.Index == SelectedIndex;
            Rectangle r = GetTabRect(e.Index);
            using (SolidBrush b = new SolidBrush(on ? Color.White : MonoTheme.Sub)) e.Graphics.FillRectangle(b, r);
            if (on) using (SolidBrush b = new SolidBrush(MonoTheme.Dark)) e.Graphics.FillRectangle(b, r.Left, r.Top, r.Width, 3);
            using (Font f = new Font(Font, on ? FontStyle.Bold : FontStyle.Regular))
                TextRenderer.DrawText(e.Graphics, TabPages[e.Index].Text, f, r, on ? Color.Black : MonoTheme.Muted, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
        }
    }

    public static class DpiSupport
    {
        [System.Runtime.InteropServices.DllImport("user32.dll")] private static extern bool SetProcessDPIAware();
        [System.Runtime.InteropServices.DllImport("kernel32.dll")] private static extern IntPtr GetConsoleWindow();
        [System.Runtime.InteropServices.DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr h, int cmd);

        /// <summary>高 DPI 環境で文字がぼやけないようにする。最初のウィンドウを作る前に呼び出す。</summary>
        public static void Enable() { try { SetProcessDPIAware(); } catch (EntryPointNotFoundException) { } }

        /// <summary>起動に使ったコンソールを最小化する (エラーの確認用に閉じずに残す)。</summary>
        public static void MinimizeConsole() { IntPtr h = GetConsoleWindow(); if (h != IntPtr.Zero) ShowWindow(h, 6); }
    }

    #endregion
}
