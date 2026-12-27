// CSV の逐次読み込みと文字コード判定。
// TextFieldParser は引用符内の空行を黙って読み飛ばすため採用していない (docs/DesignDocument.md 参照)。
using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;

namespace Cwl
{
    public enum CsvStatus
    {
        Ok = 0,
        /// <summary>レコード間の空行。レコードとしては数えない。</summary>
        Blank = 1,
        /// <summary>閉じ引用符の直後に区切り文字以外がある。</summary>
        StrayAfterQuote = 2,
        /// <summary>引用符が閉じられないまま終端に達した。</summary>
        UnclosedQuote = 3,
        /// <summary>1 レコードの上限文字数を超えた (引用符の閉じ忘れの可能性が高い)。</summary>
        TooLong = 4
    }

    /// <summary>
    /// RFC 4180 準拠の逐次 CSV パーサー。引用符内の改行・空行・区切り文字を原文どおり保持する。
    /// 不正レコードを検出した場合は、次のレコード先頭と思われる物理行まで進んで解析を再開する。
    /// </summary>
    public sealed class CsvParser : IDisposable
    {
        private readonly TextReader _reader;
        private readonly char _delim;
        private readonly char _quote;
        private readonly int _maxRecord;
        private char[] _buf;
        private int _pos;
        private int _end;
        private int _recStart;
        private int _recEnd;
        private int _segStart;
        private bool _eof;
        private bool _overflow;
        private string _pendingRaw;
        private long _line = 1;

        public CsvParser(TextReader reader, char delimiter, char quote, int maxRecordChars)
        {
            if (reader == null) throw new ArgumentNullException("reader");
            _reader = reader;
            _delim = delimiter;
            _quote = quote;
            _maxRecord = Math.Max(1024, maxRecordChars);
            _buf = new char[Math.Min(65536, _maxRecord)];
        }

        public CsvStatus Status { get; private set; }
        /// <summary>レコード先頭の物理行番号 (1 始まり)。</summary>
        public long RecordLine { get; private set; }
        /// <summary>レコード末尾の物理行番号。</summary>
        public long RecordEndLine { get; private set; }
        /// <summary>次に読む物理行番号。全件読了後は総行数 + 1 (末尾改行がない場合は総行数)。</summary>
        public long CurrentLine { get { return _line; } }
        /// <summary>引用符で囲まれていない項目の途中に引用符が現れた回数 (原文のまま受理する)。</summary>
        public long QuoteInsideUnquoted { get; private set; }
        /// <summary>レコード先頭の形 (数字=9, 英字=a)。不正レコードからの復帰位置の判定に使う。</summary>
        public string RecordStartShape { get; set; }

        public static string ShapeOf(string s, int max)
        {
            StringBuilder sb = new StringBuilder(max);
            for (int i = 0; i < s.Length && i < max; i++) sb.Append(ShapeChar(s[i]));
            return sb.ToString();
        }

        private static char ShapeChar(char c)
        {
            if (c >= '0' && c <= '9') return '9';
            if ((c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z')) return 'a';
            return c;
        }

        /// <summary>直前に読んだレコードの原文 (末尾の改行は含まない)。次の Read まで有効。</summary>
        public string GetRawText() { return _pendingRaw ?? new string(_buf, _recStart, _recEnd - _recStart); }

        /// <summary>1 レコード読む。入力の終端では false を返す。</summary>
        public bool Read(List<string> fields)
        {
            fields.Clear();
            Status = CsvStatus.Ok;
            _overflow = false;
            _pendingRaw = null;
            _recStart = _pos;
            RecordLine = _line;
            RecordEndLine = _line;
            if (_pos >= _end && !Fill()) { _recEnd = _recStart; return false; }

            bool firstUnquoted = _buf[_pos] != _quote;
            while (true)
            {
                if (_pos >= _end && !Fill())
                {
                    if (_overflow) { Resync(CsvStatus.TooLong, fields); return true; }
                    fields.Add(""); // 区切り文字の直後で終端
                    _recEnd = _end;
                    RecordEndLine = _line;
                    return true;
                }
                if (_buf[_pos] == _quote)
                {
                    CsvStatus st = ReadQuoted(fields);
                    if (st != CsvStatus.Ok) { Resync(st, fields); return true; }
                }
                else if (!ReadUnquoted(fields)) { Resync(CsvStatus.TooLong, fields); return true; }

                if (_pos >= _end && !Fill())
                {
                    if (_overflow) { Resync(CsvStatus.TooLong, fields); return true; }
                    _recEnd = _end;
                    RecordEndLine = _line;
                    return true;
                }
                char c = _buf[_pos];
                if (c == _delim) { _pos++; continue; }
                _recEnd = _pos;
                RecordEndLine = _line;
                ConsumeNewline();
                if (fields.Count == 1 && firstUnquoted && fields[0].Length == 0) Status = CsvStatus.Blank;
                return true;
            }
        }

        private bool ReadUnquoted(List<string> fields)
        {
            _segStart = _pos;
            while (true)
            {
                if (_pos >= _end)
                {
                    if (!Fill())
                    {
                        if (_overflow) return false;
                        break;
                    }
                }
                char c = _buf[_pos];
                if (c == _delim || c == '\n' || c == '\r') break;
                if (c == _quote) QuoteInsideUnquoted++;
                _pos++;
            }
            fields.Add(new string(_buf, _segStart, _pos - _segStart));
            return true;
        }

        private CsvStatus ReadQuoted(List<string> fields)
        {
            StringBuilder sb = null;
            _pos++;
            _segStart = _pos;
            while (true)
            {
                if (_pos >= _end && !Fill()) return _overflow ? CsvStatus.TooLong : CsvStatus.UnclosedQuote;
                char c = _buf[_pos];
                if (c == _quote)
                {
                    bool atEnd = false;
                    if (_pos + 1 >= _end)
                    {
                        // Fill は _pos を保ったまま後続を読み足す。
                        if (!FillKeep(1)) { if (_overflow) return CsvStatus.TooLong; atEnd = true; }
                    }
                    if (!atEnd && _buf[_pos + 1] == _quote)
                    {
                        if (sb == null) sb = new StringBuilder();
                        sb.Append(_buf, _segStart, _pos + 1 - _segStart);
                        _pos += 2;
                        _segStart = _pos;
                        continue;
                    }
                    if (sb == null) fields.Add(new string(_buf, _segStart, _pos - _segStart));
                    else { sb.Append(_buf, _segStart, _pos - _segStart); fields.Add(sb.ToString()); }
                    _pos++;
                    if (atEnd) return CsvStatus.Ok;
                    char n = _buf[_pos];
                    if (n == _delim || n == '\n' || n == '\r') return CsvStatus.Ok;
                    return CsvStatus.StrayAfterQuote;
                }
                if (c == '\n') _line++;
                else if (c == '\r')
                {
                    // CRLF は LF 側で数え、単独の CR はここで数える。
                    if (_pos + 1 >= _end) FillKeep(1);
                    if (_pos + 1 >= _end || _buf[_pos + 1] != '\n') _line++;
                }
                _pos++;
            }
        }

        private void ConsumeNewline()
        {
            char c = _buf[_pos++];
            if (c == '\r' && (_pos < _end || Fill()) && _buf[_pos] == '\n') _pos++;
            _line++;
        }

        /// <summary>不正レコードの範囲を確定し、次のレコード先頭と思われる行へ移動する。</summary>
        private void Resync(CsvStatus status, List<string> fields)
        {
            fields.Clear();
            Status = status;
            _overflow = false;
            long line = RecordLine;
            int offset = 0; // _recStart からの相対位置。Fill がバッファを詰めても有効。
            while (true)
            {
                int p = _recStart + offset;
                while (p < _end && _buf[p] != '\n' && _buf[p] != '\r') p++;
                offset = p - _recStart;
                if (p >= _end)
                {
                    _pos = _end;
                    if (Fill()) continue;
                    if (_overflow)
                    {
                        // 1 レコードの上限を超える改行なしデータ。保持できた範囲を原文とし、残りの行は読み飛ばして後続レコードへ復帰する。
                        _overflow = false;
                        _recEnd = _end;
                        RecordEndLine = SkipOverflowRest(line);
                        return;
                    }
                    // 入力の終端。読めた範囲を 1 件の不正レコードとして確定する。
                    _recEnd = _end;
                    _pos = _end;
                    RecordEndLine = line;
                    _line = line;
                    return;
                }
                int newlineAt = offset;
                if (_buf[p] == '\r')
                {
                    if (p + 1 >= _end) { _pos = _end; Fill(); p = _recStart + offset; }
                    offset += (p + 1 < _end && _buf[p + 1] == '\n') ? 2 : 1;
                }
                else offset += 1;

                if (_recStart + offset >= _end) { _pos = _end; Fill(); }
                if (LooksLikeRecordStart(offset))
                {
                    _recEnd = _recStart + newlineAt;
                    _pos = _recStart + offset;
                    RecordEndLine = line;
                    _line = line + 1;
                    _overflow = false;
                    return;
                }
                line++;
            }
        }

        /// <summary>上限を超えた不正レコードの残骸を次の改行まで読み飛ばし、後続レコードに混入しないようにする。</summary>
        private long SkipOverflowRest(long line)
        {
            // GetRawText() が呼ばれる前にバッファを上書きしないよう、原文を保持する退避は行わず末尾の改行まで _reader から直接読み飛ばす。
            char[] skip = new char[4096];
            bool prevCr = false;
            while (true)
            {
                int n = _reader.Read(skip, 0, skip.Length);
                if (n <= 0)
                {
                    _eof = true;
                    _pos = _end;
                    _line = line + (prevCr ? 1 : 0);
                    return line;
                }
                for (int i = 0; i < n; i++)
                {
                    char c = skip[i];
                    if (prevCr)
                    {
                        int nextStart = (c == '\n') ? i + 1 : i;
                        PutBackSkipped(skip, nextStart, n - nextStart);
                        _line = line + 1;
                        return line;
                    }
                    if (c == '\n')
                    {
                        PutBackSkipped(skip, i + 1, n - (i + 1));
                        _line = line + 1;
                        return line;
                    }
                    if (c == '\r') prevCr = true;
                }
            }
        }

        private void PutBackSkipped(char[] skip, int offset, int count)
        {
            // 直前に確定した原文 (_recStart.._recEnd) は保持しつつ、次の Read で残りを読めるよう末尾に余白があれば追記する。
            // _buf が満杯のときは _recRaw に退避してバッファ先頭へ戻す。
            if (count == 0) { _pos = _end; return; }
            _pendingRaw = new string(_buf, _recStart, _recEnd - _recStart);
            Array.Copy(skip, offset, _buf, 0, count);
            _recStart = 0;
            _recEnd = 0;
            _pos = 0;
            _end = count;
        }

        private bool LooksLikeRecordStart(int offset)
        {
            string shape = RecordStartShape;
            if (string.IsNullOrEmpty(shape)) return true;
            int p = _recStart + offset;
            if (p >= _end) return true; // 終端
            if (_buf[p] == _quote) { p++; offset++; }
            for (int i = 0; i < shape.Length; i++)
            {
                if (_recStart + offset + i >= _end)
                {
                    _pos = _end;
                    if (!Fill()) return false;
                }
                if (ShapeChar(_buf[_recStart + offset + i]) != shape[i]) return false;
            }
            return true;
        }

        private bool FillKeep(int ahead)
        {
            while (_pos + ahead >= _end) if (!FillCore()) return false;
            return true;
        }

        private bool Fill()
        {
            if (_pos < _end) return true;
            return FillCore();
        }

        private bool FillCore()
        {
            if (_eof) return false;
            if (_recStart > 0)
            {
                int keep = _end - _recStart;
                if (keep > 0) Array.Copy(_buf, _recStart, _buf, 0, keep);
                _pos -= _recStart;
                _segStart -= _recStart;
                _recEnd -= _recStart;
                _end = keep;
                _recStart = 0;
            }
            if (_end >= _buf.Length)
            {
                if (_buf.Length >= _maxRecord) { _overflow = true; return false; }
                Array.Resize(ref _buf, (int)Math.Min((long)_buf.Length * 2, _maxRecord));
            }
            int n = _reader.Read(_buf, _end, _buf.Length - _end);
            if (n <= 0) { _eof = true; return false; }
            _end += n;
            return true;
        }

        public void Dispose() { _reader.Dispose(); }
    }

    /// <summary>ファイルの証跡情報 (サイズ・更新日時・SHA-256) と文字コード判定の結果。</summary>
    public sealed class FileProbe
    {
        public string Path;
        public long Size;
        public DateTime LastWriteUtc;
        public string Sha256;
        /// <summary>Encoding.GetEncoding に渡せる名前。</summary>
        public string EncodingName;
        public string EncodingLabel;
        public string EncodingBasis;
        /// <summary>高 / 中 / 低</summary>
        public string EncodingConfidence;
        public int BomLength;
        public bool IsFullScan;
        public long ScannedBytes;
        public long CrLf;
        public long Lf;
        public long Cr;
        public long InvalidUtf8;
        public long InvalidCp932;
        public bool NonAscii;

        public string NewlineLabel
        {
            get
            {
                int kinds = (CrLf > 0 ? 1 : 0) + (Lf > 0 ? 1 : 0) + (Cr > 0 ? 1 : 0);
                if (kinds == 0) return "改行なし";
                if (kinds > 1) return "混在 (CRLF " + Text.N0(CrLf) + " / LF " + Text.N0(Lf) + " / CR " + Text.N0(Cr) + ")";
                return CrLf > 0 ? "CRLF" : (Lf > 0 ? "LF" : "CR");
            }
        }

        public static Encoding GetEncoding(string name)
        {
            switch ((name ?? "").Trim().ToLowerInvariant())
            {
                case "utf-8": case "utf8": case "utf-8-bom": return new UTF8Encoding(false, false);
                case "utf-16": case "utf-16le": case "unicode": return new UnicodeEncoding(false, false, false);
                case "utf-16be": return new UnicodeEncoding(true, false, false);
                case "shift_jis": case "shift-jis": case "sjis": case "cp932": case "ms932": case "932": return Encoding.GetEncoding(932);
                default:
                    int cp;
                    try { return int.TryParse(name, out cp) ? Encoding.GetEncoding(cp) : Encoding.GetEncoding(name); }
                    catch (ArgumentException ex) { throw new CwlException("ENCODING", "文字コード「" + name + "」を認識できません。", ex); }
            }
        }

        public static string LabelOf(string name, bool bom)
        {
            switch (name)
            {
                case "utf-8": return bom ? "UTF-8 (BOMあり)" : "UTF-8 (BOMなし)";
                case "utf-16le": return bom ? "UTF-16 LE (BOMあり)" : "UTF-16 LE (BOMなし)";
                case "utf-16be": return bom ? "UTF-16 BE (BOMあり)" : "UTF-16 BE (BOMなし)";
                case "cp932": return "Shift_JIS / CP932";
                default: return name;
            }
        }

        /// <summary>指定した文字コードで本文 (BOM を除く) を読む TextReader を開く。入力ファイルは読み取り専用で開く。</summary>
        public static StreamReader OpenText(string path, Encoding encoding)
        {
            FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1 << 16, FileOptions.SequentialScan);
            byte[] head = new byte[4];
            int n = ReadFully(fs, head, 0, 4);
            fs.Position = BomLengthFor(head, n, encoding);
            return new StreamReader(fs, encoding, false, 1 << 16);
        }

        private static int BomLengthFor(byte[] b, int n, Encoding e)
        {
            if (n >= 3 && b[0] == 0xEF && b[1] == 0xBB && b[2] == 0xBF && e.CodePage == 65001) return 3;
            if (n >= 2 && b[0] == 0xFF && b[1] == 0xFE && e.CodePage == 1200) return 2;
            if (n >= 2 && b[0] == 0xFE && b[1] == 0xFF && e.CodePage == 1201) return 2;
            return 0;
        }

        private static int ReadFully(Stream s, byte[] b, int off, int count)
        {
            int total = 0;
            while (total < count)
            {
                int n = s.Read(b, off + total, count - total);
                if (n <= 0) break;
                total += n;
            }
            return total;
        }

        /// <summary>先頭部分だけを調べる (GUI でのファイル追加時など、素早い判定用)。</summary>
        public static FileProbe Sample(string path, int maxBytes) { return Scan(path, maxBytes, false, null); }

        /// <summary>全体を読み、SHA-256 と文字コードを確定する。</summary>
        public static FileProbe Full(string path, ProgressState progress) { return Scan(path, long.MaxValue, true, progress); }

        /// <summary>UTF-16 の改行を 2 バイト単位で数える。</summary>
        private sealed class WideNewlines
        {
            private readonly bool _bigEndian;
            private int _first = -1;
            private bool _prevCr;
            public long CrLf, Lf, Cr;
            public WideNewlines(bool bigEndian) { _bigEndian = bigEndian; }

            public void Feed(byte[] b, int n)
            {
                for (int i = 0; i < n; i++)
                {
                    if (_first < 0) { _first = b[i]; continue; }
                    int ch = _bigEndian ? (_first << 8) | b[i] : _first | (b[i] << 8);
                    _first = -1;
                    if (ch == 0x0A) { if (_prevCr) CrLf++; else Lf++; _prevCr = false; }
                    else { if (_prevCr) Cr++; _prevCr = ch == 0x0D; }
                }
            }

            public void CopyTo(FileProbe r) { r.CrLf = CrLf; r.Lf = Lf; r.Cr = Cr + (_prevCr ? 1 : 0); }
        }

        private static FileProbe Scan(string path, long maxBytes, bool full, ProgressState progress)
        {
            FileProbe r = new FileProbe();
            r.Path = path;
            FileInfo fi = new FileInfo(path);
            r.Size = fi.Length;
            r.LastWriteUtc = fi.LastWriteTimeUtc;
            r.IsFullScan = full;
            Utf8Checker u8 = new Utf8Checker();
            Cp932Checker sj = new Cp932Checker();
            long evenNul = 0, oddNul = 0, pos = 0;
            bool prevCr = false;
            byte[] head = new byte[4];
            int headLen = 0;
            WideNewlines le = null, be = null;
            using (SHA256CryptoServiceProvider sha = full ? new SHA256CryptoServiceProvider() : null)
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1, FileOptions.SequentialScan))
            {
                byte[] buf = new byte[1 << 20];
                while (pos < maxBytes)
                {
                    if (progress != null) progress.ThrowIfCancelled();
                    int n = ReadFully(fs, buf, 0, (int)Math.Min(buf.Length, maxBytes - pos));
                    if (n <= 0) break;
                    if (headLen == 0) { headLen = Math.Min(4, n); Array.Copy(buf, head, headLen); }
                    Task hashing = full ? Task.Factory.StartNew(delegate { sha.TransformBlock(buf, 0, n, null, 0); }) : null;
                    long crLf = r.CrLf, lf = r.Lf, cr = r.Cr;
                    bool nonAscii = r.NonAscii;
                    for (int i = 0; i < n; i++)
                    {
                        byte b = buf[i];
                        if (b >= 0x20 && b < 0x80)
                        {
                            if (prevCr) { cr++; prevCr = false; }
                            if (u8.InSequence) u8.Next(b);
                            if (sj.InTrail) sj.Next(b);
                            continue;
                        }
                        if (b == 0) { if (((pos + i) & 1) == 0) evenNul++; else oddNul++; }
                        if (b == 0x0A) { if (prevCr) crLf++; else lf++; prevCr = false; }
                        else { if (prevCr) cr++; prevCr = b == 0x0D; }
                        if (b >= 0x80) nonAscii = true;
                        u8.Next(b);
                        sj.Next(b);
                    }
                    r.CrLf = crLf; r.Lf = lf; r.Cr = cr; r.NonAscii = nonAscii;
                    if (hashing != null) hashing.Wait();
                    if (pos == 0 && ((headLen >= 2 && ((head[0] == 0xFF && head[1] == 0xFE) || (head[0] == 0xFE && head[1] == 0xFF))) || evenNul + oddNul > n / 10))
                    {
                        le = new WideNewlines(false);
                        be = new WideNewlines(true);
                    }
                    if (le != null) { le.Feed(buf, n); be.Feed(buf, n); }
                    pos += n;
                    if (progress != null) progress.Add(n);
                }
                if (full)
                {
                    sha.TransformFinalBlock(new byte[0], 0, 0);
                    r.Sha256 = BitConverter.ToString(sha.Hash).Replace("-", "").ToLowerInvariant();
                }
            }
            if (prevCr) r.Cr++;
            r.ScannedBytes = pos;
            bool complete = pos >= r.Size;
            if (complete) { u8.Finish(); sj.Finish(); }
            r.InvalidUtf8 = u8.Invalid;
            r.InvalidCp932 = sj.Invalid;
            Decide(r, head, headLen, evenNul, oddNul, pos, complete);
            if (r.EncodingName == "utf-16le" && le != null) le.CopyTo(r);
            if (r.EncodingName == "utf-16be" && be != null) be.CopyTo(r);
            return r;
        }

        private static void Decide(FileProbe r, byte[] head, int n, long evenNul, long oddNul, long scanned, bool complete)
        {
            if (n >= 3 && head[0] == 0xEF && head[1] == 0xBB && head[2] == 0xBF) Set(r, "utf-8", 3, "UTF-8 の BOM を検出", "高");
            else if (n >= 2 && head[0] == 0xFF && head[1] == 0xFE) Set(r, "utf-16le", 2, "UTF-16 LE の BOM を検出", "高");
            else if (n >= 2 && head[0] == 0xFE && head[1] == 0xFF) Set(r, "utf-16be", 2, "UTF-16 BE の BOM を検出", "高");
            else if (scanned >= 4 && oddNul > scanned / 5 && evenNul < oddNul / 10) Set(r, "utf-16le", 0, "BOM なし。奇数位置の NUL の偏りから推定", "中");
            else if (scanned >= 4 && evenNul > scanned / 5 && oddNul < evenNul / 10) Set(r, "utf-16be", 0, "BOM なし。偶数位置の NUL の偏りから推定", "中");
            else if (!r.NonAscii) Set(r, "utf-8", 0, "ASCII 文字のみ (UTF-8 として読み込み)" + (complete ? "" : "。調査範囲は先頭のみ"), complete ? "高" : "中");
            else if (r.InvalidUtf8 == 0) Set(r, "utf-8", 0, "全バイト列が UTF-8 として妥当" + (complete ? "" : "。調査範囲は先頭のみ"), "高");
            else if (r.InvalidCp932 == 0) Set(r, "cp932", 0, "UTF-8 として不正、CP932 として妥当" + (complete ? "" : "。調査範囲は先頭のみ"), "中");
            else if (r.InvalidUtf8 <= r.InvalidCp932) Set(r, "utf-8", 0, "UTF-8 としての不正箇所 " + Text.N0(r.InvalidUtf8) + " 件。CP932 としての不正箇所より少ないため UTF-8 と推定", "低");
            else Set(r, "cp932", 0, "CP932 としての不正箇所 " + Text.N0(r.InvalidCp932) + " 件。UTF-8 としての不正箇所より少ないため CP932 と推定", "低");
        }

        private static void Set(FileProbe r, string name, int bom, string basis, string confidence)
        {
            r.EncodingName = name;
            r.BomLength = bom;
            r.EncodingLabel = LabelOf(name, bom > 0);
            r.EncodingBasis = basis;
            r.EncodingConfidence = confidence;
        }

        /// <summary>UTF-8 の妥当性検査 (冗長表現・サロゲート・範囲外も不正とする)。</summary>
        private sealed class Utf8Checker
        {
            private int _need;
            private byte _lo = 0x80, _hi = 0xBF;
            public long Invalid;
            public bool InSequence { get { return _need > 0; } }

            public void Next(byte b)
            {
                if (_need > 0)
                {
                    if (b >= _lo && b <= _hi) { _need--; _lo = 0x80; _hi = 0xBF; return; }
                    Invalid++;
                    _need = 0; _lo = 0x80; _hi = 0xBF;
                }
                if (b < 0x80) return;
                if (b >= 0xC2 && b <= 0xDF) _need = 1;
                else if (b >= 0xE0 && b <= 0xEF) { _need = 2; if (b == 0xE0) _lo = 0xA0; if (b == 0xED) _hi = 0x9F; }
                else if (b >= 0xF0 && b <= 0xF4) { _need = 3; if (b == 0xF0) _lo = 0x90; if (b == 0xF4) _hi = 0x8F; }
                else Invalid++;
            }

            public void Finish() { if (_need > 0) Invalid++; }
        }

        private sealed class Cp932Checker
        {
            private bool _trail;
            public long Invalid;
            public bool InTrail { get { return _trail; } }

            public void Next(byte b)
            {
                if (_trail)
                {
                    _trail = false;
                    if ((b >= 0x40 && b <= 0x7E) || (b >= 0x80 && b <= 0xFC)) return;
                    Invalid++;
                    if (b < 0x80) return;
                }
                if (b < 0x80 || (b >= 0xA1 && b <= 0xDF)) return;
                if ((b >= 0x81 && b <= 0x9F) || (b >= 0xE0 && b <= 0xFC)) _trail = true;
                else Invalid++;
            }

            public void Finish() { if (_trail) Invalid++; }
        }
    }
}
