// 読み込んだレコードの保存領域。
// 本文は一時ファイルに置き、メモリには 1 件あたり数十バイトの索引だけを保持する (大量ログ対策)。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;

namespace Cwl
{
    [Flags]
    public enum RecFlags
    {
        None = 0,
        MultiLine = 1,
        Json = 2,
        EmbeddedJson = 4,
        /// <summary>例外クラス名を含む。</summary>
        HasException = 8,
        /// <summary>スタックトレースの行 (at ...) を含む。</summary>
        HasStack = 16,
        /// <summary>前のレコードの続きと思われる行 (at ... / Caused by など) で始まる。</summary>
        Continuation = 32,
        /// <summary>文字コード変換で置換文字 U+FFFD が含まれる。</summary>
        Replacement = 64,
        /// <summary>タイムゾーン情報のない日時を、入力タイムゾーンの指定で解釈した。</summary>
        ZoneAssumed = 128,
        LongMessage = 256,
        /// <summary>同一ファイル内に同じ内容のレコードがある (正当な繰り返しの可能性)。</summary>
        SameFileRepeat = 512,
        /// <summary>重複候補。</summary>
        Duplicate = 1024,
        /// <summary>検索条件に一致した。</summary>
        Matched = 2048,
        /// <summary>除外条件に該当した (検索の一致・不一致に関係なく判定)。</summary>
        ExcludeHit = 4096,
        /// <summary>HTTP アクセスログの形式 (メソッド・パス・ステータス) を持つ。</summary>
        AccessLog = 8192,
        HasIds = 16384
    }

    /// <summary>フィルタ後のレコードの扱い。1 レコードは必ずいずれか 1 つに分類される。</summary>
    public enum Disposition : byte { Displayed = 0, Unmatched = 1, Excluded = 2, OutOfRange = 3, NoTimestamp = 4, Duplicate = 5 }

    public struct RecIndex
    {
        public long UtcTicks;
        public long Offset;
        public ulong PresetMask;
        public int Length;
        public int RecordNo;
        public int SourceId;
        public int ThreadId;
        public RecFlags Flags;
        public ushort FileId;
        public short HttpStatus;
        public short ExcludeRule;
        public byte Level;
        public byte LevelBasis;
        public byte Disposition;
        /// <summary>重複候補の根拠: 0=なし, 1=イベントID/ポインター一致, 2=別ファイル間で内容一致, 3=同一ファイル内で内容一致</summary>
        public byte DupKind;
    }

    /// <summary>ログの出所 (ロググループ・ストリーム・コンテナ・タスク)。</summary>
    public sealed class SourceInfo
    {
        public int Id;
        public string Group = "";
        public string Stream = "";
        public string Container = "";
        public string Task = "";
        /// <summary>コンテナ名・タスク ID の根拠 (列 / ストリーム名の書式)。</summary>
        public string Basis = "";
        public string Label { get { return Stream.Length > 0 ? Stream : (Task.Length > 0 ? Task : (Container.Length > 0 ? Container : "(ストリーム情報なし)")); } }
    }

    /// <summary>入力ファイルごとの設定 (GUI / CLI から指定)。null は自動判定。</summary>
    public sealed class InputFileSpec
    {
        public string Path;
        public string Label;
        public string Encoding;
        public string Delimiter;
        public string HasHeader;
        /// <summary>auto / log / aggregate</summary>
        public string Kind;
        /// <summary>役割 → 列名。値が空文字なら「割り当てなし」。</summary>
        public readonly Dictionary<string, string> Mapping = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        /// <summary>利用者が指定した分析対象の数値列: 列名 → 単位 (ms / s / us / ns / 空 = 換算しない)。</summary>
        public readonly Dictionary<string, string> MetricColumns = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        public TimeZoneInfo InputTimeZone;
        public bool InputTimeZoneAssumed;
        public string TimestampFormat;
        public EpochUnit EpochUnit = EpochUnit.Auto;
    }

    /// <summary>入力ファイル 1 つ分の読み込み結果と証跡情報。</summary>
    public sealed class InputFile
    {
        public int Id;
        public InputFileSpec Spec;
        public string Path;
        public string Name;
        public string Label;
        public FileProbe Probe;
        public FormatInfo Format;
        public bool EncodingOverridden;
        public bool MappingOverridden;
        public bool IsAggregated;
        public AggregateTable Aggregate;
        /// <summary>読み込めなかった場合の理由。空なら正常。</summary>
        public string FatalError = "";

        // 列の割り当て (-1 = なし)
        public int ColTimestamp = -1, ColMessage = -1, ColLevel = -1, ColGroup = -1, ColStream = -1, ColIngestion = -1, ColEventId = -1, ColPtr = -1,
            ColContainer = -1, ColTask = -1, ColThread = -1, ColHttpStatus = -1;
        public string[] ColumnNames = new string[0];

        // 件数。TotalRecords = ValidRecords + ErrorRecords が常に成り立つ。
        public long TotalRecords;
        public long ValidRecords;
        public long ErrorRecords;
        public long BlankLines;
        public long PhysicalLines;
        public long TimestampFailures;
        public long TimestampWithZone;
        public long TimestampWithoutZone;
        public long TimestampEpoch;
        public long AmbiguousLocalTimes;
        public long ErrorLevelRecords;
        public long WarnLevelRecords;
        public long MultiLineRecords;
        public long JsonRecords;
        public long ReplacementRecords;
        public long QuoteInsideUnquoted;
        public long MinTicks = long.MaxValue;
        public long MaxTicks = long.MinValue;
        public long AscendingPairs;
        public long DescendingPairs;
        public long EqualPairs;
        public double LoadSeconds;
        public readonly List<string> Warnings = new List<string>();

        public string OrderLabel
        {
            get
            {
                if (ValidRecords < 2) return "-";
                if (DescendingPairs == 0 && AscendingPairs == 0) return "同一時刻のみ";
                if (DescendingPairs == 0) return "昇順";
                if (AscendingPairs == 0) return "降順";
                return "混在";
            }
        }

        /// <summary>表示・検索に使うメッセージ。メッセージ列がない場合は「列名=値」を連結する。</summary>
        public string MessageOf(string[] fields) { return MessageOf(fields, null); }

        internal string MessageOf(string[] fields, Masker masker)
        {
            if (ColMessage >= 0) return ColMessage < fields.Length ? fields[ColMessage] : "";
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < fields.Length; i++)
            {
                if (i == ColTimestamp || i == ColPtr || fields[i].Length == 0) continue;
                string name = i < ColumnNames.Length ? ColumnNames[i] : "列" + (i + 1).ToString(CultureInfo.InvariantCulture);
                // 連結すると値に含まれる空白を項目の境界と区別できない。提出用の本文には機密列を含めない。
                if (masker != null && masker.IsSensitiveName(name)) continue;
                if (sb.Length > 0) sb.Append(' ');
                sb.Append(name).Append('=').Append(fields[i]);
            }
            return sb.ToString();
        }

        public int FindColumn(string name)
        {
            for (int i = 0; i < ColumnNames.Length; i++) if (string.Equals(ColumnNames[i], name, StringComparison.OrdinalIgnoreCase)) return i;
            for (int i = 0; i < Format.Columns.Length; i++) if (string.Equals(Format.Columns[i].Original, name, StringComparison.OrdinalIgnoreCase)) return i;
            return -1;
        }
    }

    /// <summary>解析できなかったレコード、または警告。</summary>
    public sealed class ParseIssue
    {
        public int FileId;
        /// <summary>true=解析不能 (分析対象外)、false=警告 (分析対象に含む)</summary>
        public bool IsError;
        public string Kind = "";
        public string Reason = "";
        public long LineFrom;
        public long LineTo;
        /// <summary>データレコードの通し番号 (1 始まり)。特定できない場合は 0。</summary>
        public long RecordNo;
        /// <summary>原文 (一時ファイル上の位置)。</summary>
        public long RawOffset;
        public int RawBytes;
        public int RawChars;
    }

    /// <summary>性能指標の測定値 1 つ。</summary>
    public struct MetricPoint
    {
        public int Seq;
        public ushort Metric;
        /// <summary>単位を仮定した値かどうか。</summary>
        public bool UnitAssumed;
        public double Value;
    }

    /// <summary>1 レコードの読み取り用ビュー。</summary>
    public sealed class LogRecord
    {
        public int Seq;
        public RecIndex Index;
        public InputFile File;
        public string[] Fields;
        /// <summary>識別子 (RuleSet.IdRules と同じ並び)。値がない場合は空文字。</summary>
        public string[] Ids;
        public long LineNo;
        public SourceInfo Source;
        public string Thread = "";
        private string _message;

        internal void SetIndex(LogStore store, int seq, RecIndex ix)
        {
            Seq = seq;
            Index = ix;
            File = store.Files[ix.FileId];
            Source = store.Sources[ix.SourceId];
            Thread = store.Threads[ix.ThreadId];
            _message = null;
        }

        public string Message { get { if (_message == null) _message = File.MessageOf(Fields); return _message; } }
        public LogLevel Level { get { return (LogLevel)Index.Level; } }
        public string TimestampText { get { return File.ColTimestamp >= 0 && File.ColTimestamp < Fields.Length ? Fields[File.ColTimestamp] : ""; } }
        public bool HasTime { get { return Index.UtcTicks != TimestampParser.Unknown; } }
    }

    /// <summary>レコードの追記と読み出し。追記は 1 スレッドで行い、読み出しは複数スレッドから行える (Reader を個別に開く)。</summary>
    public sealed class LogStore : IDisposable
    {
        private readonly string _path;
        private readonly FileStream _writer;
        private long _length;
        private byte[] _buf = new byte[1 << 16];
        private bool _disposed;

        public readonly ChunkedArray<RecIndex> Index = new ChunkedArray<RecIndex>();
        public readonly List<InputFile> Files = new List<InputFile>();
        public readonly List<SourceInfo> Sources = new List<SourceInfo>();
        private readonly Dictionary<string, int> _sourceMap = new Dictionary<string, int>(StringComparer.Ordinal);
        public readonly StringTable Threads = new StringTable();
        public readonly List<string> LevelBasis = new List<string>();
        public readonly List<ParseIssue> Issues = new List<ParseIssue>();
        /// <summary>Issues に載せきれなかった警告の件数 (エラーは全件を記録する)。</summary>
        public long SuppressedWarnings;
        public readonly ChunkedArray<MetricPoint> MetricPoints = new ChunkedArray<MetricPoint>();
        public readonly RuleSet Rules;

        public LogStore(string tempDirectory, RuleSet rules)
        {
            Rules = rules;
            Directory.CreateDirectory(tempDirectory);
            _path = System.IO.Path.Combine(tempDirectory, "cwl_" + Guid.NewGuid().ToString("N") + ".tmp");
            // DeleteOnClose により、異常終了時も OS が一時ファイルを削除する。
            _writer = new FileStream(_path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.ReadWrite | FileShare.Delete, 1 << 20,
                FileOptions.DeleteOnClose | FileOptions.SequentialScan);
        }

        public int Count { get { return Index.Count; } }
        public string SpoolPath { get { return _path; } }

        public int AddSource(string group, string stream, string container, string task, string basis)
        {
            string key = group + "\u0001" + stream + "\u0001" + container + "\u0001" + task;
            int id;
            if (_sourceMap.TryGetValue(key, out id)) return id;
            SourceInfo s = new SourceInfo();
            s.Id = Sources.Count;
            s.Group = group ?? "";
            s.Stream = stream ?? "";
            s.Container = container ?? "";
            s.Task = task ?? "";
            s.Basis = basis ?? "";
            Sources.Add(s);
            _sourceMap[key] = s.Id;
            return s.Id;
        }

        public int Append(ref RecIndex ix, string[] fields, string[] ids, long lineNo)
        {
            int p = 0;
            SerializeRecordInto(ref _buf, ref p, fields, ids, lineNo);
            return AppendSerialized(ref ix, _buf, 0, p);
        }

        /// <summary>事前にシリアライズ済みのレコードを追記する (並列読み込み時のメインスレッド負荷を軽減)。</summary>
        public int AppendSerialized(ref RecIndex ix, byte[] data, int offset, int length)
        {
            ix.Offset = _length;
            ix.Length = length;
            _writer.Write(data, offset, length);
            _length += length;
            return Index.Add(ix);
        }

        /// <summary>1 レコードをバイナリ形式で buf の pos 位置へ追記する。スレッドごとに専用バッファを渡して並列実行できる。</summary>
        public static void SerializeRecordInto(ref byte[] buf, ref int p, string[] fields, string[] ids, long lineNo)
        {
            PutLong(ref buf, ref p, fields.Length);
            for (int i = 0; i < fields.Length; i++) PutString(ref buf, ref p, fields[i]);
            int n = 0;
            if (ids != null) for (int i = 0; i < ids.Length; i++) if (!string.IsNullOrEmpty(ids[i])) n = i + 1;
            PutLong(ref buf, ref p, n);
            for (int i = 0; i < n; i++) PutString(ref buf, ref p, ids[i] ?? "");
            PutLong(ref buf, ref p, lineNo);
        }

        /// <summary>解析できなかった原文を保存する。</summary>
        public void AppendRaw(ParseIssue issue, string raw)
        {
            if (raw == null) raw = "";
            byte[] b = Encoding.UTF8.GetBytes(raw);
            issue.RawOffset = _length;
            issue.RawBytes = b.Length;
            issue.RawChars = raw.Length;
            _writer.Write(b, 0, b.Length);
            _length += b.Length;
        }

        public void Flush() { _writer.Flush(); }

        private static void Need(ref byte[] buf, int p, int n)
        {
            if (p + n <= buf.Length) return;
            Array.Resize(ref buf, (int)Math.Min(int.MaxValue - 64, Math.Max((long)buf.Length * 2, (long)p + n)));
        }

        private static void PutLong(ref byte[] buf, ref int p, long v)
        {
            Need(ref buf, p, 10);
            ulong u = (ulong)v;
            while (u >= 0x80) { buf[p++] = (byte)(u | 0x80); u >>= 7; }
            buf[p++] = (byte)u;
        }

        private static void PutString(ref byte[] buf, ref int p, string s)
        {
            int slen = s.Length;
            if (slen == 0) { Need(ref buf, p, 1); buf[p++] = 0; return; }
            // ASCII のみの文字列を 1 パスでエンコードし、非 ASCII が現れた場合のみ UTF-8 エンコーダへ切り替える。
            int max = Encoding.UTF8.GetMaxByteCount(slen);
            Need(ref buf, p, max + 10);
            int headerLen = slen < 128 ? 1 : (slen < 16384 ? 2 : (slen < 2097152 ? 3 : 4));
            if (max < 128)
            {
                int start = p + 1;
                int n = EncodeFast(s, buf, start);
                buf[p] = (byte)n;
                p = start + n;
                return;
            }
            // ASCII 仮定で先頭からエンコードを試み、非 ASCII がなければそのまま確定する。
            int dataStart = p + headerLen;
            int i = 0;
            for (; i < slen; i++)
            {
                char c = s[i];
                if (c >= 0x80) break;
                buf[dataStart + i] = (byte)c;
            }
            if (i == slen)
            {
                int hp = p;
                PutLong(ref buf, ref hp, slen);
                p = dataStart + slen;
                return;
            }
            // 非 ASCII を含む場合: 残りのバイト数を計算せずに直接エンコードし、必要なら長さに合わせて詰める。
            int actual = i + Encoding.UTF8.GetBytes(s, i, slen - i, buf, dataStart + i);
            int actualHeader = VarIntLength(actual);
            if (actualHeader != headerLen) Buffer.BlockCopy(buf, dataStart, buf, p + actualHeader, actual);
            int hp2 = p;
            PutLong(ref buf, ref hp2, actual);
            p = p + actualHeader + actual;
        }

        private static int EncodeFast(string s, byte[] buf, int offset)
        {
            int slen = s.Length;
            for (int i = 0; i < slen; i++)
            {
                char c = s[i];
                if (c >= 0x80) return i + Encoding.UTF8.GetBytes(s, i, slen - i, buf, offset + i);
                buf[offset + i] = (byte)c;
            }
            return slen;
        }

        private static int VarIntLength(int v)
        {
            uint u = (uint)v;
            int n = 1;
            while (u >= 0x80) { n++; u >>= 7; }
            return n;
        }

        public Reader OpenReader() { return new Reader(this); }

        /// <summary>時刻の昇順 (同時刻は読み込み順、日時不明は末尾) に並べた通し番号。</summary>
        public int[] SortByTime()
        {
            int n = Count;
            int[] order = new int[n];
            // 昇順の CSV や日時列のない CSV ではソートもキー配列も不要。
            long previous = long.MinValue;
            bool sorted = true;
            for (int i = 0; i < n; i++)
            {
                order[i] = i;
                if (!sorted) continue;
                long t = Index[i].UtcTicks;
                if (t == TimestampParser.Unknown) t = long.MaxValue;
                if (t < previous) sorted = false;
                previous = t;
            }
            if (sorted) return order;
            long[] keys = new long[n];
            for (int i = 0; i < n; i++)
            {
                long t = Index[i].UtcTicks;
                keys[i] = t == TimestampParser.Unknown ? long.MaxValue : t;
            }
            Array.Sort(keys, order);
            // Array.Sort は安定ソートではないため、同一時刻の範囲を読み込み順に並べ直す。
            int s = 0;
            while (s < n)
            {
                int e = s + 1;
                while (e < n && keys[e] == keys[s]) e++;
                if (e - s > 1) Array.Sort(order, s, e - s);
                s = e;
            }
            return order;
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            _writer.Dispose();
        }

        /// <summary>読み取り専用のカーソル。スレッドごとに 1 つ開く。</summary>
        public sealed class Reader : IDisposable
        {
            private const int BlockSize = 1 << 16;
            private readonly LogStore _store;
            private readonly FileStream _fs;
            private readonly Dictionary<long, byte[]> _blocks = new Dictionary<long, byte[]>();
            private readonly Queue<long> _fifo = new Queue<long>();
            private readonly int _maxBlocks;
            private long _lastBlock = -1;
            private byte[] _lastBuf;
            private byte[] _tmp = new byte[4096];

            internal Reader(LogStore store)
            {
                _store = store;
                _maxBlocks = 64;
                _fs = new FileStream(store._path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1, FileOptions.RandomAccess);
            }

            private void ReadBytes(long offset, byte[] dest, int count)
            {
                int done = 0;
                while (done < count)
                {
                    long at = offset + done;
                    long block = at >> 16;
                    byte[] b;
                    if (block == _lastBlock) b = _lastBuf;
                    else
                    {
                        if (!_blocks.TryGetValue(block, out b))
                        {
                            b = _blocks.Count >= _maxBlocks ? Evict() : new byte[BlockSize];
                            _fs.Position = block << 16;
                            int got = 0;
                            while (got < BlockSize) { int n = _fs.Read(b, got, BlockSize - got); if (n <= 0) break; got += n; }
                            _blocks[block] = b;
                            _fifo.Enqueue(block);
                        }
                        _lastBlock = block;
                        _lastBuf = b;
                    }
                    int from = (int)(at & (BlockSize - 1));
                    int take = Math.Min(BlockSize - from, count - done);
                    Buffer.BlockCopy(b, from, dest, done, take);
                    done += take;
                }
            }

            private byte[] Evict()
            {
                long k = _fifo.Dequeue();
                if (k == _lastBlock) { _lastBlock = -1; _lastBuf = null; }
                byte[] b = _blocks[k];
                _blocks.Remove(k);
                return b;
            }

            public LogRecord Read(int seq)
            {
                LogRecord r = new LogRecord();
                ReadInto(seq, r, true, true);
                return r;
            }

            /// <summary>既存の LogRecord インスタンスへ読み込む。不要な識別子・行番号の復元を省ける。</summary>
            public void ReadInto(int seq, LogRecord r, bool readIds, bool readLine)
            {
                RecIndex ix = _store.Index[seq];
                if (_tmp.Length < ix.Length) _tmp = new byte[Math.Max(ix.Length, _tmp.Length * 2)];
                ReadBytes(ix.Offset, _tmp, ix.Length);
                int p = 0;
                r.SetIndex(_store, seq, ix);
                int n = (int)GetLong(ref p);
                string[] f = r.Fields != null && r.Fields.Length == n ? r.Fields : new string[n];
                for (int i = 0; i < n; i++) f[i] = GetString(ref p);
                r.Fields = f;
                if (!readIds && !readLine) return;
                int m = (int)GetLong(ref p);
                if (readIds)
                {
                    int idLen = Math.Max(m, _store.Rules.IdRules.Count);
                    string[] ids = r.Ids != null && r.Ids.Length == idLen ? r.Ids : new string[idLen];
                    for (int i = 0; i < ids.Length; i++) ids[i] = i < m ? GetString(ref p) : "";
                    r.Ids = ids;
                }
                else
                {
                    for (int i = 0; i < m; i++) { int len = (int)GetLong(ref p); p += len; }
                }
                if (readLine) r.LineNo = GetLong(ref p);
            }

            /// <summary>識別子だけを読む。本文の文字列化を省くため Read より速い。</summary>
            public string[] ReadIds(int seq)
            {
                RecIndex ix = _store.Index[seq];
                if (_tmp.Length < ix.Length) _tmp = new byte[Math.Max(ix.Length, _tmp.Length * 2)];
                ReadBytes(ix.Offset, _tmp, ix.Length);
                int p = 0;
                int n = (int)GetLong(ref p);
                for (int i = 0; i < n; i++) { int len = (int)GetLong(ref p); p += len; }
                int m = (int)GetLong(ref p);
                string[] ids = new string[m];
                for (int i = 0; i < m; i++) ids[i] = GetString(ref p);
                return ids;
            }

            public string ReadRaw(ParseIssue issue)
            {
                if (issue.RawBytes == 0) return "";
                byte[] b = new byte[issue.RawBytes];
                ReadBytes(issue.RawOffset, b, b.Length);
                return Encoding.UTF8.GetString(b);
            }

            private long GetLong(ref int p)
            {
                ulong v = 0;
                int shift = 0;
                while (true)
                {
                    byte b = _tmp[p++];
                    v |= (ulong)(b & 0x7F) << shift;
                    if (b < 0x80) return (long)v;
                    shift += 7;
                }
            }

            private string GetString(ref int p)
            {
                int n = (int)GetLong(ref p);
                if (n == 0) return "";
                string s = Encoding.UTF8.GetString(_tmp, p, n);
                p += n;
                return s;
            }

            public void Dispose() { _fs.Dispose(); }
        }
    }
}
