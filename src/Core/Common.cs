// AWS CloudWatch Logs Analysis Tool - 共通型
// Windows PowerShell 5.1 の Add-Type (C# 5) でコンパイルするため、C# 6 以降の構文は使用しない。
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace Cwl
{
    /// <summary>ログレベル。値の大小が重要度の順序と一致する。</summary>
    public enum LogLevel : byte
    {
        UNKNOWN = 0, TRACE = 1, DEBUG = 2, INFO = 3, NOTICE = 4, WARN = 5, WARNING = 6, ERROR = 7, CRITICAL = 8, FATAL = 9
    }

    public static class Levels
    {
        public const int Count = 10;

        private static readonly Dictionary<string, LogLevel> Map = new Dictionary<string, LogLevel>(StringComparer.OrdinalIgnoreCase)
        {
            { "TRACE", LogLevel.TRACE }, { "FINEST", LogLevel.TRACE }, { "FINER", LogLevel.TRACE }, { "VERBOSE", LogLevel.TRACE },
            { "DEBUG", LogLevel.DEBUG }, { "FINE", LogLevel.DEBUG },
            { "INFO", LogLevel.INFO }, { "INFORMATION", LogLevel.INFO }, { "INFORMATIONAL", LogLevel.INFO }, { "CONFIG", LogLevel.INFO },
            { "NOTICE", LogLevel.NOTICE }, { "NOTE", LogLevel.NOTICE },
            { "WARN", LogLevel.WARN }, { "WARNING", LogLevel.WARNING },
            { "ERROR", LogLevel.ERROR }, { "ERR", LogLevel.ERROR }, { "SEVERE", LogLevel.ERROR },
            { "CRITICAL", LogLevel.CRITICAL }, { "CRIT", LogLevel.CRITICAL }, { "ALERT", LogLevel.CRITICAL },
            { "FATAL", LogLevel.FATAL }, { "EMERG", LogLevel.FATAL }, { "EMERGENCY", LogLevel.FATAL }, { "PANIC", LogLevel.FATAL },
            // 日本語ロケールの java.util.logging (SEVERE / WARNING / INFO / CONFIG / FINE / FINER / FINEST)
            { "重大", LogLevel.ERROR }, { "警告", LogLevel.WARNING }, { "情報", LogLevel.INFO }, { "構成", LogLevel.INFO }, { "普通", LogLevel.DEBUG }, { "詳細", LogLevel.TRACE }, { "最も詳細", LogLevel.TRACE }
        };

        public static bool TryParse(string s, out LogLevel level)
        {
            level = LogLevel.UNKNOWN;
            if (string.IsNullOrEmpty(s) || s.Length > 24) return false;
            return Map.TryGetValue(s.Trim(), out level);
        }

        /// <summary>ERROR 系 (ERROR / CRITICAL / FATAL) かどうか。</summary>
        public static bool IsError(LogLevel l) { return l >= LogLevel.ERROR; }

        /// <summary>WARN 系 (WARN / WARNING) かどうか。</summary>
        public static bool IsWarn(LogLevel l) { return l == LogLevel.WARN || l == LogLevel.WARNING; }

        private static readonly string[] Names = Enum.GetNames(typeof(LogLevel));
        public static string Name(int level) { return level >= 0 && level < Names.Length ? Names[level] : ((LogLevel)(byte)level).ToString(); }
    }

    /// <summary>利用者へそのまま提示できるメッセージを持つ例外。</summary>
    public sealed class CwlException : Exception
    {
        public string Code { get; private set; }
        public CwlException(string code, string message) : base(message) { Code = code; }
        public CwlException(string code, string message, Exception inner) : base(message, inner) { Code = code; }
    }

    /// <summary>処理の進捗とキャンセル要求を GUI / CLI / 処理スレッドで共有する。</summary>
    public sealed class ProgressState
    {
        private volatile bool _cancel;
        private volatile string _stage = "";
        private volatile string _detail = "";
        private long _done;
        private long _total;
        private long _peakWorkingSet;

        public string Stage { get { return _stage; } }
        public string Detail { get { return _detail; } set { _detail = value ?? ""; } }
        public long Done { get { return Interlocked.Read(ref _done); } }
        public long Total { get { return Interlocked.Read(ref _total); } }
        public bool CancelRequested { get { return _cancel; } }
        public long PeakWorkingSet { get { return Interlocked.Read(ref _peakWorkingSet); } }

        public int Percent
        {
            get
            {
                long t = Total, d = Done;
                if (t <= 0) return 0;
                if (d >= t) return 100;
                return (int)(d * 100 / t);
            }
        }

        public void Begin(string stage, long total)
        {
            _stage = stage ?? "";
            _detail = "";
            Interlocked.Exchange(ref _done, 0);
            Interlocked.Exchange(ref _total, total);
            SampleMemory();
        }

        public void Report(long done) { Interlocked.Exchange(ref _done, done); }
        public void Add(long n) { Interlocked.Add(ref _done, n); }
        public void Cancel() { _cancel = true; }
        public void Reset() { _cancel = false; _stage = ""; _detail = ""; Interlocked.Exchange(ref _done, 0); Interlocked.Exchange(ref _total, 0); }

        public void ThrowIfCancelled()
        {
            if (_cancel) throw new OperationCanceledException("処理がキャンセルされました。");
        }

        /// <summary>現在のワーキングセットを採取し、最大値を保持する。</summary>
        public void SampleMemory()
        {
            long ws;
            using (System.Diagnostics.Process p = System.Diagnostics.Process.GetCurrentProcess()) { ws = p.WorkingSet64; }
            long cur;
            while (ws > (cur = Interlocked.Read(ref _peakWorkingSet)))
            {
                if (Interlocked.CompareExchange(ref _peakWorkingSet, ws, cur) == cur) break;
            }
        }
    }

    /// <summary>文字列を整数 ID に対応付ける表。ID 0 は空文字 (値なし)。</summary>
    public sealed class StringTable
    {
        private readonly List<string> _items = new List<string>();
        private readonly Dictionary<string, int> _map = new Dictionary<string, int>(StringComparer.Ordinal);

        public StringTable() { _items.Add(""); _map[""] = 0; }
        public int Count { get { return _items.Count; } }
        public string this[int id] { get { return _items[id]; } }

        public int Add(string s)
        {
            if (string.IsNullOrEmpty(s)) return 0;
            int id;
            if (_map.TryGetValue(s, out id)) return id;
            id = _items.Count;
            _items.Add(s);
            _map[s] = id;
            return id;
        }

        public int Find(string s)
        {
            int id;
            if (s != null && _map.TryGetValue(s, out id)) return id;
            return -1;
        }
    }

    /// <summary>再確保時のコピーを避けるための分割配列。要素を直接書き換えられる。</summary>
    public sealed class ChunkedArray<T>
    {
        private const int Shift = 14;
        private const int Size = 1 << Shift;
        private const int Mask = Size - 1;
        private readonly List<T[]> _chunks = new List<T[]>();
        private int _count;

        public int Count { get { return _count; } }

        public T this[int i]
        {
            get { return _chunks[i >> Shift][i & Mask]; }
            set { _chunks[i >> Shift][i & Mask] = value; }
        }

        public int Add(T item)
        {
            int i = _count;
            if ((i >> Shift) >= _chunks.Count) _chunks.Add(new T[Size]);
            _chunks[i >> Shift][i & Mask] = item;
            _count = i + 1;
            return i;
        }

        /// <summary>要素の属する配列。chunk[Offset(i)].Field = x の形で構造体の一部だけを書き換える。</summary>
        public T[] Chunk(int i) { return _chunks[i >> Shift]; }
        public static int Offset(int i) { return i & Mask; }
    }

    /// <summary>
    /// 入力順を保ったまま処理だけを並列化する。読み取りと集約は呼び出しスレッドで順番に行うため、
    /// 並列度を変えても結果は同一になる (再現性の確保)。
    /// </summary>
    public static class OrderedParallel
    {
        public static void Run<TIn, TLocal, TOut>(IEnumerable<TIn> source, int degree, Func<TLocal> createLocal,
            Func<TLocal, TIn, TOut> work, Action<TOut> sink)
        {
            if (degree < 1) degree = 1;
            ConcurrentBag<TLocal> pool = new ConcurrentBag<TLocal>();
            Queue<Task<TOut>> queue = new Queue<Task<TOut>>();
            int window = degree == 1 ? 1 : degree + 2;
            try
            {
                foreach (TIn item in source)
                {
                    TIn captured = item;
                    if (degree == 1)
                    {
                        TLocal one;
                        if (!pool.TryTake(out one)) one = createLocal();
                        TOut r = work(one, captured);
                        pool.Add(one);
                        sink(r);
                        continue;
                    }
                    queue.Enqueue(Task.Factory.StartNew(delegate
                    {
                        TLocal local;
                        if (!pool.TryTake(out local)) local = createLocal();
                        try { return work(local, captured); }
                        finally { pool.Add(local); }
                    }, CancellationToken.None, TaskCreationOptions.None, TaskScheduler.Default));
                    if (queue.Count >= window) sink(Take(queue));
                }
                while (queue.Count > 0) sink(Take(queue));
            }
            finally
            {
                // 例外・キャンセル時も実行中の処理が終わるまで待ち、呼び出し元が資源を安全に破棄できるようにする。
                while (queue.Count > 0)
                {
                    try { queue.Dequeue().Wait(); }
                    catch (AggregateException) { }
                }
            }
        }

        private static TOut Take<TOut>(Queue<Task<TOut>> queue)
        {
            Task<TOut> t = queue.Dequeue();
            try { return t.Result; }
            catch (AggregateException ex)
            {
                Exception inner = ex.Flatten().InnerExceptions[0];
                System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(inner).Throw();
                throw;
            }
        }
    }

    public static class Text
    {
        /// <summary>NULL 相当の値 (空文字、null、-、N/A など) かどうか。原文は変更しない。</summary>
        public static bool IsNullLike(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return true;
            if (s.Length > 9) return false;
            string t = s.Trim();
            return t == "-" || string.Equals(t, "null", StringComparison.OrdinalIgnoreCase) || string.Equals(t, "(null)", StringComparison.OrdinalIgnoreCase)
                || string.Equals(t, "N/A", StringComparison.OrdinalIgnoreCase) || string.Equals(t, "undefined", StringComparison.OrdinalIgnoreCase);
        }

        public static string FirstLine(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            int i = 0;
            while (i < s.Length && (s[i] == '\r' || s[i] == '\n')) i++;
            int e = i;
            while (e < s.Length && s[e] != '\r' && s[e] != '\n') e++;
            return s.Substring(i, e - i);
        }

        /// <summary>サロゲートペアを分断しない切り出し。</summary>
        public static string Left(string s, int max)
        {
            if (s == null || s.Length <= max) return s ?? "";
            int n = max;
            if (n > 0 && char.IsHighSurrogate(s[n - 1])) n--;
            return s.Substring(0, n);
        }

        public static string Ellipsis(string s, int max)
        {
            if (s == null) return "";
            if (s.Length <= max) return s;
            return Left(s, max - 1) + "…";
        }

        public static string N0(long v) { return v.ToString("#,##0", CultureInfo.InvariantCulture); }
    }

    /// <summary>重複検出用の 128 ビットハッシュ。暗号用途ではない。</summary>
    public struct Hash128 : IComparable<Hash128>, IEquatable<Hash128>
    {
        public ulong A;
        public ulong B;

        public static Hash128 Start() { Hash128 h; h.A = 14695981039346656037UL; h.B = 0x9E3779B97F4A7C15UL; return h; }

        public void Add(string s)
        {
            if (s != null)
            {
                for (int i = 0; i < s.Length; i++) Mix(s[i]);
            }
            Mix(0x1F1F1F1FUL); // 項目の区切り。("ab","c") と ("a","bc") を区別する。
        }

        public void Add(long v) { Mix((ulong)v); Mix(0x2E2E2E2EUL); }

        private void Mix(ulong v)
        {
            unchecked
            {
                A = (A ^ v) * 1099511628211UL;
                B = (B + v) * 0xC2B2AE3D27D4EB4FUL;
                B ^= B >> 29;
            }
        }

        public bool Equals(Hash128 o) { return A == o.A && B == o.B; }
        public override bool Equals(object obj) { return obj is Hash128 && Equals((Hash128)obj); }
        public override int GetHashCode() { return A.GetHashCode(); }
        public int CompareTo(Hash128 o) { int c = A.CompareTo(o.A); return c != 0 ? c : B.CompareTo(o.B); }
    }
}
