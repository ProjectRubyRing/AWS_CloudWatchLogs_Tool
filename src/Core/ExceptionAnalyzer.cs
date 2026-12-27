// スタックトレースの構造解析 (Java の Caused by / Suppressed / 共通フレームの省略、Python、Node.js)。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;

namespace Cwl
{
    public sealed class ExceptionNode
    {
        /// <summary>先頭の例外 / Caused by / Suppressed</summary>
        public string Kind = "";
        public string ClassName = "";
        public string Message = "";
        /// <summary>Suppressed の内側など、字下げの深さ。</summary>
        public int Depth;
        public int Frames;
        /// <summary>「... N more」で省略された共通フレーム数。</summary>
        public int OmittedFrames;
        public string TopFrame = "";
    }

    public sealed class StackTrace
    {
        public const string Head = "先頭の例外", CausedBy = "Caused by", Suppressed = "Suppressed";
        public readonly List<ExceptionNode> Nodes = new List<ExceptionNode>();
        public int Frames;
        public bool HasFrames { get { return Frames > 0; } }

        public ExceptionNode First { get { return Nodes.Count > 0 ? Nodes[0] : null; } }

        /// <summary>主系列 (Suppressed の内側を除く) で最も下に現れた Caused by。根本原因とは限らない。</summary>
        public ExceptionNode Deepest
        {
            get
            {
                ExceptionNode d = null;
                foreach (ExceptionNode n in Nodes) if (n.Kind == CausedBy && n.Depth == 0) d = n;
                return d ?? First;
            }
        }

        private const string Fqcn = @"(?:[A-Za-z_$][\w$]*\.)+[A-Za-z_$][\w$]*";
        private static readonly TimeSpan Limit = TimeSpan.FromSeconds(1);
        private static readonly Regex Cause = new Regex(@"^(?<indent>\s*)(?<kind>Caused by|Suppressed):\s*(?:\[CIRCULAR REFERENCE:\s*)?(?<cls>[A-Za-z_$][\w$.]*)(?::\s?(?<msg>.*))?", RegexOptions.CultureInvariant | RegexOptions.Compiled, Limit);
        private static readonly Regex More = new Regex(@"^\s*\.{3}\s+(?<n>\d+)\s+(?:more|common frames omitted)", RegexOptions.CultureInvariant | RegexOptions.Compiled, Limit);
        private static readonly Regex FrameLine = new Regex(@"^\s*at\s+(?<f>.+)$", RegexOptions.CultureInvariant | RegexOptions.Compiled, Limit);
        private static readonly Regex JavaClass = new Regex(@"(?<![\w$.])(?<cls>(?:[A-Za-z_$][\w$]*\.)+[A-Z][\w$]*(?:Exception|Error|Throwable))\b(?::\s?(?<msg>.*))?", RegexOptions.CultureInvariant | RegexOptions.Compiled, Limit);
        private static readonly Regex ShortClass = new Regex(@"(?:^|[\s:])(?<cls>[A-Z][A-Za-z0-9]*(?:Exception|Error))(?::\s?(?<msg>.*)|$)", RegexOptions.CultureInvariant | RegexOptions.Compiled, Limit);

        public static StackTrace Parse(string text)
        {
            StackTrace t = new StackTrace();
            if (string.IsNullOrEmpty(text)) return t;
            string[] lines = SplitLines(text);
            bool python = text.IndexOf("Traceback (most recent call last)", StringComparison.Ordinal) >= 0;
            string lastPlain = "";
            ExceptionNode cur = null;
            try
            {
                for (int i = 0; i < lines.Length; i++)
                {
                    string l = lines[i];
                    if (l.Length == 0) continue;
                    Match m = FrameLine.Match(l);
                    if (m.Success && (char.IsWhiteSpace(l[0]) || cur != null))
                    {
                        t.Frames++;
                        if (cur != null) { cur.Frames++; if (cur.TopFrame.Length == 0) cur.TopFrame = Text.Left(m.Groups["f"].Value.Trim(), 300); }
                        continue;
                    }
                    m = More.Match(l);
                    if (m.Success)
                    {
                        int n;
                        if (cur != null && int.TryParse(m.Groups["n"].Value, NumberStyles.None, CultureInfo.InvariantCulture, out n)) cur.OmittedFrames += n;
                        continue;
                    }
                    m = Cause.Match(l);
                    if (m.Success)
                    {
                        cur = new ExceptionNode();
                        cur.Kind = m.Groups["kind"].Value;
                        cur.ClassName = m.Groups["cls"].Value.TrimEnd('.', ':');
                        cur.Message = Text.Left(m.Groups["msg"].Value.Trim(), 2000);
                        int depth = 0;
                        foreach (char c in m.Groups["indent"].Value) depth += c == '\t' ? 1 : 0;
                        if (depth == 0 && m.Groups["indent"].Length >= 2) depth = m.Groups["indent"].Length / 4 + (m.Groups["indent"].Length % 4 > 0 ? 1 : 0);
                        cur.Depth = depth;
                        t.Nodes.Add(cur);
                        continue;
                    }
                    if (python && char.IsWhiteSpace(l[0])) { if (l.TrimStart().StartsWith("File \"", StringComparison.Ordinal)) t.Frames++; continue; }
                    if (python) { lastPlain = l; continue; }
                    if (t.Nodes.Count == 0)
                    {
                        // 「RuntimeException: javax.naming.NamingException: ...」のように入れ子の文字列表現があるため、行の最初に現れたクラスを採用する。
                        m = JavaClass.Match(l);
                        if (!m.Success) m = ShortClass.Match(l);
                        if (m.Success)
                        {
                            cur = new ExceptionNode();
                            cur.Kind = Head;
                            cur.ClassName = m.Groups["cls"].Value;
                            cur.Message = Text.Left(m.Groups["msg"].Value.Trim(), 2000);
                            t.Nodes.Add(cur);
                        }
                    }
                }
                if (python && lastPlain.Length > 0)
                {
                    Match m = Regex.Match(lastPlain, @"^(?<cls>[A-Za-z_][\w.]*)(?::\s?(?<msg>.*))?$", RegexOptions.CultureInvariant, Limit);
                    if (m.Success)
                    {
                        ExceptionNode n = new ExceptionNode();
                        n.Kind = Head;
                        n.ClassName = m.Groups["cls"].Value;
                        n.Message = Text.Left(m.Groups["msg"].Value.Trim(), 2000);
                        n.Frames = t.Frames;
                        t.Nodes.Insert(0, n);
                    }
                }
            }
            catch (RegexMatchTimeoutException) { }
            // 先頭の例外が見つからず Caused by だけがある場合 (途中から始まるレコード) もそのまま返す。
            return t;
        }

        public static string[] SplitLines(string s)
        {
            // JSON などで改行が「\n」という 2 文字に変換されているログにも対応する。
            if (s.IndexOf('\n') < 0 && s.IndexOf('\r') < 0 && (s.IndexOf("\\n\\tat ", StringComparison.Ordinal) >= 0 || s.IndexOf("\\n    at ", StringComparison.Ordinal) >= 0 || s.IndexOf("\\nCaused by", StringComparison.Ordinal) >= 0))
                s = s.Replace("\\r\\n", "\n").Replace("\\n", "\n").Replace("\\t", "\t");
            return s.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        }

        public static string ShortName(string cls)
        {
            int i = cls.LastIndexOf('.');
            return i >= 0 ? cls.Substring(i + 1) : cls;
        }
    }

    /// <summary>ログの本文 (日時・レベルなどのヘッダーを除いた部分) を取り出す。スレッドごとに生成する。</summary>
    public sealed class MessageBody
    {
        private readonly LevelDetector _levels;
        private readonly JsonDocument _json = new JsonDocument();
        private static readonly Regex Code = new Regex(@"\b(?:WFLY[A-Z]*\d{3,}|JBAS\d{6}|UT\d{6}|ARJUNA\d{6}|IJ\d{6}|HHH\d{6}|JBWEB\d{6}|MSC\d{6}|ISPN\d{6}|RESTEASY\d{6}|ORA-\d{5}|MY-\d{6}|AMQ\d{6}|ELY\d{5}|WELD-\d{6}|EJBCLIENT\d{6}|JBREM\d{6}|JNDI\d{4,})\b", RegexOptions.CultureInvariant | RegexOptions.Compiled, TimeSpan.FromSeconds(1));

        public string Body = "";
        /// <summary>例外の解析に使う文字列 (本文に、JSON の例外フィールドを加えたもの)。</summary>
        public string TraceText = "";
        public string Logger = "";
        public string MessageCode = "";

        public MessageBody(RuleSet rules) { _levels = new LevelDetector(rules); }
        public MessageBody(CompiledLevelDetector compiled) { _levels = new LevelDetector(compiled); }

        public void Extract(LogRecord r)
        {
            string msg = r.Message;
            Logger = "";
            MessageCode = "";
            Body = msg;
            TraceText = msg;
            int s = 0;
            while (s < msg.Length && char.IsWhiteSpace(msg[s])) s++;
            if ((r.Index.Flags & RecFlags.Json) != 0 && _json.TryParseWhole(msg, s))
            {
                _json.ExpandNested();
                string inner = _json.Find("message", "msg", "log", "body", "error", "errormessage", "exceptionmessage", "exceptionexceptionmessage");
                string trace = _json.Find("stacktrace", "exceptionstacktrace", "errorstack", "stack", "thrownextendedstacktrace", "throwable", "excinfo", "exception");
                Logger = _json.Find("loggername", "logger", "name") ?? "";
                if (!string.IsNullOrEmpty(inner)) { HeaderInfo h = _levels.Detect(inner); Body = h.BodyStart > 0 ? inner.Substring(h.BodyStart) : inner; if (Logger.Length == 0) Logger = h.Logger; }
                TraceText = string.IsNullOrEmpty(trace) ? Body : Body + "\n" + trace;
                if (string.IsNullOrEmpty(trace))
                {
                    // JBoss の JSON フォーマッターは例外を入れ子のオブジェクトで出力する。
                    string cls = _json.Find("exceptionexceptiontype", "exceptiontype", "exceptionclass", "errortype", "errorclass");
                    if (!string.IsNullOrEmpty(cls)) TraceText = Body + "\n" + cls + ": " + (_json.Find("exceptionmessage", "errormessage") ?? "");
                }
            }
            else
            {
                HeaderInfo h = _levels.Detect(msg);
                Logger = h.Logger;
                if (h.BodyStart > 0) { Body = msg.Substring(h.BodyStart); TraceText = Body; }
            }
            Match c = Code.Match(Body.Length > 2000 ? Body.Substring(0, 2000) : Body);
            if (c.Success) MessageCode = c.Value;
        }
    }
}
