// CSV の読み込み処理全体。読み取りと保存は 1 スレッドで順番に、レコードの解釈だけを並列に行う。
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;

namespace Cwl
{
    public sealed class LoadOptions
    {
        public readonly List<InputFileSpec> Files = new List<InputFileSpec>();
        public RuleSet Rules = new RuleSet();
        public TimeZoneInfo InputTimeZone = TimeZoneInfo.Utc;
        /// <summary>入力タイムゾーンが利用者の指定ではなく既定値であることを示す。</summary>
        public bool InputTimeZoneAssumed = true;
        public string TempDirectory = Path.Combine(Path.GetTempPath(), "CwlAnalysisTool");
        public int Degree = Math.Max(1, Math.Min(8, Environment.ProcessorCount - 1));
        public int MaxRecordChars = 4 * 1024 * 1024;
        /// <summary>列数がヘッダーと異なるレコードの扱い: error=解析不能とする / lenient=補完して警告とする</summary>
        public string FieldCountPolicy = "error";
        public readonly Dictionary<string, string[]> ColumnAliases = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);
        public int SampleRecords = 500;
        public int MaxWarnings = 5000;
        public int MaxAggregateRows = 1000000;
    }

    public sealed class LoadResult : IDisposable
    {
        public LogStore Store;
        public LoadOptions Options;
        /// <summary>時刻順に並べた通し番号。</summary>
        public int[] Order = new int[0];
        public double Seconds;
        public long TotalRecords, ValidRecords, ErrorRecords, AggregateRows;
        public long TimestampFailures, WithoutZone, RegexTimeouts;
        public long DuplicateById, DuplicateAcrossFiles, RepeatInFile;
        public int IngestionMetric = -1;

        public bool HasAggregates { get { foreach (InputFile f in Store.Files) if (f.IsAggregated && f.FatalError.Length == 0) return true; return false; } }
        public int FailedFiles { get { int n = 0; foreach (InputFile f in Store.Files) if (f.FatalError.Length > 0) n++; return n; } }
        public void Dispose() { if (Store != null) Store.Dispose(); }
    }

    public static class Loader
    {
        private const int BatchRecords = 1000;
        private const int BatchChars = 1 << 20;

        /// <summary>1 ファイルの形式を素早く調べる (GUI のファイル追加時に使用)。先頭 1MB の標本に基づく。</summary>
        public static InputFile Inspect(InputFileSpec spec, LoadOptions options)
        {
            InputFile f = NewFile(spec, 0);
            if (f.FatalError.Length > 0) return f;
            try
            {
                f.Probe = FileProbe.Sample(spec.Path, 1 << 20);
                DetectFormat(f, options);
            }
            catch (Exception ex) { if (!IsFileProblem(ex)) throw; f.FatalError = Describe(ex); }
            return f;
        }

        private static InputFile NewFile(InputFileSpec spec, int id)
        {
            InputFile f = new InputFile();
            f.Id = id;
            f.Spec = spec;
            f.Format = new FormatInfo();
            try
            {
                f.Path = Path.GetFullPath(spec.Path);
                f.Name = Path.GetFileName(f.Path);
            }
            catch (Exception ex)
            {
                if (!(ex is ArgumentException) && !IsFileProblem(ex)) throw;
                f.Path = spec.Path ?? "";
                f.Name = f.Path;
                f.FatalError = "ファイルのパスが不正です。";
            }
            f.Label = string.IsNullOrWhiteSpace(spec.Label) ? f.Name : spec.Label.Trim();
            return f;
        }

        private static bool IsFileProblem(Exception ex) { return ex is IOException || ex is UnauthorizedAccessException || ex is CwlException || ex is NotSupportedException || ex is System.Security.SecurityException; }

        private static string Describe(Exception ex)
        {
            if (ex is FileNotFoundException || ex is DirectoryNotFoundException) return "ファイルが見つかりません。";
            if (ex is UnauthorizedAccessException) return "ファイルを読み取る権限がありません。";
            if (ex is PathTooLongException) return "ファイルのパスが長すぎます。";
            return ex.Message;
        }

        private static void DetectFormat(InputFile f, LoadOptions o)
        {
            string enc = f.Spec.Encoding;
            f.EncodingOverridden = !string.IsNullOrWhiteSpace(enc) && !string.Equals(enc, "auto", StringComparison.OrdinalIgnoreCase);
            if (f.EncodingOverridden)
            {
                Encoding resolved = FileProbe.GetEncoding(enc);
                string canonical = CanonicalEncodingName(resolved, enc);
                f.Probe.EncodingName = canonical;
                f.Probe.EncodingLabel = FileProbe.LabelOf(canonical, f.Probe.BomLength > 0);
                f.Probe.EncodingBasis = "利用者が指定";
                f.Probe.EncodingConfidence = "指定";
            }
            if (f.Probe.Size == 0)
            {
                f.Format.IsEmptyFile = true;
                f.Format.PatternName = "空ファイル";
                f.Format.Reasons.Add("ファイルサイズが 0 バイトです");
                f.Warnings.Add("空ファイルのため、分析対象のレコードはありません。");
                return;
            }
            string delim = string.Equals(f.Spec.Delimiter, "auto", StringComparison.OrdinalIgnoreCase) ? null : f.Spec.Delimiter;
            f.Format = CsvFormatDetector.Detect(f.Path, FileProbe.GetEncoding(f.Probe.EncodingName), delim, f.Spec.HasHeader, o.ColumnAliases, o.SampleRecords, f.Spec.EpochUnit, f.Spec.TimestampFormat);
            foreach (string w in f.Format.Warnings) f.Warnings.Add(w);
            ApplyMapping(f);
        }

        private static string CanonicalEncodingName(Encoding enc, string raw)
        {
            switch (enc.CodePage)
            {
                case 65001: return "utf-8";
                case 1200: return "utf-16le";
                case 1201: return "utf-16be";
                case 932: return "cp932";
                default: return raw.Trim().ToLowerInvariant();
            }
        }

        private static void ApplyMapping(InputFile f)
        {
            ColumnInfo[] cols = f.Format.Columns;
            f.ColumnNames = new string[cols.Length];
            for (int i = 0; i < cols.Length; i++) f.ColumnNames[i] = cols[i].Name;
            foreach (KeyValuePair<string, string> m in f.Spec.Mapping)
            {
                string role = null;
                foreach (string r in Roles.All) if (string.Equals(r, m.Key, StringComparison.OrdinalIgnoreCase)) role = r;
                if (role == null)
                {
                    string all = string.Join(", ", Roles.All);
                    throw new CwlException("MAPPING", "列マッピングの項目名「" + m.Key + "」は使用できません。使用できる項目: " + all);
                }
                if (m.Value == null) continue;
                int target = -1;
                if (m.Value.Length > 0)
                {
                    target = f.FindColumn(m.Value);
                    // 書式の指定などでヘッダーなしに変わると、列名は「列1」などになる。1 行目を見出しとみなしていたときの列名でも、同じ位置の列を指せるようにする。
                    if (target < 0)
                        foreach (ColumnInfo c in CsvFormatDetector.BuildColumns(f.Format.FirstRow, null, true))
                            if (string.Equals(c.Name, m.Value, StringComparison.OrdinalIgnoreCase)) target = c.Index;
                    if (target < 0) throw new CwlException("MAPPING", "列「" + m.Value + "」が見つかりません (" + f.Name + ")。");
                }
                f.MappingOverridden = true;
                for (int i = 0; i < cols.Length; i++) if (cols[i].Role == role) cols[i].Role = "";
                if (target >= 0) cols[target].Role = role;
            }
            foreach (KeyValuePair<string, string> m in f.Spec.MetricColumns)
                if (f.FindColumn(m.Key) < 0) throw new CwlException("MAPPING", "分析対象の数値列「" + m.Key + "」が見つかりません (" + f.Name + ")。");

            string kind = (f.Spec.Kind ?? "auto").ToLowerInvariant();
            if (kind != "" && kind != "auto" && kind != "log" && kind != "aggregate") throw new CwlException("MAPPING", "データ種別「" + f.Spec.Kind + "」は指定できません (auto / log / aggregate)。");
            f.IsAggregated = kind == "aggregate" || (kind != "log" && f.Format.IsAggregated);
            if (kind == "aggregate" && !f.Format.IsAggregated)
            {
                for (int i = 0; i < cols.Length; i++)
                {
                    string k = CsvFormatDetector.ClassifyAggregate(cols[i].Name);
                    if (k.Length == 0) k = cols[i].Role == Roles.Timestamp ? "timebin" : (cols[i].NonEmpty > 0 && cols[i].Numeric == cols[i].NonEmpty ? "unknown" : "key");
                    cols[i].AggKind = k;
                }
                f.Format.IsAggregated = true;
            }
            f.ColTimestamp = f.Format.RoleIndex(Roles.Timestamp);
            f.ColMessage = f.Format.RoleIndex(Roles.Message);
            f.ColLevel = f.Format.RoleIndex(Roles.Level);
            f.ColGroup = f.Format.RoleIndex(Roles.LogGroup);
            f.ColStream = f.Format.RoleIndex(Roles.LogStream);
            f.ColIngestion = f.Format.RoleIndex(Roles.Ingestion);
            f.ColEventId = f.Format.RoleIndex(Roles.EventId);
            f.ColPtr = f.Format.RoleIndex(Roles.Ptr);
            f.ColContainer = f.Format.RoleIndex(Roles.Container);
            f.ColTask = f.Format.RoleIndex(Roles.Task);
            f.ColThread = f.Format.RoleIndex(Roles.Thread);
            f.ColHttpStatus = f.Format.RoleIndex(Roles.HttpStatus);
        }

        public static LoadResult Load(LoadOptions options, ProgressState progress)
        {
            if (options.Files.Count == 0) throw new CwlException("INPUT", "入力ファイルが指定されていません。");
            if (options.Files.Count > 60000) throw new CwlException("INPUT", "入力ファイルが多すぎます (上限 60,000 件)。");
            if (progress == null) progress = new ProgressState();
            Stopwatch sw = Stopwatch.StartNew();
            LoadResult result = new LoadResult();
            result.Options = options;
            RuleSet rules = BuildRules(options, result);
            rules.Validate();

            long bytes = 0;
            foreach (InputFileSpec s in options.Files) { try { bytes += new FileInfo(s.Path).Length; } catch (Exception ex) { if (!IsFileProblem(ex) && !(ex is ArgumentException)) throw; } }
            EnsureTempSpace(options.TempDirectory, bytes);

            LogStore store = new LogStore(options.TempDirectory, rules);
            result.Store = store;
            bool ok = false;
            try
            {
                store.LevelBasis.AddRange(LevelDetector.BasisNames(rules));
                CompiledEnricherRules compiled = new CompiledEnricherRules(rules);
                HashCollector hashes = new HashCollector();
                progress.Begin("ファイルの確認 (ハッシュ計算・文字コード判定)", bytes);
                for (int i = 0; i < options.Files.Count; i++)
                {
                    InputFileSpec spec = options.Files[i];
                    if (spec.InputTimeZone == null)
                    {
                        spec.InputTimeZone = options.InputTimeZone;
                        spec.InputTimeZoneAssumed = options.InputTimeZoneAssumed;
                    }
                    InputFile f = NewFile(spec, i);
                    store.Files.Add(f);
                    progress.Detail = f.Name;
                    if (f.FatalError.Length > 0) continue;
                    try { f.Probe = FileProbe.Full(f.Path, progress); DetectFormat(f, options); }
                    catch (Exception ex) { if (!IsFileProblem(ex)) throw; f.FatalError = Describe(ex); }
                }

                progress.Begin("CSV の読み込みと解析", bytes);
                foreach (InputFile f in store.Files)
                {
                    progress.ThrowIfCancelled();
                    if (f.FatalError.Length > 0 || f.Format.IsEmptyFile) continue;
                    progress.Detail = f.Name;
                    Stopwatch fw = Stopwatch.StartNew();
                    long before = progress.Done;
                    try
                    {
                        if (f.IsAggregated) LoadAggregate(f, store, options, progress);
                        else LoadLogs(f, store, options, compiled, hashes, result, progress);
                        VerifyUnchanged(f);
                    }
                    catch (Exception ex)
                    {
                        if (!IsFileProblem(ex)) throw;
                        f.FatalError = "読み込みの途中で失敗しました: " + Describe(ex);
                    }
                    f.LoadSeconds = fw.Elapsed.TotalSeconds;
                    progress.Report(before + f.Probe.Size);
                    progress.SampleMemory();
                }
                store.Flush();
                foreach (InputFile f in store.Files)
                {
                    if (f.IsAggregated) { result.AggregateRows += f.ValidRecords; result.ErrorRecords += f.ErrorRecords; result.TotalRecords += f.ErrorRecords; continue; }
                    result.TotalRecords += f.TotalRecords;
                    result.ValidRecords += f.ValidRecords;
                    result.ErrorRecords += f.ErrorRecords;
                    result.TimestampFailures += f.TimestampFailures;
                    result.WithoutZone += f.TimestampWithoutZone;
                }
                progress.Begin("時刻順の並べ替えと重複候補の検出", 0);
                result.Order = store.SortByTime();
                progress.ThrowIfCancelled();
                hashes.Mark(store, result);
                progress.SampleMemory();
                ok = true;
            }
            finally { if (!ok) store.Dispose(); }
            result.Seconds = sw.Elapsed.TotalSeconds;
            return result;
        }

        private static RuleSet BuildRules(LoadOptions o, LoadResult result)
        {
            RuleSet r = new RuleSet();
            r.LevelRules.AddRange(o.Rules.LevelRules);
            r.IdRules.AddRange(o.Rules.IdRules);
            r.Metrics.AddRange(o.Rules.Metrics);
            r.Presets.AddRange(o.Rules.Presets);
            r.StreamPatterns.AddRange(o.Rules.StreamPatterns);
            r.ContinuationPattern = o.Rules.ContinuationPattern;
            r.ParseEmbeddedJson = o.Rules.ParseEmbeddedJson;
            r.RegexTimeoutMs = o.Rules.RegexTimeoutMs;
            Dictionary<string, bool> added = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
            foreach (InputFileSpec s in o.Files)
            {
                foreach (KeyValuePair<string, string> c in s.MetricColumns)
                {
                    if (added.ContainsKey(c.Key)) continue;
                    added[c.Key] = true;
                    double f;
                    MetricRule m = new MetricRule();
                    m.Id = "column:" + c.Key;
                    m.Name = c.Key;
                    m.Category = "利用者指定の数値列";
                    m.IsTime = TimeUnits.TryFactor(c.Value, out f);
                    m.Unit = m.IsTime ? "ms" : (c.Value ?? "");
                    m.Hints = new[] { "\u0000" }; // 本文からは抽出しない
                    r.Metrics.Add(m);
                }
            }
            MetricRule ing = new MetricRule();
            ing.Id = "ingestionDelay";
            ing.Name = "ログ取り込み遅延";
            ing.Category = "取り込み";
            ing.Hints = new[] { "\u0000" };
            result.IngestionMetric = r.Metrics.Count;
            r.Metrics.Add(ing);
            return r;
        }

        private static void EnsureTempSpace(string dir, long inputBytes)
        {
            try
            {
                Directory.CreateDirectory(dir);
                string root = Path.GetPathRoot(Path.GetFullPath(dir));
                if (root.StartsWith(@"\\", StringComparison.Ordinal)) return;
                long free = new DriveInfo(root).AvailableFreeSpace;
                long need = (long)(inputBytes * 1.6) + (64L << 20);
                if (free < need)
                    throw new CwlException("DISK", "一時ファイル用の空き容量が不足しています。必要量の目安 " + (need >> 20).ToString("#,##0", CultureInfo.InvariantCulture) + " MB に対し、空き " + (free >> 20).ToString("#,##0", CultureInfo.InvariantCulture) + " MB (" + dir + ")。設定 performance.tempDirectory で別のドライブを指定できます。");
            }
            catch (ArgumentException) { }
        }

        private static void VerifyUnchanged(InputFile f)
        {
            FileInfo now = new FileInfo(f.Path);
            if (now.Length != f.Probe.Size || now.LastWriteTimeUtc != f.Probe.LastWriteUtc)
                f.Warnings.Add("読み込みの途中でファイルが変更されました。記録したハッシュ値と分析内容が一致しない可能性があります。");
        }

        private static string ShapeHint(string firstField)
        {
            string shape = CsvParser.ShapeOf(firstField, 10);
            int digits = 0;
            foreach (char c in shape) if (c == '9') digits++;
            return digits >= 4 ? shape : null; // 数字を含まない列は行頭の手掛かりにならない
        }

        private static string DescribeCsvError(CsvStatus s)
        {
            switch (s)
            {
                case CsvStatus.StrayAfterQuote: return "閉じ引用符の直後に区切り文字以外の文字があります (引用符のエスケープ漏れの可能性)";
                case CsvStatus.UnclosedQuote: return "引用符が閉じられていません (ファイルの途中切れ、または引用符のエスケープ漏れの可能性)";
                case CsvStatus.TooLong: return "1 レコードの上限文字数を超えました (引用符の閉じ忘れの可能性)";
                default: return "";
            }
        }

        /// <summary>CSV を読み、正常なレコードを順に返す。不正なレコードは原文とともに記録する。</summary>
        private static IEnumerable<RawRecord> ReadRecords(InputFile f, LogStore store, LoadOptions o)
        {
            FileInfo now = new FileInfo(f.Path);
            if (now.Length != f.Probe.Size) f.Warnings.Add("ハッシュ計算後にファイルサイズが変化しました。");
            using (CsvParser p = new CsvParser(FileProbe.OpenText(f.Path, FileProbe.GetEncoding(f.Probe.EncodingName)), f.Format.Delimiter, '"', o.MaxRecordChars))
            {
                List<string> fields = new List<string>();
                int columns = f.Format.Columns.Length;
                bool header = f.Format.HasHeader;
                bool lenient = string.Equals(o.FieldCountPolicy, "lenient", StringComparison.OrdinalIgnoreCase);
                long no = 0, repeated = 0;
                string[] head = null;
                if (columns > 0 && f.Format.Columns[0].Sample.Length > 0) p.RecordStartShape = ShapeHint(f.Format.Columns[0].Sample);
                while (p.Read(fields))
                {
                    if (p.Status == CsvStatus.Blank || (p.Status == CsvStatus.Ok && columns > 1 && fields.Count == 1 && string.IsNullOrWhiteSpace(fields[0]))) { f.BlankLines++; continue; }
                    if (header && p.Status == CsvStatus.Ok) { header = false; head = fields.ToArray(); continue; }
                    // 「copy *.csv all.csv」のように複数の CSV を連結したファイルでは、途中に見出し行が現れる。ログとして数えず、位置を記録する。
                    if (head != null && p.Status == CsvStatus.Ok && fields.Count == head.Length && SameRow(fields, head))
                    {
                        repeated++;
                        AddIssue(store, f, o, false, "見出し行の繰り返し", "見出しと同じ内容の行です。複数の CSV を連結したものとみなし、ログとして数えていません", p.RecordLine, p.RecordEndLine, 0, p.GetRawText());
                        continue;
                    }
                    no++;
                    if (no > int.MaxValue - 1) throw new CwlException("INPUT", "1 ファイルのレコード数が上限 (約 21 億件) を超えました。");
                    f.TotalRecords++;
                    if (p.Status != CsvStatus.Ok)
                    {
                        AddIssue(store, f, o, true, "CSV 書式エラー", DescribeCsvError(p.Status), p.RecordLine, p.RecordEndLine, no, p.GetRawText());
                        GuardErrors(f);
                        continue;
                    }
                    if (fields.Count != columns)
                    {
                        string why = "列数がヘッダーと一致しません (期待 " + columns + " 列、実際 " + fields.Count + " 列)";
                        if (!lenient)
                        {
                            AddIssue(store, f, o, true, "列数不一致", why, p.RecordLine, p.RecordEndLine, no, p.GetRawText());
                            GuardErrors(f);
                            continue;
                        }
                        AddIssue(store, f, o, false, "列数不一致 (補完)", why + "。不足は空文字で補い、超過分は最終列に連結しました", p.RecordLine, p.RecordEndLine, no, p.GetRawText());
                        while (fields.Count < columns) fields.Add("");
                        if (fields.Count > columns)
                        {
                            string tail = string.Join(f.Format.Delimiter.ToString(), fields.GetRange(columns - 1, fields.Count - columns + 1).ToArray());
                            fields.RemoveRange(columns - 1, fields.Count - columns + 1);
                            fields.Add(tail);
                        }
                    }
                    if (p.RecordStartShape == null) p.RecordStartShape = ShapeHint(fields[0]) ?? "";
                    RawRecord r;
                    r.RecordNo = (int)no;
                    r.LineNo = p.RecordLine;
                    r.Fields = fields.ToArray();
                    yield return r;
                }
                if (repeated > 0) f.Warnings.Add("見出しと同じ内容の行が " + Text.N0(repeated) + " 行ありました。複数の CSV を連結したファイルとみなし、ログとして数えていません。");
                f.PhysicalLines = p.CurrentLine - 1;
                if (f.Probe.Size > 0 && !EndsWithNewline(f)) f.PhysicalLines++;
                f.QuoteInsideUnquoted = p.QuoteInsideUnquoted;
                if (f.QuoteInsideUnquoted > 0) f.Warnings.Add("引用符で囲まれていない項目の途中に引用符が " + Text.N0(f.QuoteInsideUnquoted) + " 個ありました。原文のまま読み込んでいます。");
            }
        }

        private static bool SameRow(List<string> fields, string[] head)
        {
            for (int i = 0; i < head.Length; i++) if (!string.Equals(fields[i].Trim(), head[i].Trim(), StringComparison.Ordinal)) return false;
            return true;
        }

        private static bool EndsWithNewline(InputFile f)
        {
            using (FileStream fs = new FileStream(f.Path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            {
                int n = (int)Math.Min(4, fs.Length);
                fs.Seek(-n, SeekOrigin.End);
                byte[] b = new byte[n];
                int got = fs.Read(b, 0, n);
                if (got <= 0) return false;
                int cp = FileProbe.GetEncoding(f.Probe.EncodingName).CodePage;
                if (cp == 1200) return got >= 2 && b[got - 1] == 0 && (b[got - 2] == 0x0A || b[got - 2] == 0x0D);
                if (cp == 1201) return got >= 2 && b[got - 2] == 0 && (b[got - 1] == 0x0A || b[got - 1] == 0x0D);
                return b[got - 1] == 0x0A || b[got - 1] == 0x0D;
            }
        }

        private static void GuardErrors(InputFile f)
        {
            if (f.ErrorRecords >= 200000 && f.ErrorRecords * 2 > f.TotalRecords)
                throw new CwlException("INPUT", "解析できないレコードが半数を超えたため中断しました (" + Text.N0(f.ErrorRecords) + " 件)。区切り文字・文字コード・ヘッダーの設定を確認してください。");
        }

        private static void AddIssue(LogStore store, InputFile f, LoadOptions o, bool isError, string kind, string reason, long from, long to, long recordNo, string raw)
        {
            if (isError) f.ErrorRecords++;
            else if (store.Issues.Count - CountErrors(store) >= o.MaxWarnings) { store.SuppressedWarnings++; return; }
            ParseIssue i = new ParseIssue();
            i.FileId = f.Id;
            i.IsError = isError;
            i.Kind = kind;
            i.Reason = reason;
            i.LineFrom = from;
            i.LineTo = to;
            i.RecordNo = recordNo;
            if (raw != null) store.AppendRaw(i, raw);
            store.Issues.Add(i);
        }

        private static long CountErrors(LogStore store)
        {
            long n = 0;
            foreach (InputFile f in store.Files) n += f.ErrorRecords;
            return n;
        }

        private static IEnumerable<List<RawRecord>> Batches(IEnumerable<RawRecord> source, ProgressState progress, InputFile f)
        {
            List<RawRecord> b = new List<RawRecord>(BatchRecords);
            long chars = 0, total = 0;
            double bytesPerChar = f.Probe.EncodingName.StartsWith("utf-16", StringComparison.Ordinal) ? 2 : 1.05;
            long start = progress.Done;
            foreach (RawRecord r in source)
            {
                b.Add(r);
                for (int i = 0; i < r.Fields.Length; i++) chars += r.Fields[i].Length + 1;
                if (b.Count >= BatchRecords || chars >= BatchChars)
                {
                    progress.ThrowIfCancelled();
                    yield return b;
                    total += chars;
                    progress.Report(start + (long)Math.Min(f.Probe.Size, total * bytesPerChar));
                    b = new List<RawRecord>(BatchRecords);
                    chars = 0;
                }
            }
            if (b.Count > 0) yield return b;
        }

        private sealed class ParsedBatch
        {
            public ParsedRecord[] Records;
            public byte[] Payload;
            public int[] Offsets;
            public int[] Lengths;
        }

        private static void LoadLogs(InputFile f, LogStore store, LoadOptions o, CompiledEnricherRules compiled, HashCollector hashes, LoadResult result, ProgressState progress)
        {
            long prev = long.MinValue;
            int batchNo = 0;
            OrderedParallel.Run<List<RawRecord>, RecordEnricher, ParsedBatch>(
                Batches(ReadRecords(f, store, o), progress, f), o.Degree,
                delegate { RecordEnricher e = new RecordEnricher(compiled); e.IngestionMetric = (ushort)result.IngestionMetric; return e; },
                delegate(RecordEnricher e, List<RawRecord> batch)
                {
                    e.Bind(f);
                    int count = batch.Count;
                    ParsedRecord[] r = new ParsedRecord[count];
                    int[] offsets = new int[count];
                    int[] lengths = new int[count];
                    byte[] payload = new byte[Math.Max(4096, count * 256)];
                    int pos = 0;
                    for (int i = 0; i < count; i++)
                    {
                        ParsedRecord pr = e.Enrich(batch[i]);
                        r[i] = pr;
                        int start = pos;
                        LogStore.SerializeRecordInto(ref payload, ref pos, pr.Raw.Fields, pr.Ids, pr.Raw.LineNo);
                        offsets[i] = start;
                        lengths[i] = pos - start;
                    }
                    long amb = e.TakeAmbiguousLocalTimes();
                    if (amb > 0) System.Threading.Interlocked.Add(ref f.AmbiguousLocalTimes, amb);
                    ParsedBatch pb = new ParsedBatch();
                    pb.Records = r;
                    pb.Payload = payload;
                    pb.Offsets = offsets;
                    pb.Lengths = lengths;
                    return pb;
                },
                delegate(ParsedBatch pb)
                {
                    ParsedRecord[] batch = pb.Records;
                    byte[] payload = pb.Payload;
                    int[] offsets = pb.Offsets;
                    int[] lengths = pb.Lengths;
                    for (int i = 0; i < batch.Length; i++)
                    {
                        ParsedRecord p = batch[i];
                        RecIndex ix = p.Index;
                        ix.SourceId = store.AddSource(p.Group, p.Stream, p.Container, p.Task, p.SourceBasis);
                        ix.ThreadId = store.Threads.Add(p.Thread);
                        int seq = store.AppendSerialized(ref ix, payload, offsets[i], lengths[i]);
                        hashes.Add(p);
                        if (p.Metrics != null)
                        {
                            for (int k = 0; k < p.Metrics.Count; k++) { MetricPoint m = p.Metrics[k]; m.Seq = seq; store.MetricPoints.Add(m); }
                        }
                        f.ValidRecords++;
                        LogLevel lv = (LogLevel)ix.Level;
                        if (Levels.IsError(lv)) f.ErrorLevelRecords++;
                        else if (Levels.IsWarn(lv)) f.WarnLevelRecords++;
                        if ((ix.Flags & RecFlags.MultiLine) != 0) f.MultiLineRecords++;
                        if ((ix.Flags & (RecFlags.Json | RecFlags.EmbeddedJson)) != 0) f.JsonRecords++;
                        if ((ix.Flags & RecFlags.Replacement) != 0) f.ReplacementRecords++;
                        if (p.RegexTimeouts > 0) result.RegexTimeouts += p.RegexTimeouts;
                        if (ix.UtcTicks == TimestampParser.Unknown)
                        {
                            if (f.ColTimestamp >= 0)
                            {
                                f.TimestampFailures++;
                                AddIssue(store, f, o, false, "日時解析失敗", (p.TimeError ?? "日時を解析できません") + "。時系列分析の対象外とし、その他の分析には含めています", p.Raw.LineNo, p.Raw.LineNo, p.Raw.RecordNo,
                                    Text.Left(p.Raw.Fields.Length > f.ColTimestamp ? p.Raw.Fields[f.ColTimestamp] : "", 200));
                            }
                            continue;
                        }
                        if (p.TimeKind == TsKind.WithZone) f.TimestampWithZone++;
                        else if (p.TimeKind == TsKind.WithoutZone) f.TimestampWithoutZone++;
                        else f.TimestampEpoch++;
                        long t = ix.UtcTicks;
                        if (t < f.MinTicks) f.MinTicks = t;
                        if (t > f.MaxTicks) f.MaxTicks = t;
                        if (prev != long.MinValue) { if (t > prev) f.AscendingPairs++; else if (t < prev) f.DescendingPairs++; else f.EqualPairs++; }
                        prev = t;
                    }
                    if ((++batchNo & 31) == 0) progress.SampleMemory();
                });
            if (f.ReplacementRecords > 0) f.Warnings.Add("文字コードの変換で置き換えられた文字 (U+FFFD) を含むレコードが " + Text.N0(f.ReplacementRecords) + " 件あります。文字コードの指定を確認してください。");
            if (f.AmbiguousLocalTimes > 0) f.Warnings.Add("夏時間の切り替えにより 2 通りに解釈できる日時が " + Text.N0(f.AmbiguousLocalTimes) + " 件あり、標準時として解釈しました。");
            if (f.Format.HeaderOnly && f.TotalRecords == 0 && !f.Warnings.Contains("ヘッダーのみで、データのレコードがありません。")) f.Warnings.Add("ヘッダーのみで、データのレコードがありません。");
        }

        private static void LoadAggregate(InputFile f, LogStore store, LoadOptions o, ProgressState progress)
        {
            AggregateTable t = new AggregateTable();
            t.Columns = f.Format.Columns;
            TimestampParser tp = new TimestampParser(f.Spec.InputTimeZone, f.Spec.EpochUnit, f.Spec.TimestampFormat);
            int timeCol = -1;
            for (int i = 0; i < t.Columns.Length; i++) if (t.Columns[i].AggKind == "timebin") { timeCol = i; break; }
            foreach (RawRecord r in ReadRecords(f, store, o))
            {
                if (t.Rows.Count >= o.MaxAggregateRows) throw new CwlException("INPUT", "集計結果 CSV の行数が上限 (" + Text.N0(o.MaxAggregateRows) + " 行) を超えました。");
                if ((t.Rows.Count & 1023) == 0) progress.ThrowIfCancelled();
                long ticks = TimestampParser.Unknown;
                if (timeCol >= 0)
                {
                    TsKind k; string why;
                    if (tp.TryParse(r.Fields[timeCol], out ticks, out k, out why))
                    {
                        if (k == TsKind.WithoutZone) f.TimestampWithoutZone++; else if (k == TsKind.WithZone) f.TimestampWithZone++; else f.TimestampEpoch++;
                        if (ticks < f.MinTicks) f.MinTicks = ticks;
                        if (ticks > f.MaxTicks) f.MaxTicks = ticks;
                    }
                    else
                    {
                        ticks = TimestampParser.Unknown;
                        f.TimestampFailures++;
                        AddIssue(store, f, o, false, "日時解析失敗", why, r.LineNo, r.LineNo, r.RecordNo, Text.Left(r.Fields[timeCol], 200));
                    }
                }
                t.Rows.Add(r.Fields);
                t.Ticks.Add(ticks);
                f.ValidRecords++;
            }
            t.Finish();
            f.Aggregate = t;
            f.Warnings.Add("集計結果の CSV です。各行は集計済みの区間であり、ログ件数・エラー件数・パーセンタイルの算出対象には含めません。");
        }

        /// <summary>重複候補の検出。既定では印を付けるだけで、分析対象からは外さない。</summary>
        private sealed class HashCollector
        {
            private readonly ChunkedArray<ulong> _ca = new ChunkedArray<ulong>();
            private readonly ChunkedArray<ulong> _cb = new ChunkedArray<ulong>();
            private readonly ChunkedArray<ulong> _ia = new ChunkedArray<ulong>();
            private readonly ChunkedArray<ulong> _ib = new ChunkedArray<ulong>();
            private readonly ChunkedArray<byte> _kind = new ChunkedArray<byte>();
            private int _withId;

            public void Add(ParsedRecord p)
            {
                _ca.Add(p.ContentHash.A);
                _cb.Add(p.ContentHash.B);
                _ia.Add(p.IdHash.A);
                _ib.Add(p.IdHash.B);
                _kind.Add(p.IdHashKind);
                if (p.IdHashKind != 0) _withId++;
            }

            public void Mark(LogStore store, LoadResult result)
            {
                BySecond byIdB = new BySecond(_ib);
                // 1. イベント ID / @ptr の一致
                if (_withId > 1)
                {
                    ulong[] idKeys = new ulong[_withId];
                    int[] idSeqs = new int[_withId];
                    int w = 0;
                    for (int i = 0; i < _kind.Count; i++) if (_kind[i] != 0) { idKeys[w] = _ia[i]; idSeqs[w++] = i; }
                    Array.Sort(idKeys, idSeqs);
                    int a = 0;
                    while (a < w)
                    {
                        int z = a + 1;
                        while (z < w && idKeys[z] == idKeys[a]) z++;
                        if (z - a > 1)
                        {
                            // 前半 64 ビットが同じ組の中に、後半が異なるハッシュが混ざることがある。後半ごとに束ねないと、別の値の重複を取りこぼす。
                            Array.Sort(idSeqs, a, z - a, byIdB);
                            for (int i = a; i < z; )
                            {
                                int j = i + 1;
                                while (j < z && _ib[idSeqs[j]] == _ib[idSeqs[i]]) j++;
                                for (int k = i + 1; k < j; k++) { SetDup(store, idSeqs[k], 1); result.DuplicateById++; }
                                i = j;
                            }
                        }
                        a = z;
                    }
                }

                // 2. 内容 (ロググループ・ストリーム・時刻・メッセージ) の一致
                int n = _ca.Count;
                ulong[] keys = new ulong[n];
                int[] seqs = new int[n];
                for (int i = 0; i < n; i++) { keys[i] = _ca[i]; seqs[i] = i; }
                Array.Sort(keys, seqs);
                BySecond byContentB = new BySecond(_cb);
                List<int> group = new List<int>();
                int s = 0;
                while (s < n)
                {
                    int e = s + 1;
                    while (e < n && keys[e] == keys[s]) e++;
                    if (e - s > 1)
                    {
                        Array.Sort(seqs, s, e - s, byContentB);
                        for (int i = s; i < e;)
                        {
                            int j = i + 1;
                            while (j < e && _cb[seqs[j]] == _cb[seqs[i]]) j++;
                            group.Clear();
                            for (int k = i; k < j; k++) if (store.Index[seqs[k]].DupKind == 0) group.Add(seqs[k]);
                            if (group.Count > 1) MarkContentGroup(store, group, result);
                            i = j;
                        }
                    }
                    s = e;
                }
            }

            private void MarkContentGroup(LogStore store, List<int> group, LoadResult result)
            {
                // イベント ID または @ptr が異なるレコードは別のイベントと確定できるため、ひとまとまりの「正当な繰り返し」とみなす。
                Dictionary<int, List<int>> bySource = new Dictionary<int, List<int>>();
                List<int> keysInOrder = new List<int>();
                for (int i = 0; i < group.Count; i++)
                {
                    int key = _kind[group[i]] != 0 ? -1 : store.Index[group[i]].FileId;
                    List<int> l;
                    if (!bySource.TryGetValue(key, out l)) { l = new List<int>(); bySource[key] = l; keysInOrder.Add(key); }
                    l.Add(group[i]);
                }
                // 同じ内容が最も多く含まれるファイルの件数を「実際に出力された件数」とみなし、残りを重複候補とする。
                int keep = keysInOrder[0];
                foreach (int k in keysInOrder) if (bySource[k].Count > bySource[keep].Count) keep = k;
                foreach (int k in keysInOrder)
                {
                    List<int> l = bySource[k];
                    if (k == keep)
                    {
                        if (k == -1) continue;
                        for (int i = 1; i < l.Count; i++)
                        {
                            RecIndex[] c = store.Index.Chunk(l[i]);
                            int o = ChunkedArray<RecIndex>.Offset(l[i]);
                            c[o].DupKind = 3;
                            c[o].Flags |= RecFlags.SameFileRepeat;
                            result.RepeatInFile++;
                        }
                        continue;
                    }
                    foreach (int seq in l) { SetDup(store, seq, 2); result.DuplicateAcrossFiles++; }
                }
            }

            /// <summary>ハッシュの後半 64 ビット、同じなら読み込み順 (通し番号) で並べる。</summary>
            private sealed class BySecond : IComparer<int>
            {
                private readonly ChunkedArray<ulong> _b;
                public BySecond(ChunkedArray<ulong> b) { _b = b; }
                public int Compare(int x, int y)
                {
                    int c = _b[x].CompareTo(_b[y]);
                    return c != 0 ? c : x.CompareTo(y);
                }
            }

            private static void SetDup(LogStore store, int seq, byte kind)
            {
                RecIndex[] c = store.Index.Chunk(seq);
                int o = ChunkedArray<RecIndex>.Offset(seq);
                c[o].DupKind = kind;
                c[o].Flags |= RecFlags.Duplicate;
            }
        }
    }
}
