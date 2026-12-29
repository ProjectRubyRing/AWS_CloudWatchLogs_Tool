// 日時文字列の解析。内部表現は UTC の Ticks (100 ナノ秒単位)。
// タイムゾーン情報を持たない値は、利用者が指定した入力タイムゾーンで解釈し、その件数を数える。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;

namespace Cwl
{
    public enum TsKind
    {
        None = 0,
        /// <summary>タイムゾーン情報つき (Z、オフセット、JST など)。</summary>
        WithZone = 1,
        /// <summary>タイムゾーン情報なし。入力タイムゾーンの指定に従って解釈した。</summary>
        WithoutZone = 2,
        /// <summary>Unix Epoch (定義上 UTC)。</summary>
        Epoch = 3
    }

    public enum EpochUnit { Auto = 0, Seconds = 1, Milliseconds = 2, Microseconds = 3, Nanoseconds = 4 }

    /// <summary>スレッドごとに 1 つ生成して使用する (内部に変換キャッシュを持つ)。</summary>
    public sealed class TimestampParser
    {
        public const long Unknown = long.MinValue;
        private static readonly long EpochTicks = new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc).Ticks;
        private static readonly long MaxTicks = DateTime.MaxValue.Ticks;

        private readonly TimeZoneInfo _zone;
        private readonly bool _fixedOffset;
        private readonly long _baseOffset;
        private readonly string _customFormat;
        private readonly EpochUnit _epochUnit;
        private long _cacheHour = long.MinValue;
        private long _cacheOffset;

        /// <summary>夏時間の切り替えで 2 通りに解釈できた件数 (標準時として解釈)。</summary>
        public long AmbiguousLocalTimes;

        public TimestampParser(TimeZoneInfo inputZone, EpochUnit epochUnit, string customFormat)
        {
            _zone = inputZone ?? TimeZoneInfo.Utc;
            _fixedOffset = !_zone.SupportsDaylightSavingTime && _zone.GetAdjustmentRules().Length == 0;
            _baseOffset = _zone.BaseUtcOffset.Ticks;
            _epochUnit = epochUnit;
            _customFormat = string.IsNullOrWhiteSpace(customFormat) ? null : customFormat;
        }

        public bool TryParse(string text, out long utcTicks, out TsKind kind, out string reason)
        {
            utcTicks = Unknown;
            kind = TsKind.None;
            reason = null;
            if (string.IsNullOrWhiteSpace(text)) { reason = "日時が空です"; return false; }
            string s = text.Trim();

            if (_customFormat != null)
            {
                DateTimeOffset dto;
                if (!DateTimeOffset.TryParseExact(s, _customFormat, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.AssumeUniversal, out dto))
                {
                    reason = "指定された日時書式「" + _customFormat + "」に一致しません";
                    return false;
                }
                if (FormatHasZone(_customFormat)) { utcTicks = dto.UtcTicks; kind = TsKind.WithZone; return true; }
                kind = TsKind.WithoutZone;
                return LocalToUtc(dto.DateTime.Ticks, out utcTicks, out reason);
            }

            char c0 = s[0];
            if (c0 >= '0' && c0 <= '9')
            {
                if (IsNumeric(s)) return ParseNumeric(s, out utcTicks, out kind, out reason);
                if (TryParseIsoLike(s, out utcTicks, out kind, out reason)) return true;
                if (reason != null) return false;
            }
            return TryParseOther(s, out utcTicks, out kind, out reason);
        }

        private static bool FormatHasZone(string f)
        {
            char quote = '\0';
            for (int i = 0; i < f.Length; i++)
            {
                char c = f[i];
                if (quote != '\0') { if (c == quote) quote = '\0'; }
                else if (c == '\'' || c == '"') quote = c;
                else if (c == '\\') i++;
                else if (c == 'z' || c == 'K') return true;
            }
            return false;
        }

        private static bool IsNumeric(string s)
        {
            bool dot = false;
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (c >= '0' && c <= '9') continue;
                if (c == '.' && !dot && i > 0 && i < s.Length - 1) { dot = true; continue; }
                return false;
            }
            return true;
        }

        private bool ParseNumeric(string s, out long utcTicks, out TsKind kind, out string reason)
        {
            utcTicks = Unknown;
            kind = TsKind.None;
            reason = null;
            int dot = s.IndexOf('.');
            string ip = dot < 0 ? s : s.Substring(0, dot);
            string fp = dot < 0 ? "" : s.Substring(dot + 1);

            // yyyyMMdd / yyyyMMddHHmmss / yyyyMMddHHmmssfff。Epoch と桁数が重なるため、暦日として妥当な場合だけ採用する。
            if (_epochUnit == EpochUnit.Auto && (ip.Length == 8 || ip.Length == 14 || ip.Length == 17) && (ip.StartsWith("19", StringComparison.Ordinal) || ip.StartsWith("20", StringComparison.Ordinal)))
            {
                int y = Num(ip, 0, 4), mo = Num(ip, 4, 2), d = Num(ip, 6, 2);
                int h = 0, mi = 0, se = 0;
                long frac = 0;
                if (ip.Length >= 14) { h = Num(ip, 8, 2); mi = Num(ip, 10, 2); se = Num(ip, 12, 2); }
                if (ip.Length == 17) frac = Num(ip, 14, 3) * TimeSpan.TicksPerMillisecond;
                else if (fp.Length > 0) frac = Fraction(fp, 0, fp.Length);
                long local;
                if (Compose(y, mo, d, h, mi, se, frac, out local)) { kind = TsKind.WithoutZone; return LocalToUtc(local, out utcTicks, out reason); }
            }

            if (ip.Length > 20) { reason = "数値の桁数が日時として解釈できる範囲を超えています"; return false; }
            decimal v;
            if (!decimal.TryParse(s, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out v)) { reason = "数値として解釈できません"; return false; }
            EpochUnit u = _epochUnit;
            if (u == EpochUnit.Auto)
            {
                int n = ip.Length;
                if (n <= 8) { reason = "数値の桁数が少なく Unix Epoch と判断できません"; return false; }
                u = n <= 11 ? EpochUnit.Seconds : (n <= 14 ? EpochUnit.Milliseconds : (n <= 17 ? EpochUnit.Microseconds : EpochUnit.Nanoseconds));
            }
            decimal ticks;
            switch (u)
            {
                case EpochUnit.Seconds: ticks = v * TimeSpan.TicksPerSecond; break;
                case EpochUnit.Milliseconds: ticks = v * TimeSpan.TicksPerMillisecond; break;
                case EpochUnit.Microseconds: ticks = v * 10m; break;
                default: ticks = v / 100m; break;
            }
            if (ticks > (decimal)(MaxTicks - EpochTicks)) { reason = "Unix Epoch の値が日時の範囲を超えています"; return false; }
            utcTicks = EpochTicks + (long)Math.Floor(ticks);
            kind = TsKind.Epoch;
            return true;
        }

        private static int Num(string s, int i, int n)
        {
            int v = 0;
            for (int k = 0; k < n; k++)
            {
                if (i + k >= s.Length) return -1;
                int d = s[i + k] - '0';
                if (d < 0 || d > 9) return -1;
                v = v * 10 + d;
            }
            return v;
        }

        private static long Fraction(string s, int i, int n)
        {
            long v = 0;
            for (int k = 0; k < 7; k++) v = v * 10 + (k < n ? s[i + k] - '0' : 0); // 100 ナノ秒未満は切り捨て。原文は別に保持する。
            return v;
        }

        private static bool Compose(int y, int mo, int d, int h, int mi, int se, long frac, out long ticks)
        {
            ticks = 0;
            if (y < 1 || y > 9999 || mo < 1 || mo > 12 || d < 1 || d > DateTime.DaysInMonth(y, mo)) return false;
            if (h < 0 || h > 24 || mi < 0 || mi > 59 || se < 0 || se > 60) return false;
            if (h == 24 && (mi != 0 || se != 0 || frac != 0)) return false;
            ticks = new DateTime(y, mo, d).Ticks + h * TimeSpan.TicksPerHour + mi * TimeSpan.TicksPerMinute + se * TimeSpan.TicksPerSecond + frac;
            // 24:00:00 は翌日 0 時になる。9999-12-31 24:00:00 のように範囲を超える加算は、ここで拒否する。
            // 呼び出し側の new DateTime(ticks) が例外を投げると、1 件の不正な日時でファイル全体の読み込みが止まる。
            return ticks >= 0 && ticks <= MaxTicks;
        }

        /// <summary>yyyy-MM-dd[T ]HH:mm[:ss[.,fffffffff]][ ][Z|±HH[:]mm|UTC|GMT|JST] と、区切りが / の形式。</summary>
        private bool TryParseIsoLike(string s, out long utcTicks, out TsKind kind, out string reason)
        {
            utcTicks = Unknown;
            kind = TsKind.None;
            reason = null;
            int n = s.Length, i = 0;
            int y = Num(s, 0, 4);
            if (y < 0 || n < 8) return false;
            char sep = s[4];
            if (sep != '-' && sep != '/') return false;
            i = 5;
            int mo = Digits(s, ref i, 2);
            if (mo < 0 || i >= n || s[i] != sep) return false;
            i++;
            int d = Digits(s, ref i, 2);
            if (d < 0) return false;
            int h = 0, mi = 0, se = 0;
            long frac = 0;
            long local;
            if (i < n)
            {
                if (s[i] == 'T' || s[i] == 't' || s[i] == '_') i++;
                else if (s[i] == ' ') { while (i < n && s[i] == ' ') i++; }
                else return false;
                if (i < n && (s[i] < '0' || s[i] > '9')) return false; // 午前/午後・曜日つきなどは別の解析へ
                h = Digits(s, ref i, 2);
                if (h < 0 || i >= n || s[i] != ':') return false;
                i++;
                mi = Digits(s, ref i, 2);
                if (mi < 0) return false;
                if (i < n && s[i] == ':')
                {
                    i++;
                    se = Digits(s, ref i, 2);
                    if (se < 0) return false;
                    if (i < n && (s[i] == '.' || s[i] == ',' || s[i] == ':'))
                    {
                        int st = i + 1, e = st;
                        while (e < n && s[e] >= '0' && s[e] <= '9') e++;
                        if (e == st) return false;
                        frac = Fraction(s, st, e - st);
                        i = e;
                    }
                }
            }
            if (!Compose(y, mo, d, h, mi, se, frac, out local)) { reason = "存在しない日付または時刻です"; return false; }
            while (i < n && s[i] == ' ') i++;
            if (i >= n) { kind = TsKind.WithoutZone; return LocalToUtc(local, out utcTicks, out reason); }
            long off;
            if (!TryZone(s, i, out off)) return false;
            utcTicks = local - off;
            if (utcTicks < 0 || utcTicks > MaxTicks) { reason = "日時の範囲を超えています"; utcTicks = Unknown; return false; }
            kind = TsKind.WithZone;
            return true;
        }

        private static int Digits(string s, ref int i, int max)
        {
            int v = 0, k = 0;
            while (k < max && i < s.Length && s[i] >= '0' && s[i] <= '9') { v = v * 10 + (s[i] - '0'); i++; k++; }
            return k == 0 ? -1 : v;
        }

        private static bool TryZone(string s, int i, out long offset)
        {
            offset = 0;
            string z = s.Substring(i).Trim();
            if (z.Length == 0) return false;
            if (z == "Z" || z == "z" || string.Equals(z, "UTC", StringComparison.OrdinalIgnoreCase) || string.Equals(z, "GMT", StringComparison.OrdinalIgnoreCase)) return true;
            if (string.Equals(z, "JST", StringComparison.OrdinalIgnoreCase)) { offset = 9 * TimeSpan.TicksPerHour; return true; }
            if (z[0] != '+' && z[0] != '-') return false; // EST などの略称は地域によって意味が変わるため受理しない
            int p = 1;
            int h = Digits(z, ref p, 2);
            if (h < 0 || h > 14) return false;
            int m = 0;
            bool hasColon = p < z.Length && z[p] == ':';
            if (hasColon) p++;
            if (p < z.Length)
            {
                int mStart = p;
                m = Digits(z, ref p, 2);
                if (m < 0 || m > 59 || p - mStart != 2) return false;
            }
            else if (hasColon) return false;
            if (p != z.Length) return false;
            long totalMinutes = h * 60L + m;
            if (totalMinutes > 840) return false;
            offset = totalMinutes * TimeSpan.TicksPerMinute;
            if (z[0] == '-') offset = -offset;
            return true;
        }

        private static readonly Regex Japanese = new Regex(
            @"^(?:(?<era>令和|平成|昭和|[RHS])\s*(?<ey>\d{1,2}|元)|(?<y>\d{4}))\s*(?:年|[/.\-])\s*(?<mo>\d{1,2})\s*(?:月|[/.\-])\s*(?<d>\d{1,2})\s*日?\s*(?:[(（][月火水木金土日](?:曜日?)?[)）])?\s*(?:(?<ap>午前|午後|AM|PM)?\s*(?<h>\d{1,2})\s*(?:時|:)\s*(?:(?<mi>\d{1,2})\s*分?)?\s*(?::?\s*(?<se>\d{1,2})(?:[.,](?<f>\d{1,9}))?\s*秒?)?(?:\s*(?<ap2>AM|PM))?)?\s*(?<z>Z|UTC|GMT|JST|[+\-]\d{2}:?\d{2})?$",
            RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, TimeSpan.FromSeconds(1));

        private static readonly Regex Clf = new Regex(
            @"^\[?(?<d>\d{1,2})/(?<m>[A-Za-z]{3})/(?<y>\d{4}):(?<h>\d{2}):(?<mi>\d{2}):(?<se>\d{2})(?:\.(?<f>\d{1,9}))?(?:\s*(?<z>[+\-]\d{4}))?\]?$",
            RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

        private static readonly string[] ZonedFormats =
        {
            "ddd, d MMM yyyy H:mm:ss zzz", "ddd, dd MMM yyyy HH:mm:ss 'GMT'", "ddd MMM d HH:mm:ss 'UTC' yyyy", "ddd MMM dd HH:mm:ss 'UTC' yyyy", "MMM d, yyyy h:mm:ss tt 'UTC'", "MMM d, yyyy HH:mm:ss 'UTC'"
        };

        private static readonly string[] LocalFormats =
        {
            "MMM d, yyyy h:mm:ss tt", "MMM d, yyyy H:mm:ss", "MMM d, yyyy, h:mm:ss tt", "d MMM yyyy H:mm:ss", "d MMM yyyy H:mm:ss.fff", "d-MMM-yyyy H:mm:ss", "d-MMM-yyyy H:mm:ss.fff",
            "ddd MMM d HH:mm:ss yyyy", "ddd MMM dd HH:mm:ss yyyy", "M/d/yyyy h:mm:ss tt", "M/d/yyyy h:mm tt"
        };

        private bool TryParseOther(string s, out long utcTicks, out TsKind kind, out string reason)
        {
            utcTicks = Unknown;
            kind = TsKind.None;
            reason = null;
            if (s.Length > 64) { reason = "日時として解釈できません"; return false; }

            if (Regex.IsMatch(s, @"^\d(?:\.\d+)?[Ee]\+\d{1,2}$"))
            {
                reason = "指数表記のため元の値を復元できません (Excel で開いて保存し直した CSV の可能性)";
                return false;
            }

            Match m = Japanese.Match(s);
            if (m.Success && (m.Groups["era"].Success || m.Groups["ap"].Success || m.Groups["ap2"].Success || s.IndexOf('年') >= 0 || s.IndexOf('曜') >= 0 || s.IndexOf('(') >= 0 || s.IndexOf('（') >= 0 || s.IndexOf('.') == 4))
            {
                int y;
                if (m.Groups["era"].Success)
                {
                    int ey = m.Groups["ey"].Value == "元" ? 1 : int.Parse(m.Groups["ey"].Value, CultureInfo.InvariantCulture);
                    string era = m.Groups["era"].Value.ToUpperInvariant();
                    y = ey + (era == "令和" || era == "R" ? 2018 : (era == "平成" || era == "H" ? 1988 : 1925));
                }
                else y = int.Parse(m.Groups["y"].Value, CultureInfo.InvariantCulture);
                int h = IntOf(m, "h");
                string ap = (m.Groups["ap"].Success ? m.Groups["ap"].Value : m.Groups["ap2"].Value).ToUpperInvariant();
                if (ap.Length > 0)
                {
                    if (h > 12) { reason = "午前/午後の指定と時刻が矛盾しています"; return false; }
                    if (ap == "午後" || ap == "PM") { if (h < 12) h += 12; }
                    else if (h == 12) h = 0;
                }
                string f = m.Groups["f"].Value;
                long local;
                if (!Compose(y, IntOf(m, "mo"), IntOf(m, "d"), h, IntOf(m, "mi"), IntOf(m, "se"), Fraction(f, 0, f.Length), out local)) { reason = "存在しない日付または時刻です"; return false; }
                return Finish(local, m.Groups["z"].Value, out utcTicks, out kind, out reason);
            }

            m = Clf.Match(s);
            if (m.Success)
            {
                DateTime dt;
                if (!DateTime.TryParseExact(m.Groups["d"].Value + " " + m.Groups["m"].Value + " " + m.Groups["y"].Value, "d MMM yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out dt)) { reason = "存在しない日付です"; return false; }
                string f = m.Groups["f"].Value;
                long local;
                if (!Compose(dt.Year, dt.Month, dt.Day, IntOf(m, "h"), IntOf(m, "mi"), IntOf(m, "se"), Fraction(f, 0, f.Length), out local)) { reason = "存在しない時刻です"; return false; }
                return Finish(local, m.Groups["z"].Value, out utcTicks, out kind, out reason);
            }

            DateTimeOffset dto;
            if (DateTimeOffset.TryParseExact(s, ZonedFormats, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AllowWhiteSpaces, out dto))
            {
                utcTicks = dto.UtcTicks;
                kind = TsKind.WithZone;
                return true;
            }
            DateTime ldt;
            if (DateTime.TryParseExact(s, LocalFormats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out ldt))
            {
                kind = TsKind.WithoutZone;
                return LocalToUtc(ldt.Ticks, out utcTicks, out reason);
            }
            if (Regex.IsMatch(s, @"^\d{1,2}/\d{1,2}/\d{4}")) reason = "月と日の順序を特定できません。列マッピングで日時書式を指定してください (例: MM/dd/yyyy HH:mm:ss)";
            else if (Regex.IsMatch(s, @"^[A-Za-z]{3}\s+\d{1,2}\s+\d{2}:\d{2}:\d{2}$")) reason = "年が含まれないため日時を特定できません";
            else if (Regex.IsMatch(s, @"^\d{1,2}:\d{2}(:\d{2})?")) reason = "日付が含まれないため日時を特定できません";
            else reason = "日時として解釈できません";
            return false;
        }

        private static int IntOf(Match m, string g)
        {
            Group x = m.Groups[g];
            return x.Success && x.Length > 0 ? int.Parse(x.Value, CultureInfo.InvariantCulture) : 0;
        }

        private bool Finish(long local, string zone, out long utcTicks, out TsKind kind, out string reason)
        {
            reason = null;
            if (string.IsNullOrEmpty(zone)) { kind = TsKind.WithoutZone; return LocalToUtc(local, out utcTicks, out reason); }
            long off;
            kind = TsKind.WithZone;
            if (!TryZone(zone, 0, out off)) { utcTicks = Unknown; reason = "タイムゾーンを解釈できません"; return false; }
            utcTicks = local - off;
            if (utcTicks < 0 || utcTicks > MaxTicks) { utcTicks = Unknown; reason = "日時の範囲を超えています"; return false; }
            return true;
        }

        private bool LocalToUtc(long local, out long utcTicks, out string reason)
        {
            reason = null;
            utcTicks = Unknown;
            if (_fixedOffset)
            {
                long v = local - _baseOffset;
                if (v < 0 || v > MaxTicks) { reason = "日時の範囲を超えています"; return false; }
                utcTicks = v;
                return true;
            }
            // 夏時間のある地域。1 時間単位でオフセットを保持し、切り替えのある時間帯だけ個別に判定する。
            if (local < 0 || local > MaxTicks) { reason = "日時の範囲を超えています"; return false; }
            long hour = local / TimeSpan.TicksPerHour;
            if (hour == _cacheHour) utcTicks = local - _cacheOffset;
            else
            {
                DateTime dt = new DateTime(local, DateTimeKind.Unspecified);
                if (_zone.IsInvalidTime(dt)) { reason = "夏時間への切り替えにより存在しない時刻です (" + _zone.Id + ")"; return false; }
                bool ambiguous = _zone.IsAmbiguousTime(dt);
                if (ambiguous) AmbiguousLocalTimes++;
                long off = ambiguous ? _zone.BaseUtcOffset.Ticks : _zone.GetUtcOffset(dt).Ticks;
                DateTime start = new DateTime(hour * TimeSpan.TicksPerHour, DateTimeKind.Unspecified);
                DateTime end = start.AddTicks(TimeSpan.TicksPerHour - 1);
                if (!ambiguous && !_zone.IsInvalidTime(start) && !_zone.IsInvalidTime(end) && !_zone.IsAmbiguousTime(start) && !_zone.IsAmbiguousTime(end)
                    && _zone.GetUtcOffset(start).Ticks == off && _zone.GetUtcOffset(end).Ticks == off)
                {
                    _cacheHour = hour;
                    _cacheOffset = off;
                }
                utcTicks = local - off;
            }
            if (utcTicks < 0 || utcTicks > MaxTicks) { utcTicks = Unknown; reason = "日時の範囲を超えています"; return false; }
            return true;
        }
    }

    /// <summary>UTC Ticks から表示タイムゾーンへの変換と書式化。スレッドごとに生成する。</summary>
    public sealed class DisplayClock
    {
        private readonly TimeZoneInfo _zone;
        private readonly bool _fixed;
        private readonly long _base;
        private long _hour = long.MinValue;
        private long _off;

        public DisplayClock(TimeZoneInfo zone)
        {
            _zone = zone ?? TimeZoneInfo.Utc;
            _fixed = !_zone.SupportsDaylightSavingTime && _zone.GetAdjustmentRules().Length == 0;
            _base = _zone.BaseUtcOffset.Ticks;
        }

        public TimeZoneInfo Zone { get { return _zone; } }

        public long OffsetAt(long utcTicks)
        {
            if (_fixed) return _base;
            utcTicks = Math.Max(0, Math.Min(utcTicks, DateTime.MaxValue.Ticks));
            // 15 分単位でキャッシュする。切り替えの瞬間をまたぐ枠は、先に見た側のオフセットを
            // 反対側へ流用すると現地時刻が 1 時間ずれるため、枠の両端が同じときだけ覚える。
            long quantum = TimeSpan.TicksPerMinute * 15;
            long q = utcTicks / quantum;
            if (q == _hour) return _off;
            long start = q * quantum;
            long end = start + quantum - 1;
            if (end > DateTime.MaxValue.Ticks) end = DateTime.MaxValue.Ticks;
            long offStart = _zone.GetUtcOffset(new DateTime(start, DateTimeKind.Utc)).Ticks;
            long offEnd = _zone.GetUtcOffset(new DateTime(end, DateTimeKind.Utc)).Ticks;
            if (offStart == offEnd)
            {
                _hour = q;
                _off = offStart;
                return offStart;
            }
            _hour = long.MinValue;
            return _zone.GetUtcOffset(new DateTime(utcTicks, DateTimeKind.Utc)).Ticks;
        }

        public long ToLocalTicks(long utcTicks) { return utcTicks + OffsetAt(utcTicks); }

        public DateTime ToLocal(long utcTicks)
        {
            long t = ToLocalTicks(utcTicks);
            if (t < 0) t = 0;
            if (t > DateTime.MaxValue.Ticks) t = DateTime.MaxValue.Ticks;
            return new DateTime(t, DateTimeKind.Unspecified);
        }

        public string Format(long utcTicks)
        {
            if (utcTicks == TimestampParser.Unknown) return "";
            return ToLocal(utcTicks).ToString("yyyy/MM/dd HH:mm:ss.fff", CultureInfo.InvariantCulture);
        }

        public string Format(long utcTicks, string format)
        {
            if (utcTicks == TimestampParser.Unknown) return "";
            return ToLocal(utcTicks).ToString(format, CultureInfo.InvariantCulture);
        }

        /// <summary>表示タイムゾーンの「区切りのよい時刻」にそろえた集計区間の開始 (UTC)。</summary>
        public long BucketStart(long utcTicks, long intervalTicks)
        {
            long off = OffsetAt(utcTicks);
            long local = utcTicks + off;
            long start = local - (local % intervalTicks) - off;
            // 区間内で夏時間が切り替わる場合、ログ時点のオフセットでは現地の区切りからずれる。
            // 同じ時刻が 2 回現れる場合は、ログと同じオフセットの区間を優先する。
            if (!_fixed && start >= 0)
            {
                long correction = off - OffsetAt(start);
                long adjusted = start + correction;
                if (correction != 0 && adjusted >= 0 && adjusted <= utcTicks && ToLocalTicks(adjusted) == start + off)
                    return adjusted;
            }
            return start;
        }

        public static string OffsetLabel(TimeZoneInfo zone)
        {
            TimeSpan b = zone.BaseUtcOffset;
            string s = "UTC" + (b < TimeSpan.Zero ? "-" : "+") + b.ToString("hh\\:mm", CultureInfo.InvariantCulture);
            return zone.SupportsDaylightSavingTime ? s + " (夏時間あり)" : s;
        }

        public static string Label(TimeZoneInfo zone)
        {
            if (zone.Id == "Tokyo Standard Time") return "JST (UTC+09:00)";
            if (zone.Id == "UTC") return "UTC";
            return zone.Id + " (" + OffsetLabel(zone) + ")";
        }
    }
}
