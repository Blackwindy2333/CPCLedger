using System;
using System.Globalization;

namespace PartyLedger.Utils
{
    public static class DateHelper
    {
        public const string DateFmt = "yyyy-MM-dd";
        public const string MinuteFmt = "yyyy-MM-dd HH:mm";
        public const string MonthFmt = "yyyy-MM";
        public const string TimeFmt = "yyyy-MM-dd HH:mm:ss";

        public static string ToDb(DateTime d) { return d.ToString(DateFmt, CultureInfo.InvariantCulture); }
        public static string ToDb(DateTime? d) { return d.HasValue ? ToDb(d.Value) : null; }
        public static string ToMinuteDb(DateTime d) { return d.ToString(MinuteFmt, CultureInfo.InvariantCulture); }
        public static string ToMinuteDb(DateTime? d) { return d.HasValue ? ToMinuteDb(d.Value) : null; }
        public static string ToMonthDb(DateTime d) { return d.ToString(MonthFmt, CultureInfo.InvariantCulture); }
        public static string NowStamp() { return DateTime.Now.ToString(TimeFmt, CultureInfo.InvariantCulture); }
        public static DateTime Parse(string s) { return DateTime.ParseExact(s, DateFmt, CultureInfo.InvariantCulture); }
        public static DateTime? ParseNullable(string s) { return string.IsNullOrWhiteSpace(s) ? (DateTime?)null : Parse(s); }
        public static DateTime ParseMinute(string s) { return DateTime.ParseExact(s, MinuteFmt, CultureInfo.InvariantCulture); }
        public static DateTime? ParseMinuteNullable(string s) { return string.IsNullOrWhiteSpace(s) ? (DateTime?)null : ParseMinute(s); }
        public static bool IsValidMonth(string s)
        {
            DateTime d;
            return !string.IsNullOrEmpty(s) && s.Length == 7 &&
                   DateTime.TryParseExact(s, MonthFmt, CultureInfo.InvariantCulture, DateTimeStyles.None, out d);
        }
        public static DateTime MonthStart(string ym) { return ParseMinute(ym + "-01 00:00"); }
        public static string AddMonths(string ym, int n) { return ToMonthDb(MonthStart(ym).AddMonths(n)); }
        public static DateTime AddMonths(DateTime d, int n) { return d.AddMonths(n); }
        public static string Display(DateTime d) { return ToDb(d); }
        public static string Display(DateTime? d) { return d.HasValue ? Display(d.Value) : ""; }

        public static bool TryParseFlexible(string input, out DateTime value)
        {
            value = DateTime.MinValue;
            if (string.IsNullOrWhiteSpace(input)) return false;
            string s = input.Trim();
            string[] formats = {
                "yyyy-MM-dd", "yyyy-M-d", "yyyy/MM/dd", "yyyy/M/d", "yyyy.MM.dd", "yyyy.M.d",
                "yyyy年M月d日", "yyyy年MM月dd日", "yyyyMMdd", "yyyy-MM-dd HH:mm:ss", "yyyy-MM-dd HH:mm",
                "yyyy/M/d HH:mm:ss", "yyyy/M/d HH:mm", "yyyy-M-d HH:mm:ss", "yyyy-M-d HH:mm"
            };
            if (DateTime.TryParseExact(s, formats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out value)) return true;
            return DateTime.TryParse(s, CultureInfo.GetCultureInfo("zh-CN"), DateTimeStyles.AllowWhiteSpaces, out value);
        }

        public static string FormatCnPeriod(DateTime start, DateTime? end = null)
        {
            string head = start.ToString("yyyy年M月d日 H时mm分", CultureInfo.InvariantCulture);
            if (!end.HasValue) return head;
            if (end.Value.Date == start.Date)
                return head + " 至 " + end.Value.ToString("H时mm分", CultureInfo.InvariantCulture);
            return head + " 至 " + end.Value.ToString("yyyy年M月d日 H时mm分", CultureInfo.InvariantCulture);
        }
    }
}
