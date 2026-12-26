using System;
using System.Globalization;

namespace PartyLedger.Utils
{
    public static class MoneyHelper
    {
        public static decimal FromDb(object v)
        {
            return v == null || v == DBNull.Value ? 0m : Convert.ToDecimal(v, CultureInfo.InvariantCulture);
        }
        public static decimal? FromDbNullable(object v)
        {
            return v == null || v == DBNull.Value ? (decimal?)null : Convert.ToDecimal(v, CultureInfo.InvariantCulture);
        }
        public static int? GetIntNullable(object v)
        {
            return v == null || v == DBNull.Value ? (int?)null : Convert.ToInt32(v, CultureInfo.InvariantCulture);
        }
        public static double ToDbExact(decimal value) { return (double)value; }
        public static object ToDbExactNullable(decimal? value) { return value.HasValue ? (object)(double)value.Value : DBNull.Value; }
        // v2.0 党费金额手工录入、不舍入：不能使用 "0.##"（.NET 自定义格式会四舍五入到两位小数）。
        // 自定义 0.############... 只去掉无效尾零，保留输入的小数位精度（如 12.345 显示为 12.345）。
        public static string FormatDues(decimal v) { return v.ToString("0.############################", CultureInfo.InvariantCulture); }
        public static string FormatDuesNullable(decimal? v) { return v.HasValue ? FormatDues(v.Value) : ""; }
        public static string FormatMoney2(decimal v) { return v.ToString("0.00", CultureInfo.InvariantCulture); }
        public static string Percent(decimal ratio) { return (ratio * 100m).ToString("0.0", CultureInfo.InvariantCulture) + "%"; }

        public static bool TryParseDuesAmountInput(string raw, out bool isSlash, out decimal? amount, out string error)
        {
            isSlash = false; amount = null; error = null;
            string s = (raw ?? "").Trim();
            if (s == "/" || s == "／") { isSlash = true; return true; }
            if (s.Length == 0) return true;
            string norm = s.Replace("，", "").Replace(",", "").Replace("元", "").Replace(" ", "");
            decimal val;
            if (!decimal.TryParse(norm, NumberStyles.Number, CultureInfo.InvariantCulture, out val))
            {
                error = string.Format("缴费金额「{0}」不是有效数字（如需设置空缺请输入 /）", raw);
                return false;
            }
            if (val < 0m)
            {
                error = string.Format("缴费金额「{0}」不能为负数。", raw);
                return false;
            }
            amount = val;
            return true;
        }

        public static bool TryParseFundAmount(string input, out decimal value, out string error)
        {
            value = 0m; error = null;
            string s = (input ?? "").Trim().Replace("，", "").Replace(",", "").Replace("￥", "").Replace("¥", "").Replace("元", "").Replace(" ", "");
            decimal val;
            if (!decimal.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out val) || val <= 0m)
            {
                error = "收支金额必须是大于 0 的数字。";
                return false;
            }
            if (Math.Round(val, 2, MidpointRounding.AwayFromZero) != val)
            {
                error = string.Format("收支金额最多支持两位小数（角、分），当前输入为「{0}」。", input);
                return false;
            }
            value = val;
            return true;
        }
    }
}
