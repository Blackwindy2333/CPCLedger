using System;
using System.Data.SQLite;
using System.Globalization;
using PartyLedger.Utils;

namespace PartyLedger.Data
{
    /// <summary>
    /// 仓储层共用的 SQLite 读取 / 写参小工具。
    /// 仅新增辅助，不改变 SqlExtensions 的既有行为。
    /// </summary>
    internal static class RepoHelper
    {
        // ---------- 按列名读取（列不存在时直接抛 IndexOutOfRange，便于尽早发现 SQL 与模型不一致） ----------

        public static string GetStr(SQLiteDataReader r, string col)
        {
            int i = r.GetOrdinal(col);
            return r.IsDBNull(i) ? null : Convert.ToString(r.GetValue(i), CultureInfo.InvariantCulture);
        }

        public static string GetStrNonNull(SQLiteDataReader r, string col)
        {
            string s = GetStr(r, col);
            return s ?? "";
        }

        public static long GetLong(SQLiteDataReader r, string col)
        {
            int i = r.GetOrdinal(col);
            return r.IsDBNull(i) ? 0L : Convert.ToInt64(r.GetValue(i), CultureInfo.InvariantCulture);
        }

        public static long? GetLongN(SQLiteDataReader r, string col)
        {
            int i = r.GetOrdinal(col);
            return r.IsDBNull(i) ? (long?)null : Convert.ToInt64(r.GetValue(i), CultureInfo.InvariantCulture);
        }

        public static int GetInt(SQLiteDataReader r, string col)
        {
            int i = r.GetOrdinal(col);
            return r.IsDBNull(i) ? 0 : Convert.ToInt32(r.GetValue(i), CultureInfo.InvariantCulture);
        }

        public static int? GetIntN(SQLiteDataReader r, string col)
        {
            int i = r.GetOrdinal(col);
            return r.IsDBNull(i) ? (int?)null : Convert.ToInt32(r.GetValue(i), CultureInfo.InvariantCulture);
        }

        public static bool GetBool(SQLiteDataReader r, string col)
        {
            return GetInt(r, col) != 0;
        }

        public static decimal GetDec(SQLiteDataReader r, string col)
        {
            return MoneyHelper.FromDb(GetValue(r, col));
        }

        public static decimal? GetDecN(SQLiteDataReader r, string col)
        {
            return MoneyHelper.FromDbNullable(GetValue(r, col));
        }

        private static object GetValue(SQLiteDataReader r, string col)
        {
            int i = r.GetOrdinal(col);
            return r.IsDBNull(i) ? null : r.GetValue(i);
        }

        /// <summary>yyyy-MM-dd → DateTime。</summary>
        public static DateTime GetDate(SQLiteDataReader r, string col)
        {
            return DateHelper.Parse(GetStr(r, col));
        }

        public static DateTime? GetDateN(SQLiteDataReader r, string col)
        {
            return DateHelper.ParseNullable(GetStr(r, col));
        }

        /// <summary>yyyy-MM-dd HH:mm → DateTime。</summary>
        public static DateTime GetMin(SQLiteDataReader r, string col)
        {
            return DateHelper.ParseMinute(GetStr(r, col));
        }

        public static DateTime? GetMinN(SQLiteDataReader r, string col)
        {
            return DateHelper.ParseMinuteNullable(GetStr(r, col));
        }

        // ---------- 字符串 / 参数 / 异常 小工具 ----------

        /// <summary>Trim；null → ""。用于普通单行文本字段。</summary>
        public static string TrimToEmpty(string s)
        {
            return s == null ? "" : s.Trim();
        }

        /// <summary>Trim；null / 空白 → null。用于可空文本字段。</summary>
        public static string NullIfBlank(string s)
        {
            if (s == null) return null;
            string t = s.Trim();
            return t.Length == 0 ? null : t;
        }

        /// <summary>把用户关键字转成 SQL LIKE 的“包含”模式（配合 ESCAPE '\' 使用，转义 % _ \）。</summary>
        public static string LikeContains(string raw)
        {
            string s = raw ?? "";
            s = s.Replace("\\", "\\\\").Replace("%", "\\%").Replace("_", "\\_");
            return "%" + s + "%";
        }

        public static string Now()
        {
            return DateHelper.NowStamp();
        }

        public static long LastInsertRowId(SQLiteConnection conn, SQLiteTransaction tx)
        {
            using (var cmd = new SQLiteCommand("SELECT last_insert_rowid();", conn, tx))
            {
                object v = cmd.ExecuteScalar();
                return v == null || v == DBNull.Value ? 0L : Convert.ToInt64(v, CultureInfo.InvariantCulture);
            }
        }

        /// <summary>判断 SQLiteException 是否为指定表.列（或表.列列表，可用于复合唯一索引前缀）上的 UNIQUE 违反。</summary>
        public static bool IsUniqueViolation(SQLiteException ex, string tableDotColumnPrefix)
        {
            if (ex == null || string.IsNullOrEmpty(ex.Message)) return false;
            return ex.Message.IndexOf("UNIQUE constraint failed: " + tableDotColumnPrefix, StringComparison.Ordinal) >= 0;
        }

        /// <summary>当前行数（同一连接/事务内）。</summary>
        public static int Count(SQLiteConnection conn, SQLiteTransaction tx, string sql, string paramName, object value)
        {
            using (var cmd = new SQLiteCommand(sql, conn, tx))
            {
                cmd.Param(paramName, value);
                object v = cmd.ExecuteScalar();
                return v == null || v == DBNull.Value ? 0 : Convert.ToInt32(v, CultureInfo.InvariantCulture);
            }
        }
    }
}
