using System;
using System.Data.SQLite;

namespace PartyLedger.Data
{
    internal static class SqlExtensions
    {
        public static SQLiteCommand Param(this SQLiteCommand cmd, string name, object value)
        {
            cmd.Parameters.AddWithValue(name, value ?? DBNull.Value);
            return cmd;
        }

        public static string Str(this SQLiteDataReader rd, string column)
        {
            int i = rd.GetOrdinal(column);
            return rd.IsDBNull(i) ? null : rd.GetString(i);
        }

        public static long Long(this SQLiteDataReader rd, string column)
        {
            int i = rd.GetOrdinal(column);
            return rd.IsDBNull(i) ? 0L : Convert.ToInt64(rd.GetValue(i));
        }

        public static int Int(this SQLiteDataReader rd, string column)
        {
            int i = rd.GetOrdinal(column);
            return rd.IsDBNull(i) ? 0 : Convert.ToInt32(rd.GetValue(i));
        }
    }
}
