using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Globalization;
using PartyLedger.Data;

namespace PartyLedger.Core
{
    public class SettingsService
    {
        private readonly DbContext _db;
        public SettingsService(DbContext db = null) { _db = db ?? new DbContext(); }

        public string GetString(string key, string defaultValue = "")
        {
            using (var conn = _db.Open())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = "SELECT Value FROM AppSetting WHERE Key=@k;";
                cmd.Param("@k", key);
                object v = cmd.ExecuteScalar();
                return v == null || v == DBNull.Value ? defaultValue : Convert.ToString(v, CultureInfo.InvariantCulture);
            }
        }

        public int GetInt(string key, int defaultValue)
        {
            int v;
            return int.TryParse(GetString(key, ""), NumberStyles.Integer, CultureInfo.InvariantCulture, out v) ? v : defaultValue;
        }

        public long GetLong(string key, long defaultValue)
        {
            long v;
            return long.TryParse(GetString(key, ""), NumberStyles.Integer, CultureInfo.InvariantCulture, out v) ? v : defaultValue;
        }

        public decimal GetDecimal(string key, decimal defaultValue)
        {
            decimal v;
            return decimal.TryParse(GetString(key, ""), NumberStyles.Number, CultureInfo.InvariantCulture, out v) ? v : defaultValue;
        }

        public bool GetBool(string key, bool defaultValue)
        {
            string s = GetString(key, "");
            if (s == "1" || string.Equals(s, "true", StringComparison.OrdinalIgnoreCase)) return true;
            if (s == "0" || string.Equals(s, "false", StringComparison.OrdinalIgnoreCase)) return false;
            return defaultValue;
        }

        public void Set(string key, string value)
        {
            using (var conn = _db.Open())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = "INSERT INTO AppSetting(Key,Value) VALUES(@k,@v) ON CONFLICT(Key) DO UPDATE SET Value=excluded.Value;";
                cmd.Param("@k", key).Param("@v", value ?? "");
                cmd.ExecuteNonQuery();
            }
        }

        public void SetMany(IEnumerable<KeyValuePair<string, string>> values)
        {
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                foreach (var kv in values)
                {
                    using (var cmd = conn.CreateCommand())
                    {
                        cmd.Transaction = tx;
                        cmd.CommandText = "INSERT INTO AppSetting(Key,Value) VALUES(@k,@v) ON CONFLICT(Key) DO UPDATE SET Value=excluded.Value;";
                        cmd.Param("@k", kv.Key).Param("@v", kv.Value ?? "");
                        cmd.ExecuteNonQuery();
                    }
                }
            });
        }

        public Dictionary<string, string> GetAll()
        {
            var result = new Dictionary<string, string>(StringComparer.Ordinal);
            using (var conn = _db.Open())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = "SELECT Key,Value FROM AppSetting;";
                using (var rd = cmd.ExecuteReader())
                    while (rd.Read()) result[rd.GetString(0)] = rd.IsDBNull(1) ? "" : rd.GetString(1);
            }
            return result;
        }
    }
}
