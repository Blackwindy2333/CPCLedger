using System;
using System.Data.SQLite;
using System.IO;
using System.Reflection;
using System.Text;

namespace PartyLedger.Core
{
    public static class DatabaseInitializer
    {
        public const int CurrentSchemaVersion = 1;

        public static void EnsureCreated(DbContext db = null)
        {
            db = db ?? new DbContext();
            AppPaths.EnsureDirectories();
            bool existed = File.Exists(AppPaths.DbFile);
            using (var conn = db.Open())
            {
                long version;
                using (var cmd = conn.CreateCommand())
                {
                    cmd.CommandText = "PRAGMA user_version;";
                    version = Convert.ToInt64(cmd.ExecuteScalar());
                }
                if (version > CurrentSchemaVersion)
                    throw new BusinessException(string.Format("数据库版本({0})高于本程序支持的版本({1})，请使用更新版本的软件打开。", version, CurrentSchemaVersion));
                if (version == 0)
                {
                    if (existed)
                    {
                        using (var cmd = conn.CreateCommand())
                        {
                            cmd.CommandText = "SELECT COUNT(*) FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%';";
                            if (Convert.ToInt64(cmd.ExecuteScalar()) > 0)
                                throw new BusinessException("数据库文件已存在数据表但缺少版本信息，拒绝覆盖。请先备份并联系管理员。");
                        }
                    }
                    string script = LoadInitScript();
                    db.ExecuteInTransaction(delegate(SQLiteConnection c, SQLiteTransaction tx)
                    {
                        using (var cmd = new SQLiteCommand(script, c, tx) { CommandTimeout = 120 })
                            cmd.ExecuteNonQuery();
                        using (var cmd = new SQLiteCommand("PRAGMA user_version = " + CurrentSchemaVersion + ";", c, tx))
                            cmd.ExecuteNonQuery();
                    });
                    Logger.Info("数据库初始化完成，user_version=" + CurrentSchemaVersion);
                }
            }
        }

        private static string LoadInitScript()
        {
            var asm = Assembly.GetExecutingAssembly();
            foreach (string res in asm.GetManifestResourceNames())
            {
                if (!res.EndsWith(".V1__init.sql", StringComparison.OrdinalIgnoreCase)) continue;
                using (var stream = asm.GetManifestResourceStream(res))
                using (var reader = new StreamReader(stream, Encoding.UTF8, true))
                    return reader.ReadToEnd();
            }
            throw new InvalidOperationException("程序集中未找到内嵌数据库脚本 V1__init.sql。");
        }
    }
}
