using System;
using System.IO;

namespace PartyLedger.Core
{
    public static class AppPaths
    {
        private static string _overrideBaseDir;

        public static string BaseDir
        {
            get { return _overrideBaseDir ?? AppDomain.CurrentDomain.BaseDirectory; }
        }

        public static void OverrideBaseDirectoryForTests(string baseDir)
        {
            _overrideBaseDir = string.IsNullOrEmpty(baseDir) ? null : Path.GetFullPath(baseDir);
        }

        public static string DataDir { get { return Path.Combine(BaseDir, "Data"); } }
        public static string BackupDir { get { return Path.Combine(BaseDir, "Backup"); } }
        public static string LogsDir { get { return Path.Combine(BaseDir, "Logs"); } }
        public static string ExportDir { get { return Path.Combine(BaseDir, "Export"); } }
        public static string DbFile { get { return Path.Combine(DataDir, "party.db"); } }
        /// <summary>与 DbFile 等价的兼容别名。</summary>
        public static string DatabaseFile { get { return DbFile; } }

        public static void EnsureDirectories()
        {
            foreach (var d in new[] { DataDir, BackupDir, LogsDir, ExportDir })
            {
                if (!Directory.Exists(d)) Directory.CreateDirectory(d);
            }
        }
    }
}
