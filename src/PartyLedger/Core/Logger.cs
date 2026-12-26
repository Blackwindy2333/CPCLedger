using System;
using System.Text.RegularExpressions;

namespace PartyLedger.Core
{
    public static class Logger
    {
        private static readonly NLog.Logger _log = NLog.LogManager.GetLogger("PartyLedger");
        private static readonly Regex IdCardPattern = new Regex(@"\b\d{17}[\dXx]\b", RegexOptions.Compiled);

        public static string MaskSensitive(string text)
        {
            if (string.IsNullOrEmpty(text)) return text;
            return IdCardPattern.Replace(text, delegate(Match m) { return MaskId(m.Value); });
        }

        private static string MaskId(string id)
        {
            if (string.IsNullOrEmpty(id) || id.Length < 9) return id;
            return id.Substring(0, 4) + new string('*', id.Length - 8) + id.Substring(id.Length - 4, 4);
        }

        public static void Info(string msg) { _log.Info(MaskSensitive(msg)); }
        public static void Warn(string msg) { _log.Warn(MaskSensitive(msg)); }

        public static void Error(Exception ex, string msg)
        {
            string full = MaskSensitive(msg) + " | EXCEPTION: " + (ex == null ? "(null)" : MaskSensitive(ex.ToString()));
            _log.Error(full);
        }

        public static void Fatal(Exception ex, string msg)
        {
            string full = MaskSensitive(msg) + " | EXCEPTION: " + (ex == null ? "(null)" : MaskSensitive(ex.ToString()));
            _log.Fatal(full);
        }

        public static void LogStartupInfo()
        {
            _log.Info("====================================================");
            _log.Info("党员台账管理系统启动");
            _log.Info("OS      = " + Environment.OSVersion.VersionString);
            _log.Info("CLR     = " + Environment.Version);
            _log.Info("Target  = .NETFramework,Version=v4.8");
            _log.Info("64bit进程 = " + Environment.Is64BitProcess);
            _log.Info("64bit系统 = " + Environment.Is64BitOperatingSystem);
            _log.Info("BaseDir = " + AppPaths.BaseDir);
            _log.Info("====================================================");
        }
    }
}
