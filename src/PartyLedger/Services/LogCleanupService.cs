using System;
using System.IO;
using System.Linq;
using PartyLedger.Core;

namespace PartyLedger.Services
{
    public class LogCleanupResult
    {
        public int DeletedFiles { get; set; }
        public long DeletedBytes { get; set; }
        public long RemainingBytes { get; set; }
    }

    /// <summary>
    /// 日志清理（实现计划 §10.3）：只清理 LogsDir 顶层的 *.log；按最后写入时间从旧到新删除，
    /// 直到日志总量不超过上限 LogMaxTotalBytes（默认 32MB = 33554432 字节）。
    /// 被占用/无权限删除的文件记 Warn 并跳过，继续删下一个；最后写一条 Info 汇总（删除个数、释放字节数、剩余字节数）。
    /// </summary>
    public class LogCleanupService
    {
        public const string LogMaxTotalBytesKey = "LogMaxTotalBytes";
        public const long DefaultMaxTotalBytes = 33554432L;

        /// <summary>按给定上限清理日志；maxTotalBytes &lt;= 0 时回退默认上限 33554432。返回删除统计；任何异常都不外抛。</summary>
        public static LogCleanupResult Cleanup(long maxTotalBytes, string logsDir = null)
        {
            var result = new LogCleanupResult();
            if (maxTotalBytes <= 0) maxTotalBytes = DefaultMaxTotalBytes;
            string dir = logsDir ?? AppPaths.LogsDir;
            if (!Directory.Exists(dir)) return result;

            FileInfo[] files;
            try
            {
                files = new DirectoryInfo(dir).GetFiles("*.log", SearchOption.TopDirectoryOnly)
                    .OrderBy(f => f.LastWriteTimeUtc)
                    .ThenBy(f => f.Name, StringComparer.Ordinal)
                    .ToArray();
            }
            catch (Exception ex)
            {
                Logger.Warn("日志清理：枚举日志目录失败：" + ex.Message);
                return result;
            }

            long total = 0;
            foreach (var f in files)
            {
                try { total += f.Length; }
                catch { }
            }

            if (total <= maxTotalBytes)
            {
                result.RemainingBytes = total;
                return result;
            }

            long tracked = total;
            for (int i = 0; i < files.Length && tracked > maxTotalBytes; i++)
            {
                var f = files[i];
                string name = f.Name;
                long len;
                try
                {
                    len = f.Length;
                    f.Delete();
                }
                catch (IOException ex)
                {
                    Logger.Warn("日志清理：跳过被占用的日志 " + name + "：" + ex.Message);
                    continue;
                }
                catch (UnauthorizedAccessException ex)
                {
                    Logger.Warn("日志清理：跳过无权限删除的日志 " + name + "：" + ex.Message);
                    continue;
                }
                catch (Exception ex)
                {
                    Logger.Warn("日志清理：删除 " + name + " 失败：" + ex.Message);
                    continue;
                }
                tracked -= len;
                result.DeletedFiles++;
                result.DeletedBytes += len;
                Logger.Info("日志清理：已删除最旧日志 " + name + "（" + len + " 字节）");
            }

            // 以磁盘上的实际情况为准重新统计剩余字节（期间可能有新日志写入或文件被其它程序删除）
            long remaining = -1;
            try
            {
                remaining = new DirectoryInfo(dir).GetFiles("*.log", SearchOption.TopDirectoryOnly)
                    .Sum(f => { try { return f.Length; } catch { return 0L; } });
            }
            catch (Exception ex)
            {
                Logger.Warn("日志清理：重新统计剩余日志失败：" + ex.Message);
            }
            result.RemainingBytes = remaining >= 0 ? remaining : tracked;

            Logger.Info("日志清理完成：删除 " + result.DeletedFiles + " 个日志文件，释放 " + result.DeletedBytes +
                        " 字节，剩余 " + result.RemainingBytes + " 字节（上限 " + maxTotalBytes + " 字节）。");
            if (result.RemainingBytes > maxTotalBytes)
                Logger.Warn("日志清理后日志总量仍超出上限（部分文件被占用或无权限删除），剩余 " + result.RemainingBytes +
                            " 字节，上限 " + maxTotalBytes + " 字节。");
            return result;
        }

        /// <summary>从设置读取 LogMaxTotalBytes（缺失/非法/读取失败时用默认 33554432；&lt;= 0 也回退默认）后清理。</summary>
        public static LogCleanupResult Cleanup(SettingsService settings, string logsDir = null)
        {
            long max = DefaultMaxTotalBytes;
            if (settings != null)
            {
                try
                {
                    max = settings.GetLong(LogMaxTotalBytesKey, DefaultMaxTotalBytes);
                }
                catch (Exception ex)
                {
                    Logger.Warn("日志清理：读取日志总量上限失败，使用默认值 " + DefaultMaxTotalBytes + "：" + ex.Message);
                    max = DefaultMaxTotalBytes;
                }
            }
            if (max <= 0) max = DefaultMaxTotalBytes;
            return Cleanup(max, logsDir);
        }
    }
}
