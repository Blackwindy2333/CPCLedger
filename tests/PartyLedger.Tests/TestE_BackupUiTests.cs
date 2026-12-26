using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Services;
using Xunit;

namespace PartyLedger.Tests
{
    /// <summary>
    /// E 组（计划 §14.2 第 50–56 条）：备份恢复往返与重启回调、损坏/高版本备份拒绝、
    /// 自动备份保留边界、日志脱敏与清理、启动密码流程、配置与源码红线守卫、STA UI 冒烟。
    /// </summary>
    public class TestE_BackupUiTests
    {
        private static readonly string[] ForbiddenLegacyTables = new string[]
        {
            "OrgTransfer", "PartyGroup", "DuesBaseHistory", "DuesMonth",
            "DuesPayment", "DuesAllocation", "DuesRemit", "ActivityAttachment"
        };

        private static readonly string[] RequiredBusinessTables = new string[]
        {
            "Member", "DuesRecord", "AttendanceExemption", "ActivityTypeDict", "Activity",
            "ActivityAttendee", "DemocraticReview", "FundCategory", "FundTransaction", "AppSetting"
        };

        private static void AssertBytesEqual(byte[] expected, byte[] actual, string message)
        {
            Assert.True(expected != null && actual != null, message + "（字节数组为 null）");
            if (expected.Length != actual.Length)
                Assert.True(false, message + "（长度不同：期望 " + expected.Length + "，实际 " + actual.Length + "）");
            for (int i = 0; i < expected.Length; i++)
            {
                if (expected[i] != actual[i])
                    Assert.True(false, message + "（首个不同字节在偏移 " + i + "：期望 " + expected[i] + "，实际 " + actual[i] + "）");
            }
        }

        private static void WriteSizedFile(string path, long sizeBytes)
        {
            using (var fs = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.Read))
            {
                fs.SetLength(sizeBytes);
            }
        }

        /// <summary>从测试输出目录（...\tests\PartyLedger.Tests\bin\Debug\net48\）向上找仓库根目录。</summary>
        private static string FindRepoRoot()
        {
            var dir = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory);
            while (dir != null)
            {
                if (Directory.Exists(Path.Combine(dir.FullName, "src", "PartyLedger")) &&
                    Directory.Exists(Path.Combine(dir.FullName, "tests", "PartyLedger.Tests")))
                    return dir.FullName;
                dir = dir.Parent;
            }
            throw new InvalidOperationException("找不到仓库根目录（起点：" + AppDomain.CurrentDomain.BaseDirectory + "）");
        }

        // ==================================================================
        // T50 备份恢复往返与重启回调
        // ==================================================================
        [Fact]
        public void T50_BackupRestoreRoundTrip_AndRestartCallback()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                long idA = ms.Save(new Member { Name = "备份张三", IdCard = "330101199001010011", JoinDate = new DateTime(2019, 6, 1) });
                long idB = ms.Save(new Member { Name = "备份李四", IdCard = "330101199001010022", JoinDate = new DateTime(2020, 3, 15) });
                Assert.True(idA > 0 && idB > 0);

                int restartCount = 0;
                var svc = new BackupService(env.Db);
                svc.RestartAction = delegate { restartCount++; };
                svc.Initialize();
                Assert.True(Directory.Exists(svc.GetBackupDir()));
                Assert.Equal(Path.Combine(env.TempDir, "Backup"), Path.GetFullPath(svc.GetBackupDir()));
                Assert.False(svc.PendingRestart);

                // ---- 手动备份 ----
                string backupPath = svc.CreateManualBackup();
                Assert.True(File.Exists(backupPath), "手动备份未生成文件：" + backupPath);
                Assert.Equal(Path.GetFullPath(svc.GetBackupDir()), Path.GetFullPath(Path.GetDirectoryName(backupPath)));
                Assert.Matches(@"^manual_\d{8}_\d{6}(_\d+)?\.db$", Path.GetFileName(backupPath));
                var backupInfo = new FileInfo(backupPath);
                Assert.True(backupInfo.Length > 0, "备份文件不应为空");
                byte[] backupBytes = File.ReadAllBytes(backupPath);

                // ListBackups / ValidateSqliteFile 基本行为
                var listed = svc.ListBackups();
                Assert.Contains(listed, b => string.Equals(b.FilePath, Path.GetFullPath(backupPath), StringComparison.OrdinalIgnoreCase)
                                             && b.Kind == BackupKind.Manual && b.SizeBytes == backupInfo.Length);
                Assert.Single(svc.ListBackups(BackupKind.Manual));
                Assert.Equal(DatabaseInitializer.CurrentSchemaVersion, svc.ValidateSqliteFile(backupPath));

                int baseCount = ms.GetAll(null, "All").Count;
                Assert.Equal(2, baseCount);

                // ---- 备份之后修改、新增数据 ----
                var mb = ms.GetById(idB);
                mb.Name = "备份李四-备份后已改名";
                mb.Phone = "13800000000";
                ms.Save(mb);
                long idC = ms.Save(new Member { Name = "备份王五（备份后新增）", IdCard = "330101199001010033" });
                Assert.True(idC > 0);
                Assert.Equal(baseCount + 1, ms.GetAll(null, "All").Count);
                Assert.Equal("备份李四-备份后已改名", ms.GetById(idB).Name);
                byte[] modifiedDbBytes = File.ReadAllBytes(AppPaths.DbFile);
                byte[] modifiedDbCopy = (byte[])modifiedDbBytes.Clone();

                // ---- 执行恢复（RestartAction 为测试委托，不杀进程）----
                var result = svc.RestoreFromDb(backupPath);

                Assert.NotNull(result);
                Assert.True(result.Success, "恢复应成功：" + result.ErrorMessage);
                Assert.True(result.PendingRestart, "恢复成功后应标记等待重启");
                Assert.True(result.RequiresRestart);
                Assert.True(svc.PendingRestart, "BackupService.PendingRestart 应为 true");
                Assert.Same(result, svc.LastRestoreResult);
                Assert.False(result.RolledBack);
                Assert.True(result.RestartActionInvoked);
                Assert.Null(result.RestartActionError);
                Assert.Equal(1, restartCount); // 测试委托恰好被调用 1 次，进程未被杀掉

                Assert.Equal(Path.GetFullPath(backupPath), result.BackupPath);
                Assert.Equal(Path.GetFileName(backupPath), result.BackupFileName);
                Assert.Equal(backupInfo.Length, result.BackupSizeBytes);
                Assert.Equal(DatabaseInitializer.CurrentSchemaVersion, result.SchemaVersion);
                Assert.True(result.CurrentDbSizeBytes > 0);
                Assert.Equal(new FileInfo(AppPaths.DbFile).Length, result.CurrentDbSizeBytes);
                Assert.False(string.IsNullOrEmpty(result.Message));

                // ---- 恢复前安全备份：Backup 目录非空 safety_beforeRestore_*.db，内容等于恢复前的当前库 ----
                string safetyFile = result.SafetyBackupPath;
                Assert.False(string.IsNullOrEmpty(safetyFile), "恢复前应生成安全备份");
                Assert.Equal(Path.GetFileName(safetyFile), result.SafetyBackupFileName);
                Assert.Equal(Path.GetFullPath(svc.GetBackupDir()), Path.GetFullPath(Path.GetDirectoryName(safetyFile)));
                Assert.Matches(@"^safety_beforeRestore_\d{8}_\d{6}(_\d+)?\.db$", Path.GetFileName(safetyFile));
                var safetyInfo = new FileInfo(safetyFile);
                Assert.True(safetyInfo.Length > 0, "safety 备份不应为空");
                Assert.Equal(safetyInfo.Length, result.SafetyBackupSizeBytes);
                Assert.Equal(modifiedDbCopy.Length, safetyInfo.Length);
                AssertBytesEqual(modifiedDbCopy, File.ReadAllBytes(safetyFile), "safety 备份内容应等于恢复前的当前库（修改后的数据）");
                Assert.Single(Directory.GetFiles(svc.GetBackupDir(), "safety_beforeRestore_*.db"));

                // 备份目录不产生 zip
                Assert.Empty(Directory.GetFiles(svc.GetBackupDir(), "*.zip", SearchOption.AllDirectories));

                // ---- 当前库字节应等于所选备份文件 ----
                AssertBytesEqual(backupBytes, File.ReadAllBytes(AppPaths.DbFile), "恢复后 party.db 应等于所选备份文件内容");

                // ---- 数据库内容恢复到备份时点 ----
                var msAfter = new MemberService(env.Db);
                var after = msAfter.GetAll(null, "All");
                Assert.Equal(baseCount, after.Count);
                Assert.NotNull(msAfter.GetById(idA));
                Assert.Equal("备份张三", msAfter.GetById(idA).Name);
                Assert.Equal("备份李四", msAfter.GetById(idB).Name);
                Assert.True(string.IsNullOrEmpty(msAfter.GetById(idB).Phone), "备份后修改的电话应被回滚");
                Assert.Null(msAfter.GetById(idC));
                Assert.False(after.Any(m => m.Name != null && m.Name.Contains("备份王五")));
                Assert.Equal(DatabaseInitializer.CurrentSchemaVersion, svc.ValidateSqliteFile(AppPaths.DbFile));
            }
        }

        // ==================================================================
        // T51 损坏与高版本备份拒绝（原库字节不变）
        // ==================================================================
        [Fact]
        public void T51_CorruptAndFutureSchemaBackups_AreRejected_AndCurrentDbUntouched()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                long idA = ms.Save(new Member { Name = "原始党员", IdCard = "330101199001010044" });
                Assert.True(idA > 0);

                int restartCount = 0;
                var svc = new BackupService(env.Db);
                svc.RestartAction = delegate { restartCount++; };
                svc.Initialize();
                string good = svc.CreateManualBackup();
                Assert.True(File.Exists(good));
                byte[] goodBytes = File.ReadAllBytes(good);

                string badDir = Path.Combine(env.TempDir, "bad_backups");
                Directory.CreateDirectory(badDir);

                // 1) 伪造非 SQLite 头的文件
                string fake = Path.Combine(badDir, "fake_header.db");
                File.WriteAllText(fake, "This is definitely not a SQLite database. 伪造的非 SQLite 头文件。");

                // 2) 文件头合法但字节被破坏的“损坏字节文件”
                string corrupt = Path.Combine(badDir, "corrupt_bytes.db");
                File.Copy(good, corrupt, true);
                byte[] raw = File.ReadAllBytes(corrupt);
                Assert.True(raw.Length > 2000, "备份文件过小，无法构造字节损坏样本");
                for (int i = 100; i < Math.Min(raw.Length, 1500); i++) raw[i] = (byte)(raw[i] ^ 0xFF);
                File.WriteAllBytes(corrupt, raw);
                string corruptMagic = Encoding.ASCII.GetString(File.ReadAllBytes(corrupt), 0, 15);
                Assert.Equal(BackupValidator.SqliteHeader, corruptMagic); // 头部仍然合法，靠完整性与可读性校验拒绝

                // 3) user_version=99 的合法库（表结构、数据、完整性均正常，仅版本高于本程序支持）
                string future = Path.Combine(badDir, "future_v99.db");
                File.Copy(good, future, true);
                using (var conn = new SQLiteConnection("Data Source=" + future + ";Version=3;Pooling=False;"))
                {
                    conn.Open();
                    using (var cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = "PRAGMA user_version = 99;";
                        cmd.ExecuteNonQuery();
                    }
                }
                // 放开版本上限校验可通过，证明它是结构完整、必需表齐全的合法数据库，仅因版本过高被拒
                Assert.Equal(99L, BackupValidator.ValidateSqliteFile(future, 99));
                Assert.True(File.Exists(good));

                byte[] originalDb = File.ReadAllBytes(AppPaths.DbFile);
                int beforeCount = ms.GetAll(null, "All").Count;

                foreach (string badPath in new string[] { fake, corrupt, future })
                {
                    string label = Path.GetFileName(badPath);
                    var ex1 = Assert.Throws<BusinessException>(() => svc.ValidateSqliteFile(badPath));
                    Assert.False(string.IsNullOrWhiteSpace(ex1.Message), "ValidateSqliteFile 对 " + label + " 应给出可展示的错误消息");

                    var ex2 = Assert.Throws<BusinessException>(() => svc.RestoreFromDb(badPath));
                    Assert.False(string.IsNullOrWhiteSpace(ex2.Message), "RestoreFromDb 对 " + label + " 应给出可展示的错误消息");

                    // 拒绝发生在改动当前库与生成 safety 备份之前
                    AssertBytesEqual(originalDb, File.ReadAllBytes(AppPaths.DbFile), "拒绝 " + label + " 后原 party.db 字节应与修改前完全一致");
                    Assert.Equal(0, restartCount);
                    Assert.False(svc.PendingRestart, "失败的恢复不应标记等待重启");
                    Assert.True(svc.LastRestoreResult == null || !svc.LastRestoreResult.Success);
                    Assert.Empty(Directory.GetFiles(svc.GetBackupDir(), "safety_beforeRestore_*.db"));
                    AssertBytesEqual(goodBytes, File.ReadAllBytes(good), "失败的恢复不应改动所用备份/其它备份文件");
                    Assert.Equal(beforeCount, ms.GetAll(null, "All").Count);
                    Assert.Equal("原始党员", ms.GetById(idA).Name);
                }

                // 额外：不存在的文件、空文件、合法 SQLite 但缺必需表
                string missing = Path.Combine(badDir, "missing.db");
                Assert.Throws<BusinessException>(() => svc.ValidateSqliteFile(missing));
                Assert.Throws<BusinessException>(() => svc.RestoreFromDb(missing));

                string empty = Path.Combine(badDir, "empty.db");
                File.WriteAllBytes(empty, new byte[0]);
                Assert.Throws<BusinessException>(() => svc.ValidateSqliteFile(empty));
                Assert.Throws<BusinessException>(() => svc.RestoreFromDb(empty));

                string lonely = Path.Combine(badDir, "missing_tables.db");
                using (var conn = new SQLiteConnection("Data Source=" + lonely + ";Version=3;Pooling=False;"))
                {
                    conn.Open();
                    using (var cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = "CREATE TABLE OnlyOne(Id INTEGER PRIMARY KEY, Name TEXT); PRAGMA user_version = 1;";
                        cmd.ExecuteNonQuery();
                    }
                }
                Assert.Throws<BusinessException>(() => svc.ValidateSqliteFile(lonely));
                Assert.Throws<BusinessException>(() => svc.RestoreFromDb(lonely));

                AssertBytesEqual(originalDb, File.ReadAllBytes(AppPaths.DbFile), "多次拒绝后原 party.db 字节仍应与修改前完全一致");
                Assert.Equal(0, restartCount);
                Assert.False(svc.PendingRestart);
                Assert.Empty(Directory.GetFiles(svc.GetBackupDir(), "safety_beforeRestore_*.db"));
                Assert.Equal(beforeCount, ms.GetAll(null, "All").Count);
            }
        }

        // ==================================================================
        // T52 自动备份保留边界：只删最早的多余 auto_*.db
        // ==================================================================
        [Fact]
        public void T52_AutoBackupRetention_OnlyDeletesOldestAuto()
        {
            using (var env = new TestEnv())
            {
                var settings = new SettingsService(env.Db);
                settings.Set("MaxAutoBackupCount", "10");

                string backupDir = AppPaths.BackupDir;
                Directory.CreateDirectory(backupDir);
                var utcBase = new DateTime(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc);
                var autoNames = new List<string>();
                for (int i = 0; i < 15; i++)
                {
                    string name = "auto_20260101_" + i.ToString("D6", CultureInfo.InvariantCulture) + ".db";
                    string path = Path.Combine(backupDir, name);
                    File.WriteAllBytes(path, new byte[] { (byte)('A' + i) });
                    File.SetLastWriteTimeUtc(path, utcBase.AddMinutes(i));
                    autoNames.Add(name);
                }
                var manualNames = new List<string>();
                for (int i = 0; i < 3; i++)
                {
                    string name = "manual_2025121" + i + "_00000" + i + ".db";
                    string path = Path.Combine(backupDir, name);
                    File.WriteAllBytes(path, new byte[] { (byte)('M' + i) });
                    File.SetLastWriteTimeUtc(path, utcBase.AddDays(-10 - i));
                    manualNames.Add(name);
                }
                var safetyNames = new List<string>();
                for (int i = 0; i < 2; i++)
                {
                    string name = "safety_beforeRestore_2025122" + i + "_00000" + i + ".db";
                    string path = Path.Combine(backupDir, name);
                    File.WriteAllBytes(path, new byte[] { (byte)('S' + i) });
                    File.SetLastWriteTimeUtc(path, utcBase.AddDays(-20 - i));
                    safetyNames.Add(name);
                }
                string note = Path.Combine(backupDir, "readme.txt");
                File.WriteAllText(note, "非备份文件，不应被清理。");

                Assert.Equal(20, Directory.GetFiles(backupDir, "*.db").Length);

                var svc = new BackupService(env.Db);
                int deleted = svc.EnforceMaxAutoBackups();

                Assert.Equal(5, deleted); // 15 - 10
                var autoLeft = Directory.GetFiles(backupDir, "auto_*.db").Select(Path.GetFileName).OrderBy(n => n, StringComparer.Ordinal).ToArray();
                var expectedLeft = autoNames.Skip(5).OrderBy(n => n, StringComparer.Ordinal).ToArray();
                Assert.Equal(10, autoLeft.Length);
                Assert.Equal(string.Join(",", expectedLeft), string.Join(",", autoLeft));

                // manual_ 3 个与 safety_ 2 个全部保留
                var manualLeft = Directory.GetFiles(backupDir, "manual_*.db").Select(Path.GetFileName).OrderBy(n => n, StringComparer.Ordinal).ToArray();
                var safetyLeft = Directory.GetFiles(backupDir, "safety_beforeRestore_*.db").Select(Path.GetFileName).OrderBy(n => n, StringComparer.Ordinal).ToArray();
                Assert.Equal(3, manualLeft.Length);
                Assert.Equal(2, safetyLeft.Length);
                Assert.Equal(string.Join(",", manualNames.OrderBy(n => n, StringComparer.Ordinal)), string.Join(",", manualLeft));
                Assert.Equal(string.Join(",", safetyNames.OrderBy(n => n, StringComparer.Ordinal)), string.Join(",", safetyLeft));
                Assert.True(File.Exists(note));

                // 最早 5 个 auto_ 被删，最近 10 个仍在且内容未变
                foreach (string oldest in autoNames.Take(5))
                    Assert.False(File.Exists(Path.Combine(backupDir, oldest)), "最早的自动备份应被删除：" + oldest);
                for (int i = 5; i < 15; i++)
                {
                    string p = Path.Combine(backupDir, autoNames[i]);
                    Assert.True(File.Exists(p), "最近 10 份自动备份应保留：" + autoNames[i]);
                    Assert.Equal(new byte[] { (byte)('A' + i) }, File.ReadAllBytes(p));
                }

                // Backup 目录不产生任何 .zip 文件
                Assert.Empty(Directory.GetFiles(backupDir, "*.zip", SearchOption.AllDirectories));

                // 再次执行是幂等的
                Assert.Equal(0, svc.EnforceMaxAutoBackups());
                Assert.Equal(10, Directory.GetFiles(backupDir, "auto_*.db").Length);
            }
        }

        // ==================================================================
        // T53 日志脱敏与清理
        // ==================================================================
        [Fact]
        public void T53_LogMasking_AndCleanup()
        {
            using (var env = new TestEnv())
            {
                const string id = "510104199207153219";
                const string masked = "5101**********3219";

                // 调用 Logger 写入含完整 18 位身份证及异常的消息（身份证两侧留空白，符合 \b 边界语义）
                Logger.Info("日志脱敏测试：身份证 " + id + " 出现在 Info 消息中。");
                Logger.Warn("日志脱敏测试：身份证 " + id + " 出现在 Warn 消息中。");
                Logger.Error(new InvalidOperationException("日志脱敏测试异常：身份证 " + id + " 出现在异常堆栈中。"),
                    "日志脱敏测试：身份证 " + id + " 出现在错误消息中。");
                NLog.LogManager.Flush();

                string logDir = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Logs");
                Assert.True(Directory.Exists(logDir), "NLog 日志目录不存在：" + logDir);
                var logFiles = Directory.GetFiles(logDir, "*.log", SearchOption.TopDirectoryOnly);
                Assert.NotEmpty(logFiles);

                string allText = string.Join("\n", logFiles.Select(File.ReadAllText));
                Assert.Contains("日志脱敏测试", allText);
                Assert.Contains("EXCEPTION", allText);
                Assert.Contains(masked, allText);            // 脱敏形式存在
                Assert.DoesNotContain(id, allText);          // 完整身份证号绝不出现

                // NLog keepFileOpen="false"：日志写完后不占用文件句柄，可被清理删除
                string outputConfig = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "NLog.config");
                Assert.True(File.Exists(outputConfig), "测试输出目录缺少 NLog.config");
                Assert.Matches(@"keepFileOpen\s*=\s*""false""", File.ReadAllText(outputConfig));
                string activeLog = logFiles.OrderByDescending(File.GetLastWriteTimeUtc).First();
                using (var fs = new FileStream(activeLog, FileMode.Open, FileAccess.Read, FileShare.None))
                {
                    Assert.True(fs.Length > 0);
                }

                // ---- 造超过 32MB 的旧日志，触发清理 ----
                string logsDir = AppPaths.LogsDir;
                Directory.CreateDirectory(logsDir);
                const long mb = 1024L * 1024L;
                string oldest = Path.Combine(logsDir, "party-2020-01-01.log");
                string middle = Path.Combine(logsDir, "party-2020-01-02.log");
                string newest = Path.Combine(logsDir, "party-2020-01-03.log");
                WriteSizedFile(oldest, 20 * mb);
                WriteSizedFile(middle, 20 * mb);
                WriteSizedFile(newest, 1 * mb);
                File.SetLastWriteTimeUtc(oldest, new DateTime(2020, 1, 1, 0, 0, 0, DateTimeKind.Utc));
                File.SetLastWriteTimeUtc(middle, new DateTime(2020, 1, 2, 0, 0, 0, DateTimeKind.Utc));
                File.SetLastWriteTimeUtc(newest, new DateTime(2020, 1, 3, 0, 0, 0, DateTimeKind.Utc));
                string keepTxt = Path.Combine(logsDir, "keep.txt");
                File.WriteAllText(keepTxt, "不是 .log 文件，清理不应触碰。");

                long totalBefore = 41 * mb;
                Assert.True(totalBefore > LogCleanupService.DefaultMaxTotalBytes);
                var settings = new SettingsService(env.Db);
                Assert.Equal(LogCleanupService.DefaultMaxTotalBytes, settings.GetLong(LogCleanupService.LogMaxTotalBytesKey, -1L));

                LogCleanupResult cleanup = LogCleanupService.Cleanup(settings);
                Assert.Equal(1, cleanup.DeletedFiles);
                Assert.Equal(20 * mb, cleanup.DeletedBytes);
                Assert.Equal(21 * mb, cleanup.RemainingBytes);
                Assert.True(cleanup.RemainingBytes <= LogCleanupService.DefaultMaxTotalBytes);

                Assert.False(File.Exists(oldest), "最早的日志文件应被删除");
                Assert.True(File.Exists(middle), "较新的日志文件不应被删除");
                Assert.True(File.Exists(newest), "最新的日志文件不应被删除");
                Assert.True(File.Exists(keepTxt), "非 .log 文件不应被清理");
                long actualRemaining = Directory.GetFiles(logsDir, "*.log", SearchOption.TopDirectoryOnly)
                    .Sum(f => new FileInfo(f).Length);
                Assert.Equal(21 * mb, actualRemaining);
                Assert.True(actualRemaining <= LogCleanupService.DefaultMaxTotalBytes);

                // 清理运行之后再确认所有实际日志文件中仍不含完整身份证号、仍含脱敏形式
                NLog.LogManager.Flush();
                string allTextAfter = string.Join("\n", Directory.GetFiles(logDir, "*.log", SearchOption.TopDirectoryOnly).Select(File.ReadAllText));
                Assert.DoesNotContain(id, allTextAfter);
                Assert.Contains(masked, allTextAfter);
            }
        }

        // ==================================================================
        // T54 启动密码完整流程
        // ==================================================================
        [Fact]
        public void T54_StartupPassword_FullFlow()
        {
            using (var env = new TestEnv())
            {
                var settings = new SettingsService(env.Db);
                var svc = new PasswordService(env.Db);

                // 默认未启用：任意输入直接通过
                Assert.False(svc.IsEnabled);
                Assert.True(svc.Verify("任意密码"));
                Assert.True(svc.Verify(null));
                Assert.True(svc.Verify(""));

                const string pwd1 = "DangYuan@2026";
                const string pwd2 = "NewPass#9527";

                // 启用（当前未启用时无需原密码）
                svc.EnableOrChangePassword(null, pwd1);
                Assert.True(svc.IsEnabled);
                Assert.True(svc.Verify(pwd1));
                Assert.False(svc.Verify("DangYuan@2025"));
                Assert.False(svc.Verify(""));
                Assert.False(svc.Verify(null));
                Assert.False(svc.Verify(pwd1 + " "));
                Assert.False(svc.Verify(pwd1.ToLowerInvariant()));

                // 库中只保存盐与哈希，不含明文
                string hash = settings.GetString("PasswordHash", "");
                string salt = settings.GetString("PasswordSalt", "");
                Assert.False(string.IsNullOrEmpty(hash));
                Assert.False(string.IsNullOrEmpty(salt));
                Assert.NotEqual(pwd1, hash);
                Assert.NotEqual(pwd1, salt);
                Assert.DoesNotContain(pwd1, hash);
                Assert.DoesNotContain(pwd1, salt);
                Assert.Equal(32, Convert.FromBase64String(hash).Length);
                Assert.Equal(16, Convert.FromBase64String(salt).Length);
                Assert.Equal("1", settings.GetString("PasswordEnabled", ""));
                Assert.Equal(20000, settings.GetInt("PasswordIterations", -1));

                using (var conn = env.Db.Open())
                {
                    using (var cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = "SELECT Key, Value FROM AppSetting;";
                        using (var rd = cmd.ExecuteReader())
                        {
                            while (rd.Read())
                            {
                                string key = rd.IsDBNull(0) ? "" : rd.GetString(0);
                                string value = rd.IsDBNull(1) ? "" : rd.GetString(1);
                                Assert.DoesNotContain(pwd1, key);
                                Assert.DoesNotContain(pwd1, value); // 任何设置项（含哈希/盐）都不含明文密码
                            }
                        }
                    }
                }

                // 未提供正确原密码时修改或关闭抛异常，且不改动现有密码
                Assert.Throws<BusinessException>(() => svc.EnableOrChangePassword("WrongCurrent!", pwd2));
                Assert.Throws<BusinessException>(() => svc.ChangePassword("WrongCurrent!", pwd2));
                Assert.Throws<BusinessException>(() => svc.EnableOrChangePassword(null, pwd2));
                Assert.Throws<BusinessException>(() => svc.EnableOrChangePassword("", pwd2));
                Assert.Throws<BusinessException>(() => svc.DisablePassword("WrongCurrent!"));
                Assert.Throws<BusinessException>(() => svc.DisablePassword(null));
                Assert.Throws<BusinessException>(() => svc.Disable(""));
                Assert.True(svc.IsEnabled);
                Assert.True(svc.Verify(pwd1));
                Assert.False(svc.Verify(pwd2));
                Assert.Equal(hash, settings.GetString("PasswordHash", ""));
                Assert.Equal(salt, settings.GetString("PasswordSalt", ""));

                // 新密码长度 4–32 校验
                Assert.Throws<BusinessException>(() => svc.EnableOrChangePassword(pwd1, "123"));
                Assert.Throws<BusinessException>(() => svc.EnableOrChangePassword(pwd1, null));
                Assert.Throws<BusinessException>(() => svc.EnableOrChangePassword(pwd1, new string('a', 33)));
                Assert.True(svc.Verify(pwd1));

                // 正确原密码可修改（盐随机、哈希改变）
                svc.EnableOrChangePassword(pwd1, pwd2);
                Assert.True(svc.IsEnabled);
                Assert.True(svc.Verify(pwd2));
                Assert.False(svc.Verify(pwd1));
                Assert.NotEqual(hash, settings.GetString("PasswordHash", ""));
                Assert.NotEqual(salt, settings.GetString("PasswordSalt", ""));

                // 正确原密码可关闭；关闭后清空盐与哈希、任意输入通过
                svc.DisablePassword(pwd2);
                Assert.False(svc.IsEnabled);
                Assert.True(svc.Verify("anything"));
                Assert.True(svc.Verify(null));
                Assert.Equal("0", settings.GetString("PasswordEnabled", ""));
                Assert.Equal("", settings.GetString("PasswordHash", ""));
                Assert.Equal("", settings.GetString("PasswordSalt", ""));

                // 关闭后再次启用无需原密码
                svc.EnableOrChangePassword(null, pwd1);
                Assert.True(svc.IsEnabled);
                Assert.True(svc.Verify(pwd1));
                svc.Disable(pwd1);
                Assert.False(svc.IsEnabled);
            }
        }

        // ==================================================================
        // T55 配置、打包与源码红线守卫
        // ==================================================================
        [Fact]
        public void T55_ConfigPackagingAndSourceRedLines()
        {
            string root = FindRepoRoot();
            string productDir = Path.Combine(root, "src", "PartyLedger");

            // 1) app.manifest 小写后不含 dpiaware（DPI 感知只能通过 App.config 的 PerMonitorV2）
            string manifestPath = Path.Combine(productDir, "app.manifest");
            Assert.True(File.Exists(manifestPath), "缺少 app.manifest：" + manifestPath);
            string manifest = File.ReadAllText(manifestPath);
            Assert.DoesNotContain("dpiaware", manifest.ToLowerInvariant());

            // 2) App.config 含 PerMonitorV2 且 supportedRuntime 为 v4.8
            string appConfigPath = Path.Combine(productDir, "App.config");
            Assert.True(File.Exists(appConfigPath), "缺少 App.config：" + appConfigPath);
            string appConfig = File.ReadAllText(appConfigPath);
            Assert.Contains("PerMonitorV2", appConfig);
            Match runtime = Regex.Match(appConfig, @"<supportedRuntime\b[^>]*>", RegexOptions.IgnoreCase);
            Assert.True(runtime.Success, "App.config 缺少 <supportedRuntime> 元素");
            Assert.Contains(".NETFramework,Version=v4.8", runtime.Value);
            Assert.Matches(@"version\s*=\s*""v4\.0""", runtime.Value);

            // 3) 项目源码文本不含 AdjustToContents(、不含 Microsoft.Office.Interop（扫描产品源码目录，跳过 bin/obj）
            string[] textExtensions = new string[]
            {
                ".cs", ".sql", ".config", ".manifest", ".csproj", ".xml", ".resx", ".json", ".nlog",
                ".txt", ".md", ".settings", ".props", ".targets", ".ps1", ".cmd", ".bat", ".yaml", ".yml"
            };
            var textFiles = Directory.EnumerateFiles(productDir, "*", SearchOption.AllDirectories)
                .Where(f =>
                {
                    string rel = f.Substring(productDir.Length).TrimStart(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                    string[] parts = rel.Split(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                    if (parts.Any(p => string.Equals(p, "bin", StringComparison.OrdinalIgnoreCase) ||
                                       string.Equals(p, "obj", StringComparison.OrdinalIgnoreCase))) return false;
                    return textExtensions.Contains(Path.GetExtension(f).ToLowerInvariant());
                })
                .ToList();
            Assert.NotEmpty(textFiles);
            Assert.Contains(textFiles, f => f.EndsWith("App.config", StringComparison.OrdinalIgnoreCase));
            Assert.Contains(textFiles, f => f.EndsWith("app.manifest", StringComparison.OrdinalIgnoreCase));
            foreach (string file in textFiles)
            {
                string text = File.ReadAllText(file);
                string rel = file.Substring(root.Length).TrimStart(Path.DirectorySeparatorChar);
                Assert.False(text.Contains("AdjustToContents("), "红线违规：源码包含 AdjustToContents(：" + rel);
                Assert.False(text.Contains("Microsoft.Office.Interop"), "红线违规：源码包含 Microsoft.Office.Interop：" + rel);
            }

            // 4) Sql\V1__init.sql 不建 §0.4 禁止的 8 张旧表（正则避免误伤注释），且 10 张必需业务表齐全
            string sqlPath = Path.Combine(productDir, "Sql", "V1__init.sql");
            Assert.True(File.Exists(sqlPath), "缺少初始化脚本：" + sqlPath);
            string sql = File.ReadAllText(sqlPath);
            foreach (string table in ForbiddenLegacyTables)
            {
                var pattern = new Regex(@"CREATE\s+TABLE\s+(IF\s+NOT\s+EXISTS\s+)?" + table + @"\b", RegexOptions.IgnoreCase);
                Assert.False(pattern.IsMatch(sql), "红线违规：V1__init.sql 创建了禁止的旧表 " + table);
            }
            foreach (string table in RequiredBusinessTables)
            {
                var pattern = new Regex(@"CREATE\s+TABLE\s+(IF\s+NOT\s+EXISTS\s+)?" + table + @"\b", RegexOptions.IgnoreCase);
                Assert.True(pattern.IsMatch(sql), "V1__init.sql 缺少必需业务表：" + table);
            }

            // 5) NLog keepFileOpen=false（日志不锁文件，清理可删）
            string nlogPath = Path.Combine(productDir, "NLog.config");
            Assert.True(File.Exists(nlogPath), "缺少 NLog.config：" + nlogPath);
            Assert.Matches(@"keepFileOpen\s*=\s*""false""", File.ReadAllText(nlogPath));
        }
    }
}
