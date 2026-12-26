using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using PartyLedger.Core;
using PartyLedger.Models;

namespace PartyLedger.Services
{
    /// <summary>
    /// 备份与恢复服务（实现计划 §9）。
    /// 约定：
    ///  - 备份都是“纯 party.db”的单个 SQLite 数据库文件（不打包日志、不加密、不做 zip）。
    ///  - 自动清理只匹配 Backup 目录下的 auto_*.db；manual_*、safety_beforeRestore_*、PartyLedgerBackup_* 永不自动删除。
    ///  - 恢复流程：校验所选备份 → 释放连接/清池 → 把当前库字节级备份为 safety_beforeRestore_*.db →
    ///    复制到当前库同目录的临时文件并复核 → 清理附属日志文件 → File.Replace 原子替换 → 复核当前库；
    ///    替换后任何一步失败都用安全备份回滚。
    ///  - 恢复成功后 PendingRestart = true 并调用 RestartAction（默认：启动新进程后 Environment.Exit(0)，不 Kill 任何进程）。
    ///  - 调用方（UI）应在调用 RestoreFromDb 前关闭其它打开的对话框并完成最终确认；服务只负责数据库文件本身。
    ///  - 线程约定：与普通桌面程序一致，同一时刻只做一个备份/恢复操作（服务内部不做跨进程互斥）。
    /// </summary>
    public class BackupService
    {
        public const string AutoBackupPrefix = "auto_";
        public const string ManualBackupPrefix = "manual_";
        public const string SafetyBackupPrefix = "safety_beforeRestore_";
        public const string PortableBackupPrefix = "PartyLedgerBackup_";
        public const string BackupExtension = ".db";
        public const string BackupTimestampFormat = "yyyyMMdd_HHmmss";
        public const string MaxAutoBackupCountKey = "MaxAutoBackupCount";
        public const int DefaultMaxAutoBackupCount = 10;
        public const string StartupBackupFailedMessage = "本次启动自动备份失败，程序仍继续运行";

        private const string TempFilePrefix = ".plbak_";
        private const string TempFileSuffix = ".tmp";

        private readonly DbContext _db;
        private readonly SettingsService _settings;

        /// <summary>使用共享的 DbContext（AppServices.Backups = new BackupService(Db)）。</summary>
        public BackupService(DbContext db = null) : this(db, null) { }

        /// <summary>使用给定的 SettingsService 读取 MaxAutoBackupCount（Program 中 new BackupService(settings)）。</summary>
        public BackupService(SettingsService settings) : this(null, settings) { }

        private BackupService(DbContext db, SettingsService settings)
        {
            _db = db ?? new DbContext();
            _settings = settings;
            RestartAction = DefaultRestart;
        }

        private SettingsService SettingsProvider
        {
            get { return _settings ?? new SettingsService(_db); }
        }

        /// <summary>
        /// 恢复成功后执行的“重启”动作。默认值为 <see cref="DefaultRestart"/>（启动新进程后退出当前进程，不 Kill 任何进程）；
        /// 单元测试可替换为假委托，断言调用次数而不真正退出宿主进程。
        /// </summary>
        public Action RestartAction { get; set; }

        /// <summary>是否已成功恢复并等待重启（进程内标记，恢复成功后为 true）。</summary>
        public bool PendingRestart { get; private set; }

        /// <summary>最近一次恢复操作的结果；恢复失败时也包含 ErrorMessage / RolledBack / SafetyBackupPath 等信息。</summary>
        public BackupRestoreResult LastRestoreResult { get; private set; }

        /// <summary>
        /// 启动自动备份失败时的一次性提示回调（UI 可注入）。为 null 时：仅在真实主程序 PartyLedger.exe 中弹一次
        /// MessageBox（“本次启动自动备份失败，程序仍继续运行”），其它宿主（如单元测试）只记日志，不阻塞。
        /// </summary>
        public Action<string> StartupWarningHandler { get; set; }

        // ------------------------------------------------------------------ 目录 / 命名

        /// <summary>备份目录（AppPaths.BackupDir 的完整路径）。</summary>
        public string GetBackupDir()
        {
            return Path.GetFullPath(AppPaths.BackupDir);
        }

        /// <summary>确保 Data / Backup / Logs / Export 目录存在，并清理上次异常退出遗留的 .plbak_*.tmp 临时文件。</summary>
        public void Initialize()
        {
            try
            {
                AppPaths.EnsureDirectories();
                CleanupStaleTempFiles(GetBackupDir());
                CleanupStaleTempFiles(Path.GetFullPath(AppPaths.DataDir));
            }
            catch (Exception ex)
            {
                throw new BusinessException("初始化备份目录失败：" + ex.Message, ex);
            }
        }

        /// <summary>各备份种类使用的文件名前缀；未知种类返回 null。</summary>
        public static string GetBackupFilePrefix(BackupKind kind)
        {
            switch (kind)
            {
                case BackupKind.Auto: return AutoBackupPrefix;
                case BackupKind.Manual: return ManualBackupPrefix;
                case BackupKind.SafetyBeforeRestore: return SafetyBackupPrefix;
                case BackupKind.Portable: return PortableBackupPrefix;
                default: return null;
            }
        }

        /// <summary>种类的中文展示名。</summary>
        public static string GetKindDisplayName(BackupKind kind)
        {
            switch (kind)
            {
                case BackupKind.Auto: return "自动备份";
                case BackupKind.Manual: return "手动备份";
                case BackupKind.Portable: return "手动备份（便携导出）";
                case BackupKind.SafetyBeforeRestore: return "恢复前安全备份";
                default: return "其他备份";
            }
        }

        /// <summary>按种类 + 时间戳生成备份文件名，例如 PartyLedgerBackup_20261226_193836.db。</summary>
        public static string BuildBackupFileName(BackupKind kind, DateTime timestamp)
        {
            string prefix = GetBackupFilePrefix(kind);
            if (prefix == null) throw new ArgumentOutOfRangeException("kind", "不支持的备份类型：" + kind);
            return prefix + timestamp.ToString(BackupTimestampFormat, CultureInfo.InvariantCulture) + BackupExtension;
        }

        /// <summary>SaveFileDialog 建议的文件名：PartyLedgerBackup_yyyyMMdd_HHmmss.db（当前时间）。</summary>
        public static string SuggestBackupFileName()
        {
            return SuggestBackupFileName(DateTime.Now);
        }

        /// <summary>SaveFileDialog 建议的文件名：PartyLedgerBackup_yyyyMMdd_HHmmss.db。</summary>
        public static string SuggestBackupFileName(DateTime timestamp)
        {
            return BuildBackupFileName(BackupKind.Portable, timestamp);
        }

        /// <summary>按文件名前缀识别备份种类（无法识别返回 BackupKind.Unknown）。</summary>
        public static BackupKind DetectBackupKind(string fileName)
        {
            string name = Path.GetFileName(fileName ?? "");
            if (name.StartsWith(AutoBackupPrefix, StringComparison.OrdinalIgnoreCase)) return BackupKind.Auto;
            if (name.StartsWith(ManualBackupPrefix, StringComparison.OrdinalIgnoreCase)) return BackupKind.Manual;
            if (name.StartsWith(SafetyBackupPrefix, StringComparison.OrdinalIgnoreCase)) return BackupKind.SafetyBeforeRestore;
            if (name.StartsWith(PortableBackupPrefix, StringComparison.OrdinalIgnoreCase)) return BackupKind.Portable;
            return BackupKind.Unknown;
        }

        // ------------------------------------------------------------------ 创建备份

        /// <summary>兼容无参调用：等同于 CreateBackup(BackupKind.Portable, null, -1, true)。</summary>
        public BackupCreateResult CreateBackup()
        {
            return CreateBackup(BackupKind.Portable, null, -1, true);
        }

        /// <summary>创建一份便携备份（PartyLedgerBackup_yyyyMMdd_HHmmss.db）到指定文件或目录。</summary>
        public BackupCreateResult CreateBackup(string destPath)
        {
            return CreateBackup(BackupKind.Portable, destPath, -1, true);
        }

        /// <summary>
        /// 创建一份纯 party.db 的一致性备份并返回结果。
        /// </summary>
        /// <param name="kind">备份种类：决定文件名前缀与保留策略（仅 Auto 会自动清理）。默认 Portable → PartyLedgerBackup_yyyyMMdd_HHmmss.db。</param>
        /// <param name="destPath">
        /// 目标路径：null/空 → 备份目录 BackupDir 下按种类自动命名；已存在的目录或以分隔符结尾 → 用自动命名放入该目录；
        /// 其它 → 作为完整文件路径（已存在则覆盖，可由 SaveFileDialog 先确认）。不得指向当前数据库文件本身。
        /// </param>
        /// <param name="maxCount">仅 Auto 生效：本次自动备份后保留的自动备份数量；&lt;= 0 时读取设置 MaxAutoBackupCount（默认 10）。</param>
        /// <param name="useOnlineBackup">true（默认）用 SQLite BackupDatabase 在线备份 API 读取一致性快照；false 先 GC 再 File.Copy。</param>
        /// <remarks>
        /// 无论是否在线快照，产物都先写入同目录 .plbak_*.tmp → 过与恢复相同的完整校验 → 再 Move/Replace 发布为最终文件，
        /// 所以最终文件绝不可能是半截或损坏的；失败抛 BusinessException（消息可直接展示）。
        /// </remarks>
        public BackupCreateResult CreateBackup(BackupKind kind = BackupKind.Portable, string destPath = null, int maxCount = -1, bool useOnlineBackup = true)
        {
            if (kind == BackupKind.Unknown)
                throw new BusinessException("不支持的备份类型：" + kind);

            string dbFile = Path.GetFullPath(AppPaths.DbFile);
            if (!File.Exists(dbFile))
                throw new BusinessException("当前数据库文件不存在，无法备份：" + dbFile);

            string backupDir = GetBackupDir();
            string targetPath;
            try
            {
                if (string.IsNullOrWhiteSpace(destPath))
                {
                    Directory.CreateDirectory(backupDir);
                    targetPath = BuildUniquePath(backupDir, BuildBackupFileName(kind, DateTime.Now));
                }
                else
                {
                    string requested = destPath.Trim();
                    if (Directory.Exists(requested) ||
                        requested.EndsWith("\\", StringComparison.Ordinal) ||
                        requested.EndsWith("/", StringComparison.Ordinal))
                    {
                        Directory.CreateDirectory(requested);
                        targetPath = BuildUniquePath(requested, BuildBackupFileName(kind, DateTime.Now));
                    }
                    else
                    {
                        targetPath = Path.GetFullPath(requested);
                    }
                }
            }
            catch (Exception ex)
            {
                if (ex is BusinessException) throw;
                throw new BusinessException("备份目标路径无效：" + destPath + "（" + ex.Message + "）", ex);
            }

            if (string.Equals(Path.GetFullPath(targetPath), dbFile, StringComparison.OrdinalIgnoreCase))
                throw new BusinessException("不能将备份保存到当前数据库文件（" + dbFile + "），请选择其它位置。");

            string targetDir = Path.GetDirectoryName(targetPath);
            if (string.IsNullOrEmpty(targetDir))
                throw new BusinessException("备份目标路径无效：" + destPath);
            try
            {
                Directory.CreateDirectory(targetDir);
            }
            catch (Exception ex)
            {
                throw new BusinessException("无法创建备份目录：" + targetDir + "（" + ex.Message + "）", ex);
            }

            string tempPath = CreateTempFilePath(targetDir);
            try
            {
                if (useOnlineBackup) SnapshotOnline(dbFile, tempPath);
                else SnapshotByCopy(dbFile, tempPath);

                // 与恢复使用完全相同的校验：备份必须可恢复，坏备份绝不发布。
                long schemaVersion = BackupValidator.ValidateSqliteFile(tempPath, DatabaseInitializer.CurrentSchemaVersion);

                PublishFile(tempPath, targetPath);
                var info = new FileInfo(targetPath);
                if (info.Length <= 0)
                    throw new BusinessException("备份文件写入后为空：" + targetPath);

                var result = new BackupCreateResult
                {
                    Success = true,
                    FilePath = targetPath,
                    FileName = info.Name,
                    Kind = kind,
                    KindDisplayName = GetKindDisplayName(kind),
                    SizeBytes = info.Length,
                    CreatedAt = info.LastWriteTime,
                    UsedOnlineBackup = useOnlineBackup,
                    Message = GetKindDisplayName(kind) + "成功：" + info.Name
                };
                Logger.Info("创建备份成功（" + result.KindDisplayName + "）：" + targetPath +
                            "（" + result.SizeBytes + " 字节，数据库版本 " + schemaVersion + "）");

                if (kind == BackupKind.Auto)
                    EnforceMaxAutoBackups(maxCount);

                return result;
            }
            catch (BusinessException ex)
            {
                Logger.Warn("创建备份失败：" + ex.Message);
                throw;
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "创建备份失败：" + targetPath);
                throw new BusinessException("创建备份失败：" + ex.Message, ex);
            }
            finally
            {
                TryDeleteFile(tempPath);
            }
        }

        /// <summary>
        /// 手动备份（计划 §9.2）：BackupDir 下 manual_yyyyMMdd_HHmmss.db（重名加 _1）；也可传入 SaveFileDialog 选定的完整路径。
        /// 返回最终备份文件的完整路径；失败抛 BusinessException。手动备份永不自动删除。
        /// </summary>
        public string CreateManualBackup(string destPath = null)
        {
            return CreateBackup(BackupKind.Manual, destPath, -1, true).FilePath;
        }

        /// <summary>
        /// 启动自动备份（计划 §9.2）：仅当启动前数据库已存在时才做。
        /// 成功生成 auto_yyyyMMdd_HHmmss.db（重名加 _1）并按 MaxAutoBackupCount 清理，返回完整路径；
        /// 首次新建数据库跳过自动备份（Info 日志）返回 null；失败记 Warn、弹一次警告框（或调用 StartupWarningHandler）并返回 null，不阻断启动。
        /// </summary>
        public string AutoBackupOnStartup(bool dbExistedBeforeStartup)
        {
            string dbFile = Path.GetFullPath(AppPaths.DbFile);
            if (!dbExistedBeforeStartup || !File.Exists(dbFile))
            {
                Logger.Info("首次新建数据库跳过自动备份");
                return null;
            }
            try
            {
                var result = CreateBackup(BackupKind.Auto, null, -1, true);
                return result.FilePath;
            }
            catch (Exception ex)
            {
                Logger.Warn("启动自动备份失败，程序继续运行：" + ex.Message);
                NotifyStartupBackupFailure(StartupBackupFailedMessage);
                return null;
            }
        }

        private void NotifyStartupBackupFailure(string message)
        {
            var handler = StartupWarningHandler;
            if (handler != null)
            {
                try { handler(message); }
                catch (Exception ex) { Logger.Warn("启动自动备份失败提示回调异常：" + ex.Message); }
                return;
            }
            try
            {
                string exe = System.Windows.Forms.Application.ExecutablePath;
                // 默认只在真实主程序中弹框；测试宿主/其它宿主不弹，避免阻塞自动化测试（Program 另有兜底 catch）。
                if (!string.Equals(Path.GetFileNameWithoutExtension(exe), "PartyLedger", StringComparison.OrdinalIgnoreCase)) return;
                System.Windows.Forms.MessageBox.Show(message, "党员台账", System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Warning);
            }
            catch (Exception ex)
            {
                Logger.Warn("显示启动自动备份失败提示框失败：" + ex.Message);
            }
        }

        /// <summary>
        /// 自动备份保留策略（计划 §9.2）：只处理备份目录下匹配 auto_*.db 的文件，
        /// 按最后写入时间从新到旧排序，保留最近 keep 份（keep = 设置 MaxAutoBackupCount，默认 10，&lt;=0 回退 10），
        /// 其余（最早的）逐个删除；单个删除失败记 Warn 并继续。manual_* / safety_beforeRestore_* / PartyLedgerBackup_* 永不触碰。
        /// 返回实际删除的文件数。
        /// </summary>
        public int EnforceMaxAutoBackups()
        {
            return EnforceMaxAutoBackups(-1);
        }

        /// <summary>同 EnforceMaxAutoBackups()，但可显式指定保留数量（maxCount &lt;= 0 时读取设置）。</summary>
        public int EnforceMaxAutoBackups(int maxCount)
        {
            int keep = maxCount > 0 ? maxCount : ResolveMaxAutoBackupCount();
            string dir = GetBackupDir();
            if (!Directory.Exists(dir)) return 0;

            FileInfo[] files;
            try
            {
                files = new DirectoryInfo(dir).GetFiles("auto_*.db", SearchOption.TopDirectoryOnly);
            }
            catch (Exception ex)
            {
                Logger.Warn("自动备份清理：枚举备份目录失败：" + ex.Message);
                return 0;
            }

            var ordered = files
                .OrderByDescending(f => f.LastWriteTimeUtc)
                .ThenByDescending(f => f.Name, StringComparer.Ordinal)
                .ToArray();
            int deleted = 0;
            for (int i = keep; i < ordered.Length; i++)
            {
                try
                {
                    string name = ordered[i].Name;
                    ordered[i].Delete();
                    deleted++;
                    Logger.Info("自动备份清理：删除最早的自动备份 " + name + "（保留最近 " + keep + " 份）");
                }
                catch (Exception ex)
                {
                    Logger.Warn("自动备份清理：删除 " + ordered[i].Name + " 失败：" + ex.Message);
                }
            }
            return deleted;
        }

        private int ResolveMaxAutoBackupCount()
        {
            int value = DefaultMaxAutoBackupCount;
            try
            {
                if (!File.Exists(AppPaths.DbFile)) return value;
                value = SettingsProvider.GetInt(MaxAutoBackupCountKey, DefaultMaxAutoBackupCount);
            }
            catch (Exception ex)
            {
                Logger.Warn("读取自动备份保留数量失败，使用默认值 " + DefaultMaxAutoBackupCount + "：" + ex.Message);
                return DefaultMaxAutoBackupCount;
            }
            if (value <= 0) value = DefaultMaxAutoBackupCount;
            return value;
        }

        // ------------------------------------------------------------------ 列出备份

        /// <summary>
        /// 列出备份目录（BackupDir，顶层）下所有 *.db 文件：最新在前（按 LastWriteTime 倒序，同时间按文件名倒序）。
        /// 仅读取文件元数据，不做完整性校验；目录不存在返回空列表。
        /// </summary>
        public List<BackupFileInfo> ListBackups()
        {
            var list = new List<BackupFileInfo>();
            string dir = GetBackupDir();
            if (!Directory.Exists(dir)) return list;

            FileInfo[] files;
            try
            {
                files = new DirectoryInfo(dir).GetFiles("*.db", SearchOption.TopDirectoryOnly);
            }
            catch (Exception ex)
            {
                Logger.Warn("列出备份文件失败：" + ex.Message);
                return list;
            }
            foreach (var f in files)
            {
                try
                {
                    BackupKind kind = DetectBackupKind(f.Name);
                    list.Add(new BackupFileInfo
                    {
                        FilePath = f.FullName,
                        FileName = f.Name,
                        Kind = kind,
                        KindDisplayName = GetKindDisplayName(kind),
                        CreatedAt = f.LastWriteTime,
                        SizeBytes = f.Length
                    });
                }
                catch { }
            }
            return list
                .OrderByDescending(b => b.CreatedAt)
                .ThenByDescending(b => b.FileName, StringComparer.Ordinal)
                .ToList();
        }

        /// <summary>只列出指定种类的备份（最新在前）。</summary>
        public List<BackupFileInfo> ListBackups(BackupKind kind)
        {
            return ListBackups().Where(b => b.Kind == kind).ToList();
        }

        // ------------------------------------------------------------------ 校验

        /// <summary>实例入口：校验备份文件并返回其 PRAGMA user_version；不通过抛 BusinessException（消息可直接展示）。</summary>
        public long ValidateSqliteFile(string path)
        {
            return BackupValidator.ValidateSqliteFile(path, DatabaseInitializer.CurrentSchemaVersion);
        }

        // ------------------------------------------------------------------ 恢复

        /// <summary>
        /// 用备份文件恢复当前数据库（计划 §9.4）。
        /// 成功：当前 party.db 已替换为备份内容并经复核，返回结果（PendingRestart=true），随后调用 RestartAction 一次；
        /// 失败：抛 BusinessException；若当前库尚未被改动，原库字节保持不变；若替换后复核失败，自动用安全备份回滚，
        /// 回滚结果见 LastRestoreResult / 异常消息。当前库原本不存在（无安全备份可回滚）时，恢复失败会清理写了一半的新库。
        /// 调用前请由 UI 关闭其它使用数据库的对话框并完成最终确认。
        /// </summary>
        public BackupRestoreResult RestoreFromDb(string backupPath)
        {
            string dbFile = Path.GetFullPath(AppPaths.DbFile);
            bool currentDbExisted = File.Exists(dbFile);
            var result = new BackupRestoreResult
            {
                RestoredAt = DateTime.Now,
                CurrentDbPath = dbFile,
                Success = false
            };
            string tempRestore = null;
            string safetyPath = null;
            bool safetyValid = false;
            bool dbTouched = false;

            try
            {
                if (string.IsNullOrWhiteSpace(backupPath))
                    throw new BusinessException("请先选择要恢复的备份文件。");
                string sourcePath = Path.GetFullPath(backupPath);
                result.BackupPath = sourcePath;
                result.BackupFileName = Path.GetFileName(sourcePath);
                if (string.Equals(sourcePath, dbFile, StringComparison.OrdinalIgnoreCase))
                    throw new BusinessException("所选文件就是当前正在使用的数据库，无需恢复。");

                // 1) 三重校验 + 必需表/可读性（不通过直接报错，原库不动）
                result.SchemaVersion = BackupValidator.ValidateSqliteFile(sourcePath, DatabaseInitializer.CurrentSchemaVersion);
                result.BackupSizeBytes = new FileInfo(sourcePath).Length;

                // 2) 确保目录存在、释放连接/清池，并对当前库做字节级安全备份
                Initialize();
                ReleaseConnections();
                if (currentDbExisted)
                {
                    CheckpointWalIfPresent(dbFile);
                    ReleaseConnections();
                    safetyPath = CreateSafetyBackupPath();
                    CopyCurrentDbToSafetyBackup(dbFile, safetyPath);
                    safetyValid = true;
                    var safetyInfo = new FileInfo(safetyPath);
                    result.SafetyBackupPath = safetyPath;
                    result.SafetyBackupFileName = Path.GetFileName(safetyPath);
                    result.SafetyBackupSizeBytes = safetyInfo.Length;
                    Logger.Info("恢复前安全备份已生成：" + safetyPath + "（" + safetyInfo.Length + " 字节）");
                }

                // 3) 复制所选备份到当前库同目录的临时文件，并复核“即将写入的字节”
                string dataDir = Path.GetDirectoryName(dbFile);
                if (string.IsNullOrEmpty(dataDir))
                    throw new BusinessException("当前数据库路径无效：" + dbFile);
                Directory.CreateDirectory(dataDir);
                tempRestore = Path.Combine(dataDir, TempFilePrefix + Guid.NewGuid().ToString("N") + TempFileSuffix);
                File.Copy(sourcePath, tempRestore, false);
                BackupValidator.ValidateSqliteFile(tempRestore, DatabaseInitializer.CurrentSchemaVersion);

                // 4) 清理旧日志附属文件，原子替换当前数据库
                ReleaseConnections();
                DeleteSidecarFiles(dbFile, true);
                PublishFile(tempRestore, dbFile);
                dbTouched = true;

                // 5) 复核恢复后的当前库
                BackupValidator.ValidateSqliteFile(dbFile, DatabaseInitializer.CurrentSchemaVersion);
                result.CurrentDbSizeBytes = SafeFileLength(dbFile);
            }
            catch (Exception ex)
            {
                string failure = ex is BusinessException ? ex.Message : "恢复数据库失败：" + ex.Message;
                if (!(ex is BusinessException))
                    Logger.Error(ex, "恢复数据库失败：" + (result.BackupPath ?? ""));

                if (currentDbExisted && safetyValid && safetyPath != null)
                {
                    // 尚未动过当前库（例如复制失败、临时文件复核失败）：原库字节与安全备份一致，直接报告“未被改动”
                    if (!dbTouched && FilesContentEquals(dbFile, safetyPath))
                    {
                        result.Success = false;
                        result.ErrorMessage = failure;
                        result.RolledBack = false;
                        result.Message = "恢复失败，当前数据库未被改动。";
                        result.CurrentDbSizeBytes = SafeFileLength(dbFile);
                        LastRestoreResult = result;
                        Logger.Warn("恢复失败，当前数据库未被改动：" + failure);
                        if (ex is BusinessException) throw;
                        throw new BusinessException("恢复数据库失败，当前数据库未被改动：" + ex.Message, ex);
                    }

                    if (TryRollbackToSafety(dbFile, safetyPath))
                    {
                        result.Success = false;
                        result.ErrorMessage = failure;
                        result.RolledBack = true;
                        result.Message = "恢复失败，已自动回滚到恢复前的数据库。";
                        result.CurrentDbSizeBytes = SafeFileLength(dbFile);
                        LastRestoreResult = result;
                        Logger.Warn("恢复失败，已自动回滚到恢复前的数据库：" + failure);
                        throw new BusinessException("恢复失败，已自动回滚到恢复前的数据库，未丢失数据：" + failure, ex);
                    }

                    result.Success = false;
                    result.ErrorMessage = failure;
                    result.RolledBack = false;
                    result.Message = "恢复失败，且自动回滚失败！请立即使用安全备份手动恢复：" + safetyPath;
                    result.CurrentDbSizeBytes = SafeFileLength(dbFile);
                    LastRestoreResult = result;
                    Logger.Error(ex, "恢复失败且自动回滚失败，安全备份：" + safetyPath + "；失败原因：" + failure);
                    throw new BusinessException(result.Message + "（失败原因：" + failure + "）", ex);
                }

                // 恢复前没有当前库：清理可能写了一半的新库文件；或安全备份尚未生成（当前库未被改动）
                if (!currentDbExisted)
                {
                    try { TryDeleteFile(dbFile); DeleteSidecarFiles(dbFile, false); } catch { }
                }

                result.Success = false;
                result.ErrorMessage = failure;
                result.RolledBack = false;
                result.Message = "恢复失败：" + failure;
                result.CurrentDbSizeBytes = SafeFileLength(dbFile);
                LastRestoreResult = result;
                if (ex is BusinessException) throw;
                throw new BusinessException("恢复数据库失败：" + ex.Message, ex);
            }
            finally
            {
                if (tempRestore != null) TryDeleteFile(tempRestore);
                ReleaseConnections();
            }

            // 6) 成功：标记等待重启、记日志、调用重启动作（默认动作会 Environment.Exit(0)，不再返回）
            result.Success = true;
            result.PendingRestart = true;
            result.RolledBack = false;
            result.CurrentDbSizeBytes = SafeFileLength(dbFile);
            result.Message = "数据库已恢复到备份时点（" + result.BackupFileName + "）。软件需要重启后继续使用。";
            result.RestoredAt = DateTime.Now;
            PendingRestart = true;
            LastRestoreResult = result;
            Logger.Warn("数据库已从备份恢复：" + result.BackupPath + "；恢复前安全备份：" + (safetyPath ?? "（恢复前无数据库文件）"));

            var restart = RestartAction;
            if (restart != null)
            {
                try
                {
                    result.RestartActionInvoked = true;
                    restart();
                }
                catch (Exception ex)
                {
                    result.RestartActionError = ex.Message;
                    Logger.Error(ex, "恢复完成，但执行重启动作失败，请手动重启软件。");
                }
            }
            return result;
        }

        /// <summary>
        /// 默认重启动作（计划 §9.4）：启动当前可执行文件的新进程，然后正常退出当前进程（Environment.Exit(0)）。
        /// 不调用 Process.Kill，不强行结束任何进程。
        /// </summary>
        public static void DefaultRestart()
        {
            string exe = System.Windows.Forms.Application.ExecutablePath;
            Logger.Info("数据库恢复完成，正在重启程序：" + exe);
            try { NLog.LogManager.Shutdown(); } catch { }
            System.Diagnostics.Process.Start(exe);
            Environment.Exit(0);
        }

        // ------------------------------------------------------------------ 恢复内部步骤

        private string CreateSafetyBackupPath()
        {
            string dir = GetBackupDir();
            Directory.CreateDirectory(dir);
            return BuildUniquePath(dir, BuildBackupFileName(BackupKind.SafetyBeforeRestore, DateTime.Now));
        }

        /// <summary>把当前 party.db 字节级复制为安全备份：长度必须等于源长度且大于 0，否则删除残件并中止恢复。</summary>
        private static void CopyCurrentDbToSafetyBackup(string dbFile, string safetyPath)
        {
            long sourceLength = new FileInfo(dbFile).Length;
            if (sourceLength <= 0)
                throw new BusinessException("恢复前安全备份失败（当前数据库文件为空），已中止恢复，当前数据库未被改动。");
            try
            {
                File.Copy(dbFile, safetyPath, false);
            }
            catch (Exception ex)
            {
                TryDeleteFile(safetyPath);
                throw new BusinessException("恢复前安全备份失败，已中止恢复，当前数据库未被改动：" + ex.Message, ex);
            }

            long copied;
            try { copied = new FileInfo(safetyPath).Length; }
            catch { copied = -1; }
            if (copied != sourceLength)
            {
                TryDeleteFile(safetyPath);
                throw new BusinessException("恢复前安全备份不完整（源 " + sourceLength + " 字节，副本 " + copied +
                                            " 字节），已中止恢复，当前数据库未被改动。");
            }
            long sourceAfter;
            try { sourceAfter = new FileInfo(dbFile).Length; }
            catch { sourceAfter = -1; }
            if (sourceAfter != sourceLength)
            {
                TryDeleteFile(safetyPath);
                throw new BusinessException("恢复前安全备份期间当前数据库发生变化（复制前 " + sourceLength + " 字节，复制后 " +
                                            sourceAfter + " 字节），已中止恢复，当前数据库未被改动。");
            }
        }

        private static void ReleaseConnections()
        {
            try { SQLiteConnection.ClearAllPools(); } catch { }
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
        }

        /// <summary>若遗留 WAL 文件，先尝试把其内容合并回主库（保证安全备份包含全部已提交数据）。</summary>
        private static void CheckpointWalIfPresent(string dbFile)
        {
            if (!File.Exists(dbFile + "-wal")) return;
            try
            {
                var csb = new SQLiteConnectionStringBuilder();
                csb.DataSource = dbFile;
                csb.Version = 3;
                csb.Pooling = false;
                csb.FailIfMissing = true;
                csb.BusyTimeout = 5000;
                using (var conn = new SQLiteConnection(csb.ConnectionString))
                {
                    conn.Open();
                    using (var cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = "PRAGMA wal_checkpoint(TRUNCATE);";
                        using (var rd = cmd.ExecuteReader())
                        {
                            if (rd.Read())
                            {
                                long busy = rd.IsDBNull(0) ? 0 : Convert.ToInt64(rd.GetValue(0), CultureInfo.InvariantCulture);
                                if (busy != 0) throw new IOException("WAL 检查点返回 busy=" + busy);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                throw new BusinessException("无法将数据库日志合并到主文件（WAL 检查点失败），已中止恢复，当前数据库未被改动：" + ex.Message, ex);
            }
        }

        /// <summary>清理当前库的附属文件（-journal / -wal / -shm），避免旧日志被 SQLite 套用到新数据库上。</summary>
        private static void DeleteSidecarFiles(string dbFile, bool strict)
        {
            foreach (string suffix in new[] { "-journal", "-wal", "-shm" })
            {
                string p = dbFile + suffix;
                try
                {
                    if (File.Exists(p))
                    {
                        File.Delete(p);
                        Logger.Warn("清理数据库附属文件：" + p);
                    }
                }
                catch (Exception ex)
                {
                    if (strict)
                        throw new BusinessException("无法清理数据库附属文件 " + p + "（可能被占用），已中止恢复，当前数据库未被改动：" + ex.Message, ex);
                    Logger.Warn("清理数据库附属文件 " + p + " 失败：" + ex.Message);
                }
            }
        }

        private static bool TryRollbackToSafety(string dbFile, string safetyPath)
        {
            string rollbackTemp = null;
            try
            {
                ReleaseConnections();
                string dir = Path.GetDirectoryName(dbFile);
                rollbackTemp = Path.Combine(dir, TempFilePrefix + Guid.NewGuid().ToString("N") + TempFileSuffix);
                File.Copy(safetyPath, rollbackTemp, true);
                if (new FileInfo(rollbackTemp).Length != new FileInfo(safetyPath).Length)
                    throw new IOException("安全备份副本长度不一致");
                DeleteSidecarFiles(dbFile, true);
                PublishFile(rollbackTemp, dbFile);
                rollbackTemp = null;
                DeleteSidecarFiles(dbFile, false);
                bool ok = FilesContentEquals(dbFile, safetyPath);
                if (!ok) Logger.Error(null, "回滚后的当前数据库与安全备份内容不一致：" + dbFile);
                return ok;
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "回滚到安全备份失败：" + safetyPath);
                return false;
            }
            finally
            {
                if (rollbackTemp != null) TryDeleteFile(rollbackTemp);
            }
        }

        /// <summary>
        /// 原子发布临时文件：目标不存在 → File.Move；目标存在 → File.Replace（同目录同卷，原子替换）；
        /// 仅当文件系统不支持 ReplaceFile（PlatformNotSupportedException）时退化为覆盖复制并删除临时文件。
        /// </summary>
        private static void PublishFile(string tempPath, string targetPath)
        {
            if (!File.Exists(targetPath))
            {
                File.Move(tempPath, targetPath);
                return;
            }
            try
            {
                File.Replace(tempPath, targetPath, null);
                return;
            }
            catch (PlatformNotSupportedException) { }
            File.Copy(tempPath, targetPath, true);
            TryDeleteFile(tempPath);
        }

        // ------------------------------------------------------------------ 快照

        private static void SnapshotOnline(string dbFile, string tempPath)
        {
            try { SQLiteConnection.ClearAllPools(); } catch { }
            GC.Collect();
            GC.WaitForPendingFinalizers();

            var src = new SQLiteConnectionStringBuilder();
            src.DataSource = dbFile;
            src.Version = 3;
            src.ReadOnly = true;
            src.FailIfMissing = true;
            src.Pooling = false;
            src.BusyTimeout = 5000;

            var dst = new SQLiteConnectionStringBuilder();
            dst.DataSource = tempPath;
            dst.Version = 3;
            dst.Pooling = false;
            dst.FailIfMissing = false;
            dst.BusyTimeout = 5000;

            using (var source = new SQLiteConnection(src.ConnectionString))
            using (var dest = new SQLiteConnection(dst.ConnectionString))
            {
                source.Open();
                dest.Open();
                // pages < 0：一次复制全部页；retryMilliseconds = 250：遇锁时等待后重试。
                source.BackupDatabase(dest, "main", "main", -1, null, 250);
            }
        }

        private static void SnapshotByCopy(string dbFile, string tempPath)
        {
            try { SQLiteConnection.ClearAllPools(); } catch { }
            GC.Collect();
            GC.WaitForPendingFinalizers();
            File.Copy(dbFile, tempPath, false);
            if (new FileInfo(tempPath).Length <= 0)
                throw new BusinessException("当前数据库文件为空，无法生成备份。");
        }

        // ------------------------------------------------------------------ 小工具

        private static string CreateTempFilePath(string directory)
        {
            return Path.Combine(directory, TempFilePrefix + Guid.NewGuid().ToString("N") + TempFileSuffix);
        }

        /// <summary>在 directory 下为 fileNameWithExt 选一个不存在的名字：重名依次尝试 _1、_2 …（加在扩展名前）。</summary>
        private static string BuildUniquePath(string directory, string fileNameWithExt)
        {
            string baseName = Path.GetFileNameWithoutExtension(fileNameWithExt);
            string ext = Path.GetExtension(fileNameWithExt);
            string candidate = Path.Combine(directory, fileNameWithExt);
            int i = 1;
            while (File.Exists(candidate) || Directory.Exists(candidate))
            {
                candidate = Path.Combine(directory, baseName + "_" + i.ToString(CultureInfo.InvariantCulture) + ext);
                i++;
            }
            return candidate;
        }

        private static void CleanupStaleTempFiles(string directory)
        {
            if (!Directory.Exists(directory)) return;
            try
            {
                foreach (var f in new DirectoryInfo(directory).GetFiles(TempFilePrefix + "*" + TempFileSuffix, SearchOption.TopDirectoryOnly))
                {
                    try
                    {
                        f.Delete();
                        Logger.Warn("备份服务：清理上次遗留的临时文件 " + f.Name);
                    }
                    catch { }
                }
            }
            catch (Exception ex)
            {
                Logger.Warn("备份服务：清理临时文件失败：" + ex.Message);
            }
        }

        private static void TryDeleteFile(string path)
        {
            try
            {
                if (!string.IsNullOrEmpty(path) && File.Exists(path)) File.Delete(path);
            }
            catch { }
        }

        private static long SafeFileLength(string path)
        {
            try { return File.Exists(path) ? new FileInfo(path).Length : 0; }
            catch { return 0; }
        }

        private static bool FilesContentEquals(string a, string b)
        {
            try
            {
                if (!File.Exists(a) || !File.Exists(b)) return false;
                var fa = new FileInfo(a);
                var fb = new FileInfo(b);
                if (fa.Length != fb.Length) return false;
                using (var sa = new FileStream(a, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var sb = new FileStream(b, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    var ba = new byte[81920];
                    var bb = new byte[81920];
                    while (true)
                    {
                        int na = ReadFull(sa, ba);
                        int nb = ReadFull(sb, bb);
                        if (na != nb) return false;
                        if (na == 0) return true;
                        for (int i = 0; i < na; i++)
                            if (ba[i] != bb[i]) return false;
                    }
                }
            }
            catch
            {
                return false;
            }
        }

        private static int ReadFull(Stream stream, byte[] buffer)
        {
            int total = 0;
            while (total < buffer.Length)
            {
                int n = stream.Read(buffer, total, buffer.Length - total);
                if (n <= 0) break;
                total += n;
            }
            return total;
        }
    }

    /// <summary>
    /// 备份文件校验器（计划 §9.3 的 public static 入口）：
    /// 1) 文件存在且 ≥16 字节，文件头为 "SQLite format 3\0"；
    /// 2) 以只读方式打开，PRAGMA integrity_check 必须为 ok；
    /// 3) PRAGMA user_version 不得高于本程序支持的版本（拒绝降级覆盖）；
    /// 4) 本程序的 10 张必需业务表齐全，且逐表 SELECT COUNT(*) 可读。
    /// 所有不通过的情况统一抛 BusinessException（消息可直接展示给用户）；不会修改被校验文件。
    /// </summary>
    public static class BackupValidator
    {
        public const string SqliteHeader = "SQLite format 3";
        public const string IntegrityOkText = "ok";

        /// <summary>备份中必须存在的业务表（与 Sql/V1__init.sql 的 10 张表一致）。</summary>
        public static readonly string[] RequiredTables = new string[]
        {
            "Member",
            "DuesRecord",
            "AttendanceExemption",
            "ActivityTypeDict",
            "Activity",
            "ActivityAttendee",
            "DemocraticReview",
            "FundCategory",
            "FundTransaction",
            "AppSetting"
        };

        /// <summary>按本程序当前支持的数据库版本校验（等价于 ValidateSqliteFile(path, DatabaseInitializer.CurrentSchemaVersion)）。</summary>
        public static long ValidateSqliteFile(string path)
        {
            return ValidateSqliteFile(path, DatabaseInitializer.CurrentSchemaVersion);
        }

        /// <summary>校验备份文件，通过返回其 PRAGMA user_version；不通过抛 BusinessException。</summary>
        public static long ValidateSqliteFile(string path, long maxSupportedSchemaVersion)
        {
            // ---- 第 1 重：文件存在 + 大小 + 文件头 ----
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
                throw new BusinessException("备份文件不存在：" + (path ?? ""));

            byte[] header = new byte[16];
            try
            {
                using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    int read = 0;
                    while (read < header.Length)
                    {
                        int n = fs.Read(header, read, header.Length - read);
                        if (n <= 0) break;
                        read += n;
                    }
                    if (read < header.Length)
                        throw new BusinessException("所选文件太小，不是有效的 SQLite 数据库备份。");
                }
            }
            catch (BusinessException) { throw; }
            catch (Exception ex)
            {
                throw new BusinessException("无法读取备份文件：" + ex.Message, ex);
            }

            string magic = Encoding.ASCII.GetString(header, 0, 15);
            if (!string.Equals(magic, SqliteHeader, StringComparison.Ordinal) || header[15] != 0)
                throw new BusinessException("所选文件不是有效的 SQLite 数据库文件（文件头不符）。");

            // ---- 第 2、3 重 + 必需表/可读性 ----
            long userVersion;
            try
            {
                var csb = new SQLiteConnectionStringBuilder();
                csb.DataSource = path;
                csb.Version = 3;
                csb.ReadOnly = true;
                csb.FailIfMissing = true;
                csb.Pooling = false;
                csb.BusyTimeout = 5000;

                using (var conn = new SQLiteConnection(csb.ConnectionString))
                {
                    conn.Open();

                    object integrity = Scalar(conn, "PRAGMA integrity_check;");
                    string integrityText = integrity == null || integrity == DBNull.Value
                        ? ""
                        : Convert.ToString(integrity, CultureInfo.InvariantCulture);
                    if (!string.Equals(integrityText, IntegrityOkText, StringComparison.OrdinalIgnoreCase))
                        throw new BusinessException("备份数据库完整性校验未通过（integrity_check=" + integrityText +
                                                    "），已拒绝恢复以防损坏现有数据。");

                    object uv = Scalar(conn, "PRAGMA user_version;");
                    userVersion = uv == null || uv == DBNull.Value ? 0L : Convert.ToInt64(uv, CultureInfo.InvariantCulture);
                    if (userVersion > maxSupportedSchemaVersion)
                        throw new BusinessException(string.Format(
                            "该备份来自更新版本的程序（数据库版本 {0} > 本程序支持的 {1}）。请先升级软件后再恢复，已拒绝降级覆盖。",
                            userVersion, maxSupportedSchemaVersion));

                    var existing = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    using (var cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = "SELECT name FROM sqlite_master WHERE type='table';";
                        using (var rd = cmd.ExecuteReader())
                        {
                            while (rd.Read())
                            {
                                if (!rd.IsDBNull(0)) existing.Add(rd.GetString(0));
                            }
                        }
                    }
                    var missing = RequiredTables.Where(t => !existing.Contains(t)).ToArray();
                    if (missing.Length > 0)
                        throw new BusinessException("备份数据库缺少必需的数据表（" + string.Join("、", missing) +
                                                    "），不是完整的党员台账备份，已拒绝恢复。");

                    // 可读性：逐表实际查询（能发现“表存在但数据页损坏 / 表结构异常”的备份）
                    foreach (string table in RequiredTables)
                    {
                        using (var cmd = conn.CreateCommand())
                        {
                            cmd.CommandText = "SELECT COUNT(*) FROM \"" + table.Replace("\"", "\"\"") + "\";";
                            cmd.ExecuteScalar();
                        }
                    }
                }
            }
            catch (BusinessException) { throw; }
            catch (Exception ex)
            {
                throw new BusinessException("备份文件不是可读的 SQLite 数据库（" + ex.Message +
                                            "），已拒绝恢复以防损坏现有数据。", ex);
            }
            return userVersion;
        }

        private static object Scalar(SQLiteConnection conn, string sql)
        {
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = sql;
                return cmd.ExecuteScalar();
            }
        }
    }
}
