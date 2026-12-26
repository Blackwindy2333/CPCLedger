using System;

namespace PartyLedger.Models
{
    /// <summary>备份种类：只影响文件命名、界面展示与自动保留策略，不影响恢复校验。</summary>
    public enum BackupKind
    {
        /// <summary>启动自动备份：auto_yyyyMMdd_HHmmss.db，按 MaxAutoBackupCount 自动清理（唯一会被自动删除的种类）。</summary>
        Auto = 0,
        /// <summary>手动备份（计划命名）：manual_yyyyMMdd_HHmmss.db，永不自动删除。</summary>
        Manual = 1,
        /// <summary>恢复前自动生成的安全备份：safety_beforeRestore_yyyyMMdd_HHmmss.db，永不自动删除。</summary>
        SafetyBeforeRestore = 2,
        /// <summary>手动导出的便携备份：PartyLedgerBackup_yyyyMMdd_HHmmss.db，永不自动删除。</summary>
        Portable = 3,
        /// <summary>备份目录中无法按文件名前缀识别种类的 .db 文件。</summary>
        Unknown = 99
    }

    /// <summary>备份目录中一个 .db 文件的描述（仅读取文件元数据，不做完整性校验）。</summary>
    public class BackupFileInfo
    {
        /// <summary>完整路径。</summary>
        public string FilePath { get; set; }
        /// <summary>文件名（含扩展名）。</summary>
        public string FileName { get; set; }
        /// <summary>按文件名前缀识别出的种类。</summary>
        public BackupKind Kind { get; set; }
        /// <summary>种类的中文展示名（自动备份 / 手动备份 / 恢复前安全备份 / 其他备份）。</summary>
        public string KindDisplayName { get; set; }
        /// <summary>文件最后写入时间（本地时间）。</summary>
        public DateTime CreatedAt { get; set; }
        /// <summary>文件大小（字节）。</summary>
        public long SizeBytes { get; set; }
        /// <summary>是否为启动自动备份。</summary>
        public bool IsAutoBackup { get { return Kind == BackupKind.Auto; } }
        /// <summary>是否属于自动清理范围（只有 auto_*.db 会被自动删除）。</summary>
        public bool CanAutoDelete { get { return Kind == BackupKind.Auto; } }

        public override string ToString()
        {
            return FileName ?? base.ToString();
        }
    }

    /// <summary>创建一份备份的结果（失败时方法抛 BusinessException，不返回本对象）。</summary>
    public class BackupCreateResult
    {
        public bool Success { get; set; }
        /// <summary>最终备份文件的完整路径。</summary>
        public string FilePath { get; set; }
        public string FileName { get; set; }
        public BackupKind Kind { get; set; }
        public string KindDisplayName { get; set; }
        /// <summary>备份文件大小（字节）。</summary>
        public long SizeBytes { get; set; }
        /// <summary>备份文件最后写入时间（本地时间）。</summary>
        public DateTime CreatedAt { get; set; }
        /// <summary>true 表示用 SQLite 在线备份 API 生成的一致性快照；false 表示文件级复制。</summary>
        public bool UsedOnlineBackup { get; set; }
        /// <summary>可直接展示给用户的中文消息。</summary>
        public string Message { get; set; }
        public string ErrorMessage { get; set; }
        public bool IsAutoBackup { get { return Kind == BackupKind.Auto; } }
        public bool CanAutoDelete { get { return Kind == BackupKind.Auto; } }

        /// <summary>便于 `string path = service.CreateBackup();` 这样直接取得完整路径。</summary>
        public static implicit operator string(BackupCreateResult result)
        {
            return result == null ? null : result.FilePath;
        }

        public override string ToString()
        {
            return FilePath ?? base.ToString();
        }
    }

    /// <summary>RestoreFromDb 的结果。失败时方法抛 BusinessException，同时把失败详情写入 BackupService.LastRestoreResult。</summary>
    public class BackupRestoreResult
    {
        public bool Success { get; set; }
        public bool IsSuccess { get { return Success; } }

        /// <summary>所选备份文件的完整路径。</summary>
        public string BackupPath { get; set; }
        public string BackupFileName { get; set; }
        public long BackupSizeBytes { get; set; }
        /// <summary>备份的 PRAGMA user_version。</summary>
        public long SchemaVersion { get; set; }

        /// <summary>恢复前自动生成的安全备份完整路径（恢复前没有数据库文件时为 null）。</summary>
        public string SafetyBackupPath { get; set; }
        public string SafetyBackupFileName { get; set; }
        public long SafetyBackupSizeBytes { get; set; }

        /// <summary>被恢复的当前数据库路径（AppPaths.DbFile）。</summary>
        public string CurrentDbPath { get; set; }
        /// <summary>恢复成功（或回滚）后当前数据库文件大小。</summary>
        public long CurrentDbSizeBytes { get; set; }

        /// <summary>已成功恢复，等待重启程序后生效。</summary>
        public bool PendingRestart { get; set; }
        /// <summary>PendingRestart 的别名。</summary>
        public bool RequiresRestart { get { return PendingRestart; } }

        /// <summary>恢复过程中失败并已用安全备份自动回滚到恢复前的数据库。</summary>
        public bool RolledBack { get; set; }
        /// <summary>恢复成功后是否已调用 RestartAction（默认重启动作会结束当前进程，通常不再返回）。</summary>
        public bool RestartActionInvoked { get; set; }
        /// <summary>RestartAction 抛出的异常消息（数据已恢复成功，仅重启动作失败；此时请手动重启软件）。</summary>
        public string RestartActionError { get; set; }

        /// <summary>可直接展示给用户的中文消息。</summary>
        public string Message { get; set; }
        public string ErrorMessage { get; set; }
        /// <summary>恢复成功的时间（本地时间）；失败时为开始恢复的时间。</summary>
        public DateTime RestoredAt { get; set; }

        public override string ToString()
        {
            return Message ?? (Success ? "恢复成功" : (ErrorMessage ?? "恢复失败"));
        }
    }
}
