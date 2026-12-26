using PartyLedger.Services;

namespace PartyLedger.Core
{
    /// <summary>组合根：所有窗体与服务共享同一数据库上下文。</summary>
    public static class AppServices
    {
        private static DbContext _db;
        public static DbContext Db { get { if (_db == null) _db = new DbContext(); return _db; } }
        public static void ResetForTests() { _db = null; }
        public static SettingsService Settings { get { return new SettingsService(Db); } }
        public static MemberService Members { get { return new MemberService(Db); } }
        public static DuesService Dues { get { return new DuesService(Db); } }
        public static ActivityService Activities { get { return new ActivityService(Db); } }
        public static AttendanceAnalysisService Attendance { get { return new AttendanceAnalysisService(Db); } }
        public static FundService Funds { get { return new FundService(Db); } }
        public static ReminderService Reminders { get { return new ReminderService(Db); } }
        public static PasswordService Passwords { get { return new PasswordService(Db); } }
        public static BackupService Backups { get { return new BackupService(Db); } }
        public static WordExportService WordExport { get { return new WordExportService(Db); } }
        public static ExcelExportService ExcelExport { get { return new ExcelExportService(Db); } }
        public static MemberImportService MemberImport { get { return new MemberImportService(Db); } }
    }
}
