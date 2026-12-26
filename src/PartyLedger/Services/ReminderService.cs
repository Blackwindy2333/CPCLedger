using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using PartyLedger.Core;
using PartyLedger.Data;
using PartyLedger.Models;
using PartyLedger.Utils;

namespace PartyLedger.Services
{
    /// <summary>
    /// 提醒中心汇总（仅 3 类，绝无转接/转正提醒）：
    /// ① 党费连续未缴纳分级提醒（DuesArrears，触发启动弹窗）
    /// ② 长期未参加组织生活（OrgLifeAbsence，触发启动弹窗）
    /// ③ 当月入党周年 / 政治生日（PoliticalBirthday，不单独触发启动弹窗）。
    /// 范围均为 LeaveBranchDate 为空的在册党员。列表项实际类型为 ReminderItemEx（继承 ReminderItem）。
    /// </summary>
    public class ReminderService
    {
        public const string CategoryDuesArrears = "DuesArrears";
        public const string CategoryOrgLifeAbsence = "OrgLifeAbsence";
        public const string CategoryPoliticalBirthday = "PoliticalBirthday";

        private readonly DbContext _db;
        private readonly MemberRepo _members;
        private readonly DuesRecordRepo _duesRecords;
        private readonly ActivityRepo _activities;
        private readonly AttendanceExemptionRepo _exemptions;
        private readonly DuesService _dues;
        private readonly AttendanceAnalysisService _attendance;
        private readonly SettingsService _settings;

        public ReminderService(DbContext db)
            : this(db ?? new DbContext(), null, null, null, null, null, null, null)
        {
        }

        public ReminderService(DbContext db, MemberRepo members, DuesRecordRepo duesRecords, ActivityRepo activities,
            AttendanceExemptionRepo exemptions, DuesService dues, AttendanceAnalysisService attendance, SettingsService settings)
        {
            _db = db ?? new DbContext();
            _members = members ?? new MemberRepo(_db);
            _duesRecords = duesRecords ?? new DuesRecordRepo(_db);
            _activities = activities ?? new ActivityRepo(_db);
            _exemptions = exemptions ?? new AttendanceExemptionRepo(_db);
            _settings = settings ?? new SettingsService(_db);
            _dues = dues ?? new DuesService(_db);
            _attendance = attendance ?? new AttendanceAnalysisService(_db);
        }

        // ==================================================================
        // 汇总入口
        // ==================================================================

        public ReminderBundle BuildBundle()
        {
            return BuildBundle(DateTime.Today);
        }

        /// <summary>构建提醒汇总包（3 个集合；HasStartupPopup = 党费欠缴数>0 || 未参会数>0，政治生日不弹）。</summary>
        public ReminderBundle BuildBundle(DateTime today)
        {
            var bundle = new ReminderBundle();
            bundle.DuesArrears = BuildDuesArrears(today);
            bundle.OrgLifeAbsence = BuildOrgLifeAbsence(today);
            bundle.PoliticalBirthday = BuildPoliticalBirthday(today);
            return bundle;
        }

        // ==================================================================
        // ① 党费连续未缴纳分级提醒
        // ==================================================================

        public List<ReminderItem> BuildDuesArrears(DateTime today)
        {
            List<Member> members = GetOnRosterMembers();
            var items = new List<ReminderItemEx>();
            int warn1 = _settings.GetInt("DuesOverdueWarn1", 3);
            int warn2 = _settings.GetInt("DuesOverdueWarn2", 5);
            int serious = _settings.GetInt("DuesOverdueSerious", 6);
            foreach (Member m in members)
            {
                List<DuesRecord> recs = _duesRecords.GetByMember(m.Id) ?? new List<DuesRecord>();
                DuesArrearsInfo info = _dues.EvaluateArrears(m, recs, today, warn1, warn2, serious);
                if (info == null || string.IsNullOrEmpty(info.Level) || info.Level == "None") continue;
                var item = new ReminderItemEx
                {
                    Category = CategoryDuesArrears,
                    MemberId = m.Id,
                    ActivityId = null,
                    Name = m.Name ?? "",
                    Level = info.Level,
                    Summary = "连续 " + info.StreakMonths.ToString(CultureInfo.InvariantCulture) + " 个统计月份未缴纳党费",
                    Detail = info.DisplayText ?? "",
                    Extra1 = info.StreakMonths.ToString(CultureInfo.InvariantCulture),
                    Extra2 = string.Join("、", info.UnpaidMonthList.ToArray()),
                    StreakMonths = info.StreakMonths,
                    MonthList = new List<string>(info.UnpaidMonthList)
                };
                items.Add(item);
            }
            return items
                .OrderByDescending(x => DuesSeverityRank(x.Level))
                .ThenByDescending(x => x.StreakMonths)
                .ThenBy(x => x.Name ?? "", StringComparer.Ordinal)
                .ThenBy(x => x.MemberId ?? 0L)
                .Cast<ReminderItem>()
                .ToList();
        }

        private static int DuesSeverityRank(string level)
        {
            if (level == "Serious") return 3;
            if (level == "Orange") return 2;
            if (level == "Warn") return 1;
            return 0;
        }

        // ==================================================================
        // ② 长期未参加组织生活
        // ==================================================================

        public List<ReminderItem> BuildOrgLifeAbsence(DateTime today)
        {
            List<Member> members = GetOnRosterMembers();
            List<Activity> acts = _activities.GetDoneOrgLifeAll() ?? new List<Activity>();
            List<AttendanceExemption> allEx = _exemptions.GetAll() ?? new List<AttendanceExemption>();
            var exByMember = new Dictionary<long, List<AttendanceExemption>>();
            foreach (AttendanceExemption ex in allEx)
            {
                if (ex == null) continue;
                List<AttendanceExemption> list;
                if (!exByMember.TryGetValue(ex.MemberId, out list)) { list = new List<AttendanceExemption>(); exByMember[ex.MemberId] = list; }
                list.Add(ex);
            }
            int warnMonths = _settings.GetInt("OrgLifeWarnMonths", 5);
            int seriousMonths = _settings.GetInt("OrgLifeSeriousMonths", 6);
            var items = new List<ReminderItemEx>();
            foreach (Member m in members)
            {
                List<AttendanceExemption> exs;
                if (!exByMember.TryGetValue(m.Id, out exs)) exs = new List<AttendanceExemption>();
                AttendanceEvaluation ev = _attendance.Evaluate(m, acts, exs, today, warnMonths, seriousMonths);
                if (ev == null || !ev.ShouldRemind) continue;
                var item = new ReminderItemEx
                {
                    Category = CategoryOrgLifeAbsence,
                    MemberId = m.Id,
                    ActivityId = null,
                    Name = m.Name ?? "",
                    Level = ev.Level,
                    Summary = "连续 " + ev.MissedMonths.ToString(CultureInfo.InvariantCulture) + " 个有会月份未参加组织生活（" +
                              (ev.CurrentMonthAttended ? "本月已参加" : "本月未参加") + "）",
                    Detail = ev.DisplayText ?? "",
                    Extra1 = ev.MissedMonths.ToString(CultureInfo.InvariantCulture),
                    Extra2 = string.Join("、", ev.MissedMonthList.ToArray()),
                    StreakMonths = ev.MissedMonths,
                    MonthList = new List<string>(ev.MissedMonthList),
                    CurrentMonthAttended = ev.CurrentMonthAttended
                };
                items.Add(item);
            }
            return items
                .OrderByDescending(x => DuesSeverityRank(x.Level))
                .ThenByDescending(x => x.StreakMonths)
                .ThenBy(x => x.Name ?? "", StringComparer.Ordinal)
                .ThenBy(x => x.MemberId ?? 0L)
                .Cast<ReminderItem>()
                .ToList();
        }

        // ==================================================================
        // ③ 当月入党周年（政治生日）
        // ==================================================================

        public List<ReminderItem> BuildPoliticalBirthday(DateTime today)
        {
            var items = new List<ReminderItem>();
            List<Member> members = GetOnRosterMembers()
                .Where(m => m.JoinDate.HasValue && m.JoinDate.Value.Month == today.Month && m.JoinDate.Value.Year <= today.Year)
                .OrderBy(m => m.JoinDate.Value.Day)
                .ThenBy(m => m.Name ?? "", StringComparer.Ordinal)
                .ThenBy(m => m.Id)
                .ToList();
            foreach (Member m in members)
            {
                DateTime jd = m.JoinDate.Value;
                int years = today.Year - jd.Year;
                string jdText = DateHelper.ToDb(jd);
                string phone = (m.Phone ?? "").Trim();
                var item = new ReminderItemEx
                {
                    Category = CategoryPoliticalBirthday,
                    MemberId = m.Id,
                    ActivityId = null,
                    Name = m.Name ?? "",
                    Level = "Info",
                    Summary = "今年满 " + years.ToString(CultureInfo.InvariantCulture) + " 周年（入党日期 " + jdText + "）",
                    Detail = "姓名：" + (m.Name ?? "") + "；入党日期：" + jdText + "；今年满 " +
                             years.ToString(CultureInfo.InvariantCulture) + " 周年；联系电话：" + (phone.Length > 0 ? phone : "未填写") + "。",
                    Extra1 = jdText,
                    Extra2 = phone,
                    StreakMonths = 0,
                    AnniversaryYears = years,
                    JoinDateText = jdText,
                    Phone = phone
                };
                items.Add(item);
            }
            return items;
        }

        // ==================================================================
        // 内部工具
        // ==================================================================

        /// <summary>在册（LeaveBranchDate 为空）党员，按姓名 Ordinal 排序。</summary>
        private List<Member> GetOnRosterMembers()
        {
            List<Member> all = _members.GetAll("", "OnRoster") ?? new List<Member>();
            return all.Where(m => m != null && m.IsOnRoster)
                      .OrderBy(m => m.Name ?? "", StringComparer.Ordinal)
                      .ThenBy(m => m.Id)
                      .ToList();
        }
    }
}
