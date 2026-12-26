using System;
using System.Collections.Generic;

namespace PartyLedger.Models
{
    /// <summary>
    /// 长期未参加组织生活分析结论。在既有 AttendanceWarningInfo 的基础上补充
    /// 「本月是否已参加至少 1 场适用组织生活」这一提示字段（§14.2 第 20 条验收需要）。
    /// </summary>
    public class AttendanceEvaluation : AttendanceWarningInfo
    {
        public bool CurrentMonthAttended { get; set; }
        public string CurrentMonthAttendedText { get { return CurrentMonthAttended ? "本月已参加" : "本月未参加"; } }
    }

    /// <summary>党费「按月登记」Tab 加载所需的整月编辑模型。</summary>
    public class DuesMonthEditModel
    {
        public string YearMonth { get; set; }
        /// <summary>严格按「包含已转出党员」勾选口径得到的统计范围（按姓名排序）。</summary>
        public List<Member> ScopeMembers { get; set; }
        /// <summary>本月已有 DuesRecord 但不在统计范围内的党员（追加显示在表格末尾，标注已转出）。</summary>
        public List<Member> ExtraMembers { get; set; }
        /// <summary>表格行：先是 ScopeMembers，再是 ExtraMembers，可直接绑定到 DuesEditRow 的可编辑列。</summary>
        public List<DuesEditRow> Rows { get; set; }
        /// <summary>本月库内已有记录（key = MemberId）。</summary>
        public Dictionary<long, DuesRecord> RecordsByMember { get; set; }

        public DuesMonthEditModel()
        {
            YearMonth = "";
            ScopeMembers = new List<Member>();
            ExtraMembers = new List<Member>();
            Rows = new List<DuesEditRow>();
            RecordsByMember = new Dictionary<long, DuesRecord>();
        }
    }

    /// <summary>
    /// ReminderService 实际返回的提醒项（继承 ReminderItem，可直接当 ReminderItem 用）。
    /// 附加结构化字段，便于首页提醒 Tab 直接展示各列：
    /// DuesArrears → StreakMonths / MonthList；OrgLifeAbsence → StreakMonths / MonthList / CurrentMonthAttended；
    /// PoliticalBirthday → AnniversaryYears / JoinDateText / Phone。
    /// </summary>
    public class ReminderItemEx : ReminderItem
    {
        /// <summary>DuesArrears：连续未缴月数；OrgLifeAbsence：连续有会未参加月数；PoliticalBirthday：0。</summary>
        public int StreakMonths { get; set; }
        public List<string> MonthList { get; set; }
        /// <summary>OrgLifeAbsence 专用：本月是否已参加至少 1 场适用组织生活；其他类别为 null。</summary>
        public bool? CurrentMonthAttended { get; set; }
        /// <summary>PoliticalBirthday 专用：今年满多少周年。</summary>
        public int AnniversaryYears { get; set; }
        /// <summary>PoliticalBirthday 专用：入党日期 yyyy-MM-dd。</summary>
        public string JoinDateText { get; set; }
        /// <summary>PoliticalBirthday 专用：联系电话（未填为 ""）。</summary>
        public string Phone { get; set; }

        public ReminderItemEx()
        {
            MonthList = new List<string>();
            JoinDateText = "";
            Phone = "";
        }

        /// <summary>涉及月份文本，如「2026-06、2026-04」。</summary>
        public string MonthsText { get { return MonthList == null ? "" : string.Join("、", MonthList.ToArray()); } }
    }

    /// <summary>删除党员前读取的关联子表条数（用于二次确认文案与日志）。</summary>
    public class MemberLinkedCounts
    {
        public int Dues { get; set; }
        public int Attendees { get; set; }
        public int Reviews { get; set; }
        public int Exemptions { get; set; }
        public int Total { get { return Dues + Attendees + Reviews + Exemptions; } }
    }
}
