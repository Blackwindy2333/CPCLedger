using System.Collections.Generic;

namespace PartyLedger.Models
{
    public static class ActivityStatus
    {
        public const string Plan = "Plan";
        public const string Done = "Done";
        public const string Cancelled = "Cancelled";
    }

    public static class ActivityTypes
    {
        public const string BranchAssembly = "BranchAssembly";
        public const string BranchCommittee = "BranchCommittee";
        public const string GroupMeeting = "GroupMeeting";
        public const string PartyLecture = "PartyLecture";
        public const string ThemePartyDay = "ThemePartyDay";
        public const string OrgLifeMeeting = "OrgLifeMeeting";
        public const string DemocraticReview = "DemocraticReview";
        public const string GroupStudy = "GroupStudy";
        public const string Other = "Other";
    }

    public static class FundTypes
    {
        public const string JG = "党建经费";
        public const string DF = "党费";
        public static readonly string[] All = { JG, DF };
    }

    public static class FundDirections
    {
        public const string In = "In";
        public const string Out = "Out";
    }

    public static class ReviewGrades
    {
        public static readonly string[] All = { "优秀", "合格", "基本合格", "不合格" };
    }

    public enum DuesState { Slash, Paid, Unpaid }

    public static class EnumText
    {
        public static string ActivityStatusText(string status)
        {
            if (status == ActivityStatus.Done) return "已开展";
            if (status == ActivityStatus.Cancelled) return "已取消";
            return "计划中";
        }
        public static string DuesStateText(DuesState state)
        {
            if (state == DuesState.Slash) return "/";
            if (state == DuesState.Paid) return "已缴";
            return "未缴";
        }
        public static string DirectionText(string direction) { return direction == FundDirections.In ? "收入" : "支出"; }
    }
}
