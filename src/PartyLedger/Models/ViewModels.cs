using System;
using System.Collections.Generic;

namespace PartyLedger.Models
{
    public class DuesMonthCellView
    {
        public string YearMonth { get; set; }
        public string StatusText { get; set; }
        public string AmountDisplay { get; set; }
        public decimal PaidAmount { get; set; }
        public bool IsSlash { get; set; }
        public bool IsPaid { get; set; }
        public bool HasRecord { get; set; }
    }

    public class MemberDuesYearSummary
    {
        public long MemberId { get; set; }
        public string MemberName { get; set; }
        public List<DuesMonthCellView> Rows { get; set; }
        public int PaidMonths { get; set; }
        public int UnpaidMonths { get; set; }
        public int SlashMonths { get; set; }
        public decimal PaidAmountSum { get; set; }
        public int UnfilledPaidCount { get; set; }
        public MemberDuesYearSummary() { Rows = new List<DuesMonthCellView>(); }
    }

    public class DuesMonthCellSummary
    {
        public long MemberId { get; set; }
        public string MemberName { get; set; }
        public string StatusText { get; set; }
        public string AmountDisplay { get; set; }
        public bool Paid { get; set; }
    }

    public class DuesMonthSummary
    {
        public string YearMonth { get; set; }
        public int ScopeCount { get; set; }
        public int SlashCount { get; set; }
        public int BaseCount { get; set; }
        public int PaidCount { get; set; }
        public int UnpaidCount { get; set; }
        public decimal PayRate { get; set; }
        public decimal PaidAmountSum { get; set; }
        public int UnfilledPaidCount { get; set; }
        public string UnpaidNamesText { get; set; }
        public List<DuesMonthCellSummary> Rows { get; set; }
        public DuesMonthSummary() { Rows = new List<DuesMonthCellSummary>(); UnpaidNamesText = "无"; }
        public string PayRateText { get { return PartyLedger.Utils.MoneyHelper.Percent(PayRate); } }
    }

    public class BranchYearDuesSummary
    {
        public int Year { get; set; }
        public List<DuesMonthSummary> MonthlyRows { get; set; }
        public decimal TotalPaidAmount { get; set; }
        public int TotalPaidPersonTimes { get; set; }
        public int TotalUnpaidPersonTimes { get; set; }
        public int TotalSlashPersonTimes { get; set; }
        public int TotalBasePersonTimes { get; set; }
        public decimal OverallPayRate { get; set; }
        public List<MemberDuesYearSummary> MemberSummaries { get; set; }
        public BranchYearDuesSummary() { MonthlyRows = new List<DuesMonthSummary>(); MemberSummaries = new List<MemberDuesYearSummary>(); }
        public string OverallPayRateText { get { return PartyLedger.Utils.MoneyHelper.Percent(OverallPayRate); } }
    }

    public class FundBalanceIndicators
    {
        public decimal CarryIn { get; set; }
        public decimal YearIncome { get; set; }
        public decimal YearExpense { get; set; }
        public decimal YearNet { get; set; }
        public decimal YearEndTotal { get; set; }
    }

    public class YearlyBalanceRow
    {
        public int Year { get; set; }
        public decimal CarryIn { get; set; }
        public decimal YearIncome { get; set; }
        public decimal YearExpense { get; set; }
        public decimal YearNet { get; set; }
        public decimal YearEndTotal { get; set; }
    }

    public class ReminderItem
    {
        public string Category { get; set; }
        public long? MemberId { get; set; }
        public long? ActivityId { get; set; }
        public string Name { get; set; }
        public string Level { get; set; }
        public string Summary { get; set; }
        public string Detail { get; set; }
        public string Extra1 { get; set; }
        public string Extra2 { get; set; }
    }

    public class ReminderBundle
    {
        public List<ReminderItem> DuesArrears { get; set; }
        public List<ReminderItem> OrgLifeAbsence { get; set; }
        public List<ReminderItem> PoliticalBirthday { get; set; }
        public ReminderBundle() { DuesArrears = new List<ReminderItem>(); OrgLifeAbsence = new List<ReminderItem>(); PoliticalBirthday = new List<ReminderItem>(); }
        public bool HasStartupPopup { get { return DuesArrears.Count > 0 || OrgLifeAbsence.Count > 0; } }
    }

    public class DuesEditRow
    {
        public long MemberId { get; set; }
        public string MemberName { get; set; }
        public string AmountText { get; set; }
        public bool IsPaid { get; set; }
        public DuesEditRow() { MemberName = ""; AmountText = ""; }
    }

    public class DuesArrearsInfo
    {
        public string Level { get; set; }
        public int StreakMonths { get; set; }
        public List<string> UnpaidMonthList { get; set; }
        public string DisplayText { get; set; }
        public DuesArrearsInfo() { Level = "None"; UnpaidMonthList = new List<string>(); DisplayText = ""; }
    }

    public class AttendanceWarningInfo
    {
        public string Level { get; set; }
        public int MissedMonths { get; set; }
        public List<string> MissedMonthList { get; set; }
        public bool ShouldRemind { get { return Level != "None"; } }
        public string DisplayText { get; set; }
        public AttendanceWarningInfo() { Level = "None"; MissedMonthList = new List<string>(); DisplayText = ""; }
    }

    public class CommitteeBuildResult
    {
        public List<string> AddedNames { get; set; }
        public List<string> MissingNames { get; set; }
        public List<string> AmbiguousNames { get; set; }
        public int SkippedExisting { get; set; }
        public CommitteeBuildResult() { AddedNames = new List<string>(); MissingNames = new List<string>(); AmbiguousNames = new List<string>(); }
    }

    public class MemberImportRow
    {
        public int RowNo { get; set; }
        public string Name { get; set; }
        public string IdCard { get; set; }
        public string Phone { get; set; }
        public string WorkUnit { get; set; }
        public string AdminDuty { get; set; }
        public string WorkUnitAddress { get; set; }
        public string JoinDateText { get; set; }
        public string JoinBranchDateText { get; set; }
        public string LeaveBranchDateText { get; set; }
        public string Remark { get; set; }
        public DateTime? JoinDate { get; set; }
        public DateTime? JoinBranchDate { get; set; }
        public DateTime? LeaveBranchDate { get; set; }
        public string ErrorText { get; set; }
        public bool IsValid { get { return string.IsNullOrEmpty(ErrorText); } }
        public MemberImportRow() { Name = ""; IdCard = ""; Phone = ""; WorkUnit = ""; AdminDuty = ""; WorkUnitAddress = ""; JoinDateText = ""; JoinBranchDateText = ""; LeaveBranchDateText = ""; Remark = ""; ErrorText = ""; }
    }
}
