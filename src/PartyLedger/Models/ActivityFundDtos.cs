using System;
using System.Collections.Generic;
using PartyLedger.Utils;

namespace PartyLedger.Models
{
    /// <summary>首页 / 支委会概况统计（只统计人数与次数，不做任何法定人数判断）。</summary>
    public class ActivityOverview
    {
        public int Year { get; set; }
        /// <summary>本年度全部活动（含支委会、含已取消）。</summary>
        public int TotalCount { get; set; }
        public int PlannedCount { get; set; }
        public int DoneCount { get; set; }
        public int CancelledCount { get; set; }
        /// <summary>本年度已开展且计入组织生活考勤的活动数。</summary>
        public int OrgLifeDoneCount { get; set; }
        /// <summary>本年度支委会记录数（计划中 + 已开展，不含已取消）——首页「本年度共召开支委会 X 次」口径。</summary>
        public int CommitteeRecordedCount { get; set; }
        public int CommitteeDoneCount { get; set; }
        public int CommitteePlanCount { get; set; }
        public int CommitteeCancelledCount { get; set; }
        /// <summary>本年度支委会全部记录数（含已取消）。</summary>
        public int CommitteeTotalCount { get; set; }
        /// <summary>本年度最近一次未取消支委会的会议时间（含未来的计划记录，按开始时间取最大值）。</summary>
        public DateTime? LatestCommitteeDate { get; set; }
        public DateTime? LatestCommitteeStartTime { get; set; }
        public string LatestCommitteeDateText
        {
            get { return LatestCommitteeDate.HasValue ? LatestCommitteeDate.Value.ToString("yyyy-MM-dd") : ""; }
        }
    }

    /// <summary>组织生活考勤统计（仅统计已开展且计入组织生活的活动，人数口径与 Activity 模型一致）。</summary>
    public class OrgLifeStats
    {
        public int Year { get; set; }
        public int ActivityCount { get; set; }
        public int ExpectedCount { get; set; }
        public int ActualCount { get; set; }
        public int AbsentCount { get; set; }
        public decimal AttendanceRate { get; set; }
        public string AttendanceRateText { get { return MoneyHelper.Percent(AttendanceRate); } }
    }

    /// <summary>支部委员会会议统计（未取消 = 计划中 + 已开展）。</summary>
    public class CommitteeStats
    {
        public DateTime? From { get; set; }
        public DateTime? To { get; set; }
        /// <summary>含已取消的全部支委会记录数。</summary>
        public int TotalCount { get; set; }
        /// <summary>未取消（计划中 + 已开展）的支委会记录数。</summary>
        public int RecordedCount { get; set; }
        public int PlanCount { get; set; }
        public int DoneCount { get; set; }
        public int CancelledCount { get; set; }
        /// <summary>扩大会议次数（未取消记录中 IsExpanded=true）。</summary>
        public int ExpandedCount { get; set; }
        public int ExpectedTotal { get; set; }
        public int ActualTotal { get; set; }
        public int AbsentTotal { get; set; }
        public DateTime? LatestMeetingDate { get; set; }
    }

    /// <summary>某活动关联的经费收支汇总（不修改任何流水）。</summary>
    public class ActivityFundSummary
    {
        public long ActivityId { get; set; }
        public int Count { get; set; }
        public int IncomeCount { get; set; }
        public int ExpenseCount { get; set; }
        public decimal IncomeTotal { get; set; }
        public decimal ExpenseTotal { get; set; }
        public List<FundTransaction> Transactions { get; set; }
        public ActivityFundSummary() { Transactions = new List<FundTransaction>(); }
    }

    /// <summary>单账别（或两账合并）的账面汇总。</summary>
    public class FundAccountSummary
    {
        public string FundType { get; set; }
        public decimal Opening { get; set; }
        public decimal TotalIncome { get; set; }
        public decimal TotalExpense { get; set; }
        public decimal Balance { get; set; }
        public int Count { get; set; }
        public string BalanceText { get { return MoneyHelper.FormatMoney2(Balance); } }
    }

    /// <summary>保存支出前的结余模拟结果（超结余只警告，不阻断）。</summary>
    public class OverdraftCheck
    {
        public bool NeedsWarning { get; set; }
        public decimal CurrentBalance { get; set; }
        public decimal ProjectedBalance { get; set; }
        public string Message { get; set; }
        public OverdraftCheck() { Message = ""; }
    }
}
