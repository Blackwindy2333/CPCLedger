using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using PartyLedger.Core;
using PartyLedger.Data;
using PartyLedger.Models;
using PartyLedger.UI;
using PartyLedger.Utils;

namespace PartyLedger.Services
{
    /// <summary>
    /// Word 导出：通用会议记录（表格式/公文叙述式、单篇/汇编）、支委会专属 Word、
    /// 党费月度明细与支部年度汇总、经费收支明细、历年结余与当年结余。
    /// 纯 OpenXML 文本表格，无图片、无 Office COM；所有金额用 decimal 原值累加。
    /// </summary>
    public class WordExportService
    {
        private readonly DbContext _db;
        private readonly SettingsService _settings;
        private readonly ActivityRepo _activityRepo;
        private readonly FundTransactionRepo _fundTxRepo;
        private readonly DuesService _duesService;
        private readonly FundService _fundService;

        public WordExportService(DbContext db = null)
        {
            _db = db ?? new DbContext();
            _settings = new SettingsService(_db);
            _activityRepo = new ActivityRepo(_db);
            _fundTxRepo = new FundTransactionRepo(_db);
            _duesService = new DuesService(_db);
            _fundService = new FundService(_db);
        }

        #region 默认文件名（Suggest）

        /// <summary>通用会议单篇默认文件名：会议记录_yyyyMMdd_Title.docx。</summary>
        public static string SuggestMeetingFileName(Activity activity)
        {
            if (activity == null) throw new ArgumentNullException("activity");
            return "会议记录_" + activity.StartTime.ToString("yyyyMMdd", CultureInfo.InvariantCulture)
                + "_" + SafeFilePart(activity.Title) + ".docx";
        }

        /// <summary>支委会会议单篇默认文件名：支委会会议记录_yyyyMMdd_Title.docx。</summary>
        public static string SuggestCommitteeMeetingFileName(Activity activity)
        {
            if (activity == null) throw new ArgumentNullException("activity");
            return "支委会会议记录_" + activity.StartTime.ToString("yyyyMMdd", CultureInfo.InvariantCulture)
                + "_" + SafeFilePart(activity.Title) + ".docx";
        }

        /// <summary>通用会议汇编默认文件名：会议记录汇编_{year}年_yyyyMMdd_HHmmss.docx。</summary>
        public static string SuggestMeetingBatchFileName(DateTime? now = null)
        {
            DateTime t = now ?? DateTime.Now;
            return "会议记录汇编_" + t.Year.ToString(CultureInfo.InvariantCulture) + "年_"
                + t.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture) + ".docx";
        }

        /// <summary>支委会会议汇编默认文件名：支部委员会会议记录汇编_{year}年_yyyyMMdd_HHmmss.docx。</summary>
        public static string SuggestCommitteeMeetingBatchFileName(DateTime? now = null)
        {
            DateTime t = now ?? DateTime.Now;
            return "支部委员会会议记录汇编_" + t.Year.ToString(CultureInfo.InvariantCulture) + "年_"
                + t.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture) + ".docx";
        }

        /// <summary>党费月度明细默认文件名：党费按月明细_{ym}.docx。</summary>
        public static string SuggestDuesMonthFileName(string ym)
        {
            return "党费按月明细_" + (ym ?? "").Trim() + ".docx";
        }

        /// <summary>支部党费年度汇总默认文件名：支部党费年度汇总_{year}.docx。</summary>
        public static string SuggestDuesYearFileName(int year)
        {
            return "支部党费年度汇总_" + year.ToString(CultureInfo.InvariantCulture) + ".docx";
        }

        /// <summary>收支明细默认文件名：收支明细表.docx。</summary>
        public static string SuggestFundDetailFileName()
        {
            return "收支明细表.docx";
        }

        /// <summary>历年结余与当年结余默认文件名：历年结余与当年结余_{year}.docx。</summary>
        public static string SuggestFundBalanceFileName(int year)
        {
            return "历年结余与当年结余_" + year.ToString(CultureInfo.InvariantCulture) + ".docx";
        }

        #endregion

        #region 通用会议 Word（§8.3）

        /// <summary>导出单篇通用会议记录。BranchCommittee 记录从通用入口导出时同样支持（§8.3）。</summary>
        public string ExportMeetingWord(long activityId, WordExportLayout layout, string filePath = null)
        {
            ValidateLayout(layout);
            Activity a = LoadActivity(activityId);
            return ExportMeetingDocuments(new List<Activity> { a }, layout, filePath, false, true);
        }

        /// <summary>按 Id 集合批量导出通用会议汇编（按 StartTime ASC, Id ASC；篇间分页、末尾不分页）。</summary>
        public string ExportMeetingsWord(IList<long> activityIds, WordExportLayout layout, string filePath = null)
        {
            ValidateLayout(layout);
            List<Activity> list = LoadActivitiesByIds(activityIds);
            return ExportMeetingDocuments(list, layout, filePath, false, false);
        }

        /// <summary>按已选活动集合批量导出通用会议汇编（先按 Id 重读并挂载出席人员，按时间升序成册）。</summary>
        public string ExportMeetingsWord(IList<Activity> activities, WordExportLayout layout, string filePath = null)
        {
            ValidateLayout(layout);
            List<Activity> list = LoadActivitiesFromSelection(activities);
            return ExportMeetingDocuments(list, layout, filePath, false, false);
        }

        private string ExportMeetingDocuments(List<Activity> ordered, WordExportLayout layout, string filePath, bool committee, bool single)
        {
            if (committee)
            {
                foreach (Activity a in ordered)
                {
                    if (a == null || !string.Equals(a.TypeCode, ActivityTypes.BranchCommittee, StringComparison.Ordinal))
                        throw new ArgumentException("支委会会议专属导出仅支持支部委员会类型的活动记录。", "ordered");
                }
            }

            string defaultName;
            if (single)
                defaultName = committee ? SuggestCommitteeMeetingFileName(ordered[0]) : SuggestMeetingFileName(ordered[0]);
            else
                defaultName = committee ? SuggestCommitteeMeetingBatchFileName() : SuggestMeetingBatchFileName();
            string target = ResolvePath(filePath, defaultName);
            ExportTheme theme = LoadTheme();

            return WriteDocument(target, delegate(WordBuilder wb)
            {
                if (layout == WordExportLayout.Table)
                    wb.SetPageSetup(false);
                else
                    wb.SetPageSetup(false, 1701, 1418, 1588, 1474);

                for (int i = 0; i < ordered.Count; i++)
                {
                    wb.AddPageBreakIfNotFirst(i == 0);
                    if (committee)
                    {
                        if (layout == WordExportLayout.Table) RenderCommitteeTable(wb, ordered[i], theme);
                        else RenderCommitteeNarrative(wb, ordered[i], theme);
                    }
                    else
                    {
                        if (layout == WordExportLayout.Table) RenderGeneralTable(wb, ordered[i], theme);
                        else RenderGeneralNarrative(wb, ordered[i], theme);
                    }
                }
            });
        }

        private static void RenderGeneralTable(WordBuilder wb, Activity a, ExportTheme theme)
        {
            WordParaStyle body = MakeBody(theme);
            WordParaStyle title = WordParaStyle.Make(theme.TitleFont, 18, true, true);
            wb.AddParagraph(GetGeneralMeetingTitle(a), title);
            if (!string.IsNullOrEmpty(theme.BranchFullName))
                wb.AddParagraph("（" + theme.BranchFullName + "）", WordParaStyle.Make(theme.BodyFont, 12, false, true));

            int[] w4 = { 1500, 2979, 1500, 2979 };
            Table tbl = wb.CreateTable(w4);
            string headText = (a.TypeName ?? "") +
                ((a.IsExpanded && a.TypeCode == ActivityTypes.BranchCommittee) ? "（扩大）" : "");
            wb.AddTableRow(tbl, w4, R(C(0, 4, headText, true)), body, true);
            wb.AddTableRow(tbl, w4, R(C(0, 1, "时间"), C(1, 3, DateHelper.FormatCnPeriod(a.StartTime, a.EndTime))), body);
            wb.AddTableRow(tbl, w4, R(C(0, 1, "地点"), C(1, 3, OrDash(a.Location))), body);
            wb.AddTableRow(tbl, w4, R(C(0, 1, "主持人"), C(1, 1, a.HostName ?? ""), C(2, 1, "记录人"), C(3, 1, a.RecorderName ?? "")), body);
            if (a.TypeCode == ActivityTypes.PartyLecture)
            {
                wb.AddTableRow(tbl, w4, R(C(0, 1, "授课人"), C(1, 1, a.TeacherName ?? ""),
                    C(2, 1, "授课形式"), C(3, 1, a.LectureForm ?? "")), body);
            }
            wb.AddTableRow(tbl, w4, R(C(0, 1, "应到人数"), C(1, 1, a.ExpectedCount + " 人"),
                C(2, 1, "实到人数"), C(3, 1, a.ActualCount + " 人")), body);
            wb.AddTableRow(tbl, w4, R(C(0, 1, "缺席人数"), C(1, 1, a.AbsentCount + " 人"),
                C(2, 1, "状态"), C(3, 1, EnumText.ActivityStatusText(a.Status))), body);
            wb.AddTableRow(tbl, w4, R(C(0, 1, "出席人员"), C(1, 3, OrNone(a.PresentNamesText))), body);
            wb.AddTableRow(tbl, w4, R(C(0, 1, "缺席及原因"), C(1, 3, OrNone(a.AbsentText))), body);
            wb.AddTableRow(tbl, w4, R(C(0, 1, "列席人员"), C(1, 3, OrNone(a.GuestsText))), body);
            AddLabeledBlock(wb, tbl, w4, "会议议题", OrDefault(a.Topics, "（无）"), body);
            AddLabeledBlock(wb, tbl, w4, "会议（活动）主要内容", OrDefault(a.Content, "（正文待补充）"), body);
            if (!string.IsNullOrWhiteSpace(a.Decision))
                AddLabeledBlock(wb, tbl, w4, "会议决议（议定事项）", a.Decision, body);
            if (!string.IsNullOrWhiteSpace(a.DutyAndDeadline))
                AddLabeledBlock(wb, tbl, w4, "责任分工与完成时限", a.DutyAndDeadline, body);
            if (!string.IsNullOrWhiteSpace(a.ImplementationNote))
                AddLabeledBlock(wb, tbl, w4, "落实情况备注", a.ImplementationNote, body);

            wb.AddParagraph("主持人签字：______________　　记录人签字：______________", body);
            wb.AddParagraph("党支部书记审核签字：______________　　　　年　　月　　日", body);
        }

        private static void RenderGeneralNarrative(WordBuilder wb, Activity a, ExportTheme theme)
        {
            WordParaStyle title = WordParaStyle.Make(theme.TitleFont, 22, true, true);
            title.LinePt = 34;
            WordParaStyle nb = MakeNarrativeBody(theme);
            WordParaStyle right = MakeRightStyle(nb);

            string titleText = (a.Title ?? "").Trim();
            if (titleText.IndexOf("记录", StringComparison.Ordinal) < 0) titleText += "记录";
            wb.AddParagraph(titleText, title);

            wb.AddParagraph("时间：" + DateHelper.FormatCnPeriod(a.StartTime, a.EndTime) + "。地点：" + OrDash(a.Location) + "。", nb);
            wb.AddParagraph("主持人：" + OrDash(a.HostName) + "。记录人：" + OrDash(a.RecorderName) +
                "。本次会议应到 " + a.ExpectedCount + " 人，实到 " + a.ActualCount + " 人，缺席 " + a.AbsentCount + " 人。", nb);
            wb.AddParagraph("出席人员：" + OrNone(a.PresentNamesText) + "。", nb);
            wb.AddParagraph("缺席人员及原因：" + OrNone(a.AbsentText) + "。", nb);
            wb.AddParagraph("列席人员：" + OrNone(a.GuestsText) + "。", nb);
            if (a.TypeCode == ActivityTypes.PartyLecture)
                wb.AddParagraph("本次党课授课人：" + OrDash(a.TeacherName) + "，授课形式：" + OrDash(a.LectureForm) + "。", nb);

            if (!string.IsNullOrWhiteSpace(a.Topics))
            {
                wb.AddParagraph("会议议题：", nb);
                wb.AddMultiline(a.Topics, nb);
            }
            wb.AddParagraph("会议内容：", nb);
            wb.AddMultiline(a.Content, nb);
            if (!string.IsNullOrWhiteSpace(a.Decision))
            {
                wb.AddParagraph("会议决议（议定事项）：", nb);
                wb.AddMultiline(a.Decision, nb);
            }
            wb.AddParagraph("散会。", nb);
            wb.AddParagraph("主持人签字：" + OrDash(a.HostName) + "　　记录人签字：" + OrDash(a.RecorderName), right);
            wb.AddParagraph(string.Format(CultureInfo.InvariantCulture, "{0} 年 {1} 月 {2} 日",
                a.StartTime.Year, a.StartTime.Month, a.StartTime.Day), right);
        }

        private static string GetGeneralMeetingTitle(Activity a)
        {
            switch (a.TypeCode)
            {
                case ActivityTypes.BranchAssembly: return "支部党员大会会议记录";
                case ActivityTypes.BranchCommittee: return "支部委员会会议记录";
                case ActivityTypes.GroupMeeting:
                    return string.IsNullOrWhiteSpace(a.GroupName) ? "党小组会会议记录" : a.GroupName.Trim() + "会议记录";
                case ActivityTypes.PartyLecture: return "党课记录";
                default:
                    string tn = string.IsNullOrWhiteSpace(a.TypeName) ? "会议活动" : a.TypeName.Trim();
                    return tn + "记录";
            }
        }

        #endregion

        #region 支委会专属 Word（§8.4）

        /// <summary>导出单篇支委会会议记录（表格式或支委会公文叙述式）。</summary>
        public string ExportCommitteeMeetingWord(long activityId, WordExportLayout layout, string filePath = null)
        {
            ValidateLayout(layout);
            Activity a = LoadActivity(activityId);
            return ExportMeetingDocuments(new List<Activity> { a }, layout, filePath, true, true);
        }

        /// <summary>按 Id 集合批量导出支委会会议记录汇编。</summary>
        public string ExportCommitteeMeetingsWord(IList<long> activityIds, WordExportLayout layout, string filePath = null)
        {
            ValidateLayout(layout);
            List<Activity> list = LoadActivitiesByIds(activityIds);
            return ExportMeetingDocuments(list, layout, filePath, true, false);
        }

        /// <summary>按已选会议集合批量导出支委会会议记录汇编。</summary>
        public string ExportCommitteeMeetingsWord(IList<Activity> activities, WordExportLayout layout, string filePath = null)
        {
            ValidateLayout(layout);
            List<Activity> list = LoadActivitiesFromSelection(activities);
            return ExportMeetingDocuments(list, layout, filePath, true, false);
        }

        private static void RenderCommitteeTable(WordBuilder wb, Activity a, ExportTheme theme)
        {
            WordParaStyle body = MakeBody(theme);
            WordParaStyle title = WordParaStyle.Make(theme.TitleFont, 18, true, true);
            wb.AddParagraph(a.IsExpanded ? "支部委员会扩大会议记录" : "支部委员会会议记录", title);
            if (!string.IsNullOrEmpty(theme.BranchFullName))
                wb.AddParagraph("（" + theme.BranchFullName + "）", WordParaStyle.Make(theme.BodyFont, 12, false, true));

            int[] w4 = { 1500, 2979, 1500, 2979 };
            Table tbl = wb.CreateTable(w4);
            wb.AddTableRow(tbl, w4, R(C(0, 4, a.IsExpanded ? "支部委员会（扩大）会议" : "支部委员会会议", true)), body, true);
            wb.AddTableRow(tbl, w4, R(C(0, 1, "会议时间"), C(1, 3, DateHelper.FormatCnPeriod(a.StartTime, a.EndTime))), body);
            wb.AddTableRow(tbl, w4, R(C(0, 1, "会议地点"), C(1, 3, OrDash(a.Location))), body);
            wb.AddTableRow(tbl, w4, R(C(0, 1, "主持人"), C(1, 1, OrDash(a.HostName)), C(2, 1, "记录人"), C(3, 1, OrDash(a.RecorderName))), body);
            wb.AddTableRow(tbl, w4, R(C(0, 1, "应到委员"), C(1, 1, a.ExpectedCount + " 人"), C(2, 1, "实到委员"), C(3, 1, a.ActualCount + " 人")), body);
            wb.AddTableRow(tbl, w4, R(C(0, 1, "出席人员"), C(1, 3, OrNone(a.PresentNamesText))), body);
            wb.AddTableRow(tbl, w4, R(C(0, 1, "缺席人员及原因"), C(1, 3, OrNone(a.AbsentText))), body);
            wb.AddTableRow(tbl, w4, R(C(0, 1, "列席人员"), C(1, 3, OrNone(a.GuestsText))), body);
            AddLabeledBlock(wb, tbl, w4, "会议议题", a.Topics ?? "", body);
            AddLabeledBlock(wb, tbl, w4, "讨论发言与会议主要内容", a.Content ?? "", body);
            AddLabeledBlock(wb, tbl, w4, "会议议定事项（决议）", OrDefault(a.Decision, "（无）"), body);
            AddLabeledBlock(wb, tbl, w4, "责任分工与完成时限", OrDefault(a.DutyAndDeadline, "（待明确）"), body);
            AddLabeledBlock(wb, tbl, w4, "落实情况备注", OrDefault(a.ImplementationNote, "（待补充）"), body);

            wb.AddParagraph("主持人签字：______________　　记录人签字：______________", body);
            wb.AddParagraph("党支部书记审核：______________　　　　年　　月　　日", body);
        }

        private static void RenderCommitteeNarrative(WordBuilder wb, Activity a, ExportTheme theme)
        {
            WordParaStyle title = WordParaStyle.Make(theme.TitleFont, 22, true, true);
            title.LinePt = 34;
            WordParaStyle nb = MakeNarrativeBody(theme);
            WordParaStyle right = MakeRightStyle(nb);

            string titleText = (a.Title ?? "").Trim();
            if (string.IsNullOrEmpty(titleText))
                titleText = a.IsExpanded ? "支部委员会扩大会议记录" : "支部委员会会议记录";
            else if (titleText.IndexOf("记录", StringComparison.Ordinal) < 0)
                titleText += "记录";
            wb.AddParagraph(titleText, title);

            wb.AddParagraph("时间：" + DateHelper.FormatCnPeriod(a.StartTime, a.EndTime) + "。地点：" + OrDash(a.Location) + "。", nb);
            wb.AddParagraph("主持人：" + OrDash(a.HostName) + "。记录人：" + OrDash(a.RecorderName) +
                "。本次会议应到委员 " + a.ExpectedCount + " 人，实到委员 " + a.ActualCount + " 人，缺席委员 " + a.AbsentCount + " 人。", nb);
            wb.AddParagraph("出席人员：" + OrNone(a.PresentNamesText) + "。", nb);
            wb.AddParagraph("缺席人员及原因：" + OrNone(a.AbsentText) + "。", nb);
            wb.AddParagraph("列席人员：" + OrNone(a.GuestsText) + "。", nb);

            if (!string.IsNullOrWhiteSpace(a.Topics))
            {
                wb.AddParagraph("会议议题：", nb);
                wb.AddMultiline(a.Topics, nb);
            }
            wb.AddParagraph("讨论发言与会议主要内容：", nb);
            wb.AddMultiline(a.Content, nb);

            wb.AddParagraph("会议议定事项（决议）：", nb);
            wb.AddMultiline(a.Decision, nb);
            wb.AddParagraph("责任分工与完成时限：", nb);
            wb.AddMultiline(a.DutyAndDeadline, nb);
            if (!string.IsNullOrWhiteSpace(a.ImplementationNote))
            {
                wb.AddParagraph("落实情况：", nb);
                wb.AddMultiline(a.ImplementationNote, nb);
            }
            wb.AddParagraph("散会。", nb);
            wb.AddParagraph("主持人签字：" + OrDash(a.HostName) + "　　记录人签字：" + OrDash(a.RecorderName), right);
            wb.AddParagraph(string.Format(CultureInfo.InvariantCulture, "{0} 年 {1} 月 {2} 日",
                a.StartTime.Year, a.StartTime.Month, a.StartTime.Day), right);
        }

        #endregion

        #region 党费 Word（§8.7 第1、2项）

        /// <summary>导出党费单月明细（A4 横向 6 列，含合计行与落款）。</summary>
        public string ExportDuesMonthWord(string yearMonth, bool includeTransferred = false, string filePath = null)
        {
            string ym = (yearMonth ?? "").Trim();
            if (!DateHelper.IsValidMonth(ym))
                throw new ArgumentException("年月格式必须为 yyyy-MM。", "yearMonth");

            DuesMonthSummary s = _duesService.GetMonthSummary(ym, includeTransferred);
            ExportTheme theme = LoadTheme();
            string target = ResolvePath(filePath, SuggestDuesMonthFileName(ym));
            return WriteDocument(target, delegate(WordBuilder wb)
            {
                wb.SetPageSetup(true, 1134, 1134, 1134, 1134);
                WordParaStyle title = WordParaStyle.Make(theme.TitleFont, 18, true, true);
                wb.AddParagraph(theme.BranchFullName + ym + "党费收缴明细表", title);
                wb.AddParagraph("单位：元（金额手动登记不舍入；“/”为手工标记空缺，不计入未缴纳统计与基数）",
                    WordParaStyle.Make(theme.BodyFont, 11, false, false));

                WordParaStyle body = MakeBody(theme);
                int[] w6 = { 900, 2200, 2200, 2600, 2670, 4000 };
                Table tbl = wb.CreateTable(w6);
                wb.AddTableRow(tbl, w6, R(C(0, 1, "序号", true), C(1, 1, "姓名", true), C(2, 1, "所属月份", true),
                    C(3, 1, "缴费金额(元)", true), C(4, 1, "是否缴纳", true), C(5, 1, "状态", true)), body, true);

                List<DuesMonthCellSummary> rows = s.Rows ?? new List<DuesMonthCellSummary>();
                for (int i = 0; i < rows.Count; i++)
                {
                    DuesMonthCellSummary r = rows[i];
                    string status = r.StatusText;
                    if (status == "/" || r.AmountDisplay == "/")
                    {
                        status = "/";
                        wb.AddTableRow(tbl, w6, R(C(0, 1, (i + 1).ToString(CultureInfo.InvariantCulture)),
                            C(1, 1, r.MemberName ?? ""), C(2, 1, ym), C(3, 1, "/"), C(4, 1, "—"), C(5, 1, "/")), body);
                    }
                    else if (r.Paid)
                    {
                        wb.AddTableRow(tbl, w6, R(C(0, 1, (i + 1).ToString(CultureInfo.InvariantCulture)),
                            C(1, 1, r.MemberName ?? ""), C(2, 1, ym), C(3, 1, r.AmountDisplay ?? ""),
                            C(4, 1, "是"), C(5, 1, "已缴")), body);
                    }
                    else
                    {
                        wb.AddTableRow(tbl, w6, R(C(0, 1, (i + 1).ToString(CultureInfo.InvariantCulture)),
                            C(1, 1, r.MemberName ?? ""), C(2, 1, ym), C(3, 1, r.AmountDisplay ?? ""),
                            C(4, 1, "否"), C(5, 1, "未缴")), body);
                    }
                }

                string summaryText = "基数 " + s.BaseCount + " 人，已缴 " + s.PaidCount + " 人，未缴 " + s.UnpaidCount +
                    " 人，“/” " + s.SlashCount + " 人";
                wb.AddTableRow(tbl, w6, R(C(0, 3, "合计", true), C(3, 1, MoneyHelper.FormatDues(s.PaidAmountSum), true),
                    C(4, 2, summaryText, true)), body);

                DateTime today = DateTime.Today;
                WordParaStyle sign = MakeRightStyle(body);
                wb.AddParagraph("党支部：" + theme.BranchFullName, sign);
                wb.AddParagraph("制表人：________　审核：________　" + string.Format(CultureInfo.InvariantCulture,
                    "{0}年{1}月{2}日", today.Year, today.Month, today.Day), sign);
            });
        }

        /// <summary>导出支部党费年度汇总（A4 纵向：各月汇总 7 列 + 各党员年度汇总 5 列 + 合计行）。</summary>
        public string ExportBranchDuesYearWord(int year, bool includeTransferred = false, string filePath = null)
        {
            ValidateYear(year);
            BranchYearDuesSummary s = _duesService.GetBranchYearSummary(year, includeTransferred);
            ExportTheme theme = LoadTheme();
            string target = ResolvePath(filePath, SuggestDuesYearFileName(year));
            return WriteDocument(target, delegate(WordBuilder wb)
            {
                wb.SetPageSetup(false);
                WordParaStyle title = WordParaStyle.Make(theme.TitleFont, 18, true, true);
                wb.AddParagraph(theme.BranchFullName + year.ToString(CultureInfo.InvariantCulture) + "年度党费收缴汇总表", title);
                WordParaStyle body = MakeBody(theme);
                WordParaStyle heading = WordParaStyle.Make(theme.BodyFont, 12, true, false);
                heading.LinePt = 22;
                wb.AddParagraph("各月党费收缴汇总", heading);

                int[] wm = { 1400, 1100, 1100, 1100, 1100, 1158, 2000 };
                Table t1 = wb.CreateTable(wm);
                wb.AddTableRow(t1, wm, R(C(0, 1, "月份", true), C(1, 1, "基数人数", true), C(2, 1, "已缴人数", true),
                    C(3, 1, "未缴人数", true), C(4, 1, "“/”人数", true), C(5, 1, "缴纳率", true),
                    C(6, 1, "已缴金额合计(元)", true)), body, true);
                List<DuesMonthSummary> months = s.MonthlyRows ?? new List<DuesMonthSummary>();
                for (int i = 0; i < 12; i++)
                {
                    DuesMonthSummary m = i < months.Count ? months[i] : new DuesMonthSummary();
                    wb.AddTableRow(t1, wm, R(C(0, 1, (i + 1).ToString(CultureInfo.InvariantCulture) + "月"),
                        C(1, 1, m.BaseCount.ToString(CultureInfo.InvariantCulture)),
                        C(2, 1, m.PaidCount.ToString(CultureInfo.InvariantCulture)),
                        C(3, 1, m.UnpaidCount.ToString(CultureInfo.InvariantCulture)),
                        C(4, 1, m.SlashCount.ToString(CultureInfo.InvariantCulture)),
                        C(5, 1, MoneyHelper.Percent(m.PayRate)),
                        C(6, 1, MoneyHelper.FormatDues(m.PaidAmountSum))), body);
                }
                wb.AddTableRow(t1, wm, R(C(0, 1, "全年合计/人次", true),
                    C(1, 1, s.TotalBasePersonTimes.ToString(CultureInfo.InvariantCulture), true),
                    C(2, 1, s.TotalPaidPersonTimes.ToString(CultureInfo.InvariantCulture), true),
                    C(3, 1, s.TotalUnpaidPersonTimes.ToString(CultureInfo.InvariantCulture), true),
                    C(4, 1, s.TotalSlashPersonTimes.ToString(CultureInfo.InvariantCulture), true),
                    C(5, 1, MoneyHelper.Percent(s.OverallPayRate), true),
                    C(6, 1, MoneyHelper.FormatDues(s.TotalPaidAmount), true)), body);

                wb.AddParagraph("", body);
                wb.AddParagraph("各党员年度党费汇总", heading);

                int[] wp = { 2200, 1500, 1500, 1500, 2258 };
                Table t2 = wb.CreateTable(wp);
                wb.AddTableRow(t2, wp, R(C(0, 1, "姓名", true), C(1, 1, "已缴月数", true), C(2, 1, "未缴月数", true),
                    C(3, 1, "“/”月数", true), C(4, 1, "已缴金额合计(元)", true)), body, true);
                List<MemberDuesYearSummary> members = s.MemberSummaries ?? new List<MemberDuesYearSummary>();
                int sumPaid = 0, sumUnpaid = 0, sumSlash = 0;
                decimal sumAmount = 0m;
                foreach (MemberDuesYearSummary m in members)
                {
                    sumPaid += m.PaidMonths;
                    sumUnpaid += m.UnpaidMonths;
                    sumSlash += m.SlashMonths;
                    sumAmount += m.PaidAmountSum;
                    wb.AddTableRow(t2, wp, R(C(0, 1, m.MemberName ?? ""),
                        C(1, 1, m.PaidMonths.ToString(CultureInfo.InvariantCulture)),
                        C(2, 1, m.UnpaidMonths.ToString(CultureInfo.InvariantCulture)),
                        C(3, 1, m.SlashMonths.ToString(CultureInfo.InvariantCulture)),
                        C(4, 1, MoneyHelper.FormatDues(m.PaidAmountSum))), body);
                }
                wb.AddTableRow(t2, wp, R(C(0, 1, "合计", true),
                    C(1, 1, sumPaid.ToString(CultureInfo.InvariantCulture), true),
                    C(2, 1, sumUnpaid.ToString(CultureInfo.InvariantCulture), true),
                    C(3, 1, sumSlash.ToString(CultureInfo.InvariantCulture), true),
                    C(4, 1, MoneyHelper.FormatDues(sumAmount), true)), body);

                WordParaStyle note = WordParaStyle.Make(theme.BodyFont, 11, false, false);
                note.LinePt = 18;
                wb.AddParagraph("注：本表按党费按月登记的手工记录汇总，“/”月份已剔除出基数与未缴纳统计。", note);
                DateTime today = DateTime.Today;
                WordParaStyle sign = MakeRightStyle(body);
                wb.AddParagraph("党支部：" + theme.BranchFullName, sign);
                wb.AddParagraph("制表人：________　审核：________　" + string.Format(CultureInfo.InvariantCulture,
                    "{0}年{1}月{2}日", today.Year, today.Month, today.Day), sign);
            });
        }

        /// <summary>ExportBranchDuesYearWord 的等价别名，供页面按“党费年度汇总”命名直接调用。</summary>
        public string ExportDuesYearWord(int year, bool includeTransferred = false, string filePath = null)
        {
            return ExportBranchDuesYearWord(year, includeTransferred, filePath);
        }

        #endregion

        #region 经费收支与结余 Word（§8.7 第3、4项）

        /// <summary>
        /// 导出收支明细 Word（A4 横向 11 列）。fundTypeOrNull 为“党建经费”或“党费”时导出单账；
        /// 为空、“全部”、“ALL”、“合并”时在同一文档中分页导出两账各自独立的明细表。
        /// from/to 含首尾；direction 可传 In/Out 或 收入/支出；categoryId、keyword 对摘要/凭证号/经办人过滤。
        /// 期初余额 = 该账设置期初 + 起始日期之前的累计收支净额。
        /// </summary>
        public string ExportFundDetailWord(string fundTypeOrNull, DateTime? from = null, DateTime? to = null,
            string direction = null, long? categoryId = null, string keyword = null, string filePath = null)
        {
            if (from.HasValue && to.HasValue && from.Value.Date > to.Value.Date)
                throw new ArgumentException("起始日期不能晚于截止日期。");
            string[] fundTypes = ResolveFundTypes(fundTypeOrNull);
            string dir = NormalizeDirectionFilter(direction);
            string kw = string.IsNullOrWhiteSpace(keyword) ? null : keyword.Trim();
            ExportTheme theme = LoadTheme();
            string target = ResolvePath(filePath, SuggestFundDetailFileName());

            return WriteDocument(target, delegate(WordBuilder wb)
            {
                wb.SetPageSetup(true, 1134, 1134, 1134, 1134);
                for (int i = 0; i < fundTypes.Length; i++)
                {
                    if (i > 0) wb.AddPageBreak();
                    RenderFundDetailAccount(wb, theme, fundTypes[i], from, to, dir, categoryId, kw, i == 0);
                }
            });
        }

        private void RenderFundDetailAccount(WordBuilder wb, ExportTheme theme, string fundType,
            DateTime? from, DateTime? to, string direction, long? categoryId, string keyword, bool isFirstAccount)
        {
            List<FundTransaction> all = _fundTxRepo.GetAllForBalance(fundType) ?? new List<FundTransaction>();
            all = all.OrderBy(t => t.BizDate).ThenBy(t => t.Id).ToList();

            decimal rangeOpening = _fundService.GetOpening(fundType);
            if (from.HasValue)
            {
                DateTime start = from.Value.Date;
                foreach (FundTransaction t in all)
                    if (t.BizDate.Date < start) rangeOpening += t.SignedAmount;
            }

            List<FundTransaction> rows = new List<FundTransaction>();
            foreach (FundTransaction t in all)
            {
                if (from.HasValue && t.BizDate.Date < from.Value.Date) continue;
                if (to.HasValue && t.BizDate.Date > to.Value.Date) continue;
                if (direction != null && t.Direction != direction) continue;
                if (categoryId.HasValue && t.CategoryId != categoryId.Value) continue;
                if (keyword != null)
                {
                    bool hit = ContainsIgnoreCase(t.Summary, keyword) || ContainsIgnoreCase(t.VoucherNo, keyword)
                        || ContainsIgnoreCase(t.HandlerName, keyword);
                    if (!hit) continue;
                }
                rows.Add(t);
            }

            WordParaStyle title = WordParaStyle.Make(theme.TitleFont, 18, true, true);
            wb.AddParagraph(theme.BranchFullName + fundType + "收支明细表", title);
            string period = "统计期间：" + (from.HasValue ? from.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : "不限")
                + " 至 " + (to.HasValue ? to.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : "不限")
                + "　　单位：元";
            wb.AddParagraph(period, WordParaStyle.Make(theme.BodyFont, 11, false, false));

            WordParaStyle tableStyle = WordParaStyle.Make(theme.BodyFont, 10.5, false, false);
            tableStyle.LinePt = 16;
            int[] wf = { 550, 1150, 900, 600, 1750, 2500, 1220, 1220, 1280, 2400, 1000 };
            Table tbl = wb.CreateTable(wf);
            wb.AddTableRow(tbl, wf, R(C(0, 1, "序号", true), C(1, 1, "日期", true), C(2, 1, "账别", true),
                C(3, 1, "收支", true), C(4, 1, "分类", true), C(5, 1, "摘要", true), C(6, 1, "收入(元)", true),
                C(7, 1, "支出(元)", true), C(8, 1, "余额(元)", true), C(9, 1, "凭证号", true),
                C(10, 1, "经办人", true)), tableStyle, true);

            wb.AddTableRow(tbl, wf, R(C(0, 1, "—"), C(1, 1, "期初"), C(2, 1, fundType), C(3, 1, "—"),
                C(4, 1, "期初结转"), C(5, 1, "期初滚存余额"), C(6, 1, ""), C(7, 1, ""),
                C(8, 1, MoneyHelper.FormatMoney2(rangeOpening)), C(9, 1, ""), C(10, 1, "")), tableStyle);

            decimal running = rangeOpening;
            decimal totalIn = 0m, totalOut = 0m;
            for (int i = 0; i < rows.Count; i++)
            {
                FundTransaction t = rows[i];
                if (t.Direction == FundDirections.In) totalIn += t.Amount; else totalOut += t.Amount;
                running += t.SignedAmount;
                string category = !string.IsNullOrWhiteSpace(t.CategoryName) ? t.CategoryName : (t.CategoryNameSnapshot ?? "");
                wb.AddTableRow(tbl, wf, R(C(0, 1, (i + 1).ToString(CultureInfo.InvariantCulture)),
                    C(1, 1, DateHelper.ToDb(t.BizDate)), C(2, 1, t.FundType ?? fundType),
                    C(3, 1, t.Direction == FundDirections.In ? "收入" : "支出"),
                    C(4, 1, category ?? ""), C(5, 1, t.Summary ?? ""),
                    C(6, 1, t.Direction == FundDirections.In ? MoneyHelper.FormatMoney2(t.Amount) : ""),
                    C(7, 1, t.Direction == FundDirections.In ? "" : MoneyHelper.FormatMoney2(t.Amount)),
                    C(8, 1, MoneyHelper.FormatMoney2(running)), C(9, 1, t.VoucherNo ?? ""),
                    C(10, 1, t.HandlerName ?? "")), tableStyle);
            }

            wb.AddTableRow(tbl, wf, R(C(0, 6, "合计", true),
                C(6, 1, MoneyHelper.FormatMoney2(totalIn), true),
                C(7, 1, MoneyHelper.FormatMoney2(totalOut), true),
                C(8, 1, MoneyHelper.FormatMoney2(running), true),
                C(9, 2, "", true)), tableStyle);

            WordParaStyle sign = MakeRightStyle(MakeBody(theme));
            wb.AddParagraph("经办人：________　　　　审核人：________", sign);
        }

        /// <summary>导出选定年度的历年结余与当年结余 Word（A4 横向：选定年 5 指标三列 + 逐年结余一览）。</summary>
        public string ExportFundBalanceWord(int year, string filePath = null)
        {
            ValidateYear(year);
            FundBalanceIndicators jg = _fundService.BuildBalanceIndicators(FundTypes.JG, year);
            FundBalanceIndicators df = _fundService.BuildBalanceIndicators(FundTypes.DF, year);
            FundBalanceIndicators merged = new FundBalanceIndicators
            {
                CarryIn = jg.CarryIn + df.CarryIn,
                YearIncome = jg.YearIncome + df.YearIncome,
                YearExpense = jg.YearExpense + df.YearExpense,
                YearNet = jg.YearNet + df.YearNet,
                YearEndTotal = jg.YearEndTotal + df.YearEndTotal
            };
            List<YearlyBalanceRow> mergedRows = _fundService.BuildYearlyRows(null) ?? new List<YearlyBalanceRow>();
            List<YearlyBalanceRow> jgRows = _fundService.BuildYearlyRows(FundTypes.JG) ?? new List<YearlyBalanceRow>();
            List<YearlyBalanceRow> dfRows = _fundService.BuildYearlyRows(FundTypes.DF) ?? new List<YearlyBalanceRow>();
            ExportTheme theme = LoadTheme();
            string target = ResolvePath(filePath, SuggestFundBalanceFileName(year));

            return WriteDocument(target, delegate(WordBuilder wb)
            {
                wb.SetPageSetup(true, 1134, 1134, 1134, 1134);
                WordParaStyle title = WordParaStyle.Make(theme.TitleFont, 16, true, true);
                wb.AddParagraph(theme.BranchFullName + "历年结余与当年结余汇总表", title);
                wb.AddParagraph(year.ToString(CultureInfo.InvariantCulture) + "年　　单位：元",
                    WordParaStyle.Make(theme.BodyFont, 12, false, true));

                WordParaStyle tableStyle = WordParaStyle.Make(theme.BodyFont, 10.5, false, false);
                tableStyle.LinePt = 16;
                int[] wbWidths = { 1700, 1500, 2270, 2250, 2250, 2250, 2350 };
                Table t1 = wb.CreateTable(wbWidths);
                wb.AddTableRow(t1, wbWidths, BalanceHeader(tableStyle), tableStyle, true);
                string range = year.ToString(CultureInfo.InvariantCulture) + "年度";
                AddBalanceRow(wb, t1, wbWidths, range, "党建经费", jg, tableStyle);
                AddBalanceRow(wb, t1, wbWidths, range, "党费", df, tableStyle);
                AddBalanceRow(wb, t1, wbWidths, range, "两账合并", merged, tableStyle);

                WordParaStyle body = MakeBody(theme);
                WordParaStyle heading = WordParaStyle.Make(theme.BodyFont, 12, true, false);
                heading.LinePt = 22;
                wb.AddParagraph("", body);
                wb.AddParagraph("逐年结余一览", heading);

                Table t2 = wb.CreateTable(wbWidths);
                wb.AddTableRow(t2, wbWidths, BalanceHeader(tableStyle), tableStyle, true);
                AddYearlyGroup(wb, t2, wbWidths, "两账合并", mergedRows, tableStyle);
                AddYearlyGroup(wb, t2, wbWidths, "党建经费", jgRows, tableStyle);
                AddYearlyGroup(wb, t2, wbWidths, "党费", dfRows, tableStyle);

                WordParaStyle note = WordParaStyle.Make(theme.BodyFont, 10.5, false, false);
                note.LinePt = 18;
                wb.AddParagraph("口径说明：历年结余=年初滚存结转（期初+以前年度累计收支净额）；当年净结余=当年收入−当年支出；年末累计结余=历年结余+当年净结余。", note);
                wb.AddParagraph("注：各账别按各自期初余额与收支独立计算；两账合并为党建经费与党费对应指标之和。", note);
                DateTime today = DateTime.Today;
                wb.AddParagraph("制表人：________　　　　审核人：________　　　　" + string.Format(CultureInfo.InvariantCulture,
                    "{0}年{1}月{2}日", today.Year, today.Month, today.Day), MakeRightStyle(body));
            });
        }

        private static List<Tuple<int, int, string, bool>> BalanceHeader(WordParaStyle tableStyle)
        {
            return R(C(0, 1, "年份/范围", true), C(1, 1, "账别", true), C(2, 1, "历年结余(年初)", true),
                C(3, 1, "当年收入", true), C(4, 1, "当年支出", true), C(5, 1, "当年净结余", true),
                C(6, 1, "年末累计结余", true));
        }

        private static void AddBalanceRow(WordBuilder wb, Table tbl, int[] widths, string range, string account,
            FundBalanceIndicators v, WordParaStyle style)
        {
            wb.AddTableRow(tbl, widths, R(C(0, 1, range), C(1, 1, account),
                C(2, 1, MoneyHelper.FormatMoney2(v.CarryIn)), C(3, 1, MoneyHelper.FormatMoney2(v.YearIncome)),
                C(4, 1, MoneyHelper.FormatMoney2(v.YearExpense)), C(5, 1, MoneyHelper.FormatMoney2(v.YearNet)),
                C(6, 1, MoneyHelper.FormatMoney2(v.YearEndTotal))), style);
        }

        private static void AddYearlyGroup(WordBuilder wb, Table tbl, int[] widths, string account,
            List<YearlyBalanceRow> rows, WordParaStyle style)
        {
            foreach (YearlyBalanceRow r in rows.OrderBy(x => x.Year))
            {
                wb.AddTableRow(tbl, widths, R(C(0, 1, r.Year.ToString(CultureInfo.InvariantCulture)), C(1, 1, account),
                    C(2, 1, MoneyHelper.FormatMoney2(r.CarryIn)), C(3, 1, MoneyHelper.FormatMoney2(r.YearIncome)),
                    C(4, 1, MoneyHelper.FormatMoney2(r.YearExpense)), C(5, 1, MoneyHelper.FormatMoney2(r.YearNet)),
                    C(6, 1, MoneyHelper.FormatMoney2(r.YearEndTotal))), style);
            }
        }

        #endregion

        #region 内部辅助

        private sealed class ExportTheme
        {
            public string BranchFullName;
            public string TitleFont;
            public string BodyFont;
            public int BodyFontPt;
        }

        private ExportTheme LoadTheme()
        {
            string branch = _settings.GetString(AppSettingKeys.BranchFullName, "");
            string titleFont = _settings.GetString(AppSettingKeys.WordTitleFont, "黑体");
            string bodyFont = _settings.GetString(AppSettingKeys.WordBodyFont, "仿宋");
            int bodyPt = _settings.GetInt(AppSettingKeys.WordBodyFontSizePt, 14);
            if (string.IsNullOrWhiteSpace(titleFont)) titleFont = "黑体";
            if (string.IsNullOrWhiteSpace(bodyFont)) bodyFont = "仿宋";
            if (bodyPt <= 0 || bodyPt > 72) bodyPt = 14;
            return new ExportTheme
            {
                BranchFullName = (branch ?? "").Trim(),
                TitleFont = titleFont.Trim(),
                BodyFont = bodyFont.Trim(),
                BodyFontPt = bodyPt
            };
        }

        private static WordParaStyle MakeBody(ExportTheme theme)
        {
            return WordParaStyle.Make(theme.BodyFont, theme.BodyFontPt, false, false);
        }

        private static WordParaStyle MakeNarrativeBody(ExportTheme theme)
        {
            WordParaStyle s = WordParaStyle.Make(theme.BodyFont, Math.Max(theme.BodyFontPt, 14), false, false);
            s.LinePt = 28;
            s.FirstLine2Chars = true;
            return s;
        }

        private static WordParaStyle MakeRightStyle(WordParaStyle source)
        {
            return new WordParaStyle
            {
                FontName = source.FontName,
                FontSizePt = source.FontSizePt,
                Bold = source.Bold,
                Center = false,
                Right = true,
                LinePt = source.LinePt,
                FirstLine2Chars = false
            };
        }

        private static Tuple<int, int, string, bool> C(int startCol, int span, string text, bool isHeader = false)
        {
            return Tuple.Create(startCol, span, text ?? "", isHeader);
        }

        private static List<Tuple<int, int, string, bool>> R(params Tuple<int, int, string, bool>[] cells)
        {
            return new List<Tuple<int, int, string, bool>>(cells);
        }

        private static void AddLabeledBlock(WordBuilder wb, Table tbl, int[] widths, string label, string content, WordParaStyle body)
        {
            wb.AddTableRow(tbl, widths, R(C(0, 4, label, true)), body);
            wb.AddTableRow(tbl, widths, R(C(0, 4, content ?? "", false)), body);
        }

        private static string OrDash(string s)
        {
            return string.IsNullOrWhiteSpace(s) ? "—" : s.Trim();
        }

        private static string OrNone(string s)
        {
            return string.IsNullOrWhiteSpace(s) ? "无" : s.Trim();
        }

        private static string OrDefault(string s, string fallback)
        {
            return string.IsNullOrWhiteSpace(s) ? fallback : s;
        }

        private static bool ContainsIgnoreCase(string source, string keyword)
        {
            return !string.IsNullOrEmpty(source) && source.IndexOf(keyword, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static string SafeFilePart(string text)
        {
            string safe = MaskHelper.SafeFileName(text);
            safe = (safe ?? "").Trim().TrimEnd('.', ' ');
            return safe.Length == 0 ? "未命名" : safe;
        }

        private static void ValidateLayout(WordExportLayout layout)
        {
            if (layout != WordExportLayout.Table && layout != WordExportLayout.Narrative)
                throw new ArgumentOutOfRangeException("layout", "Word 导出仅支持表格式或公文叙述式。");
        }

        private static void ValidateYear(int year)
        {
            if (year < 1 || year > 9999) throw new ArgumentOutOfRangeException("year", "年份必须在 1～9999 之间。");
        }

        private static string[] ResolveFundTypes(string fundTypeOrNull)
        {
            string s = (fundTypeOrNull ?? "").Trim();
            if (s.Length == 0 || s == "全部" || s == "ALL" || s == "All" || s == "all" || s == "合并" || s == "两账合并")
                return new[] { FundTypes.JG, FundTypes.DF };
            if (s == FundTypes.JG || s == FundTypes.DF) return new[] { s };
            throw new ArgumentException("账别只能是“党建经费”“党费”，或留空/“全部”导出两账。", "fundTypeOrNull");
        }

        private static string NormalizeDirectionFilter(string direction)
        {
            string s = (direction ?? "").Trim();
            if (s.Length == 0 || s == "全部" || s == "ALL" || s == "All") return null;
            if (s == FundDirections.In || s == "收入") return FundDirections.In;
            if (s == FundDirections.Out || s == "支出") return FundDirections.Out;
            throw new ArgumentException("收支方向只能为 In/Out、收入/支出，或留空表示全部。", "direction");
        }

        private Activity LoadActivity(long activityId)
        {
            if (activityId <= 0) throw new ArgumentOutOfRangeException("activityId", "会议活动 Id 无效。");
            Activity a = _activityRepo.GetById(activityId);
            if (a == null) throw new InvalidOperationException("会议活动不存在或已被删除，无法导出 Word。");
            return a;
        }

        private List<Activity> LoadActivitiesByIds(IList<long> ids)
        {
            if (ids == null) throw new ArgumentNullException("activityIds");
            if (ids.Count == 0) throw new ArgumentException("至少选择一篇会议记录再导出。", "activityIds");
            List<long> distinct = ids.Distinct().ToList();
            if (distinct.Any(id => id <= 0)) throw new ArgumentException("会议活动 Id 无效。", "activityIds");
            List<Activity> loaded = _activityRepo.GetForWordExport(distinct) ?? new List<Activity>();
            if (loaded.Count != distinct.Count)
                throw new InvalidOperationException("有 " + (distinct.Count - loaded.Count).ToString(CultureInfo.InvariantCulture)
                    + " 篇所选会议记录不存在或已被删除，请刷新列表后重试。");
            return loaded.OrderBy(a => a.StartTime).ThenBy(a => a.Id).ToList();
        }

        private List<Activity> LoadActivitiesFromSelection(IList<Activity> activities)
        {
            if (activities == null) throw new ArgumentNullException("activities");
            if (activities.Count == 0) throw new ArgumentException("至少选择一篇会议记录再导出。", "activities");
            List<long> ids = new List<long>();
            foreach (Activity a in activities)
            {
                if (a == null || a.Id <= 0) throw new ArgumentException("所选会议记录尚未保存或 Id 无效。", "activities");
                ids.Add(a.Id);
            }
            return LoadActivitiesByIds(ids);
        }

        private static string ResolvePath(string filePath, string defaultFileName)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                return Path.Combine(AppPaths.ExportDir, defaultFileName);
            return Path.GetFullPath(filePath.Trim());
        }

        /// <summary>
        /// 先生成到同目录临时文件，成功后覆盖目标；失败不留下半成品，也不提前破坏已有文件。
        /// </summary>
        private static string WriteDocument(string targetPath, Action<WordBuilder> build)
        {
            string target = Path.GetFullPath(targetPath);
            string dir = Path.GetDirectoryName(target);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
            string temp = target + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                using (WordprocessingDocument doc = WordprocessingDocument.Create(temp, WordprocessingDocumentType.Document))
                {
                    WordBuilder wb = new WordBuilder(doc);
                    build(wb);
                    wb.Save();
                }
                File.Copy(temp, target, true);
                return target;
            }
            finally
            {
                if (File.Exists(temp))
                {
                    try { File.Delete(temp); } catch { }
                }
            }
        }

        #endregion
    }
}
