using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using ClosedXML.Excel;
using PartyLedger.Core;
using PartyLedger.Export;
using PartyLedger.Models;
using PartyLedger.Utils;

namespace PartyLedger.Services
{
    /// <summary>
    /// Excel 导出服务（实现计划 §8.1 / §8.6 清单）。
    /// 所有方法只负责生成文件，不弹任何对话框（保存路径由 UI 用 SaveFileDialog 选定后传入）；
    /// 每个方法都返回实际写入的完整路径。filePath 为空时保存到 AppPaths.ExportDir 下的默认文件名。
    /// 样式、列宽、显式行高估算统一由 <see cref="ExcelBuilder"/> 与 <see cref="ExcelRowHeightHelper"/> 完成，本类不做列宽自适应。
    /// </summary>
    public class ExcelExportService
    {
        #region 列定义（与 §8.6 逐列一致；列数/宽度成对断言）

        // ① 党员名册及年度党费明细（Sheet1 党员名册 12 列）
        public static readonly string[] RosterHeaders = { "序号", "姓名", "身份证号", "联系电话", "工作单位", "行政职务", "单位地址", "入党时间", "进入本支部日期", "转出本支部日期", "本月党费状态", "备注" };
        public static readonly double[] RosterWidths = { 6, 10, 22, 15, 22, 14, 24, 12, 12, 13, 12, 24 };

        // ① Sheet2 / ④ 党员年度明细（8 列，同一结构复用）
        public static readonly string[] DuesDetailHeaders = { "姓名", "身份证号", "所属年份", "所属月份", "缴费金额", "是否缴纳", "是否空缺“/”", "状态说明" };
        public static readonly double[] DuesDetailWidths = { 12, 22, 10, 11, 13, 11, 12, 12 };

        // ② 支部委员会会议台账（17 列）
        public static readonly string[] CommitteeLedgerHeaders = { "序号", "会议时间", "会议名称", "是否扩大会", "主持人", "记录人", "应到人数", "实到人数", "出席人员", "缺席人员及原因", "列席人员", "议题", "会议主要内容", "会议议定事项", "责任分工与完成时限", "落实情况备注", "备注" };
        public static readonly double[] CommitteeLedgerWidths = { 6, 18, 26, 10, 10, 10, 9, 9, 26, 24, 20, 30, 50, 34, 30, 28, 20 };

        // ③ 通用会议活动目录（17 列）
        public static readonly string[] ActivityDirectoryHeaders = { "序号", "会议名称", "类型", "状态", "开始时间", "结束时间", "地点", "主持人", "记录人", "应到人数", "实到人数", "缺席人数", "出席名单", "缺席及原因", "议题", "主要内容", "会议决议" };
        public static readonly double[] ActivityDirectoryWidths = { 6, 26, 14, 10, 17, 17, 15, 10, 10, 8, 8, 8, 28, 26, 28, 45, 32 };

        // ④ 党费按月明细（7 列）
        public static readonly string[] DuesMonthHeaders = { "序号", "姓名", "所属月份", "缴费金额", "是否缴纳", "是否空缺“/”", "状态" };
        public static readonly double[] DuesMonthWidths = { 6, 12, 11, 14, 11, 12, 12 };

        // ④ 党费年度汇总 - Sheet1 各月支部汇总（7 列）
        public static readonly string[] DuesMonthlySummaryHeaders = { "月份", "统计基数人数", "已缴人数", "未缴人数", "“/”人数", "缴纳率", "已缴金额合计" };
        public static readonly double[] DuesMonthlySummaryWidths = { 10, 13, 10, 10, 10, 10, 16 };

        // ④ 党费年度汇总 - Sheet2 各党员年度汇总（5 列）
        public static readonly string[] DuesMemberSummaryHeaders = { "姓名", "已缴月数", "未缴月数", "“/”月数", "已缴金额合计" };
        public static readonly double[] DuesMemberSummaryWidths = { 16, 11, 11, 11, 16 };

        // ④ 党费年度汇总 - Sheet3 年度矩阵（18 列 = 序号+姓名+12 月+4 个汇总列）
        public static readonly string[] DuesMatrixHeaders = { "序号", "姓名", "1月", "2月", "3月", "4月", "5月", "6月", "7月", "8月", "9月", "10月", "11月", "12月", "已缴月数", "未缴月数", "“/”月数", "已缴金额合计" };
        public static readonly double[] DuesMatrixWidths = { 6, 12, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 11, 11, 11, 15 };

        // ⑤ 收支明细（14 列）
        public static readonly string[] FundDetailHeaders = { "序号", "日期", "账别", "收支方向", "分类", "摘要", "收入(元)", "支出(元)", "逐笔余额(元)", "凭证号", "经办人", "审批人", "凭证张数", "备注" };
        public static readonly double[] FundDetailWidths = { 6, 12, 10, 10, 20, 30, 13, 13, 14, 16, 10, 10, 9, 20 };

        // ⑤ 收支汇总（4 列）
        public static readonly string[] FundSummaryHeaders = { "项目", "党建经费", "党费", "合计" };
        public static readonly double[] FundSummaryWidths = { 28, 18, 18, 18 };

        // ⑤ 历年结余与当年结余 - Sheet1 年度结余汇总（4 列）
        public static readonly string[] FundYearHeaders = { "指标", "党建经费(元)", "党费(元)", "两账合并(元)" };
        public static readonly double[] FundYearWidths = { 32, 20, 20, 20 };

        // ⑤ 历年结余与当年结余 - Sheet2 逐年结余一览（每块 6 列，三块同结构）
        public static readonly string[] FundYearlyHeaders = { "年份", "年初历年结余(元)", "当年收入(元)", "当年支出(元)", "当年净结余(元)", "年末累计结余(元)" };
        public static readonly double[] FundYearlyWidths = { 12, 22, 20, 20, 20, 22 };

        static ExcelExportService()
        {
            ExcelBuilder.AssertColumns(RosterHeaders, RosterWidths);
            ExcelBuilder.AssertColumns(DuesDetailHeaders, DuesDetailWidths);
            ExcelBuilder.AssertColumns(CommitteeLedgerHeaders, CommitteeLedgerWidths);
            ExcelBuilder.AssertColumns(ActivityDirectoryHeaders, ActivityDirectoryWidths);
            ExcelBuilder.AssertColumns(DuesMonthHeaders, DuesMonthWidths);
            ExcelBuilder.AssertColumns(DuesMonthlySummaryHeaders, DuesMonthlySummaryWidths);
            ExcelBuilder.AssertColumns(DuesMemberSummaryHeaders, DuesMemberSummaryWidths);
            ExcelBuilder.AssertColumns(FundDetailHeaders, FundDetailWidths);
            ExcelBuilder.AssertColumns(FundSummaryHeaders, FundSummaryWidths);
            ExcelBuilder.AssertColumns(FundYearHeaders, FundYearWidths);
            ExcelBuilder.AssertColumns(FundYearlyHeaders, FundYearlyWidths);
            if (DuesMatrixHeaders.Length != 18 || DuesMatrixWidths.Length != 18)
                throw new InvalidOperationException("年度矩阵列定义必须为 18 列（序号、姓名、1~12 月、已缴月数、未缴月数、“/”月数、已缴金额合计）。");
        }

        #endregion

        #region 字段与构造

        private readonly DbContext _db;
        private readonly SettingsService _settings;
        private readonly MemberService _members;
        private readonly DuesService _dues;
        private readonly FundService _funds;

        public ExcelExportService(DbContext db = null)
        {
            _db = db ?? new DbContext();
            _settings = new SettingsService(_db);
            _members = new MemberService(_db);
            _dues = new DuesService(_db);
            _funds = new FundService(_db);
        }

        #endregion

        #region 默认文件名（Suggest）

        /// <summary>党员名册及年度党费明细默认文件名：党员名册及年度党费明细.xlsx。</summary>
        public static string SuggestRosterFileName()
        {
            return "党员名册及年度党费明细.xlsx";
        }

        public static string SuggestRosterFileName(int year)
        {
            return "党员名册及年度党费明细.xlsx";
        }

        /// <summary>支部委员会会议台账默认文件名：支部委员会会议台账.xlsx。</summary>
        public static string SuggestCommitteeLedgerFileName()
        {
            return "支部委员会会议台账.xlsx";
        }

        /// <summary>通用会议活动目录默认文件名：通用会议活动目录.xlsx。</summary>
        public static string SuggestActivityDirectoryFileName(DateTime? from, DateTime? to)
        {
            return "通用会议活动目录.xlsx";
        }

        public static string SuggestActivityDirectoryFileName()
        {
            return "通用会议活动目录.xlsx";
        }

        /// <summary>党费单月明细默认文件名：党费按月明细_{ym}.xlsx。</summary>
        public static string SuggestDuesMonthFileName(string ym)
        {
            return "党费按月明细_" + (ym ?? "").Trim() + ".xlsx";
        }

        /// <summary>党费年度汇总（4 Sheet）默认文件名：党费年度汇总_{year}.xlsx。</summary>
        public static string SuggestDuesYearFileName(int year)
        {
            return "党费年度汇总_" + year.ToString(CultureInfo.InvariantCulture) + ".xlsx";
        }

        /// <summary>党员年度党费明细默认文件名：党员年度党费明细_{姓名}_{year}.xlsx。</summary>
        public static string SuggestMemberDuesFileName(Member member, int year)
        {
            string name = member != null ? SafeFilePart(member.Name) : "";
            if (name.Length == 0) name = "党员";
            return "党员年度党费明细_" + name + "_" + year.ToString(CultureInfo.InvariantCulture) + ".xlsx";
        }

        /// <summary>支部经费收支明细默认文件名：支部经费收支明细.xlsx。</summary>
        public static string SuggestFundLedgerFileName(string fundTypeOrNull = null)
        {
            return "支部经费收支明细.xlsx";
        }

        /// <summary>
        /// 收支明细默认文件名（UI 调用：fundType, from, to）。文件内部按单账/全部账别分别生成 Sheet，
        /// 文件名保持稳定，不随筛选条件变化。
        /// </summary>
        public static string SuggestFundLedgerFileName(string fundTypeOrNull, DateTime? from, DateTime? to)
        {
            return "支部经费收支明细.xlsx";
        }

        /// <summary>收支分类汇总默认文件名：收支分类汇总.xlsx。</summary>
        public static string SuggestFundCategorySummaryFileName(string fundTypeOrNull, DateTime? from, DateTime? to)
        {
            return "收支分类汇总.xlsx";
        }

        /// <summary>历年结余与当年结余默认文件名：历年结余与当年结余_{year}.xlsx。</summary>
        public static string SuggestFundYearlyFileName(int year)
        {
            return "历年结余与当年结余_" + year.ToString(CultureInfo.InvariantCulture) + ".xlsx";
        }

        private static string SafeFilePart(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return "";
            string invalid = new string(Path.GetInvalidFileNameChars()) + "\\/:*?\"<>|";
            StringBuilder sb = new StringBuilder();
            foreach (char ch in s.Trim())
            {
                if (ch < ' ' || invalid.IndexOf(ch) >= 0) sb.Append('_');
                else sb.Append(ch);
            }
            string r = sb.ToString().Trim().TrimEnd('.');
            if (r.Length > 40) r = r.Substring(0, 40);
            return r;
        }

        #endregion

        #region ① 党员名册及年度党费明细（2 Sheet）

        /// <summary>
        /// 导出《党员名册及年度党费明细.xlsx》：Sheet1「党员名册」12 列（当前筛选的党员列表），
        /// Sheet2「党员年度党费明细」8 列（每名导出党员 12 个月，共 12×N 行）。
        /// </summary>
        /// <param name="filePath">保存路径；为空则保存到默认导出目录的默认文件名。</param>
        /// <param name="year">年度党费明细所属年份；0 表示当前年。</param>
        /// <param name="members">当前列表的党员（保持列表顺序）；null 表示导出全部党员档案。</param>
        /// <returns>实际保存的完整路径。</returns>
        public string ExportMemberRoster(string filePath = null, int year = 0, IList<Member> members = null)
        {
            if (year <= 0) year = DateTime.Today.Year;
            ValidateYear(year);

            List<Member> list = new List<Member>();
            if (members == null)
            {
                List<Member> all = _members.GetAll(null, "All");
                if (all != null) foreach (Member m in all) if (m != null) list.Add(m);
            }
            else
            {
                foreach (Member m in members) if (m != null) list.Add(m);
            }

            string target = ResolvePath(filePath, SuggestRosterFileName());
            XLWorkbook wb = ExcelBuilder.CreateWorkbook();
            using (wb)
            {
                IXLWorksheet ws1 = wb.Worksheets.Add("党员名册");
                WriteRosterSheet(ws1, list);
                IXLWorksheet ws2 = wb.Worksheets.Add("党员年度党费明细");
                FillDuesDetailSheet(ws2, year, list);
                SaveWorkbook(wb, target);
            }
            Logger.Info("已导出党员名册及年度党费明细 Excel：" + target);
            return target;
        }

        private void WriteRosterSheet(IXLWorksheet ws, IList<Member> members)
        {
            WriteTableHeader(ws, 1, RosterHeaders, RosterWidths);

            // 本月党费状态：导出时当前月实时状态（一次取当月记录建立字典，避免逐人查询）
            string curYm = DateHelper.ToMonthDb(DateTime.Today);
            Dictionary<long, DuesRecord> curMap = new Dictionary<long, DuesRecord>();
            List<DuesRecord> curRecords = _dues.GetMonthRecords(curYm);
            if (curRecords != null)
            {
                foreach (DuesRecord r in curRecords)
                {
                    if (r != null) curMap[r.MemberId] = r;
                }
            }

            int dataCount = 0;
            for (int i = 0; i < members.Count; i++)
            {
                Member m = members[i];
                int row = 2 + i;
                dataCount++;
                bool stripe = (i % 2 == 1);
                string[] texts = new string[RosterHeaders.Length];

                ExcelCellHelper.SetInt(ws, row, 1, i + 1);
                texts[0] = (i + 1).ToString(CultureInfo.InvariantCulture);
                texts[1] = m.Name ?? "";
                ExcelCellHelper.SetText(ws, row, 2, texts[1]);
                texts[2] = m.IdCard ?? "";
                ExcelCellHelper.SetText(ws, row, 3, texts[2]);
                texts[3] = m.Phone ?? "";
                ExcelCellHelper.SetText(ws, row, 4, texts[3]);
                texts[4] = m.WorkUnit ?? "";
                ExcelCellHelper.SetText(ws, row, 5, texts[4]);
                texts[5] = m.AdminDuty ?? "";
                ExcelCellHelper.SetText(ws, row, 6, texts[5]);
                texts[6] = m.WorkUnitAddress ?? "";
                ExcelCellHelper.SetText(ws, row, 7, texts[6]);
                texts[7] = WriteDateOrText(ws, row, 8, m.JoinDate);
                texts[8] = WriteDateOrText(ws, row, 9, m.JoinBranchDate);
                texts[9] = WriteDateOrText(ws, row, 10, m.LeaveBranchDate);

                DuesRecord rec;
                string status;
                if (curMap.TryGetValue(m.Id, out rec) && rec != null)
                    status = rec.IsSlash ? "/" : (rec.IsPaid ? "已缴" : "未缴");
                else
                    status = m.IsOnRoster ? "未录入" : "—";
                texts[10] = status;
                ExcelCellHelper.SetText(ws, row, 11, status);
                texts[11] = m.Remark ?? "";
                ExcelCellHelper.SetText(ws, row, 12, texts[11]);

                ExcelBuilder.StyleWrappedRow(ws, row, texts, RosterWidths, stripe, false, null, RosterHeaders.Length);
                if (status == "已缴") ExcelBuilder.SetFontColor(ws, row, 11, ExcelBuilder.PaidFontColor);
                else if (status == "未缴") ExcelBuilder.SetRowFill(ws, row, 11, 1, ExcelBuilder.UnpaidFill);
                else if (status == "/") ExcelBuilder.SetRowFill(ws, row, 11, 1, ExcelBuilder.SlashFill);
            }

            int lastRow;
            if (dataCount == 0)
            {
                lastRow = ExcelBuilder.WriteEmptyPlaceholder(ws, 2, RosterHeaders.Length, false);
            }
            else
            {
                lastRow = 1 + dataCount;
            }
            ExcelBuilder.ApplyTableBorder(ws, 1, lastRow, RosterHeaders.Length);
            ExcelBuilder.Freeze(ws, 1, 2);
            if (dataCount > 0) ExcelBuilder.ApplyAutoFilter(ws, 1, lastRow, RosterHeaders.Length);
            ExcelBuilder.ApplyPrintSetup(ws, 1, lastRow, RosterHeaders.Length, 1);
        }

        /// <summary>
        /// 写入 Sheet2「党员年度党费明细」/ Sheet4「党员年度明细」：8 列，每个党员 1~12 月共 12 行。
        /// 身份证号以文本格式整串写入；缴费金额有 Amount 写数字（0.## 不舍入显示），"/" 写文本 "/"，其余留空。
        /// </summary>
        private void FillDuesDetailSheet(IXLWorksheet ws, int year, IList<Member> members)
        {
            WriteTableHeader(ws, 1, DuesDetailHeaders, DuesDetailWidths);
            List<DuesRecord> yearRecords = _dues.GetYearRecords(year);
            if (yearRecords == null) yearRecords = new List<DuesRecord>();

            int dataCount = 0;
            for (int i = 0; i < members.Count; i++)
            {
                Member m = members[i];
                if (m == null) continue;
                MemberDuesYearSummary ms = _dues.BuildMemberSummary(m, year, yearRecords);
                for (int k = 0; k < 12; k++)
                {
                    DuesMonthCellView cell = ms.Rows[k];
                    int row = 2 + dataCount;
                    bool stripe = (dataCount % 2 == 1);
                    dataCount++;
                    WriteDuesDetailRow(ws, row, m, year, k + 1, cell, stripe);
                }
            }

            int lastRow;
            if (dataCount == 0)
            {
                lastRow = ExcelBuilder.WriteEmptyPlaceholder(ws, 2, DuesDetailHeaders.Length, false);
            }
            else
            {
                lastRow = 1 + dataCount;
            }
            ExcelBuilder.ApplyTableBorder(ws, 1, lastRow, DuesDetailHeaders.Length);
            ExcelBuilder.Freeze(ws, 1, 0);
            if (dataCount > 0) ExcelBuilder.ApplyAutoFilter(ws, 1, lastRow, DuesDetailHeaders.Length);
            ExcelBuilder.ApplyPrintSetup(ws, 1, lastRow, DuesDetailHeaders.Length, 1);
        }

        private static void WriteDuesDetailRow(IXLWorksheet ws, int row, Member m, int year, int month, DuesMonthCellView cell, bool stripe)
        {
            ExcelCellHelper.SetText(ws, row, 1, m != null ? (m.Name ?? "") : "");
            ExcelCellHelper.SetText(ws, row, 2, m != null ? (m.IdCard ?? "") : "");
            ExcelCellHelper.SetInt(ws, row, 3, year);
            ExcelCellHelper.SetInt(ws, row, 4, month);
            WriteDuesAmountCell(ws, row, 5, cell.AmountDisplay, cell.IsSlash);
            ExcelCellHelper.SetText(ws, row, 6, cell.IsSlash ? "—" : (cell.IsPaid ? "是" : "否"));
            ExcelCellHelper.SetText(ws, row, 7, cell.IsSlash ? "是" : "否");
            ExcelCellHelper.SetText(ws, row, 8, cell.StatusText ?? "");

            ExcelBuilder.StyleDataRow(ws, row, 1, 8, stripe);
            if (cell.IsSlash) ExcelBuilder.SetRowFill(ws, row, 5, 1, ExcelBuilder.SlashFill);
            else if (cell.IsPaid) ExcelBuilder.SetFontColor(ws, row, 8, ExcelBuilder.PaidFontColor);
            else if (cell.StatusText == "未缴") ExcelBuilder.SetRowFill(ws, row, 8, 1, ExcelBuilder.UnpaidFill);
        }

        #endregion

        #region ② 支部委员会会议台账（17 列）

        /// <summary>
        /// 导出《支部委员会会议台账.xlsx》：Sheet「支委会会议台账」，17 列（含责任分工与完成时限、落实情况备注）。
        /// 传入的通常是支委会页面当前筛选结果的副本；按会议时间升序写入，长文本自动换行并按估算行高设置。
        /// </summary>
        public string ExportCommitteeLedgerExcel(string filePath, IList<Activity> activities)
        {
            List<Activity> list = SortActivities(activities);
            string target = ResolvePath(filePath, SuggestCommitteeLedgerFileName());
            XLWorkbook wb = ExcelBuilder.CreateWorkbook();
            using (wb)
            {
                IXLWorksheet ws = wb.Worksheets.Add("支委会会议台账");
                WriteTableHeader(ws, 1, CommitteeLedgerHeaders, CommitteeLedgerWidths);
                int dataCount = 0;
                for (int i = 0; i < list.Count; i++)
                {
                    Activity a = list[i];
                    int row = 2 + i;
                    dataCount++;
                    bool stripe = (i % 2 == 1);
                    string[] texts = new string[CommitteeLedgerHeaders.Length];
                    int col = 1;
                    ExcelCellHelper.SetInt(ws, row, col, i + 1); texts[col - 1] = (i + 1).ToString(CultureInfo.InvariantCulture); col++;
                    ExcelCellHelper.SetDateTime(ws, row, col, a.StartTime); texts[col - 1] = a.StartTime.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture); col++;
                    texts[col - 1] = a.Title ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = string.IsNullOrEmpty(a.ExpandedText) ? "" : a.ExpandedText; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.HostName ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.RecorderName ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    ExcelCellHelper.SetInt(ws, row, col, a.ExpectedCount); texts[col - 1] = a.ExpectedCount.ToString(CultureInfo.InvariantCulture); col++;
                    ExcelCellHelper.SetInt(ws, row, col, a.ActualCount); texts[col - 1] = a.ActualCount.ToString(CultureInfo.InvariantCulture); col++;
                    texts[col - 1] = a.PresentNamesText ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.AbsentText ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.GuestsText ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.Topics ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.Content ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.Decision ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.DutyAndDeadline ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.ImplementationNote ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.Remark ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    if (col - 1 != CommitteeLedgerHeaders.Length)
                        throw new InvalidOperationException("支委会会议台账列数与表头不一致。");

                    ExcelBuilder.StyleWrappedRow(ws, row, texts, CommitteeLedgerWidths, stripe, false, null, CommitteeLedgerHeaders.Length);
                }
                int lastRow;
                if (dataCount == 0) lastRow = ExcelBuilder.WriteEmptyPlaceholder(ws, 2, CommitteeLedgerHeaders.Length, false);
                else lastRow = 1 + dataCount;
                ExcelBuilder.ApplyTableBorder(ws, 1, lastRow, CommitteeLedgerHeaders.Length);
                ExcelBuilder.Freeze(ws, 1, 0);
                if (dataCount > 0) ExcelBuilder.ApplyAutoFilter(ws, 1, lastRow, CommitteeLedgerHeaders.Length);
                ExcelBuilder.ApplyPrintSetup(ws, 1, lastRow, CommitteeLedgerHeaders.Length, 1);
                SaveWorkbook(wb, target);
            }
            Logger.Info("已导出支部委员会会议台账 Excel：" + target);
            return target;
        }

        #endregion

        #region ③ 通用会议活动目录（17 列）

        /// <summary>
        /// 导出《通用会议活动目录.xlsx》：Sheet「会议活动目录」，17 列。
        /// 导出传入列表（即 UI 当前筛选、当前排序的副本）；是否含支委会由调用方的筛选决定（默认筛选不含支委会）。
        /// </summary>
        public string ExportActivityDirectoryExcel(string filePath, IList<Activity> activities)
        {
            List<Activity> list = SortActivities(activities);
            string target = ResolvePath(filePath, SuggestActivityDirectoryFileName());
            XLWorkbook wb = ExcelBuilder.CreateWorkbook();
            using (wb)
            {
                IXLWorksheet ws = wb.Worksheets.Add("会议活动目录");
                WriteTableHeader(ws, 1, ActivityDirectoryHeaders, ActivityDirectoryWidths);
                int dataCount = 0;
                for (int i = 0; i < list.Count; i++)
                {
                    Activity a = list[i];
                    int row = 2 + i;
                    dataCount++;
                    bool stripe = (i % 2 == 1);
                    string[] texts = new string[ActivityDirectoryHeaders.Length];
                    int col = 1;
                    ExcelCellHelper.SetInt(ws, row, col, i + 1); texts[col - 1] = (i + 1).ToString(CultureInfo.InvariantCulture); col++;
                    texts[col - 1] = a.Title ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.TypeName ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.StatusText ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    ExcelCellHelper.SetDateTime(ws, row, col, a.StartTime); texts[col - 1] = a.StartTime.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture); col++;
                    if (a.EndTime.HasValue)
                    {
                        ExcelCellHelper.SetDateTime(ws, row, col, a.EndTime.Value);
                        texts[col - 1] = a.EndTime.Value.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture);
                    }
                    else
                    {
                        ExcelCellHelper.SetText(ws, row, col, "");
                        texts[col - 1] = "";
                    }
                    col++;
                    texts[col - 1] = a.Location ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.HostName ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.RecorderName ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    ExcelCellHelper.SetInt(ws, row, col, a.ExpectedCount); texts[col - 1] = a.ExpectedCount.ToString(CultureInfo.InvariantCulture); col++;
                    ExcelCellHelper.SetInt(ws, row, col, a.ActualCount); texts[col - 1] = a.ActualCount.ToString(CultureInfo.InvariantCulture); col++;
                    ExcelCellHelper.SetInt(ws, row, col, a.AbsentCount); texts[col - 1] = a.AbsentCount.ToString(CultureInfo.InvariantCulture); col++;
                    texts[col - 1] = a.PresentNamesText ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.AbsentText ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.Topics ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.Content ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    texts[col - 1] = a.Decision ?? ""; ExcelCellHelper.SetText(ws, row, col, texts[col - 1]); col++;
                    if (col - 1 != ActivityDirectoryHeaders.Length)
                        throw new InvalidOperationException("会议活动目录列数与表头不一致。");

                    ExcelBuilder.StyleWrappedRow(ws, row, texts, ActivityDirectoryWidths, stripe, false, null, ActivityDirectoryHeaders.Length);
                }
                int lastRow;
                if (dataCount == 0) lastRow = ExcelBuilder.WriteEmptyPlaceholder(ws, 2, ActivityDirectoryHeaders.Length, false);
                else lastRow = 1 + dataCount;
                ExcelBuilder.ApplyTableBorder(ws, 1, lastRow, ActivityDirectoryHeaders.Length);
                ExcelBuilder.Freeze(ws, 1, 0);
                if (dataCount > 0) ExcelBuilder.ApplyAutoFilter(ws, 1, lastRow, ActivityDirectoryHeaders.Length);
                ExcelBuilder.ApplyPrintSetup(ws, 1, lastRow, ActivityDirectoryHeaders.Length, 1);
                SaveWorkbook(wb, target);
            }
            Logger.Info("已导出通用会议活动目录 Excel：" + target);
            return target;
        }

        private static List<Activity> SortActivities(IList<Activity> activities)
        {
            List<Activity> list = new List<Activity>();
            if (activities != null)
            {
                foreach (Activity a in activities) if (a != null) list.Add(a);
            }
            return list.OrderBy(a => a.StartTime).ThenBy(a => a.Id).ToList();
        }

        #endregion

        #region ④ 党费：单月明细 / 年度汇总（4 Sheet）/ 单人年度明细

        /// <summary>
        /// 导出单月党费明细《党费按月明细_{ym}.xlsx》：Sheet「{MM}月党费明细」，7 列 + 底部合计行 + 未缴人员名单注。
        /// </summary>
        /// <param name="yearMonth">所属月份 yyyy-MM。</param>
        /// <param name="includeTransferred">是否包含已转出党员（统计范围口径与页面一致）。</param>
        /// <param name="filePath">保存路径；为空用默认文件名保存到导出目录。</param>
        public string ExportDuesMonthExcel(string yearMonth, bool includeTransferred = false, string filePath = null)
        {
            string ym = (yearMonth ?? "").Trim();
            if (!DateHelper.IsValidMonth(ym) || ym.Length != 7)
                throw new ArgumentException("所属月份格式应为 yyyy-MM，例如 2026-07。");
            DuesMonthSummary summary = _dues.GetMonthSummary(ym, includeTransferred);
            if (summary == null) throw new InvalidOperationException("党费单月汇总计算失败。");

            string mm = ym.Substring(5, 2);
            string sheetName = mm + "月党费明细";
            string target = ResolvePath(filePath, SuggestDuesMonthFileName(ym));
            XLWorkbook wb = ExcelBuilder.CreateWorkbook();
            using (wb)
            {
                IXLWorksheet ws = wb.Worksheets.Add(sheetName);
                WriteTableHeader(ws, 1, DuesMonthHeaders, DuesMonthWidths);

                List<DuesMonthCellSummary> rows = summary.Rows ?? new List<DuesMonthCellSummary>();
                int dataCount = rows.Count;
                int monthsSlash = summary.SlashCount;
                for (int i = 0; i < dataCount; i++)
                {
                    DuesMonthCellSummary c = rows[i];
                    int row = 2 + i;
                    bool stripe = (i % 2 == 1);
                    bool isSlash = (c.StatusText == "/") || (c.AmountDisplay == "/");
                    ExcelCellHelper.SetInt(ws, row, 1, i + 1);
                    ExcelCellHelper.SetText(ws, row, 2, c.MemberName ?? "");
                    ExcelCellHelper.SetText(ws, row, 3, ym);
                    WriteDuesAmountCell(ws, row, 4, c.AmountDisplay, isSlash);
                    ExcelCellHelper.SetText(ws, row, 5, isSlash ? "—" : (c.Paid ? "是" : "否"));
                    ExcelCellHelper.SetText(ws, row, 6, isSlash ? "是" : "否");
                    // 「状态」列按计划只写 已缴 / 未缴 / “/”：未录入按未缴处理
                    string st = isSlash ? "/" : (c.Paid ? "已缴" : "未缴");
                    ExcelCellHelper.SetText(ws, row, 7, st);
                    ExcelBuilder.StyleDataRow(ws, row, 1, 7, stripe);
                    if (isSlash) ExcelBuilder.SetRowFill(ws, row, 4, 1, ExcelBuilder.SlashFill);
                    else if (c.Paid) ExcelBuilder.SetFontColor(ws, row, 7, ExcelBuilder.PaidFontColor);
                    else ExcelBuilder.SetRowFill(ws, row, 7, 1, ExcelBuilder.UnpaidFill);
                }

                int next = 2 + dataCount;
                if (dataCount == 0)
                {
                    ExcelBuilder.WriteEmptyPlaceholder(ws, next, DuesMonthHeaders.Length, false);
                    next++;
                }

                // 底部合计行
                int totalRow = next;
                string totalLabel = "合计（已缴人数 " + summary.PaidCount.ToString(CultureInfo.InvariantCulture)
                    + " 人，基数 " + summary.BaseCount.ToString(CultureInfo.InvariantCulture)
                    + " 人，未缴 " + summary.UnpaidCount.ToString(CultureInfo.InvariantCulture)
                    + " 人，“/” " + summary.SlashCount.ToString(CultureInfo.InvariantCulture) + " 人）";
                ExcelCellHelper.SetText(ws, totalRow, 1, "");
                ws.Range(totalRow, 2, totalRow, 3).Merge();
                ExcelCellHelper.SetText(ws, totalRow, 2, totalLabel);
                ExcelCellHelper.SetDuesNum(ws, totalRow, 4, summary.PaidAmountSum);
                ExcelCellHelper.SetText(ws, totalRow, 5, "");
                ExcelCellHelper.SetText(ws, totalRow, 6, "");
                ExcelCellHelper.SetText(ws, totalRow, 7, "");
                ExcelBuilder.StyleDataRow(ws, totalRow, 1, 7, false, true, ExcelBuilder.TotalFill);
                ws.Range(totalRow, 2, totalRow, 3).Style.Alignment.WrapText = true;
                ws.Range(totalRow, 2, totalRow, 3).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                string[] totalTexts = { "", totalLabel, "", "", "", "", "" };
                ExcelRowHeightHelper.ApplyWrapAndHeight(ws.Row(totalRow), totalTexts, DuesMonthWidths);

                // 未缴人员名单说明（空 2 行后）
                string unpaidNames = string.IsNullOrWhiteSpace(summary.UnpaidNamesText) ? "无" : summary.UnpaidNamesText.Trim();
                int noteRow = totalRow + 2;
                ExcelBuilder.WriteMergedNote(ws, noteRow, 1, 7, "未缴人员名单（" + summary.UnpaidCount.ToString(CultureInfo.InvariantCulture) + " 人）：" + unpaidNames,
                    TotalWidthOf(DuesMonthWidths), true, false, null);

                ExcelBuilder.ApplyTableBorder(ws, 1, totalRow, 7);
                ExcelBuilder.Freeze(ws, 1, 0);
                if (dataCount > 0) ExcelBuilder.ApplyAutoFilter(ws, 1, 1 + dataCount, 7);
                ExcelBuilder.ApplyPrintSetup(ws, 1, noteRow, 7, 1);
                SaveWorkbook(wb, target);
            }
            Logger.Info("已导出党费按月明细 Excel：" + target);
            return target;
        }

        /// <summary>
        /// 导出党费年度汇总《党费年度汇总_{year}.xlsx》，4 个 Sheet：
        /// 各月支部汇总 / 各党员年度汇总 / 年度矩阵 / 党员年度明细。
        /// </summary>
        public string ExportDuesYearExcel(int year, bool includeTransferred = false, string filePath = null)
        {
            ValidateYear(year);
            BranchYearDuesSummary summary = _dues.GetBranchYearSummary(year, includeTransferred);
            if (summary == null) throw new InvalidOperationException("党费年度汇总计算失败。");
            List<Member> scope = _dues.ResolveScopeMembers(includeTransferred);
            if (scope == null) scope = new List<Member>();

            string target = ResolvePath(filePath, SuggestDuesYearFileName(year));
            XLWorkbook wb = ExcelBuilder.CreateWorkbook();
            using (wb)
            {
                IXLWorksheet ws1 = wb.Worksheets.Add("各月支部汇总");
                WriteBranchMonthlySummarySheet(ws1, year, summary);
                IXLWorksheet ws2 = wb.Worksheets.Add("各党员年度汇总");
                WriteMemberYearSummarySheet(ws2, summary);
                IXLWorksheet ws3 = wb.Worksheets.Add("年度矩阵");
                WriteYearMatrixSheet(ws3, summary);
                IXLWorksheet ws4 = wb.Worksheets.Add("党员年度明细");
                FillDuesDetailSheet(ws4, year, scope);
                SaveWorkbook(wb, target);
            }
            Logger.Info("已导出党费年度汇总 Excel：" + target);
            return target;
        }

        /// <summary>「导出支部党费年度汇总Excel」：与年度总表 Excel 为同一份 4 Sheet 工作簿（复用 ExportDuesYearExcel）。</summary>
        public string ExportBranchDuesYearExcel(int year, bool includeTransferred = false, string filePath = null)
        {
            return ExportDuesYearExcel(year, includeTransferred, filePath);
        }

        private void WriteBranchMonthlySummarySheet(IXLWorksheet ws, int year, BranchYearDuesSummary summary)
        {
            WriteTableHeader(ws, 1, DuesMonthlySummaryHeaders, DuesMonthlySummaryWidths);
            int row = 2;
            for (int m = 1; m <= 12; m++)
            {
                DuesMonthSummary ms = (summary.MonthlyRows != null && m - 1 < summary.MonthlyRows.Count) ? summary.MonthlyRows[m - 1] : null;
                string ym = (ms != null && !string.IsNullOrWhiteSpace(ms.YearMonth))
                    ? ms.YearMonth
                    : year.ToString("0000", CultureInfo.InvariantCulture) + "-" + m.ToString("00", CultureInfo.InvariantCulture);
                ExcelCellHelper.SetText(ws, row, 1, ym);
                // 统计基数人数 = 已缴 + 未缴（不含“/”空缺），与全年 TotalBasePersonTimes 的人次口径保持一致。
                ExcelCellHelper.SetInt(ws, row, 2, ms != null ? ms.BaseCount : 0);
                ExcelCellHelper.SetInt(ws, row, 3, ms != null ? ms.PaidCount : 0);
                ExcelCellHelper.SetInt(ws, row, 4, ms != null ? ms.UnpaidCount : 0);
                ExcelCellHelper.SetInt(ws, row, 5, ms != null ? ms.SlashCount : 0);
                ExcelCellHelper.SetPercent(ws, row, 6, ms != null ? ms.PayRate : 0m);
                ExcelCellHelper.SetDuesNum(ws, row, 7, ms != null ? ms.PaidAmountSum : 0m);
                ExcelBuilder.StyleDataRow(ws, row, 1, 7, (m % 2 == 0));
                row++;
            }
            // 第 13 个数据行（工作表第 14 行）：全年合计（人次口径；缴纳率为全年整体缴纳率）
            int totalRow = row;
            ExcelCellHelper.SetText(ws, totalRow, 1, "全年合计(人次)");
            ExcelCellHelper.SetInt(ws, totalRow, 2, summary.TotalBasePersonTimes);
            ExcelCellHelper.SetInt(ws, totalRow, 3, summary.TotalPaidPersonTimes);
            ExcelCellHelper.SetInt(ws, totalRow, 4, summary.TotalUnpaidPersonTimes);
            ExcelCellHelper.SetInt(ws, totalRow, 5, summary.TotalSlashPersonTimes);
            ExcelCellHelper.SetPercent(ws, totalRow, 6, summary.OverallPayRate);
            ExcelCellHelper.SetDuesNum(ws, totalRow, 7, summary.TotalPaidAmount);
            ExcelBuilder.StyleDataRow(ws, totalRow, 1, 7, false, true, ExcelBuilder.TotalFill);
            ExcelBuilder.ApplyTableBorder(ws, 1, totalRow, 7);
            ExcelBuilder.Freeze(ws, 1, 0);
            ExcelBuilder.ApplyAutoFilter(ws, 1, totalRow - 1, 7);
            ExcelBuilder.ApplyPrintSetup(ws, 1, totalRow, 7, 1);
        }

        private void WriteMemberYearSummarySheet(IXLWorksheet ws, BranchYearDuesSummary summary)
        {
            WriteTableHeader(ws, 1, DuesMemberSummaryHeaders, DuesMemberSummaryWidths);
            List<MemberDuesYearSummary> members = summary.MemberSummaries ?? new List<MemberDuesYearSummary>();
            int dataCount = members.Count;
            for (int i = 0; i < dataCount; i++)
            {
                MemberDuesYearSummary ms = members[i];
                int row = 2 + i;
                ExcelCellHelper.SetText(ws, row, 1, ms.MemberName ?? "");
                ExcelCellHelper.SetInt(ws, row, 2, ms.PaidMonths);
                ExcelCellHelper.SetInt(ws, row, 3, ms.UnpaidMonths);
                ExcelCellHelper.SetInt(ws, row, 4, ms.SlashMonths);
                ExcelCellHelper.SetDuesNum(ws, row, 5, ms.PaidAmountSum);
                ExcelBuilder.StyleDataRow(ws, row, 1, 5, (i % 2 == 1));
            }
            int totalRow;
            if (dataCount == 0)
            {
                totalRow = ExcelBuilder.WriteEmptyPlaceholder(ws, 2, 5, false) + 1;
            }
            else
            {
                totalRow = 2 + dataCount;
            }
            // 底部合计行：已缴/未缴/“/”列合计为「人次（月次）」，金额列为全员已缴金额合计
            ExcelCellHelper.SetText(ws, totalRow, 1, "合计（月次）");
            ExcelCellHelper.SetInt(ws, totalRow, 2, summary.TotalPaidPersonTimes);
            ExcelCellHelper.SetInt(ws, totalRow, 3, summary.TotalUnpaidPersonTimes);
            ExcelCellHelper.SetInt(ws, totalRow, 4, summary.TotalSlashPersonTimes);
            ExcelCellHelper.SetDuesNum(ws, totalRow, 5, summary.TotalPaidAmount);
            ExcelBuilder.StyleDataRow(ws, totalRow, 1, 5, false, true, ExcelBuilder.TotalFill);
            ExcelBuilder.ApplyTableBorder(ws, 1, totalRow, 5);
            ExcelBuilder.Freeze(ws, 1, 0);
            if (dataCount > 0) ExcelBuilder.ApplyAutoFilter(ws, 1, 1 + dataCount, 5);
            ExcelBuilder.ApplyPrintSetup(ws, 1, totalRow, 5, 1);
        }

        private void WriteYearMatrixSheet(IXLWorksheet ws, BranchYearDuesSummary summary)
        {
            WriteTableHeader(ws, 1, DuesMatrixHeaders, DuesMatrixWidths);
            List<MemberDuesYearSummary> members = summary.MemberSummaries ?? new List<MemberDuesYearSummary>();
            int dataCount = members.Count;
            for (int i = 0; i < dataCount; i++)
            {
                MemberDuesYearSummary ms = members[i];
                int row = 2 + i;
                bool stripe = (i % 2 == 1);
                ExcelCellHelper.SetInt(ws, row, 1, i + 1);
                ExcelCellHelper.SetText(ws, row, 2, ms.MemberName ?? "");

                // 自检：逐月已缴数字格累加必须等于该行「已缴金额合计」，slash 不计入
                decimal check = 0m;
                for (int m = 0; m < 12; m++)
                {
                    DuesMonthCellView cell = ms.Rows[m];
                    int col = 3 + m;
                    WriteDuesAmountCell(ws, row, col, cell.AmountDisplay, cell.IsSlash);
                    if (cell.IsPaid && !cell.IsSlash) check += cell.PaidAmount;
                }
                ExcelCellHelper.SetInt(ws, row, 15, ms.PaidMonths);
                ExcelCellHelper.SetInt(ws, row, 16, ms.UnpaidMonths);
                ExcelCellHelper.SetInt(ws, row, 17, ms.SlashMonths);
                ExcelCellHelper.SetDuesNum(ws, row, 18, ms.PaidAmountSum);
                if (check != ms.PaidAmountSum)
                    throw new InvalidOperationException("年度矩阵自检失败：" + (ms.MemberName ?? "") + " 的逐月已缴金额累加与已缴金额合计不一致。");

                ExcelBuilder.StyleDataRow(ws, row, 1, 18, stripe);
                // 状态底色（在斑马纹之后覆盖）：已缴绿字、未缴浅黄底、“/”灰底
                for (int m = 0; m < 12; m++)
                {
                    DuesMonthCellView cell = ms.Rows[m];
                    int col = 3 + m;
                    if (cell.IsSlash) ExcelBuilder.SetRowFill(ws, row, col, 1, ExcelBuilder.SlashFill);
                    else if (cell.IsPaid) ExcelBuilder.SetFontColor(ws, row, col, ExcelBuilder.PaidFontColor);
                    else if (cell.StatusText == "未缴") ExcelBuilder.SetRowFill(ws, row, col, 1, ExcelBuilder.UnpaidFill);
                }
            }
            int lastRow;
            if (dataCount == 0) lastRow = ExcelBuilder.WriteEmptyPlaceholder(ws, 2, DuesMatrixHeaders.Length, false);
            else lastRow = 1 + dataCount;
            ExcelBuilder.ApplyTableBorder(ws, 1, lastRow, DuesMatrixHeaders.Length);
            ExcelBuilder.Freeze(ws, 1, 2);
            if (dataCount > 0) ExcelBuilder.ApplyAutoFilter(ws, 1, lastRow, DuesMatrixHeaders.Length);
            ExcelBuilder.ApplyPrintSetup(ws, 1, lastRow, DuesMatrixHeaders.Length, 1);
        }

        /// <summary>
        /// 导出该党员年度党费明细 Excel（1 个 Sheet「党员年度党费明细」：标题、8 列表头、12 个月明细、汇总指标、注释）。
        /// </summary>
        public string ExportMemberDuesExcel(long memberId, int year, string filePath = null)
        {
            ValidateYear(year);
            Member m = _members.GetById(memberId);
            if (m == null) throw new BusinessException("该党员档案不存在或已被删除。");
            MemberDuesYearSummary summary = _dues.GetMemberYearSummary(memberId, year);
            if (summary == null) throw new InvalidOperationException("该党员年度党费汇总计算失败。");

            string target = ResolvePath(filePath, SuggestMemberDuesFileName(m, year));
            XLWorkbook wb = ExcelBuilder.CreateWorkbook();
            using (wb)
            {
                IXLWorksheet ws = wb.Worksheets.Add("党员年度党费明细");
                ExcelBuilder.SetColumnWidths(ws, DuesDetailWidths);
                double totalWidth = TotalWidthOf(DuesDetailWidths);

                string branch = BranchName;
                string title = (branch.Length > 0 ? branch + "　" : "") + (m.Name ?? "")
                    + year.ToString(CultureInfo.InvariantCulture) + "年度党费明细表";
                ExcelBuilder.WriteMergedTitle(ws, 1, 1, 8, title);
                string note = "所属年份：" + year.ToString(CultureInfo.InvariantCulture) + "　姓名：" + (m.Name ?? "")
                    + "　金额单位：元；「/」为手工标记空缺，不计入基数与未缴统计。";
                ExcelBuilder.WriteMergedNote(ws, 2, 1, 8, note, totalWidth, false);

                ExcelBuilder.WriteBlockHeader(ws, 3, 1, DuesDetailHeaders);
                int row = 4;
                for (int k = 0; k < 12; k++)
                {
                    DuesMonthCellView cell = summary.Rows[k];
                    WriteDuesDetailRow(ws, row, m, year, k + 1, cell, (k % 2 == 1));
                    row++;
                }
                int detailLastRow = row - 1;
                ExcelBuilder.ApplyTableBorder(ws, 3, detailLastRow, 8);
                ExcelBuilder.Freeze(ws, 3, 0);
                ExcelBuilder.ApplyAutoFilter(ws, 3, detailLastRow, 8);

                // 汇总指标块（标签合并 A:B，数值写 C 列）
                int srow = detailLastRow + 2;
                string[] labels = { "已缴月数", "未缴月数", "“/”月数", "已缴金额合计(元)", "已缴未填金额月数" };
                int[] intValues = { summary.PaidMonths, summary.UnpaidMonths, summary.SlashMonths, 0, summary.UnfilledPaidCount };
                for (int i = 0; i < labels.Length; i++)
                {
                    int r = srow + i;
                    ws.Range(r, 1, r, 2).Merge();
                    ExcelCellHelper.SetText(ws, r, 1, labels[i]);
                    var labelRange = ws.Range(r, 1, r, 2);
                    labelRange.Style.Font.FontName = ExcelBuilder.DefaultFontName;
                    labelRange.Style.Font.FontSize = ExcelBuilder.DataFontSize;
                    labelRange.Style.Font.Bold = true;
                    labelRange.Style.Fill.BackgroundColor = ExcelBuilder.TotalFill;
                    labelRange.Style.Fill.PatternType = XLFillPatternValues.Solid;
                    labelRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                    labelRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                    labelRange.Style.Alignment.WrapText = false;
                    labelRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    labelRange.Style.Border.OutsideBorderColor = ExcelBuilder.GridLineColor;

                    if (i == 3)
                    {
                        ExcelCellHelper.SetDuesNum(ws, r, 3, summary.PaidAmountSum);
                        ws.Cell(r, 3).Style.Font.Bold = true;
                    }
                    else
                    {
                        ExcelCellHelper.SetInt(ws, r, 3, intValues[i]);
                    }
                    var valCell = ws.Cell(r, 3);
                    valCell.Style.Font.FontName = ExcelBuilder.DefaultFontName;
                    valCell.Style.Font.FontSize = ExcelBuilder.DataFontSize;
                    valCell.Style.Fill.BackgroundColor = ExcelBuilder.TotalFill;
                    valCell.Style.Fill.PatternType = XLFillPatternValues.Solid;
                    valCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
                    valCell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                    valCell.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    valCell.Style.Border.OutsideBorderColor = ExcelBuilder.GridLineColor;
                    ws.Row(r).Height = 20;
                }

                int noteRow = srow + labels.Length + 1;
                ExcelBuilder.WriteMergedNote(ws, noteRow, 1, 8,
                    "注：已缴金额合计按登记金额（decimal）精确累加，不作四舍五入；“/”月份不计入基数与未缴统计。",
                    totalWidth, true, false, null);
                ExcelBuilder.ApplyPrintSetup(ws, 3, noteRow, 8, 3);
                SaveWorkbook(wb, target);
            }
            Logger.Info("已导出党员年度党费明细 Excel：" + target);
            return target;
        }

        /// <summary>
        /// 导出该党员年度党费明细 Excel（UI 调用签名：memberId, year, includeTransferred, filePath）。
        /// 单人明细始终导出所选党员本人的 12 个月数据，includeTransferred 不影响结果（保留参数用于与页面口径调用一致）。
        /// </summary>
        public string ExportMemberDuesExcel(long memberId, int year, bool includeTransferred, string filePath = null)
        {
            return ExportMemberDuesExcel(memberId, year, filePath);
        }

        #endregion

        #region ⑤ 支部费用收支：明细 + 汇总 / 历年结余与当年结余

        /// <summary>
        /// 导出《支部经费收支明细.xlsx》（含逐笔余额与收支分类汇总）。Sheet 按当前账别视图生成：
        /// 单账视图（党建经费 / 党费）：2 个 Sheet「收支明细」「收支汇总」；
        /// 全部（合并查看）视图：3 个 Sheet「党建经费明细」「党费明细」「收支汇总」。
        /// </summary>
        /// <param name="filePath">保存路径。</param>
        /// <param name="fundTypeOrNull">账别：党建经费 / 党费；null、空串或「全部」表示全部（合并查看）。</param>
        /// <param name="from">起始日期（含）；null 表示不限。</param>
        /// <param name="to">截止日期（含）；null 表示不限。</param>
        public string ExportFundLedgerExcel(string filePath = null, string fundTypeOrNull = null, DateTime? from = null, DateTime? to = null)
        {
            if (from.HasValue && to.HasValue && from.Value.Date > to.Value.Date)
                throw new ArgumentException("起始日期不能晚于截止日期。");
            bool all = IsAllFundType(fundTypeOrNull);
            string ft = all ? null : NormalizeFundType(fundTypeOrNull);

            string target = ResolvePath(filePath, SuggestFundLedgerFileName(ft));
            XLWorkbook wb = ExcelBuilder.CreateWorkbook();
            using (wb)
            {
                if (all)
                {
                    RenderFundDetailSheet(wb.Worksheets.Add("党建经费明细"), FundTypes.JG, from, to);
                    RenderFundDetailSheet(wb.Worksheets.Add("党费明细"), FundTypes.DF, from, to);
                }
                else
                {
                    RenderFundDetailSheet(wb.Worksheets.Add("收支明细"), ft, from, to);
                }
                RenderFundSummarySheet(wb.Worksheets.Add("收支汇总"), from, to);
                SaveWorkbook(wb, target);
            }
            Logger.Info("已导出支部经费收支明细 Excel：" + target);
            return target;
        }

        private void RenderFundDetailSheet(IXLWorksheet ws, string fundType, DateTime? from, DateTime? to)
        {
            double totalWidth = TotalWidthOf(FundDetailWidths);
            string period = PeriodText(from, to);
            string branch = BranchName;

            // 全量本账别流水（按业务日期、Id 升序），用于计算区间期初与区间流水
            List<FundTransaction> all = _funds.GetTransactions(fundType, null, null, null, null, null, true);
            if (all == null) all = new List<FundTransaction>();
            all = all.Where(t => t != null).OrderBy(t => t.BizDate.Date).ThenBy(t => t.Id).ToList();

            decimal openingOfType = _funds.GetOpening(fundType);
            decimal rangeOpening = openingOfType;
            List<FundTransaction> rows = new List<FundTransaction>();
            DateTime? start = from.HasValue ? from.Value.Date : (DateTime?)null;
            DateTime? end = to.HasValue ? to.Value.Date : (DateTime?)null;
            foreach (FundTransaction t in all)
            {
                DateTime d = t.BizDate.Date;
                if (start.HasValue && d < start.Value)
                {
                    rangeOpening += t.SignedAmount;
                    continue;
                }
                if (end.HasValue && d > end.Value) continue;
                rows.Add(t);
            }

            ExcelBuilder.SetColumnWidths(ws, FundDetailWidths);
            ExcelBuilder.WriteMergedTitle(ws, 1, 1, 14, branch + fundType + "收支明细表（" + period + "）");
            string openingNote = "期初口径：本表期初 = 账别期初设置(" + openingOfType.ToString("0.00", CultureInfo.InvariantCulture)
                + ") + 本区间起始日之前的本账别累计净额，本区间期初余额为 "
                + rangeOpening.ToString("0.00", CultureInfo.InvariantCulture) + " 元。与党费按月收缴登记表分开独立记账。";
            ExcelBuilder.WriteMergedNote(ws, 2, 1, 14, openingNote, totalWidth, true, false, null);
            ExcelBuilder.WriteBlockHeader(ws, 3, 1, FundDetailHeaders);

            // 第 4 行：期初行
            int openingRow = 4;
            for (int c = 1; c <= 14; c++) ExcelCellHelper.SetText(ws, openingRow, c, "");
            ExcelCellHelper.SetText(ws, openingRow, 3, fundType);
            ExcelCellHelper.SetText(ws, openingRow, 4, "期初");
            ExcelCellHelper.SetText(ws, openingRow, 5, "期初结转");
            ExcelCellHelper.SetText(ws, openingRow, 6, "期初滚存余额");
            ExcelCellHelper.SetMoneyNum(ws, openingRow, 9, rangeOpening);
            ExcelBuilder.StyleDataRow(ws, openingRow, 1, 14, false, true, ExcelBuilder.OpeningFill);
            ws.Cell(openingRow, 9).Style.Font.Bold = true;
            ws.Row(openingRow).Height = 22;

            decimal running = rangeOpening;
            decimal totalIn = 0m;
            decimal totalOut = 0m;
            for (int i = 0; i < rows.Count; i++)
            {
                FundTransaction t = rows[i];
                int row = 5 + i;
                bool stripe = (i % 2 == 1);
                string category = CategoryDisplay(t);
                bool isIn = (t.Direction == FundDirections.In);
                if (isIn) totalIn += t.Amount; else totalOut += t.Amount;
                running += t.SignedAmount;

                string[] texts = new string[14];
                ExcelCellHelper.SetInt(ws, row, 1, i + 1); texts[0] = (i + 1).ToString(CultureInfo.InvariantCulture);
                ExcelCellHelper.SetDate(ws, row, 2, t.BizDate); texts[1] = t.BizDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                ExcelCellHelper.SetText(ws, row, 3, fundType); texts[2] = fundType;
                string dirText = isIn ? "收入" : "支出";
                ExcelCellHelper.SetText(ws, row, 4, dirText); texts[3] = dirText;
                ExcelCellHelper.SetText(ws, row, 5, category); texts[4] = category;
                ExcelCellHelper.SetText(ws, row, 6, t.Summary ?? ""); texts[5] = t.Summary ?? "";
                if (isIn) { ExcelCellHelper.SetMoneyNum(ws, row, 7, t.Amount); texts[6] = MoneyHelper.FormatMoney2(t.Amount); }
                else { ExcelCellHelper.SetText(ws, row, 7, ""); texts[6] = ""; }
                if (!isIn) { ExcelCellHelper.SetMoneyNum(ws, row, 8, t.Amount); texts[7] = MoneyHelper.FormatMoney2(t.Amount); }
                else { ExcelCellHelper.SetText(ws, row, 8, ""); texts[7] = ""; }
                ExcelCellHelper.SetMoneyNum(ws, row, 9, running); texts[8] = MoneyHelper.FormatMoney2(running);
                ExcelCellHelper.SetText(ws, row, 10, t.VoucherNo ?? ""); texts[9] = t.VoucherNo ?? "";
                ExcelCellHelper.SetText(ws, row, 11, t.HandlerName ?? ""); texts[10] = t.HandlerName ?? "";
                ExcelCellHelper.SetText(ws, row, 12, t.ApproverName ?? ""); texts[11] = t.ApproverName ?? "";
                ExcelCellHelper.SetInt(ws, row, 13, t.VoucherCount); texts[12] = t.VoucherCount.ToString(CultureInfo.InvariantCulture);
                ExcelCellHelper.SetText(ws, row, 14, t.Remark ?? ""); texts[13] = t.Remark ?? "";

                ExcelBuilder.StyleWrappedRow(ws, row, texts, FundDetailWidths, stripe, false, null, 14);
            }

            // 底部合计行
            int totalRow = 5 + rows.Count;
            for (int c = 1; c <= 14; c++) ExcelCellHelper.SetText(ws, totalRow, c, "");
            ExcelCellHelper.SetText(ws, totalRow, 6, "合计");
            ExcelCellHelper.SetMoneyNum(ws, totalRow, 7, totalIn);
            ExcelCellHelper.SetMoneyNum(ws, totalRow, 8, totalOut);
            ExcelCellHelper.SetMoneyNum(ws, totalRow, 9, running);
            ExcelBuilder.StyleDataRow(ws, totalRow, 1, 14, false, true, ExcelBuilder.TotalFill);
            ws.Row(totalRow).Height = 22;

            // 对账自检：期初行余额 + 收入合计 − 支出合计 == 期末合计行余额
            if (rangeOpening + totalIn - totalOut != running)
                throw new InvalidOperationException("收支明细自检失败：期初行余额 + 收入合计 − 支出合计 ≠ 期末合计行余额。");
            decimal walk = rangeOpening;
            for (int i = 0; i < rows.Count; i++)
            {
                walk += rows[i].SignedAmount;
            }
            if (walk != running)
                throw new InvalidOperationException("收支明细自检失败：逐笔余额累加与期末余额不一致。");

            ExcelBuilder.ApplyTableBorder(ws, 3, totalRow, 14);
            ExcelBuilder.Freeze(ws, 3, 0);
            if (rows.Count > 0) ExcelBuilder.ApplyAutoFilter(ws, 3, 4 + rows.Count, 14);
            ExcelBuilder.ApplyPrintSetup(ws, 3, totalRow, 14, 3);
        }

        private void RenderFundSummarySheet(IXLWorksheet ws, DateTime? from, DateTime? to)
        {
            ExcelBuilder.SetColumnWidths(ws, FundSummaryWidths);
            double totalWidth = TotalWidthOf(FundSummaryWidths);
            string period = PeriodText(from, to);

            // 取两账在 [from, to] 内的流水（同时用于表 1 与分类汇总，保证同源自洽）
            List<FundTransaction> jgRows = _funds.GetTransactions(FundTypes.JG, from, to, null, null, null, true) ?? new List<FundTransaction>();
            List<FundTransaction> dfRows = _funds.GetTransactions(FundTypes.DF, from, to, null, null, null, true) ?? new List<FundTransaction>();
            jgRows = jgRows.Where(t => t != null).ToList();
            dfRows = dfRows.Where(t => t != null).ToList();
            decimal openJG = RangeOpening(FundTypes.JG, from);
            decimal openDF = RangeOpening(FundTypes.DF, from);
            decimal inJG = 0m, inDF = 0m, outJG = 0m, outDF = 0m;
            foreach (FundTransaction t in jgRows) { if (t.Direction == FundDirections.In) inJG += t.Amount; else outJG += t.Amount; }
            foreach (FundTransaction t in dfRows) { if (t.Direction == FundDirections.In) inDF += t.Amount; else outDF += t.Amount; }
            decimal netJG = inJG - outJG, netDF = inDF - outDF;
            decimal endJG = openJG + netJG, endDF = openDF + netDF;

            int row = 1;
            ExcelBuilder.WriteMergedTitle(ws, row, 1, 4, BranchName + "收支汇总表（" + period + "）");
            row++;
            ExcelBuilder.WriteMergedNote(ws, row, 1, 4, "一、各账期间汇总（所选日期区间内两账并列；合计 = 党建经费 + 党费）", totalWidth, false, true, null);
            row++;

            // 表 1：各账期间汇总
            int t1Header = row;
            ExcelBuilder.WriteBlockHeader(ws, t1Header, 1, FundSummaryHeaders);
            row++;
            decimal[] jgCol = { openJG, inJG, outJG, netJG, endJG };
            decimal[] dfCol = { openDF, inDF, outDF, netDF, endDF };
            string[] indNames =
            {
                "区间期初滚存", "区间收入", "区间支出", "区间净收支", "区间期末余额"
            };
            for (int i = 0; i < indNames.Length; i++)
            {
                ExcelCellHelper.SetText(ws, row, 1, indNames[i]);
                ExcelCellHelper.SetMoneyNum(ws, row, 2, jgCol[i]);
                ExcelCellHelper.SetMoneyNum(ws, row, 3, dfCol[i]);
                ExcelCellHelper.SetMoneyNum(ws, row, 4, jgCol[i] + dfCol[i]);
                ExcelBuilder.StyleDataRow(ws, row, 1, 4, (i % 2 == 1), i == 4, i == 4 ? ExcelBuilder.GreenFill : null);
                row++;
            }
            int t1Last = row - 1;
            ExcelBuilder.ApplyTableBorder(ws, t1Header, t1Last, 4);
            // 自洽校验
            if (endJG != openJG + inJG - outJG || endDF != openDF + inDF - outDF)
                throw new InvalidOperationException("收支汇总自检失败：区间期末余额不等于期初 + 收入 − 支出。");

            // 表 2：收入分类汇总
            row++;
            ExcelBuilder.WriteMergedNote(ws, row, 1, 4, "二、收入分类汇总（所选日期区间内全部收入分类；合计 = 各分类金额之和）", totalWidth, false, true, null);
            row++;
            int incHeader = row;
            ExcelBuilder.WriteBlockHeader(ws, incHeader, 1, new[] { "账别", "收入分类", "金额(元)", "笔数" });
            row++;
            List<KeyValuePair<string, List<FundTransaction>>> bothSources = new List<KeyValuePair<string, List<FundTransaction>>>
            {
                new KeyValuePair<string, List<FundTransaction>>(FundTypes.JG, jgRows),
                new KeyValuePair<string, List<FundTransaction>>(FundTypes.DF, dfRows)
            };
            decimal incDetailSum = 0m;
            int incCountSum = 0;
            row = WriteCategoryBlock(ws, row, FundDirections.In, incHeader, bothSources, out incDetailSum, out incCountSum);
            int incLast = row - 1;
            if (incDetailSum != inJG + inDF)
                throw new InvalidOperationException("收支汇总自检失败：收入分类汇总合计与区间收入合计不一致。");

            // 表 3：支出分类汇总
            row++;
            ExcelBuilder.WriteMergedNote(ws, row, 1, 4, "三、支出分类汇总（所选日期区间内全部支出分类；合计 = 各分类金额之和）", totalWidth, false, true, null);
            row++;
            int expHeader = row;
            ExcelBuilder.WriteBlockHeader(ws, expHeader, 1, new[] { "账别", "支出分类", "金额(元)", "笔数" });
            row++;
            decimal expDetailedSum = 0m;
            int expCountSum = 0;
            row = WriteCategoryBlock(ws, row, FundDirections.Out, expHeader, bothSources, out expDetailedSum, out expCountSum);
            int expLast = row - 1;
            if (expDetailedSum != outJG + outDF)
                throw new InvalidOperationException("收支汇总自检失败：支出分类汇总合计与区间支出合计不一致。");

            int lastRow = expLast;
            ExcelBuilder.ApplyPrintSetup(ws, 1, lastRow, 4, -1);
        }

        /// <summary>写一个「账别 | 分类 | 金额(元) | 笔数」分类汇总块（含合计行），返回下一个空行行号。</summary>
        private int WriteCategoryBlock(IXLWorksheet ws, int startRow, string direction, int headerRow,
            IList<KeyValuePair<string, List<FundTransaction>>> sources, out decimal amountTotal, out int countTotal)
        {
            int row = startRow;
            amountTotal = 0m;
            countTotal = 0;
            int dataIndex = 0;
            for (int ai = 0; ai < sources.Count; ai++)
            {
                string ft = sources[ai].Key;
                List<FundTransaction> src = sources[ai].Value ?? new List<FundTransaction>();
                // 直接使用表 1 的同源数据（已在所选日期区间内过滤），保证分类汇总合计与区间收支合计一致
                List<FundTransaction> tx = src.Where(t => t != null && t.Direction == direction).ToList();
                var groups = tx.GroupBy(t => CategoryDisplay(t))
                    .Select(g => new { Name = g.Key, Amount = g.Sum(x => x.Amount), Count = g.Count() })
                    .OrderBy(g => g.Name, StringComparer.Ordinal).ToList();
                for (int gi = 0; gi < groups.Count; gi++)
                {
                    var g = groups[gi];
                    ExcelCellHelper.SetText(ws, row, 1, ft);
                    ExcelCellHelper.SetText(ws, row, 2, g.Name);
                    ExcelCellHelper.SetMoneyNum(ws, row, 3, g.Amount);
                    ExcelCellHelper.SetInt(ws, row, 4, g.Count);
                    ExcelBuilder.StyleDataRow(ws, row, 1, 4, (dataIndex % 2 == 1));
                    amountTotal += g.Amount;
                    countTotal += g.Count;
                    dataIndex++;
                    row++;
                }
            }
            // 合计行
            ExcelCellHelper.SetText(ws, row, 1, "合计");
            ExcelCellHelper.SetText(ws, row, 2, "");
            ExcelCellHelper.SetMoneyNum(ws, row, 3, amountTotal);
            ExcelCellHelper.SetInt(ws, row, 4, countTotal);
            ExcelBuilder.StyleDataRow(ws, row, 1, 4, false, true, ExcelBuilder.TotalFill);
            row++;
            ExcelBuilder.ApplyTableBorder(ws, headerRow, row - 1, 4);
            return row + 1;
        }

        /// <summary>
        /// 导出《收支分类汇总.xlsx》：单个 Sheet「收支分类汇总」，按当前账别范围与日期范围，
        /// 分「一、收入分类汇总」「二、支出分类汇总」两块列出各账别各分类的金额(元)与笔数及合计。
        /// 与收支明细 Excel 的「收支汇总」Sheet 使用同一分类聚合逻辑。
        /// </summary>
        public string ExportFundCategorySummaryExcel(string filePath, string fundTypeOrNull = null, DateTime? from = null, DateTime? to = null)
        {
            if (from.HasValue && to.HasValue && from.Value.Date > to.Value.Date)
                throw new ArgumentException("起始日期不能晚于截止日期。");
            bool all = IsAllFundType(fundTypeOrNull);
            string ft = all ? null : NormalizeFundType(fundTypeOrNull);

            List<KeyValuePair<string, List<FundTransaction>>> sources = new List<KeyValuePair<string, List<FundTransaction>>>();
            if (all)
            {
                sources.Add(new KeyValuePair<string, List<FundTransaction>>(FundTypes.JG, QueryRange(FundTypes.JG, from, to)));
                sources.Add(new KeyValuePair<string, List<FundTransaction>>(FundTypes.DF, QueryRange(FundTypes.DF, from, to)));
            }
            else
            {
                sources.Add(new KeyValuePair<string, List<FundTransaction>>(ft, QueryRange(ft, from, to)));
            }
            decimal inSum = 0m, outSum = 0m;
            foreach (KeyValuePair<string, List<FundTransaction>> kv in sources)
            {
                foreach (FundTransaction t in kv.Value)
                {
                    if (t.Direction == FundDirections.In) inSum += t.Amount; else outSum += t.Amount;
                }
            }

            string target = ResolvePath(filePath, "收支分类汇总.xlsx");
            XLWorkbook wb = ExcelBuilder.CreateWorkbook();
            using (wb)
            {
                IXLWorksheet ws = wb.Worksheets.Add("收支分类汇总");
                ExcelBuilder.SetColumnWidths(ws, FundSummaryWidths);
                double totalWidth = TotalWidthOf(FundSummaryWidths);
                string period = PeriodText(from, to);
                string scopeText = all ? "全部账别（党建经费 + 党费）" : ft;
                int row = 1;
                ExcelBuilder.WriteMergedTitle(ws, row, 1, 4, BranchName + "收支分类汇总表");
                row++;
                ExcelBuilder.WriteMergedNote(ws, row, 1, 4,
                    "统计范围：" + scopeText + "　日期区间：" + period + "　金额单位：元；按业务日期（含首尾两日）与所选账别统计，金额按原始登记值精确累加。",
                    totalWidth, true, false, null);
                row += 2;
                ExcelBuilder.WriteMergedNote(ws, row, 1, 4, "一、收入分类汇总", totalWidth, false, true, null);
                row++;
                int incHeader = row;
                ExcelBuilder.WriteBlockHeader(ws, incHeader, 1, new[] { "账别", "收入分类", "金额(元)", "笔数" });
                row++;
                decimal incTotal = 0m;
                int incCount = 0;
                row = WriteCategoryBlock(ws, row, FundDirections.In, incHeader, sources, out incTotal, out incCount);
                if (incTotal != inSum) throw new InvalidOperationException("收支分类汇总自检失败：收入分类合计与区间收入合计不一致。");
                row++;
                ExcelBuilder.WriteMergedNote(ws, row, 1, 4, "二、支出分类汇总", totalWidth, false, true, null);
                row++;
                int expHeader = row;
                ExcelBuilder.WriteBlockHeader(ws, expHeader, 1, new[] { "账别", "支出分类", "金额(元)", "笔数" });
                row++;
                decimal expTotal = 0m;
                int expCount = 0;
                row = WriteCategoryBlock(ws, row, FundDirections.Out, expHeader, sources, out expTotal, out expCount);
                if (expTotal != outSum) throw new InvalidOperationException("收支分类汇总自检失败：支出分类合计与区间支出合计不一致。");
                int lastRow = row - 2;
                ExcelBuilder.ApplyPrintSetup(ws, 1, lastRow, 4, -1);
                SaveWorkbook(wb, target);
            }
            Logger.Info("已导出收支分类汇总 Excel：" + target);
            return target;
        }

        private List<FundTransaction> QueryRange(string fundType, DateTime? from, DateTime? to)
        {
            List<FundTransaction> rows = _funds.GetTransactions(fundType, from, to, null, null, null, true);
            if (rows == null) return new List<FundTransaction>();
            return rows.Where(t => t != null).OrderBy(t => t.BizDate.Date).ThenBy(t => t.Id).ToList();
        }

        /// <summary>区间期初 = 账别期初设置 + 区间起始日之前该账别全部流水净额。</summary>
        private decimal RangeOpening(string fundType, DateTime? from)
        {
            decimal opening = _funds.GetOpening(fundType);
            if (!from.HasValue) return opening;
            DateTime start = from.Value.Date;
            List<FundTransaction> all = _funds.GetTransactions(fundType, null, null, null, null, null, true);
            if (all != null)
            {
                foreach (FundTransaction t in all)
                    if (t != null && t.BizDate.Date < start) opening += t.SignedAmount;
            }
            return opening;
        }

        private static string CategoryDisplay(FundTransaction t)
        {
            if (t == null) return "";
            if (!string.IsNullOrWhiteSpace(t.CategoryName)) return t.CategoryName.Trim();
            if (!string.IsNullOrWhiteSpace(t.CategoryNameSnapshot)) return t.CategoryNameSnapshot.Trim();
            return "（未分类）";
        }

        /// <summary>
        /// 导出《历年结余与当年结余_{year}.xlsx》：Sheet1「年度结余汇总」五指标三列 + 口径注释；
        /// Sheet2「逐年结余一览」纵向三张 6 列小表（两账合并 / 党建经费 / 党费），相邻年份滚存衔接连续。
        /// </summary>
        public string ExportFundYearlyExcel(string filePath, int year)
        {
            ValidateYear(year);
            string target = ResolvePath(filePath, SuggestFundYearlyFileName(year));
            XLWorkbook wb = ExcelBuilder.CreateWorkbook();
            using (wb)
            {
                FundBalanceIndicators jg = _funds.BuildBalanceIndicators(FundTypes.JG, year);
                FundBalanceIndicators df = _funds.BuildBalanceIndicators(FundTypes.DF, year);
                FundBalanceIndicators merged = _funds.BuildBalanceIndicators(null, year);
                if (merged.CarryIn != jg.CarryIn + df.CarryIn || merged.YearIncome != jg.YearIncome + df.YearIncome
                    || merged.YearExpense != jg.YearExpense + df.YearExpense || merged.YearNet != jg.YearNet + df.YearNet
                    || merged.YearEndTotal != jg.YearEndTotal + df.YearEndTotal)
                    throw new InvalidOperationException("历年结余自检失败：两账合并指标不等于党建经费指标 + 党费指标。");

                IXLWorksheet ws1 = wb.Worksheets.Add("年度结余汇总");
                WriteFundYearSummarySheet(ws1, year, jg, df, merged);
                IXLWorksheet ws2 = wb.Worksheets.Add("逐年结余一览");
                WriteFundYearlySheet(ws2, year);
                SaveWorkbook(wb, target);
            }
            Logger.Info("已导出历年结余与当年结余 Excel：" + target);
            return target;
        }

        /// <summary>参数顺序便捷重载：ExportFundYearlyExcel(year)。</summary>
        public string ExportFundYearlyExcel(int year, string filePath = null)
        {
            return ExportFundYearlyExcel(filePath, year);
        }

        private void WriteFundYearSummarySheet(IXLWorksheet ws, int year, FundBalanceIndicators jg, FundBalanceIndicators df, FundBalanceIndicators merged)
        {
            ExcelBuilder.SetColumnWidths(ws, FundYearWidths);
            double totalWidth = TotalWidthOf(FundYearWidths);
            string ys = year.ToString(CultureInfo.InvariantCulture);

            ExcelBuilder.WriteMergedTitle(ws, 1, 1, 4, ys + "年度历年结余与当年结余汇总表");
            ExcelBuilder.WriteBlockHeader(ws, 2, 1, FundYearHeaders);

            string[] names =
            {
                "① 历年结余（年初滚存结转）", "② 当年收入", "③ 当年支出", "④ 当年净结余（收入−支出）", "⑤ 年末累计结余（历年+当年净结余）"
            };
            decimal[] jgCol = { jg.CarryIn, jg.YearIncome, jg.YearExpense, jg.YearNet, jg.YearEndTotal };
            decimal[] dfCol = { df.CarryIn, df.YearIncome, df.YearExpense, df.YearNet, df.YearEndTotal };
            decimal[] mgCol = { merged.CarryIn, merged.YearIncome, merged.YearExpense, merged.YearNet, merged.YearEndTotal };
            for (int i = 0; i < names.Length; i++)
            {
                int row = 3 + i;
                bool last = (i == names.Length - 1);
                ExcelCellHelper.SetText(ws, row, 1, names[i]);
                ExcelCellHelper.SetMoneyNum(ws, row, 2, jgCol[i]);
                ExcelCellHelper.SetMoneyNum(ws, row, 3, dfCol[i]);
                ExcelCellHelper.SetMoneyNum(ws, row, 4, mgCol[i]);
                if (mgCol[i] != jgCol[i] + dfCol[i])
                    throw new InvalidOperationException("历年结余自检失败：两账合并列不等于党建经费 + 党费。");
                ExcelBuilder.StyleDataRow(ws, row, 1, 4, (i % 2 == 1), last, last ? ExcelBuilder.GreenFill : null);
            }
            ExcelBuilder.ApplyTableBorder(ws, 2, 7, 4);

            // 第 9 行起：口径注释说明
            string[] notes =
            {
                "口径说明：",
                "1. 历年结余（年初滚存结转）= 账别期初设置 + 该年度 1 月 1 日之前的全部收支净额（收入为正、支出为负）。",
                "2. 当年收入 / 当年支出 = 业务日期在 " + ys + "-01-01 至 " + ys + "-12-31 的本年收入 / 支出合计（按原始登记金额精确累加，不作四舍五入）。",
                "3. 当年净结余 = 当年收入 − 当年支出；年末累计结余 = 历年结余 + 当年净结余。",
                "4. 两账合并列 = 党建经费列 + 党费列（两账期初分别设置、独立核算；合并列仅用于汇总展示）。",
                "5. 数据来源：支部费用收支流水与账别期初设置；与党费按月收缴登记表分开独立记账，不引用收缴登记数据。"
            };
            int noteRow = 9;
            for (int i = 0; i < notes.Length; i++)
            {
                ExcelBuilder.WriteMergedNote(ws, noteRow, 1, 4, notes[i], totalWidth, true, i == 0, i == 0 ? null : ExcelBuilder.NoteFontColor);
                noteRow++;
            }
            ExcelBuilder.ApplyPrintSetup(ws, 1, noteRow - 1, 4, -1);
        }

        private void WriteFundYearlySheet(IXLWorksheet ws, int year)
        {
            ExcelBuilder.SetColumnWidths(ws, FundYearlyWidths);
            int row = 1;
            // 三组：一、两账合并；二、党建经费；三、党费
            string[] captions = { "一、两账合并逐年结余", "二、党建经费逐年结余", "三、党费逐年结余" };
            string[] fundTypes = { null, FundTypes.JG, FundTypes.DF };
            for (int g = 0; g < captions.Length; g++)
            {
                List<YearlyBalanceRow> rows = BuildYearlyRowsForExport(fundTypes[g], year);
                ExcelBuilder.WriteMergedTitle(ws, row, 1, 6, captions[g]);
                row++;
                ExcelBuilder.WriteBlockHeader(ws, row, 1, FundYearlyHeaders);
                int headerRow = row;
                row++;
                for (int i = 0; i < rows.Count; i++)
                {
                    YearlyBalanceRow r = rows[i];
                    if (i > 0 && r.CarryIn != rows[i - 1].YearEndTotal)
                        throw new InvalidOperationException("逐年结余自检失败：" + (fundTypes[g] ?? "两账合并") + " 相邻年份滚存不衔接。");
                    ExcelCellHelper.SetInt(ws, row, 1, r.Year);
                    ExcelCellHelper.SetMoneyNum(ws, row, 2, r.CarryIn);
                    ExcelCellHelper.SetMoneyNum(ws, row, 3, r.YearIncome);
                    ExcelCellHelper.SetMoneyNum(ws, row, 4, r.YearExpense);
                    ExcelCellHelper.SetMoneyNum(ws, row, 5, r.YearNet);
                    ExcelCellHelper.SetMoneyNum(ws, row, 6, r.YearEndTotal);
                    ExcelBuilder.StyleDataRow(ws, row, 1, 6, (i % 2 == 1));
                    row++;
                }
                ExcelBuilder.ApplyTableBorder(ws, headerRow, row - 1, 6);
                row += 2; // 表间空 2 行
            }
            ExcelBuilder.ApplyPrintSetup(ws, 1, row - 1, 6, -1);
        }

        /// <summary>
        /// 某口径（null=两账合并）的逐年结余行：包含全部流水年份 ∪ {今年, 导出年度}，按年份升序；
        /// 复用 FundService.BuildYearlyRows 的滚存公式，保证相邻年份 CarryIn == 上一行 YearEndTotal。
        /// </summary>
        private List<YearlyBalanceRow> BuildYearlyRowsForExport(string fundTypeOrNull, int year)
        {
            bool all = (fundTypeOrNull == null);
            List<FundTransaction> records = _funds.GetTransactions(all ? null : fundTypeOrNull, null, null, null, null, null, true);
            if (records == null) records = new List<FundTransaction>();
            records = records.Where(t => t != null).OrderBy(t => t.BizDate).ThenBy(t => t.Id).ToList();
            decimal opening = _funds.GetOpening(all ? null : fundTypeOrNull);

            SortedSet<int> years = new SortedSet<int>();
            foreach (FundTransaction t in records) years.Add(t.BizDate.Year);
            years.Add(DateTime.Today.Year);
            if (year >= 1900 && year <= 2999) years.Add(year);

            List<YearlyBalanceRow> rows = new List<YearlyBalanceRow>();
            foreach (int y in years)
            {
                List<YearlyBalanceRow> built = FundService.BuildYearlyRows(records, opening, y);
                YearlyBalanceRow hit = null;
                if (built != null)
                {
                    foreach (YearlyBalanceRow b in built)
                    {
                        if (b != null && b.Year == y) { hit = b; break; }
                    }
                }
                if (hit == null)
                {
                    FundBalanceIndicators ind = FundService.BuildBalanceIndicators(records, opening, y);
                    hit = new YearlyBalanceRow
                    {
                        Year = y, CarryIn = ind.CarryIn, YearIncome = ind.YearIncome, YearExpense = ind.YearExpense,
                        YearNet = ind.YearNet, YearEndTotal = ind.YearEndTotal
                    };
                }
                rows.Add(hit);
            }
            return rows;
        }

        #endregion

        #region 公共小工具

        private string BranchName
        {
            get
            {
                string b = "";
                try { b = _settings.GetString(AppSettingKeys.BranchFullName, ""); }
                catch (Exception) { b = ""; }
                return (b ?? "").Trim();
            }
        }

        private static void ValidateYear(int year)
        {
            if (year < 1900 || year > 2999)
                throw new ArgumentException("年份无效：" + year.ToString(CultureInfo.InvariantCulture) + "（应为 1900~2999）。");
        }

        private static void WriteTableHeader(IXLWorksheet ws, int headerRow, string[] headers, double[] widths)
        {
            ExcelBuilder.WriteHeader(ws, headerRow, headers, widths);
            ws.Row(headerRow).Height = ExcelBuilder.HeaderRowHeight;
        }

        private static double TotalWidthOf(double[] widths)
        {
            double sum = 0;
            if (widths != null) foreach (double w in widths) sum += w;
            return sum;
        }

        private static string WriteDateOrText(IXLWorksheet ws, int row, int col, DateTime? value)
        {
            if (value.HasValue)
            {
                ExcelCellHelper.SetDate(ws, row, col, value.Value);
                return value.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            }
            ExcelCellHelper.SetText(ws, row, col, "");
            return "";
        }

        /// <summary>
        /// 党费金额格："/" → 文本 "/"；有金额（已缴或未缴已填）→ 数字（0.## 显示，不舍入存储值）；未填 → 留空（文本格式）。
        /// </summary>
        private static void WriteDuesAmountCell(IXLWorksheet ws, int row, int col, string amountDisplay, bool isSlash)
        {
            if (isSlash || amountDisplay == "/")
            {
                ExcelCellHelper.SetText(ws, row, col, "/");
                return;
            }
            string disp = (amountDisplay ?? "").Trim();
            decimal val;
            if (disp.Length > 0 && decimal.TryParse(disp, NumberStyles.Number, CultureInfo.InvariantCulture, out val))
            {
                ExcelCellHelper.SetDuesNum(ws, row, col, val);
                return;
            }
            ExcelCellHelper.SetText(ws, row, col, disp);
        }

        private static string PeriodText(DateTime? from, DateTime? to)
        {
            string f = from.HasValue ? from.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : "不限";
            string t = to.HasValue ? to.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : "不限";
            return f + " 至 " + t;
        }

        private static bool IsAllFundType(string fundTypeOrNull)
        {
            string s = (fundTypeOrNull ?? "").Trim();
            if (s.Length == 0) return true;
            if (s == "全部" || s == "全部（合并查看）" || s == "合并" || s == "两账合并" || s == "全部账别") return true;
            if (string.Equals(s, "ALL", StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        private static string NormalizeFundType(string fundTypeOrNull)
        {
            string s = (fundTypeOrNull ?? "").Trim();
            if (s == FundTypes.JG || s == FundTypes.DF) return s;
            throw new ArgumentException("账别无效：" + s + "（仅支持“党建经费”“党费”或“全部”）。");
        }

        private static string ResolvePath(string filePath, string defaultFileName)
        {
            string path;
            if (string.IsNullOrWhiteSpace(filePath))
            {
                string dir = AppPaths.ExportDir;
                if (string.IsNullOrWhiteSpace(dir)) dir = Environment.CurrentDirectory;
                path = Path.Combine(dir, defaultFileName);
            }
            else
            {
                string raw = filePath.Trim();
                if (Directory.Exists(raw) || raw.EndsWith("\\", StringComparison.Ordinal) || raw.EndsWith("/", StringComparison.Ordinal))
                    path = Path.Combine(raw, defaultFileName);
                else
                    path = raw;
                path = Path.GetFullPath(path);
            }
            string parent = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(parent) && !Directory.Exists(parent)) Directory.CreateDirectory(parent);
            return path;
        }

        private static void SaveWorkbook(XLWorkbook wb, string path)
        {
            try
            {
                wb.SaveAs(path);
            }
            catch (Exception ex)
            {
                if (ex is BusinessException) throw;
                throw new BusinessException("无法保存 Excel 文件（请确认文件未被 Excel/WPS 打开占用、路径可写）：" + path + "；" + ex.Message, ex);
            }
        }

        #endregion
    }
}
