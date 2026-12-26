using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Utils;

namespace PartyLedger.UI
{
    public partial class DuesManagePage
    {
        // ------------------------------------------------------------------ 支部年度汇总：字段

        private DataGridView _branchMonthGrid;
        private DataGridView _branchMemberGrid;
        private Label _lblBranchInfo;
        private Label _lblBranchMessage;
        private List<BranchMonthRow> _branchMonthRows = new List<BranchMonthRow>();
        private List<BranchMemberRow> _branchMemberRows = new List<BranchMemberRow>();

        /// <summary>支部年度汇总上表（各月汇总）的一行；最后一行为全年合计（人次）。</summary>
        private sealed class BranchMonthRow
        {
            public string MonthText { get; set; }
            public int BaseCount { get; set; }
            public int PaidCount { get; set; }
            public int UnpaidCount { get; set; }
            public int SlashCount { get; set; }
            public string RateText { get; set; }
            public string PaidAmountText { get; set; }
            public bool IsTotal { get; set; }

            public BranchMonthRow()
            {
                MonthText = "";
                RateText = "";
                PaidAmountText = "";
            }
        }

        /// <summary>支部年度汇总下表（各党员年度汇总）的一行；最后一行为合计（人次合计/金额合计）。</summary>
        private sealed class BranchMemberRow
        {
            public string MemberName { get; set; }
            public int PaidMonths { get; set; }
            public int UnpaidMonths { get; set; }
            public int SlashMonths { get; set; }
            public string PaidAmountText { get; set; }
            public decimal PaidAmountSum { get; set; }
            public bool IsTotal { get; set; }

            public BranchMemberRow()
            {
                MemberName = "";
                PaidAmountText = "";
            }
        }

        // ------------------------------------------------------------------ 支部年度汇总：构建

        private void BuildBranchTab(TabPage page)
        {
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 7;
            root.BackColor = Theme.WindowBack;
            root.Padding = Padding.Empty;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 44f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 56f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            FlowLayoutPanel bar = Theme.Toolbar();
            bar.Name = "flowDuesBranchBar";
            bar.Dock = DockStyle.Fill;

            Button btnRefresh = Theme.MakeButton("刷新", BranchRefreshClicked);
            btnRefresh.Name = "btnDuesRefreshBranch";
            Button btnExcel = Theme.MakeButton("导出支部党费年度汇总Excel", ExportBranchYearExcelClicked, true);
            btnExcel.Name = "btnDuesExportBranchExcel";
            Button btnWord = Theme.MakeButton("导出支部党费年度汇总Word", ExportBranchYearWordClicked);
            btnWord.Name = "btnDuesExportBranchWord";
            bar.Controls.Add(btnRefresh);
            bar.Controls.Add(btnExcel);
            bar.Controls.Add(btnWord);

            _lblBranchInfo = new Label();
            _lblBranchInfo.Name = "lblDuesBranchInfo";
            _lblBranchInfo.AutoSize = false;
            _lblBranchInfo.Dock = DockStyle.Fill;
            _lblBranchInfo.Height = 32;
            _lblBranchInfo.ForeColor = Theme.TextMain;
            _lblBranchInfo.BackColor = Color.White;
            _lblBranchInfo.BorderStyle = BorderStyle.FixedSingle;
            _lblBranchInfo.Padding = new Padding(10, 0, 10, 0);
            _lblBranchInfo.TextAlign = ContentAlignment.MiddleLeft;
            _lblBranchInfo.AutoEllipsis = true;
            _lblBranchInfo.Margin = new Padding(6, 4, 6, 2);
            _lblBranchInfo.Text = "尚未加载";

            Label lblTitle1 = Theme.SectionTitle("一、全年各月汇总表（12 个月 + 全年合计行）");
            lblTitle1.Name = "lblDuesBranchTitle1";
            lblTitle1.Margin = new Padding(8, 4, 0, 2);

            _branchMonthGrid = new DataGridView();
            _branchMonthGrid.Name = "duesBranchMonthGrid";
            Theme.StyleGrid(_branchMonthGrid);
            _branchMonthGrid.Dock = DockStyle.Fill;
            _branchMonthGrid.Margin = new Padding(6, 0, 6, 4);
            _branchMonthGrid.ReadOnly = true;
            _branchMonthGrid.AutoGenerateColumns = false;
            _branchMonthGrid.MultiSelect = false;

            DataGridViewTextBoxColumn mMonth = Theme.TextCol("MonthText", "月份", 1.05f, DataGridViewContentAlignment.MiddleCenter);
            mMonth.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn mBase = Theme.TextCol("BaseCount", "统计基数人数", 1.05f, DataGridViewContentAlignment.MiddleCenter);
            mBase.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn mPaid = Theme.TextCol("PaidCount", "已缴人数", 0.95f, DataGridViewContentAlignment.MiddleCenter);
            mPaid.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn mUnpaid = Theme.TextCol("UnpaidCount", "未缴人数", 0.95f, DataGridViewContentAlignment.MiddleCenter);
            mUnpaid.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn mSlash = Theme.TextCol("SlashCount", "“/”人数", 0.9f, DataGridViewContentAlignment.MiddleCenter);
            mSlash.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn mRate = Theme.TextCol("RateText", "缴纳率", 0.9f, DataGridViewContentAlignment.MiddleCenter);
            mRate.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn mAmount = Theme.TextCol("PaidAmountText", "已缴金额合计(元)", 1.35f, DataGridViewContentAlignment.MiddleRight);
            mAmount.SortMode = DataGridViewColumnSortMode.NotSortable;
            _branchMonthGrid.Columns.Add(mMonth);
            _branchMonthGrid.Columns.Add(mBase);
            _branchMonthGrid.Columns.Add(mPaid);
            _branchMonthGrid.Columns.Add(mUnpaid);
            _branchMonthGrid.Columns.Add(mSlash);
            _branchMonthGrid.Columns.Add(mRate);
            _branchMonthGrid.Columns.Add(mAmount);
            _branchMonthGrid.DataSource = _branchMonthRows;

            Label lblTitle2 = Theme.SectionTitle("二、各党员年度党费汇总表（范围随顶部“统计时包含已转出党员”开关）");
            lblTitle2.Name = "lblDuesBranchTitle2";
            lblTitle2.Margin = new Padding(8, 6, 0, 2);

            _branchMemberGrid = new DataGridView();
            _branchMemberGrid.Name = "duesBranchMemberGrid";
            Theme.StyleGrid(_branchMemberGrid);
            _branchMemberGrid.Dock = DockStyle.Fill;
            _branchMemberGrid.Margin = new Padding(6, 0, 6, 2);
            _branchMemberGrid.ReadOnly = true;
            _branchMemberGrid.AutoGenerateColumns = false;
            _branchMemberGrid.MultiSelect = false;

            DataGridViewTextBoxColumn nName = Theme.TextCol("MemberName", "姓名", 2.0f, DataGridViewContentAlignment.MiddleLeft);
            nName.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn nPaid = Theme.TextCol("PaidMonths", "已缴月数", 1.0f, DataGridViewContentAlignment.MiddleCenter);
            nPaid.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn nUnpaid = Theme.TextCol("UnpaidMonths", "未缴月数", 1.0f, DataGridViewContentAlignment.MiddleCenter);
            nUnpaid.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn nSlash = Theme.TextCol("SlashMonths", "“/”月数", 1.0f, DataGridViewContentAlignment.MiddleCenter);
            nSlash.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn nAmount = Theme.TextCol("PaidAmountText", "已缴金额合计(元)", 1.5f, DataGridViewContentAlignment.MiddleRight);
            nAmount.SortMode = DataGridViewColumnSortMode.NotSortable;
            _branchMemberGrid.Columns.Add(nName);
            _branchMemberGrid.Columns.Add(nPaid);
            _branchMemberGrid.Columns.Add(nUnpaid);
            _branchMemberGrid.Columns.Add(nSlash);
            _branchMemberGrid.Columns.Add(nAmount);
            _branchMemberGrid.DataSource = _branchMemberRows;

            _lblBranchMessage = new Label();
            _lblBranchMessage.Name = "lblDuesBranchMessage";
            _lblBranchMessage.AutoSize = false;
            _lblBranchMessage.Dock = DockStyle.Fill;
            _lblBranchMessage.Height = 28;
            _lblBranchMessage.AutoEllipsis = true;
            _lblBranchMessage.TextAlign = ContentAlignment.MiddleLeft;
            _lblBranchMessage.ForeColor = Theme.TextMuted;
            _lblBranchMessage.BackColor = Theme.WindowBack;
            _lblBranchMessage.Padding = new Padding(8, 0, 8, 0);
            _lblBranchMessage.Margin = new Padding(0, 2, 0, 4);
            _lblBranchMessage.Text = "";

            root.Controls.Add(bar, 0, 0);
            root.Controls.Add(_lblBranchInfo, 0, 1);
            root.Controls.Add(lblTitle1, 0, 2);
            root.Controls.Add(_branchMonthGrid, 0, 3);
            root.Controls.Add(lblTitle2, 0, 4);
            root.Controls.Add(_branchMemberGrid, 0, 5);
            root.Controls.Add(_lblBranchMessage, 0, 6);
            page.Controls.Add(root);
        }

        // ------------------------------------------------------------------ 支部年度汇总：加载

        private void LoadBranchTabSafe()
        {
            try
            {
                LoadBranchTabCore();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载支部党费年度汇总失败：" + _year);
                _needLoadBranchTab = true;
                _branchMonthRows = new List<BranchMonthRow>();
                _branchMemberRows = new List<BranchMemberRow>();
                try
                {
                    _branchMonthGrid.DataSource = null;
                    _branchMonthGrid.DataSource = _branchMonthRows;
                    _branchMemberGrid.DataSource = null;
                    _branchMemberGrid.DataSource = _branchMemberRows;
                }
                catch (Exception) { }
                if (_lblBranchInfo != null)
                {
                    _lblBranchInfo.Text = _year + " 年度支部党费汇总加载失败";
                    _lblBranchInfo.ForeColor = Theme.AlertFg;
                }
                if (_lblBranchMessage != null)
                {
                    _lblBranchMessage.Text = "加载 " + _year + " 年度支部党费汇总失败：" + ex.Message;
                    _lblBranchMessage.ForeColor = Theme.AlertFg;
                }
            }
        }

        private void LoadBranchTabCore()
        {
            BranchYearDuesSummary s = AppServices.Dues.GetBranchYearSummary(_year, _includeTransferred);
            if (s == null) s = new BranchYearDuesSummary();

            List<BranchMonthRow> monthRows = new List<BranchMonthRow>();
            List<DuesMonthSummary> months = s.MonthlyRows ?? new List<DuesMonthSummary>();
            for (int m = 0; m < 12; m++)
            {
                DuesMonthSummary ms = m < months.Count ? months[m] : null;
                BranchMonthRow row = new BranchMonthRow();
                row.MonthText = (m + 1).ToString(CultureInfo.InvariantCulture) + "月";
                if (ms != null)
                {
                    row.BaseCount = ms.BaseCount;
                    row.PaidCount = ms.PaidCount;
                    row.UnpaidCount = ms.UnpaidCount;
                    row.SlashCount = ms.SlashCount;
                    row.RateText = MoneyHelper.Percent(ms.PayRate);
                    row.PaidAmountText = MoneyHelper.FormatDues(ms.PaidAmountSum);
                }
                else
                {
                    row.RateText = MoneyHelper.Percent(0m);
                    row.PaidAmountText = MoneyHelper.FormatDues(0m);
                }
                monthRows.Add(row);
            }
            BranchMonthRow totalMonth = new BranchMonthRow();
            totalMonth.MonthText = "全年合计(人次)";
            totalMonth.BaseCount = s.TotalBasePersonTimes;
            totalMonth.PaidCount = s.TotalPaidPersonTimes;
            totalMonth.UnpaidCount = s.TotalUnpaidPersonTimes;
            totalMonth.SlashCount = s.TotalSlashPersonTimes;
            totalMonth.RateText = MoneyHelper.Percent(s.OverallPayRate);
            totalMonth.PaidAmountText = MoneyHelper.FormatDues(s.TotalPaidAmount);
            totalMonth.IsTotal = true;
            monthRows.Add(totalMonth);
            _branchMonthRows = monthRows;

            List<BranchMemberRow> memberRows = new List<BranchMemberRow>();
            List<MemberDuesYearSummary> members = s.MemberSummaries ?? new List<MemberDuesYearSummary>();
            int sumPaid = 0, sumUnpaid = 0, sumSlash = 0, unfilledTotal = 0;
            decimal sumAmount = 0m;
            foreach (MemberDuesYearSummary m in members)
            {
                if (m == null) continue;
                BranchMemberRow row = new BranchMemberRow();
                row.MemberName = m.MemberName ?? "";
                row.PaidMonths = m.PaidMonths;
                row.UnpaidMonths = m.UnpaidMonths;
                row.SlashMonths = m.SlashMonths;
                row.PaidAmountSum = m.PaidAmountSum;
                row.PaidAmountText = MoneyHelper.FormatDues(m.PaidAmountSum);
                memberRows.Add(row);
                sumPaid += m.PaidMonths;
                sumUnpaid += m.UnpaidMonths;
                sumSlash += m.SlashMonths;
                sumAmount += m.PaidAmountSum;
                unfilledTotal += m.UnfilledPaidCount;
            }
            BranchMemberRow totalMember = new BranchMemberRow();
            totalMember.MemberName = "合计（" + memberRows.Count.ToString(CultureInfo.InvariantCulture) + " 人，月次合计）";
            totalMember.PaidMonths = sumPaid;
            totalMember.UnpaidMonths = sumUnpaid;
            totalMember.SlashMonths = sumSlash;
            totalMember.PaidAmountSum = sumAmount;
            totalMember.PaidAmountText = MoneyHelper.FormatDues(sumAmount);
            totalMember.IsTotal = true;
            memberRows.Add(totalMember);
            _branchMemberRows = memberRows;

            _branchMonthGrid.DataSource = null;
            _branchMonthGrid.DataSource = _branchMonthRows;
            _branchMemberGrid.DataSource = null;
            _branchMemberGrid.DataSource = _branchMemberRows;
            try
            {
                _branchMonthGrid.ClearSelection();
                _branchMemberGrid.ClearSelection();
            }
            catch (Exception) { }

            _lblBranchInfo.Text = _year + " 年度支部党费汇总　｜　统计口径：" + (_includeTransferred ? "全部党员（含已转出）" : "在册党员（不含已转出）") +
                "　｜　党员 " + (memberRows.Count - 1).ToString(CultureInfo.InvariantCulture) + " 人" +
                "　｜　全年已缴 " + s.TotalPaidPersonTimes.ToString(CultureInfo.InvariantCulture) + " 人次、未缴 " + s.TotalUnpaidPersonTimes.ToString(CultureInfo.InvariantCulture) + " 人次、“/” " + s.TotalSlashPersonTimes.ToString(CultureInfo.InvariantCulture) + " 人次" +
                "　｜　全年已缴金额合计：" + MoneyHelper.FormatDues(s.TotalPaidAmount) + " 元";
            _lblBranchInfo.ForeColor = Theme.TextMain;

            if (members.Count == 0)
            {
                _lblBranchMessage.Text = "统计范围内没有党员，暂无支部年度汇总。可在“党员台账”添加党员，或勾选顶部“统计时包含已转出党员”。";
                _lblBranchMessage.ForeColor = Theme.WarnFg;
            }
            else if (unfilledTotal > 0)
            {
                _lblBranchMessage.Text = "提示：全年有 " + unfilledTotal.ToString(CultureInfo.InvariantCulture) + " 人次标记为已缴但未填金额（计入已缴人次，不计入已缴金额合计）。全年合计行为各月人次之和；全年缴纳率 = 全年已缴人次 ÷ 全年统计基数人次；“/”不计入基数与未缴。";
                _lblBranchMessage.ForeColor = Theme.WarnFg;
            }
            else
            {
                _lblBranchMessage.Text = "说明：各月按当月范围党员统计（未录入按未缴，“/”不计入基数与未缴）；全年合计行为各月人次之和，全年缴纳率 = 全年已缴人次 ÷ 全年统计基数人次；下表合计行为各党员月数/人次合计与金额合计。";
                _lblBranchMessage.ForeColor = Theme.TextMuted;
            }
            _needLoadBranchTab = false;
        }

        private void BranchRefreshClicked(object sender, EventArgs e)
        {
            _needLoadBranchTab = true;
            LoadBranchTabSafe();
        }

        // ------------------------------------------------------------------ 支部年度汇总：颜色格式化

        private void BranchMonthGrid_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (_branchMonthGrid == null || e.RowIndex < 0 || e.RowIndex >= _branchMonthRows.Count) return;
            BranchMonthRow row = _branchMonthRows[e.RowIndex];
            if (row.IsTotal)
            {
                e.CellStyle.Font = BoldFont;
                Theme.GridColors(e, Theme.MutedBg, Theme.TextMain);
                return;
            }
            string colName = _branchMonthGrid.Columns[e.ColumnIndex].Name;
            if (colName == "col_PaidCount")
            {
                if (row.PaidCount > 0) e.CellStyle.ForeColor = Theme.OkFg;
            }
            else if (colName == "col_UnpaidCount")
            {
                if (row.UnpaidCount > 0) e.CellStyle.ForeColor = Theme.AlertFg;
            }
            else if (colName == "col_SlashCount")
            {
                if (row.SlashCount > 0 && row.BaseCount + row.SlashCount > 0) Theme.GridColors(e, Theme.MutedBg, Theme.MutedFg);
            }
            else if (colName == "col_RateText")
            {
                if (row.BaseCount > 0 && row.PaidCount < row.BaseCount) e.CellStyle.ForeColor = Theme.WarnFg;
                else if (row.BaseCount > 0) e.CellStyle.ForeColor = Theme.OkFg;
            }
            else if (colName == "col_PaidAmountText")
            {
                if (row.PaidCount > 0) e.CellStyle.ForeColor = Theme.OkFg;
            }
        }

        private void BranchMemberGrid_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (_branchMemberGrid == null || e.RowIndex < 0 || e.RowIndex >= _branchMemberRows.Count) return;
            BranchMemberRow row = _branchMemberRows[e.RowIndex];
            if (row.IsTotal)
            {
                e.CellStyle.Font = BoldFont;
                Theme.GridColors(e, Theme.MutedBg, Theme.TextMain);
                return;
            }
            string colName = _branchMemberGrid.Columns[e.ColumnIndex].Name;
            if (colName == "col_MemberName")
            {
                e.CellStyle.Font = BoldFont;
            }
            else if (colName == "col_PaidMonths")
            {
                if (row.PaidMonths > 0) e.CellStyle.ForeColor = Theme.OkFg;
            }
            else if (colName == "col_UnpaidMonths")
            {
                if (row.UnpaidMonths > 0) Theme.GridColors(e, Theme.WarnBg, Theme.AlertFg);
            }
            else if (colName == "col_SlashMonths")
            {
                if (row.SlashMonths > 0) Theme.GridColors(e, Theme.MutedBg, Theme.MutedFg);
            }
            else if (colName == "col_PaidAmountText")
            {
                if (row.PaidAmountSum > 0m) e.CellStyle.ForeColor = Theme.OkFg;
            }
        }
    }
}
