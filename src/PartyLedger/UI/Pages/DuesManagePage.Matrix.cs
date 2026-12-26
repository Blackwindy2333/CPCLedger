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
        // ------------------------------------------------------------------ 年度矩阵：字段

        private const int MatrixSeqCol = 0;
        private const int MatrixNameCol = 1;
        private const int MatrixMonthColStart = 2;
        private const int MatrixMonthCount = 12;

        private DataGridView _matrixGrid;
        private Label _lblMatrixInfo;
        private Label _lblMatrixMessage;
        private List<MatrixRow> _matrixRows = new List<MatrixRow>();

        /// <summary>年度矩阵的一行（12 个月份格 + 合计）。</summary>
        private sealed class MatrixRow
        {
            public int Seq { get; set; }
            public string MemberName { get; set; }
            public string M1 { get; set; }
            public string M2 { get; set; }
            public string M3 { get; set; }
            public string M4 { get; set; }
            public string M5 { get; set; }
            public string M6 { get; set; }
            public string M7 { get; set; }
            public string M8 { get; set; }
            public string M9 { get; set; }
            public string M10 { get; set; }
            public string M11 { get; set; }
            public string M12 { get; set; }
            public int PaidMonths { get; set; }
            public int UnpaidMonths { get; set; }
            public int SlashMonths { get; set; }
            public string PaidAmountText { get; set; }
            public decimal PaidAmountSum { get; set; }
            public bool[] IsSlash { get; set; }
            public bool[] IsPaid { get; set; }
            public bool[] HasRecord { get; set; }
            public bool[] PaidUnfilled { get; set; }

            public MatrixRow()
            {
                MemberName = "";
                M1 = ""; M2 = ""; M3 = ""; M4 = ""; M5 = ""; M6 = "";
                M7 = ""; M8 = ""; M9 = ""; M10 = ""; M11 = ""; M12 = "";
                PaidAmountText = "";
                IsSlash = new bool[12];
                IsPaid = new bool[12];
                HasRecord = new bool[12];
                PaidUnfilled = new bool[12];
            }

            public void SetMonth(int monthIndex, string display)
            {
                switch (monthIndex)
                {
                    case 0: M1 = display; break;
                    case 1: M2 = display; break;
                    case 2: M3 = display; break;
                    case 3: M4 = display; break;
                    case 4: M5 = display; break;
                    case 5: M6 = display; break;
                    case 6: M7 = display; break;
                    case 7: M8 = display; break;
                    case 8: M9 = display; break;
                    case 9: M10 = display; break;
                    case 10: M11 = display; break;
                    case 11: M12 = display; break;
                }
            }
        }

        // ------------------------------------------------------------------ 年度矩阵：构建

        private void BuildMatrixTab(TabPage page)
        {
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 4;
            root.BackColor = Theme.WindowBack;
            root.Padding = Padding.Empty;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            FlowLayoutPanel bar = Theme.Toolbar();
            bar.Name = "flowDuesMatrixBar";
            bar.Dock = DockStyle.Fill;

            Button btnRefresh = Theme.MakeButton("刷新", MatrixRefreshClicked);
            btnRefresh.Name = "btnDuesRefreshMatrix";
            Button btnYearExcel = Theme.MakeButton("导出党费全年Excel", ExportMatrixYearExcelClicked, true);
            btnYearExcel.Name = "btnDuesExportYearExcel";
            Button btnYearWord = Theme.MakeButton("导出党费年度Word", ExportMatrixYearWordClicked);
            btnYearWord.Name = "btnDuesExportYearWord";
            Button btnBranchExcel = Theme.MakeButton("导出支部党费年度汇总Excel", ExportBranchYearExcelClicked);
            btnBranchExcel.Name = "btnDuesMatrixExportBranchExcel";
            Button btnBranchWord = Theme.MakeButton("导出支部党费年度汇总Word", ExportBranchYearWordClicked);
            btnBranchWord.Name = "btnDuesMatrixExportBranchWord";

            _lblMatrixInfo = new Label();
            _lblMatrixInfo.Name = "lblDuesMatrixInfo";
            _lblMatrixInfo.AutoSize = false;
            _lblMatrixInfo.Dock = DockStyle.Fill;
            _lblMatrixInfo.Height = 32;
            _lblMatrixInfo.ForeColor = Theme.TextMain;
            _lblMatrixInfo.BackColor = Color.White;
            _lblMatrixInfo.BorderStyle = BorderStyle.FixedSingle;
            _lblMatrixInfo.Padding = new Padding(10, 0, 10, 0);
            _lblMatrixInfo.TextAlign = ContentAlignment.MiddleLeft;
            _lblMatrixInfo.Margin = new Padding(6, 4, 6, 2);
            _lblMatrixInfo.Text = "尚未加载";

            bar.Controls.Add(btnRefresh);
            bar.Controls.Add(btnYearExcel);
            bar.Controls.Add(btnYearWord);
            bar.Controls.Add(btnBranchExcel);
            bar.Controls.Add(btnBranchWord);

            _matrixGrid = new DataGridView();
            _matrixGrid.Name = "duesMatrixGrid";
            Theme.StyleGrid(_matrixGrid);
            _matrixGrid.Dock = DockStyle.Fill;
            _matrixGrid.Margin = new Padding(6, 2, 6, 2);
            _matrixGrid.ReadOnly = true;
            _matrixGrid.AutoGenerateColumns = false;
            _matrixGrid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            _matrixGrid.ColumnHeadersHeight = Theme.ScalePixels(_matrixGrid, 32);
            _matrixGrid.AllowUserToOrderColumns = false;
            _matrixGrid.ScrollBars = ScrollBars.Both;

            DataGridViewTextBoxColumn colSeq = Theme.FixedTextCol("Seq", "序号", 46, DataGridViewContentAlignment.MiddleCenter);
            colSeq.Name = "col_Seq";
            colSeq.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn colName = Theme.FixedTextCol("MemberName", "姓名", 82, DataGridViewContentAlignment.MiddleLeft);
            colName.Name = "col_MemberName";
            colName.SortMode = DataGridViewColumnSortMode.NotSortable;
            _matrixGrid.Columns.Add(colSeq);
            _matrixGrid.Columns.Add(colName);

            for (int i = 0; i < MatrixMonthCount; i++)
            {
                string prop = "M" + (i + 1).ToString(CultureInfo.InvariantCulture);
                DataGridViewTextBoxColumn c = new DataGridViewTextBoxColumn();
                c.Name = "col_M" + (i + 1).ToString(CultureInfo.InvariantCulture);
                c.HeaderText = (i + 1).ToString(CultureInfo.InvariantCulture) + "月";
                c.DataPropertyName = prop;
                c.AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
                c.Width = Theme.ScalePixels(50);
                c.MinimumWidth = Theme.ScalePixels(40);
                c.SortMode = DataGridViewColumnSortMode.NotSortable;
                c.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                _matrixGrid.Columns.Add(c);
            }

            DataGridViewTextBoxColumn colPaid = Theme.FixedTextCol("PaidMonths", "已缴月数", 64, DataGridViewContentAlignment.MiddleCenter);
            colPaid.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn colUnpaid = Theme.FixedTextCol("UnpaidMonths", "未缴月数", 64, DataGridViewContentAlignment.MiddleCenter);
            colUnpaid.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn colSlash = Theme.FixedTextCol("SlashMonths", "“/”月数", 64, DataGridViewContentAlignment.MiddleCenter);
            colSlash.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn colAmount = Theme.FixedTextCol("PaidAmountText", "已缴金额合计", 96, DataGridViewContentAlignment.MiddleRight);
            colAmount.SortMode = DataGridViewColumnSortMode.NotSortable;
            _matrixGrid.Columns.Add(colPaid);
            _matrixGrid.Columns.Add(colUnpaid);
            _matrixGrid.Columns.Add(colSlash);
            _matrixGrid.Columns.Add(colAmount);

            // 冻结前两列（序号、姓名）
            colSeq.Frozen = true;
            colName.Frozen = true;
            _matrixGrid.DataSource = _matrixRows;

            _lblMatrixMessage = new Label();
            _lblMatrixMessage.Name = "lblDuesMatrixMessage";
            _lblMatrixMessage.AutoSize = false;
            _lblMatrixMessage.Dock = DockStyle.Fill;
            _lblMatrixMessage.Height = 26;
            _lblMatrixMessage.AutoEllipsis = true;
            _lblMatrixMessage.TextAlign = ContentAlignment.MiddleLeft;
            _lblMatrixMessage.ForeColor = Theme.TextMuted;
            _lblMatrixMessage.BackColor = Theme.WindowBack;
            _lblMatrixMessage.Padding = new Padding(8, 0, 8, 0);
            _lblMatrixMessage.Margin = new Padding(0, 2, 0, 2);
            _lblMatrixMessage.Text = "";

            root.Controls.Add(bar, 0, 0);
            root.Controls.Add(_lblMatrixInfo, 0, 1);
            root.Controls.Add(_matrixGrid, 0, 2);
            root.Controls.Add(_lblMatrixMessage, 0, 3);
            page.Controls.Add(root);
        }

        // ------------------------------------------------------------------ 年度矩阵：加载

        private void LoadMatrixSafe()
        {
            try
            {
                LoadMatrixCore();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载党费年度矩阵失败：" + _year);
                _matrixRows = new List<MatrixRow>();
                try { _matrixGrid.DataSource = null; _matrixGrid.DataSource = _matrixRows; }
                catch (Exception) { }
                _needLoadMatrix = true;
                if (_lblMatrixInfo != null)
                {
                    _lblMatrixInfo.Text = _year + " 年度党费矩阵加载失败";
                    _lblMatrixInfo.ForeColor = Theme.AlertFg;
                }
                if (_lblMatrixMessage != null)
                {
                    _lblMatrixMessage.Text = "加载 " + _year + " 年度党费矩阵失败：" + ex.Message;
                    _lblMatrixMessage.ForeColor = Theme.AlertFg;
                }
            }
        }

        private void LoadMatrixCore()
        {
            List<MemberDuesYearSummary> list = AppServices.Dues.GetYearMatrix(_year, _includeTransferred);
            if (list == null) list = new List<MemberDuesYearSummary>();
            List<MatrixRow> rows = new List<MatrixRow>();
            decimal totalAmount = 0m;
            int totalPaid = 0, totalUnpaid = 0, totalSlash = 0;
            int seq = 0;
            foreach (MemberDuesYearSummary s in list)
            {
                if (s == null) continue;
                seq++;
                MatrixRow row = new MatrixRow();
                row.Seq = seq;
                row.MemberName = s.MemberName ?? "";
                row.PaidMonths = s.PaidMonths;
                row.UnpaidMonths = s.UnpaidMonths;
                row.SlashMonths = s.SlashMonths;
                row.PaidAmountSum = s.PaidAmountSum;
                row.PaidAmountText = MoneyHelper.FormatDues(s.PaidAmountSum);
                List<DuesMonthCellView> cells = s.Rows ?? new List<DuesMonthCellView>();
                for (int m = 0; m < MatrixMonthCount; m++)
                {
                    DuesMonthCellView v = m < cells.Count ? cells[m] : null;
                    if (v == null)
                    {
                        row.SetMonth(m, "");
                        continue;
                    }
                    row.IsSlash[m] = v.IsSlash;
                    row.IsPaid[m] = v.IsPaid && !v.IsSlash;
                    row.HasRecord[m] = v.HasRecord;
                    row.PaidUnfilled[m] = v.IsPaid && !v.IsSlash && string.IsNullOrEmpty(v.AmountDisplay ?? "");
                    row.SetMonth(m, v.IsSlash ? "/" : (v.AmountDisplay ?? ""));
                }
                rows.Add(row);
                totalAmount += s.PaidAmountSum;
                totalPaid += s.PaidMonths;
                totalUnpaid += s.UnpaidMonths;
                totalSlash += s.SlashMonths;
            }
            _matrixRows = rows;
            _matrixGrid.DataSource = null;
            _matrixGrid.DataSource = _matrixRows;
            try { _matrixGrid.ClearSelection(); }
            catch (Exception) { }
            _needLoadMatrix = false;

            _lblMatrixInfo.Text = _year + " 年度党费收缴矩阵　｜　统计范围：" + (_includeTransferred ? "全部党员（含已转出）" : "在册党员（不含已转出）") +
                "　｜　党员 " + rows.Count.ToString(CultureInfo.InvariantCulture) + " 人" +
                "　｜　全年已缴 " + totalPaid.ToString(CultureInfo.InvariantCulture) + " 人次" +
                "、未缴 " + totalUnpaid.ToString(CultureInfo.InvariantCulture) + " 人次" +
                "、“/” " + totalSlash.ToString(CultureInfo.InvariantCulture) + " 人次" +
                "　｜　已缴金额合计：" + MoneyHelper.FormatDues(totalAmount) + " 元";
            _lblMatrixInfo.ForeColor = Theme.TextMain;
            _lblMatrixMessage.ForeColor = Theme.TextMuted;
            _lblMatrixMessage.Text = "颜色说明：浅绿=已缴（格内为金额）；浅黄=有记录未缴；浅红=无记录（未录入按未缴）；灰底“/”=空缺不计基数与未缴。鼠标悬停单元格可看明细；横向滚动可查看全部月份。";
            if (rows.Count == 0)
            {
                _lblMatrixMessage.Text = "统计范围内没有党员，暂无矩阵数据。可在“党员台账”添加党员，或勾选顶部“统计时包含已转出党员”。";
                _lblMatrixMessage.ForeColor = Theme.WarnFg;
            }
        }

        private void MatrixRefreshClicked(object sender, EventArgs e)
        {
            _needLoadMatrix = true;
            LoadMatrixSafe();
        }

        // ------------------------------------------------------------------ 年度矩阵：格式化与提示

        private void MatrixGrid_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _matrixRows.Count || e.ColumnIndex < 0 || _matrixGrid == null) return;
            MatrixRow row = _matrixRows[e.RowIndex];
            int col = e.ColumnIndex;
            if (col >= MatrixMonthColStart && col < MatrixMonthColStart + MatrixMonthCount)
            {
                int m = col - MatrixMonthColStart;
                if (row.IsSlash[m]) Theme.GridColors(e, Theme.MutedBg, Theme.MutedFg);
                else if (row.IsPaid[m]) Theme.GridColors(e, Theme.OkBg, Theme.OkFg);
                else if (row.HasRecord[m]) Theme.GridColors(e, Theme.WarnBg, Theme.OrangeFg);
                else Theme.GridColors(e, Theme.AlertBg, Theme.AlertFg);
                return;
            }
            string colName = _matrixGrid.Columns[col].Name;
            if (colName == "col_PaidMonths")
            {
                if (row.PaidMonths > 0) Theme.GridColors(e, Color.White, Theme.OkFg);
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
            else if (colName == "col_MemberName")
            {
                e.CellStyle.Font = BoldFont;
            }
        }

        private void MatrixGrid_CellToolTipTextNeeded(object sender, DataGridViewCellToolTipTextNeededEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _matrixRows.Count || e.ColumnIndex < 0 || _matrixGrid == null) return;
            int col = e.ColumnIndex;
            if (col < MatrixMonthColStart || col >= MatrixMonthColStart + MatrixMonthCount) return;
            MatrixRow row = _matrixRows[e.RowIndex];
            int m = col - MatrixMonthColStart;
            string monthText = _year.ToString("0000", CultureInfo.InvariantCulture) + "-" + (m + 1).ToString("00", CultureInfo.InvariantCulture);
            string status;
            if (row.IsSlash[m]) status = "空缺“/”（不计入基数与未缴）";
            else if (row.IsPaid[m]) status = row.PaidUnfilled[m] ? "已缴（未填金额，请补充）" : "已缴";
            else if (row.HasRecord[m]) status = "未缴（有记录）";
            else status = "未缴（未录入，按未缴统计）";
            string display;
            if (row.IsSlash[m]) display = "/";
            else if (row.PaidUnfilled[m]) display = "（未填）";
            else
            {
                string[] cells = new string[] { row.M1, row.M2, row.M3, row.M4, row.M5, row.M6, row.M7, row.M8, row.M9, row.M10, row.M11, row.M12 };
                display = string.IsNullOrEmpty(cells[m]) ? "（空）" : cells[m] + " 元";
            }
            e.ToolTipText = row.MemberName + "　" + monthText + "：" + status + "；格内显示：" + display;
        }
    }
}
