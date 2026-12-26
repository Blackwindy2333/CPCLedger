using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Text;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Utils;

namespace PartyLedger.UI
{
    public partial class DuesManagePage
    {
        // ------------------------------------------------------------------ 单月汇总：字段

        private DateTimePicker _dtSummaryMonth;
        private DataGridView _monthGrid;
        private FlowLayoutPanel _monthMetricsPanel;
        private TextBox _txtMonthUnpaidNames;
        private Label _lblMonthInfo;
        private Label _lblMonthMessage;
        private MetricCardUi _cardMonthScope;
        private MetricCardUi _cardMonthBase;
        private MetricCardUi _cardMonthPaid;
        private MetricCardUi _cardMonthUnpaid;
        private MetricCardUi _cardMonthSlash;
        private MetricCardUi _cardMonthRate;
        private MetricCardUi _cardMonthAmount;

        private List<MonthDetailRow> _monthDetailRows = new List<MonthDetailRow>();
        private string _summaryYm = DateTime.Now.ToString("yyyy-MM", CultureInfo.InvariantCulture);
        private bool _loadingMonthTab;

        /// <summary>单月汇总全员明细网格的一行。</summary>
        private sealed class MonthDetailRow
        {
            public int Seq { get; set; }
            public string MemberName { get; set; }
            public string AmountDisplay { get; set; }
            public string PaidText { get; set; }
            public string SlashText { get; set; }
            public string StatusText { get; set; }
            /// <summary>0=已缴 1=空缺“/” 2=有记录未缴 3=无记录（未录入，按未缴）。</summary>
            public int StateKind { get; set; }

            public MonthDetailRow()
            {
                MemberName = "";
                AmountDisplay = "";
                PaidText = "";
                SlashText = "";
                StatusText = "";
            }
        }

        // ------------------------------------------------------------------ 单月汇总：构建

        private void BuildMonthTab(TabPage page)
        {
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 6;
            root.BackColor = Theme.WindowBack;
            root.Padding = Padding.Empty;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            FlowLayoutPanel bar = Theme.Toolbar();
            bar.Name = "flowDuesMonthBar";
            bar.Dock = DockStyle.Fill;

            Label lblMonth = new Label();
            lblMonth.Text = "汇总年月：";
            lblMonth.AutoSize = true;
            lblMonth.Margin = new Padding(6, 7, 0, 0);

            _dtSummaryMonth = new DateTimePicker();
            _dtSummaryMonth.Name = "dtDuesSummaryMonth";
            _dtSummaryMonth.Format = DateTimePickerFormat.Custom;
            _dtSummaryMonth.CustomFormat = "yyyy-MM";
            _dtSummaryMonth.ShowUpDown = true;
            _dtSummaryMonth.Width = 84;
            _dtSummaryMonth.Value = SafeMonthDateTime(_summaryYm);
            _dtSummaryMonth.Margin = new Padding(0, 3, 10, 0);

            Button btnRefresh = Theme.MakeButton("刷新", MonthRefreshClicked);
            btnRefresh.Name = "btnDuesRefreshMonthSummary";
            Button btnExcel = Theme.MakeButton("导出单月汇总Excel", ExportSummaryMonthExcelClicked, true);
            btnExcel.Name = "btnDuesExportMonthSummaryExcel";
            Button btnWord = Theme.MakeButton("导出单月党费明细Word", ExportSummaryMonthWordClicked);
            btnWord.Name = "btnDuesExportMonthSummaryWord";

            bar.Controls.Add(lblMonth);
            bar.Controls.Add(_dtSummaryMonth);
            bar.Controls.Add(btnRefresh);
            bar.Controls.Add(btnExcel);
            bar.Controls.Add(btnWord);

            _lblMonthInfo = new Label();
            _lblMonthInfo.Name = "lblDuesMonthInfo";
            _lblMonthInfo.AutoSize = false;
            _lblMonthInfo.Dock = DockStyle.Fill;
            _lblMonthInfo.Height = 32;
            _lblMonthInfo.ForeColor = Theme.TextMain;
            _lblMonthInfo.BackColor = Color.White;
            _lblMonthInfo.BorderStyle = BorderStyle.FixedSingle;
            _lblMonthInfo.Padding = new Padding(10, 0, 10, 0);
            _lblMonthInfo.TextAlign = ContentAlignment.MiddleLeft;
            _lblMonthInfo.AutoEllipsis = true;
            _lblMonthInfo.Margin = new Padding(6, 4, 6, 2);
            _lblMonthInfo.Text = "尚未加载";

            _monthMetricsPanel = new FlowLayoutPanel();
            _monthMetricsPanel.Name = "flowDuesMonthMetrics";
            _monthMetricsPanel.Dock = DockStyle.Fill;
            _monthMetricsPanel.AutoSize = true;
            _monthMetricsPanel.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            _monthMetricsPanel.WrapContents = true;
            _monthMetricsPanel.BackColor = Theme.WindowBack;
            _monthMetricsPanel.Padding = new Padding(4, 0, 4, 0);
            _monthMetricsPanel.Margin = Padding.Empty;

            _cardMonthScope = CreateMetricCard("统计人数（含“/”）", 132, Theme.TextMain);
            _cardMonthBase = CreateMetricCard("统计基数人数（扣除“/”）", 168, Theme.TextMain);
            _cardMonthPaid = CreateMetricCard("已缴纳人数", 122, Theme.OkFg);
            _cardMonthUnpaid = CreateMetricCard("未缴纳人数", 122, Theme.AlertFg);
            _cardMonthSlash = CreateMetricCard("空缺“/”人数", 122, Theme.MutedFg);
            _cardMonthRate = CreateMetricCard("缴纳率（已缴/基数）", 148, Theme.Primary);
            _cardMonthAmount = CreateMetricCard("已缴金额合计（元）", 168, Theme.Primary);
            _monthMetricsPanel.Controls.Add(_cardMonthScope.Panel);
            _monthMetricsPanel.Controls.Add(_cardMonthBase.Panel);
            _monthMetricsPanel.Controls.Add(_cardMonthPaid.Panel);
            _monthMetricsPanel.Controls.Add(_cardMonthUnpaid.Panel);
            _monthMetricsPanel.Controls.Add(_cardMonthSlash.Panel);
            _monthMetricsPanel.Controls.Add(_cardMonthRate.Panel);
            _monthMetricsPanel.Controls.Add(_cardMonthAmount.Panel);

            _txtMonthUnpaidNames = new TextBox();
            _txtMonthUnpaidNames.Name = "txtDuesMonthUnpaidNames";
            _txtMonthUnpaidNames.Multiline = true;
            _txtMonthUnpaidNames.ReadOnly = true;
            _txtMonthUnpaidNames.WordWrap = true;
            _txtMonthUnpaidNames.ScrollBars = ScrollBars.Vertical;
            _txtMonthUnpaidNames.Dock = DockStyle.Fill;
            _txtMonthUnpaidNames.Height = 62;
            _txtMonthUnpaidNames.BackColor = Color.FromArgb(255, 248, 240);
            _txtMonthUnpaidNames.ForeColor = Theme.AlertFg;
            _txtMonthUnpaidNames.Font = new Font(Theme.BaseFont.FontFamily, 10.5F, FontStyle.Bold);
            _txtMonthUnpaidNames.BorderStyle = BorderStyle.FixedSingle;
            _txtMonthUnpaidNames.TabStop = false;
            _txtMonthUnpaidNames.Margin = new Padding(6, 2, 6, 4);
            _txtMonthUnpaidNames.Text = "未缴纳人员名单：（尚未加载）";

            _monthGrid = new DataGridView();
            _monthGrid.Name = "duesMonthGrid";
            Theme.StyleGrid(_monthGrid);
            _monthGrid.Dock = DockStyle.Fill;
            _monthGrid.Margin = new Padding(6, 2, 6, 2);
            _monthGrid.ReadOnly = true;
            _monthGrid.AutoGenerateColumns = false;
            _monthGrid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            _monthGrid.MultiSelect = false;

            DataGridViewTextBoxColumn colSeq = Theme.FixedTextCol("Seq", "序号", 46, DataGridViewContentAlignment.MiddleCenter);
            colSeq.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn colName = Theme.TextCol("MemberName", "姓名", 1.6f, DataGridViewContentAlignment.MiddleLeft);
            colName.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn colAmount = Theme.TextCol("AmountDisplay", "缴费金额(元)", 1.2f, DataGridViewContentAlignment.MiddleRight);
            colAmount.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn colPaid = Theme.TextCol("PaidText", "是否缴纳", 0.9f, DataGridViewContentAlignment.MiddleCenter);
            colPaid.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn colSlash = Theme.TextCol("SlashText", "是否空缺“/”", 0.9f, DataGridViewContentAlignment.MiddleCenter);
            colSlash.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn colStatus = Theme.TextCol("StatusText", "状态说明", 2.4f, DataGridViewContentAlignment.MiddleLeft);
            colStatus.SortMode = DataGridViewColumnSortMode.NotSortable;
            _monthGrid.Columns.Add(colSeq);
            _monthGrid.Columns.Add(colName);
            _monthGrid.Columns.Add(colAmount);
            _monthGrid.Columns.Add(colPaid);
            _monthGrid.Columns.Add(colSlash);
            _monthGrid.Columns.Add(colStatus);
            _monthGrid.DataSource = _monthDetailRows;

            _lblMonthMessage = new Label();
            _lblMonthMessage.Name = "lblDuesMonthMessage";
            _lblMonthMessage.AutoSize = false;
            _lblMonthMessage.Dock = DockStyle.Fill;
            _lblMonthMessage.Height = 28;
            _lblMonthMessage.AutoEllipsis = true;
            _lblMonthMessage.TextAlign = ContentAlignment.MiddleLeft;
            _lblMonthMessage.ForeColor = Theme.TextMuted;
            _lblMonthMessage.BackColor = Theme.WindowBack;
            _lblMonthMessage.Padding = new Padding(8, 0, 8, 0);
            _lblMonthMessage.Margin = new Padding(0, 2, 0, 4);
            _lblMonthMessage.Text = "";

            root.Controls.Add(bar, 0, 0);
            root.Controls.Add(_lblMonthInfo, 0, 1);
            root.Controls.Add(_monthMetricsPanel, 0, 2);
            root.Controls.Add(_txtMonthUnpaidNames, 0, 3);
            root.Controls.Add(_monthGrid, 0, 4);
            root.Controls.Add(_lblMonthMessage, 0, 5);
            page.Controls.Add(root);
        }

        // ------------------------------------------------------------------ 单月汇总：加载

        private void LoadMonthTabSafe()
        {
            try
            {
                LoadMonthTabCore();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载党费单月汇总失败：" + _summaryYm);
                _needLoadMonthTab = true;
                _monthDetailRows = new List<MonthDetailRow>();
                try { _monthGrid.DataSource = null; _monthGrid.DataSource = _monthDetailRows; }
                catch (Exception) { }
                if (_lblMonthInfo != null)
                {
                    _lblMonthInfo.Text = _summaryYm + " 单月党费汇总加载失败";
                    _lblMonthInfo.ForeColor = Theme.AlertFg;
                }
                if (_lblMonthMessage != null)
                {
                    _lblMonthMessage.Text = "加载 " + _summaryYm + " 单月汇总失败：" + ex.Message;
                    _lblMonthMessage.ForeColor = Theme.AlertFg;
                }
            }
        }

        private void LoadMonthTabCore()
        {
            _loadingMonthTab = true;
            try
            {
                if (!DateHelper.IsValidMonth(_summaryYm) || _summaryYm.Length != 7)
                    _summaryYm = DateTime.Now.ToString("yyyy-MM", CultureInfo.InvariantCulture);

                DuesMonthSummary s = AppServices.Dues.GetMonthSummary(_summaryYm, _includeTransferred);
                if (s == null) s = new DuesMonthSummary();

                Dictionary<long, DuesRecord> recordsByMember = new Dictionary<long, DuesRecord>();
                try
                {
                    List<DuesRecord> monthRecords = AppServices.Dues.GetMonthRecords(_summaryYm);
                    if (monthRecords != null)
                    {
                        foreach (DuesRecord r in monthRecords)
                        {
                            if (r != null) recordsByMember[r.MemberId] = r;
                        }
                    }
                }
                catch (Exception ex)
                {
                    Logger.Warn("读取单月党费原始记录失败（仅影响明细说明）：" + ex.Message);
                }

                List<DuesMonthCellSummary> cells = s.Rows ?? new List<DuesMonthCellSummary>();
                List<MonthDetailRow> rows = new List<MonthDetailRow>();
                for (int i = 0; i < cells.Count; i++)
                {
                    DuesMonthCellSummary c = cells[i];
                    if (c == null) continue;
                    MonthDetailRow row = new MonthDetailRow();
                    row.Seq = i + 1;
                    row.MemberName = c.MemberName ?? "";
                    string display = c.AmountDisplay ?? "";
                    bool isSlash = (c.StatusText ?? "").Trim() == "/" || display.Trim() == "/";
                    DuesRecord rec;
                    bool hasRecord = recordsByMember.TryGetValue(c.MemberId, out rec);
                    row.AmountDisplay = display;
                    if (isSlash)
                    {
                        row.PaidText = "—";
                        row.SlashText = "是";
                        row.StatusText = "空缺“/”（不计入基数与未缴）";
                        row.StateKind = 1;
                    }
                    else if (c.Paid)
                    {
                        row.PaidText = "是";
                        row.SlashText = "否";
                        row.StatusText = string.IsNullOrEmpty(display.Trim()) ? "已缴（未填金额，请补充）" : "已缴";
                        row.StateKind = 0;
                    }
                    else
                    {
                        row.PaidText = "否";
                        row.SlashText = "否";
                        row.StatusText = hasRecord ? "未缴（有记录）" : "未缴（未录入，按未缴统计）";
                        row.StateKind = hasRecord ? 2 : 3;
                    }
                    rows.Add(row);
                }
                _monthDetailRows = rows;
                _monthGrid.DataSource = null;
                _monthGrid.DataSource = _monthDetailRows;
                try { _monthGrid.ClearSelection(); }
                catch (Exception) { }

                ApplyMonthSummary(s);
                _needLoadMonthTab = false;
            }
            finally
            {
                _loadingMonthTab = false;
            }
        }

        private void ApplyMonthSummary(DuesMonthSummary s)
        {
            if (_cardMonthScope == null) return;
            if (s == null) s = new DuesMonthSummary();
            _cardMonthScope.ValueLabel.Text = s.ScopeCount.ToString(CultureInfo.InvariantCulture) + " 人";
            _cardMonthBase.ValueLabel.Text = s.BaseCount.ToString(CultureInfo.InvariantCulture) + " 人";
            _cardMonthPaid.ValueLabel.Text = s.PaidCount.ToString(CultureInfo.InvariantCulture) + " 人";
            _cardMonthUnpaid.ValueLabel.Text = s.UnpaidCount.ToString(CultureInfo.InvariantCulture) + " 人";
            _cardMonthUnpaid.ValueLabel.ForeColor = s.UnpaidCount > 0 ? Theme.AlertFg : Theme.TextMuted;
            _cardMonthSlash.ValueLabel.Text = s.SlashCount.ToString(CultureInfo.InvariantCulture) + " 人";
            _cardMonthRate.ValueLabel.Text = MoneyHelper.Percent(s.PayRate);
            _cardMonthAmount.ValueLabel.Text = MoneyHelper.FormatDues(s.PaidAmountSum) + " 元";

            _lblMonthInfo.Text = _summaryYm + " 单月党费汇总　｜　统计口径：" + (_includeTransferred ? "全部党员（含已转出）" : "在册党员（不含已转出）") +
                "　｜　未录入的党员按未缴统计；“/”不计入统计基数与未缴人数。";
            _lblMonthInfo.ForeColor = Theme.TextMain;

            string names = s.UnpaidNamesText;
            if (string.IsNullOrEmpty(names) || names.Trim() == "无" || s.UnpaidCount == 0) names = "无";
            StringBuilder sb = new StringBuilder();
            sb.Append("未缴纳人员名单（").Append(s.UnpaidCount.ToString(CultureInfo.InvariantCulture)).Append(" 人）：");
            sb.Append(names);
            if (s.UnfilledPaidCount > 0)
                sb.Append("　｜　另有 ").Append(s.UnfilledPaidCount.ToString(CultureInfo.InvariantCulture)).Append(" 人已缴但未填金额，请补充。");
            _txtMonthUnpaidNames.Text = sb.ToString();
            _txtMonthUnpaidNames.ForeColor = s.UnpaidCount > 0 ? Theme.AlertFg : Theme.OkFg;

            if (s.ScopeCount == 0)
            {
                _lblMonthMessage.Text = "统计范围内没有党员，暂无单月汇总数据。可在“党员台账”添加党员，或勾选顶部“统计时包含已转出党员”。";
                _lblMonthMessage.ForeColor = Theme.WarnFg;
            }
            else if (s.UnfilledPaidCount > 0)
            {
                _lblMonthMessage.Text = "提示：" + _summaryYm + " 有 " + s.UnfilledPaidCount.ToString(CultureInfo.InvariantCulture) + " 人标记为已缴但未填金额（已计入已缴人数，不计入已缴金额合计）；可到“按月登记”补充金额。";
                _lblMonthMessage.ForeColor = Theme.WarnFg;
            }
            else
            {
                _lblMonthMessage.Text = "口径：统计人数 = 范围党员数（含“/”）；统计基数人数 = 统计人数 − “/”人数；缴纳率 = 已缴人数 ÷ 统计基数人数；已缴金额合计只累加已缴且有金额的记录。";
                _lblMonthMessage.ForeColor = Theme.TextMuted;
            }
        }

        private void DtSummaryMonth_ValueChanged(object sender, EventArgs e)
        {
            if (_initializing || _loadingMonthTab || _dtSummaryMonth == null) return;
            try
            {
                string ym = DateHelper.ToMonthDb(_dtSummaryMonth.Value);
                if (!string.Equals(ym, _summaryYm, StringComparison.Ordinal))
                {
                    _summaryYm = ym;
                    _needLoadMonthTab = true;
                    LoadMonthTabSafe();
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "切换单月汇总月份失败");
                if (_lblMonthMessage != null)
                {
                    _lblMonthMessage.Text = "切换汇总月份失败：" + ex.Message;
                    _lblMonthMessage.ForeColor = Theme.AlertFg;
                }
            }
        }

        private void MonthRefreshClicked(object sender, EventArgs e)
        {
            _needLoadMonthTab = true;
            LoadMonthTabSafe();
        }

        // ------------------------------------------------------------------ 单月汇总：颜色格式化

        private void MonthGrid_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _monthDetailRows.Count) return;
            int kind = _monthDetailRows[e.RowIndex].StateKind;
            if (kind == 0) Theme.GridColors(e, Theme.OkBg, Theme.OkFg);
            else if (kind == 1) Theme.GridColors(e, Theme.MutedBg, Theme.MutedFg);
            else if (kind == 2) Theme.GridColors(e, Theme.WarnBg, Theme.OrangeFg);
            else Theme.GridColors(e, Theme.AlertBg, Theme.AlertFg);
        }
    }
}
