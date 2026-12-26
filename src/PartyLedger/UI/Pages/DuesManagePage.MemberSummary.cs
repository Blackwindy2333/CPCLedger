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
        // ------------------------------------------------------------------ 单人汇总：字段

        private ComboBox _cboMember;
        private NumericUpDown _numMemberYear;
        private DataGridView _memberGrid;
        private FlowLayoutPanel _memberMetricsPanel;
        private Label _lblMemberInfo;
        private Label _lblMemberMessage;
        private MetricCardUi _cardMemPaid;
        private MetricCardUi _cardMemUnpaid;
        private MetricCardUi _cardMemSlash;
        private MetricCardUi _cardMemAmount;
        private MetricCardUi _cardMemUnfilled;

        private List<MemberMonthRow> _memberRows = new List<MemberMonthRow>();
        private bool _loadingMemberTab;
        private long _memberTabSelectedId;

        /// <summary>下拉框里的党员选项。</summary>
        private sealed class MemberOption
        {
            public long Id { get; private set; }
            public string Name { get; private set; }
            public bool IsTransferred { get; private set; }

            public MemberOption(long id, string name, bool isTransferred)
            {
                Id = id;
                Name = name ?? "";
                IsTransferred = isTransferred;
            }

            public override string ToString()
            {
                return IsTransferred ? Name + "（已转出）" : Name;
            }
        }

        /// <summary>单人年度明细网格中的一行（一个月）。</summary>
        private sealed class MemberMonthRow
        {
            public int Seq { get; set; }
            public string MonthText { get; set; }
            public string YearMonthText { get; set; }
            public string AmountDisplay { get; set; }
            public string PaidText { get; set; }
            public string SlashText { get; set; }
            public string StatusText { get; set; }
            /// <summary>0=已缴 1=空缺“/” 2=有记录未缴 3=无记录（未录入，按未缴）。</summary>
            public int StateKind { get; set; }

            public MemberMonthRow()
            {
                MonthText = "";
                YearMonthText = "";
                AmountDisplay = "";
                PaidText = "";
                SlashText = "";
                StatusText = "";
            }
        }

        /// <summary>指标卡（小标题 + 大号数值）。</summary>
        private sealed class MetricCardUi
        {
            public Panel Panel { get; set; }
            public Label TitleLabel { get; set; }
            public Label ValueLabel { get; set; }
        }

        private static MetricCardUi CreateMetricCard(string title, int width, Color valueColor)
        {
            Panel p = new Panel();
            p.BackColor = Color.White;
            p.BorderStyle = BorderStyle.FixedSingle;
            p.Size = new Size(width, 64);
            p.Margin = new Padding(4, 4, 6, 4);
            p.Padding = new Padding(8, 3, 8, 3);
            p.Anchor = AnchorStyles.Left | AnchorStyles.Right;

            Label t = new Label();
            t.Text = title;
            t.Dock = DockStyle.Top;
            t.Height = 20;
            t.ForeColor = Theme.TextMuted;
            t.BackColor = Color.Transparent;
            t.Font = Theme.BaseFont;
            t.TextAlign = ContentAlignment.MiddleLeft;
            t.AutoEllipsis = true;

            Label v = new Label();
            v.Text = "—";
            v.Dock = DockStyle.Fill;
            v.ForeColor = valueColor;
            v.BackColor = Color.Transparent;
            v.Font = new Font(Theme.BaseFont.FontFamily, 12F, FontStyle.Bold);
            v.TextAlign = ContentAlignment.MiddleLeft;
            v.AutoEllipsis = true;

            p.Controls.Add(v);
            p.Controls.Add(t);

            MetricCardUi c = new MetricCardUi();
            c.Panel = p;
            c.TitleLabel = t;
            c.ValueLabel = v;
            return c;
        }

        // ------------------------------------------------------------------ 单人汇总：构建

        private void BuildMemberTab(TabPage page)
        {
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 5;
            root.BackColor = Theme.WindowBack;
            root.Padding = Padding.Empty;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            FlowLayoutPanel bar = Theme.Toolbar();
            bar.Name = "flowDuesMemberBar";
            bar.Dock = DockStyle.Fill;

            Label lblPick = new Label();
            lblPick.Text = "选择党员：";
            lblPick.AutoSize = true;
            lblPick.Margin = new Padding(6, 7, 0, 0);

            _cboMember = new ComboBox();
            _cboMember.Name = "cboDuesMember";
            _cboMember.DropDownStyle = ComboBoxStyle.DropDownList;
            _cboMember.Width = 190;
            _cboMember.MaxDropDownItems = 20;
            _cboMember.Margin = new Padding(0, 3, 10, 0);

            Label lblYear = new Label();
            lblYear.Text = "年份：";
            lblYear.AutoSize = true;
            lblYear.Margin = new Padding(0, 7, 0, 0);

            _numMemberYear = new NumericUpDown();
            _numMemberYear.Name = "numDuesMemberYear";
            _numMemberYear.Minimum = YearMin;
            _numMemberYear.Maximum = YearMax;
            _numMemberYear.Value = ClampYear(_year);
            _numMemberYear.Width = 68;
            _numMemberYear.Margin = new Padding(0, 3, 10, 0);

            Button btnRefresh = Theme.MakeButton("刷新", MemberRefreshClicked);
            btnRefresh.Name = "btnDuesRefreshMember";
            Button btnExport = Theme.MakeButton("导出该党员年度党费明细Excel", ExportMemberExcelClicked, true);
            btnExport.Name = "btnDuesExportMemberExcel";

            bar.Controls.Add(lblPick);
            bar.Controls.Add(_cboMember);
            bar.Controls.Add(lblYear);
            bar.Controls.Add(_numMemberYear);
            bar.Controls.Add(btnRefresh);
            bar.Controls.Add(btnExport);

            _lblMemberInfo = new Label();
            _lblMemberInfo.Name = "lblDuesMemberInfo";
            _lblMemberInfo.AutoSize = false;
            _lblMemberInfo.Dock = DockStyle.Fill;
            _lblMemberInfo.Height = 32;
            _lblMemberInfo.ForeColor = Theme.TextMain;
            _lblMemberInfo.BackColor = Color.White;
            _lblMemberInfo.BorderStyle = BorderStyle.FixedSingle;
            _lblMemberInfo.Padding = new Padding(10, 0, 10, 0);
            _lblMemberInfo.TextAlign = ContentAlignment.MiddleLeft;
            _lblMemberInfo.AutoEllipsis = true;
            _lblMemberInfo.Margin = new Padding(6, 4, 6, 2);
            _lblMemberInfo.Text = "尚未加载";

            _memberMetricsPanel = new FlowLayoutPanel();
            _memberMetricsPanel.Name = "flowDuesMemberMetrics";
            _memberMetricsPanel.Dock = DockStyle.Fill;
            _memberMetricsPanel.AutoSize = true;
            _memberMetricsPanel.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            _memberMetricsPanel.WrapContents = true;
            _memberMetricsPanel.BackColor = Theme.WindowBack;
            _memberMetricsPanel.Padding = new Padding(4, 0, 4, 0);
            _memberMetricsPanel.Margin = Padding.Empty;

            _cardMemPaid = CreateMetricCard("已缴月数", 128, Theme.OkFg);
            _cardMemUnpaid = CreateMetricCard("未缴月数", 128, Theme.AlertFg);
            _cardMemSlash = CreateMetricCard("“/”月数（空缺）", 136, Theme.MutedFg);
            _cardMemAmount = CreateMetricCard("已缴金额合计（元）", 168, Theme.Primary);
            _cardMemUnfilled = CreateMetricCard("已缴未填金额月数", 160, Theme.OrangeFg);
            _memberMetricsPanel.Controls.Add(_cardMemPaid.Panel);
            _memberMetricsPanel.Controls.Add(_cardMemUnpaid.Panel);
            _memberMetricsPanel.Controls.Add(_cardMemSlash.Panel);
            _memberMetricsPanel.Controls.Add(_cardMemAmount.Panel);
            _memberMetricsPanel.Controls.Add(_cardMemUnfilled.Panel);

            _memberGrid = new DataGridView();
            _memberGrid.Name = "duesMemberGrid";
            Theme.StyleGrid(_memberGrid);
            _memberGrid.Dock = DockStyle.Fill;
            _memberGrid.Margin = new Padding(6, 2, 6, 2);
            _memberGrid.ReadOnly = true;
            _memberGrid.AutoGenerateColumns = false;
            _memberGrid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            _memberGrid.MultiSelect = false;

            DataGridViewTextBoxColumn colSeq = Theme.FixedTextCol("Seq", "序号", 46, DataGridViewContentAlignment.MiddleCenter);
            colSeq.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn colMonth = Theme.FixedTextCol("MonthText", "月份", 60, DataGridViewContentAlignment.MiddleCenter);
            colMonth.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn colYm = Theme.FixedTextCol("YearMonthText", "所属年月", 82, DataGridViewContentAlignment.MiddleCenter);
            colYm.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn colAmount = Theme.TextCol("AmountDisplay", "缴费金额(元)", 1.4f, DataGridViewContentAlignment.MiddleRight);
            colAmount.SortMode = DataGridViewColumnSortMode.NotSortable;
            colAmount.FillWeight = 1.4f;
            DataGridViewTextBoxColumn colPaid = Theme.TextCol("PaidText", "是否缴纳", 1f, DataGridViewContentAlignment.MiddleCenter);
            colPaid.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn colSlash = Theme.TextCol("SlashText", "是否空缺“/”", 1f, DataGridViewContentAlignment.MiddleCenter);
            colSlash.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn colStatus = Theme.TextCol("StatusText", "状态说明", 2.6f, DataGridViewContentAlignment.MiddleLeft);
            colStatus.SortMode = DataGridViewColumnSortMode.NotSortable;
            _memberGrid.Columns.Add(colSeq);
            _memberGrid.Columns.Add(colMonth);
            _memberGrid.Columns.Add(colYm);
            _memberGrid.Columns.Add(colAmount);
            _memberGrid.Columns.Add(colPaid);
            _memberGrid.Columns.Add(colSlash);
            _memberGrid.Columns.Add(colStatus);
            _memberGrid.DataSource = _memberRows;

            _lblMemberMessage = new Label();
            _lblMemberMessage.Name = "lblDuesMemberMessage";
            _lblMemberMessage.AutoSize = false;
            _lblMemberMessage.Dock = DockStyle.Fill;
            _lblMemberMessage.Height = 28;
            _lblMemberMessage.AutoEllipsis = true;
            _lblMemberMessage.TextAlign = ContentAlignment.MiddleLeft;
            _lblMemberMessage.ForeColor = Theme.TextMuted;
            _lblMemberMessage.BackColor = Theme.WindowBack;
            _lblMemberMessage.Padding = new Padding(8, 0, 8, 0);
            _lblMemberMessage.Margin = new Padding(0, 2, 0, 4);
            _lblMemberMessage.Text = "";

            root.Controls.Add(bar, 0, 0);
            root.Controls.Add(_lblMemberInfo, 0, 1);
            root.Controls.Add(_memberMetricsPanel, 0, 2);
            root.Controls.Add(_memberGrid, 0, 3);
            root.Controls.Add(_lblMemberMessage, 0, 4);
            page.Controls.Add(root);
        }

        // ------------------------------------------------------------------ 单人汇总：加载

        private void LoadMemberTabSafe()
        {
            try
            {
                LoadMemberTabCore();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载党费单人年度汇总失败：" + _year);
                _needLoadMemberTab = true;
                _memberRows = new List<MemberMonthRow>();
                try { _memberGrid.DataSource = null; _memberGrid.DataSource = _memberRows; }
                catch (Exception) { }
                if (_lblMemberInfo != null)
                {
                    _lblMemberInfo.Text = "加载 " + _year + " 年度党员党费汇总失败";
                    _lblMemberInfo.ForeColor = Theme.AlertFg;
                }
                if (_lblMemberMessage != null)
                {
                    _lblMemberMessage.Text = "加载失败：" + ex.Message;
                    _lblMemberMessage.ForeColor = Theme.AlertFg;
                }
            }
        }

        private void LoadMemberTabCore()
        {
            _loadingMemberTab = true;
            try
            {
                List<Member> scope = AppServices.Dues.ResolveScopeMembers(_includeTransferred);
                if (scope == null) scope = new List<Member>();
                List<MemberOption> options = new List<MemberOption>();
                foreach (Member m in scope)
                {
                    if (m == null) continue;
                    options.Add(new MemberOption(m.Id, m.Name ?? "", m.LeaveBranchDate.HasValue));
                }

                long currentId = _memberTabSelectedId;
                if (currentId <= 0 && _cboMember != null && _cboMember.SelectedItem is MemberOption)
                    currentId = ((MemberOption)_cboMember.SelectedItem).Id;
                int wantIndex = -1;
                for (int i = 0; i < options.Count; i++)
                {
                    if (options[i].Id == currentId) { wantIndex = i; break; }
                }
                if (wantIndex < 0 && options.Count > 0) wantIndex = 0;

                _cboMember.BeginUpdate();
                try
                {
                    _cboMember.Items.Clear();
                    foreach (MemberOption o in options) _cboMember.Items.Add(o);
                    _cboMember.SelectedIndex = wantIndex; // 无选项时为 -1；事件处理被 _loadingMemberTab 屏蔽
                }
                finally
                {
                    _cboMember.EndUpdate();
                }

                if (options.Count == 0)
                {
                    _memberTabSelectedId = 0;
                    _cboMember.Enabled = false;
                    _memberRows = new List<MemberMonthRow>();
                    _memberGrid.DataSource = null;
                    _memberGrid.DataSource = _memberRows;
                    ApplyMemberSummary(null, null);
                    _lblMemberInfo.Text = _year + " 年度党费单人汇总　｜　统计范围内没有党员";
                    _lblMemberInfo.ForeColor = Theme.WarnFg;
                    _lblMemberMessage.ForeColor = Theme.WarnFg;
                    _lblMemberMessage.Text = "统计范围内没有党员，无法查看单人汇总。可在“党员台账”添加党员，或勾选顶部“统计时包含已转出党员”。";
                    _needLoadMemberTab = false;
                    return;
                }

                _cboMember.Enabled = true;
                MemberOption sel = wantIndex >= 0 ? options[wantIndex] : null;
                _memberTabSelectedId = sel != null ? sel.Id : 0;
                LoadMemberDetailCore(sel);
                _needLoadMemberTab = false;
            }
            finally
            {
                _loadingMemberTab = false;
            }
        }

        private void LoadMemberDetailSafe(MemberOption sel)
        {
            _loadingMemberTab = true;
            try
            {
                LoadMemberDetailCore(sel);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载党员年度党费明细失败：" + (sel != null ? sel.Id : 0) + " " + _year);
                _memberRows = new List<MemberMonthRow>();
                try { _memberGrid.DataSource = null; _memberGrid.DataSource = _memberRows; }
                catch (Exception) { }
                ApplyMemberSummary(null, sel);
                _lblMemberInfo.Text = _year + " 年度党费明细加载失败";
                _lblMemberInfo.ForeColor = Theme.AlertFg;
                _lblMemberMessage.Text = "加载 " + (sel != null ? "“" + sel.Name + "”" : "") + " " + _year + " 年度党费明细失败：" + ex.Message;
                _lblMemberMessage.ForeColor = Theme.AlertFg;
            }
            finally
            {
                _loadingMemberTab = false;
            }
        }

        private void LoadMemberDetailCore(MemberOption sel)
        {
            if (sel == null)
            {
                _memberRows = new List<MemberMonthRow>();
                _memberGrid.DataSource = null;
                _memberGrid.DataSource = _memberRows;
                ApplyMemberSummary(null, null);
                return;
            }
            int year = _year;
            MemberDuesYearSummary s = AppServices.Dues.GetMemberYearSummary(sel.Id, year);
            if (s == null)
            {
                s = new MemberDuesYearSummary();
                s.MemberId = sel.Id;
                s.MemberName = sel.Name;
            }
            List<DuesMonthCellView> cells = s.Rows ?? new List<DuesMonthCellView>();
            List<MemberMonthRow> rows = new List<MemberMonthRow>();
            for (int m = 0; m < 12; m++)
            {
                DuesMonthCellView v = m < cells.Count ? cells[m] : null;
                MemberMonthRow row = new MemberMonthRow();
                row.Seq = m + 1;
                row.MonthText = (m + 1).ToString(CultureInfo.InvariantCulture) + "月";
                row.YearMonthText = year.ToString("0000", CultureInfo.InvariantCulture) + "-" + (m + 1).ToString("00", CultureInfo.InvariantCulture);
                if (v == null)
                {
                    row.AmountDisplay = "";
                    row.PaidText = "否";
                    row.SlashText = "否";
                    row.StatusText = "未缴（未录入，按未缴统计）";
                    row.StateKind = 3;
                }
                else if (v.IsSlash)
                {
                    row.AmountDisplay = "/";
                    row.PaidText = "—";
                    row.SlashText = "是";
                    row.StatusText = "空缺“/”（不计入基数与未缴）";
                    row.StateKind = 1;
                }
                else if (v.IsPaid)
                {
                    row.AmountDisplay = v.AmountDisplay ?? "";
                    row.PaidText = "是";
                    row.SlashText = "否";
                    row.StatusText = string.IsNullOrEmpty(v.AmountDisplay ?? "") ? "已缴（未填金额，请补充）" : "已缴";
                    row.StateKind = 0;
                }
                else if (v.HasRecord)
                {
                    row.AmountDisplay = v.AmountDisplay ?? "";
                    row.PaidText = "否";
                    row.SlashText = "否";
                    row.StatusText = "未缴（有记录）";
                    row.StateKind = 2;
                }
                else
                {
                    row.AmountDisplay = v.AmountDisplay ?? "";
                    row.PaidText = "否";
                    row.SlashText = "否";
                    row.StatusText = "未缴（无记录，按未缴统计）";
                    row.StateKind = 3;
                }
                rows.Add(row);
            }
            _memberRows = rows;
            _memberGrid.DataSource = null;
            _memberGrid.DataSource = _memberRows;
            try { _memberGrid.ClearSelection(); }
            catch (Exception) { }

            ApplyMemberSummary(s, sel);
            _lblMemberInfo.Text = year.ToString(CultureInfo.InvariantCulture) + " 年度党费明细　｜　党员：" + (s.MemberName ?? sel.Name) + (sel.IsTransferred ? "（已转出）" : "（在册）") +
                "　｜　统计口径：" + (_includeTransferred ? "全部党员（含已转出）" : "在册党员（不含已转出）") +
                "　｜　“/”为手工标记空缺，不计入基数与未缴；未录入的月份按未缴统计。";
            _lblMemberInfo.ForeColor = Theme.TextMain;
            if (s.UnfilledPaidCount > 0)
            {
                _lblMemberMessage.Text = "提示：“" + (s.MemberName ?? sel.Name) + "”在 " + year + " 年度有 " + s.UnfilledPaidCount.ToString(CultureInfo.InvariantCulture) + " 个月标记为已缴但未填金额；可到“按月登记”定位对应月份补充金额（已缴未填月份不计入已缴金额合计）。";
                _lblMemberMessage.ForeColor = Theme.WarnFg;
            }
            else if (s.PaidMonths == 0 && s.SlashMonths == 0)
            {
                _lblMemberMessage.Text = "“" + (s.MemberName ?? sel.Name) + "”在 " + year + " 年度尚无已缴或空缺“/”的党费记录（12 个月均按未缴统计）。";
                _lblMemberMessage.ForeColor = Theme.TextMuted;
            }
            else
            {
                _lblMemberMessage.Text = "共 12 个月：已缴 " + s.PaidMonths + " 个月、未缴 " + s.UnpaidMonths + " 个月、空缺“/” " + s.SlashMonths + " 个月；已缴金额合计 " + MoneyHelper.FormatDues(s.PaidAmountSum) + " 元。";
                _lblMemberMessage.ForeColor = Theme.TextMuted;
            }
        }

        private void ApplyMemberSummary(MemberDuesYearSummary s, MemberOption sel)
        {
            if (_cardMemPaid == null) return;
            if (s == null)
            {
                _cardMemPaid.ValueLabel.Text = "—";
                _cardMemUnpaid.ValueLabel.Text = "—";
                _cardMemSlash.ValueLabel.Text = "—";
                _cardMemAmount.ValueLabel.Text = "—";
                _cardMemUnfilled.ValueLabel.Text = "—";
                _cardMemUnpaid.ValueLabel.ForeColor = Theme.TextMuted;
                _cardMemUnfilled.ValueLabel.ForeColor = Theme.TextMuted;
                return;
            }
            _cardMemPaid.ValueLabel.Text = s.PaidMonths.ToString(CultureInfo.InvariantCulture) + " 个月";
            _cardMemUnpaid.ValueLabel.Text = s.UnpaidMonths.ToString(CultureInfo.InvariantCulture) + " 个月";
            _cardMemUnpaid.ValueLabel.ForeColor = s.UnpaidMonths > 0 ? Theme.AlertFg : Theme.TextMuted;
            _cardMemSlash.ValueLabel.Text = s.SlashMonths.ToString(CultureInfo.InvariantCulture) + " 个月";
            _cardMemAmount.ValueLabel.Text = MoneyHelper.FormatDues(s.PaidAmountSum) + " 元";
            _cardMemUnfilled.ValueLabel.Text = s.UnfilledPaidCount.ToString(CultureInfo.InvariantCulture) + " 个月";
            _cardMemUnfilled.ValueLabel.ForeColor = s.UnfilledPaidCount > 0 ? Theme.AlertFg : Theme.TextMuted;
        }

        private void CboMember_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_initializing || _loadingMemberTab || _cboMember == null) return;
            try
            {
                MemberOption sel = _cboMember.SelectedItem as MemberOption;
                _memberTabSelectedId = sel != null ? sel.Id : 0;
                LoadMemberDetailSafe(sel);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "切换单人汇总党员失败");
                if (_lblMemberMessage != null)
                {
                    _lblMemberMessage.Text = "切换党员失败：" + ex.Message;
                    _lblMemberMessage.ForeColor = Theme.AlertFg;
                }
            }
        }

        private void MemberRefreshClicked(object sender, EventArgs e)
        {
            _needLoadMemberTab = true;
            LoadMemberTabSafe();
        }

        // ------------------------------------------------------------------ 单人汇总：颜色格式化

        private void MemberGrid_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _memberRows.Count) return;
            int kind = _memberRows[e.RowIndex].StateKind;
            if (kind == 0) Theme.GridColors(e, Theme.OkBg, Theme.OkFg);
            else if (kind == 1) Theme.GridColors(e, Theme.MutedBg, Theme.MutedFg);
            else if (kind == 2) Theme.GridColors(e, Theme.WarnBg, Theme.OrangeFg);
            else Theme.GridColors(e, Theme.AlertBg, Theme.AlertFg);
        }
    }
}
