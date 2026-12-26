using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Services;
using PartyLedger.Utils;

namespace PartyLedger.UI
{
    /// <summary>
    /// 支部费用收支页面（党建经费 / 党费两本账与历年、当年结余展示）。
    /// 顶部账别视图三选一 + 全账口径结余卡片；下方 3 个子 Tab：收支明细、收支分类汇总、历年结余与当年结余。
    /// 计算口径全部复用 FundService（decimal 累加、GetAccountSummary、BuildBalanceIndicators、BuildYearlyRows），
    /// 本页只负责交互、展示、导出触发；导入导出复用 ExcelExportService / WordExportService。
    /// </summary>
    public class FundManagePage : AppPageBase
    {
        private const int TabTransactions = 0;
        private const int TabCategorySummary = 1;
        private const int TabYearlyBalance = 2;
        private const int YearMin = 1990;
        private const int YearMax = 2100;
        private const string DialogTitle = "提示";

        private readonly FundService _fundService = new FundService();

        /// <summary>当前顶部账别视图：FundTypes.JG / FundTypes.DF / null（全部合并）。</summary>
        private string _viewFundType;

        private bool _initializing = true;
        private bool _disposed;
        private bool _suppressEvents;
        private bool _filterCategoryLoading;

        private Font _boldFont;
        private Font _cardValueFont;

        private TabControl _tabs;
        private readonly TabPage[] _tabPages = new TabPage[3];

        private bool _needLoadTransactions = true;
        private bool _needLoadCategorySummary = true;
        private bool _needLoadYearlyBalance = true;
        private long? _pendingSelectTransactionId;

        // 顶部视图单选与卡片
        private RadioButton _rbViewJG;
        private RadioButton _rbViewDF;
        private RadioButton _rbViewAll;
        private readonly Label[] _cardTitles = new Label[4];
        private readonly Label[] _cardValues = new Label[4];
        private readonly Label[] _cardSubs = new Label[4];

        // 子 Tab 1：收支明细
        private CheckBox _chkUnlimited;
        private DateTimePicker _dtpFrom;
        private DateTimePicker _dtpTo;
        private ComboBox _cboDirectionFilter;
        private ComboBox _cboCategoryFilter;
        private TextBox _txtKeyword;
        private DataGridView _gridTx;
        private Label _lblTxTotals;
        private int _colTxIncome = -1;
        private int _colTxExpense = -1;
        private List<FundTransaction> _txList = new List<FundTransaction>();
        private List<FundCategory> _filterCategoryOptions = new List<FundCategory>();

        // 子 Tab 2：收支分类汇总
        private NumericUpDown _numCatYear;
        private CheckBox _chkCatAllYears;
        private DataGridView _gridCatIncome;
        private DataGridView _gridCatExpense;
        private Label _lblCatSummary;
        private readonly List<CategorySummaryItem> _catIncomeRows = new List<CategorySummaryItem>();
        private readonly List<CategorySummaryItem> _catExpenseRows = new List<CategorySummaryItem>();

        // 子 Tab 3：历年结余与当年结余
        private NumericUpDown _numBalanceYear;
        private Label[,] _balanceCells;
        private RadioButton _rbBalanceAll;
        private RadioButton _rbBalanceJG;
        private RadioButton _rbBalanceDF;
        private Label _lblYearlyTitle;
        private DataGridView _gridYearly;

        public FundManagePage(INavigator navigator) : base(navigator)
        {
            Name = "FundManagePage";
            _viewFundType = FundTypes.JG;
            _initializing = true;
            try
            {
                DoubleBuffered = true;
                BuildLayout();
                HookSharedEvents();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "构建经费管理页失败");
            }
            finally
            {
                _initializing = false;
            }

            try
            {
                RefreshCards();
                if (_tabs != null) EnsureTabLoadedSafely(_tabs.SelectedIndex);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "首次加载经费管理页失败");
                Alert("加载经费管理页失败：" + ex.Message);
            }
        }

        public override PageKey Key { get { return PageKey.Funds; } }

        protected override void Dispose(bool disposing)
        {
            _disposed = true;
            base.Dispose(disposing);
            if (disposing)
            {
                if (_boldFont != null)
                {
                    try { _boldFont.Dispose(); } catch { }
                    _boldFont = null;
                }
                if (_cardValueFont != null)
                {
                    try { _cardValueFont.Dispose(); } catch { }
                    _cardValueFont = null;
                }
            }
        }

        public override void OnActivated()
        {
            if (_disposed) return;
            try
            {
                _pendingSelectTransactionId = SelectedTransactionId();
                _needLoadTransactions = true;
                _needLoadCategorySummary = true;
                _needLoadYearlyBalance = true;
                RefreshCards();
                EnsureTabLoadedSafely(_tabs.SelectedIndex);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "刷新经费管理页失败");
                Alert("刷新经费页失败：" + ex.Message);
            }
        }

        /// <summary>Ctrl+N：切到收支明细并打开「新增收入」。</summary>
        public override void HandleShortcutNew()
        {
            if (_disposed) return;
            try
            {
                if (_tabs != null && _tabs.SelectedIndex != TabTransactions) _tabs.SelectedIndex = TabTransactions;
                EnsureTabLoadedSafely(TabTransactions);
                OpenAdd(FundDirections.In);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "快捷新增经费流水失败");
                Alert("新增失败：" + ex.Message);
            }
        }

        // ================================================================== 布局构建

        private void BuildLayout()
        {
            SuspendLayout();
            try
            {
                _cardValueFont = new Font(Theme.BaseFont.FontFamily, 15F, FontStyle.Bold);
                _boldFont = new Font(Theme.BaseFont, FontStyle.Bold);
                BackColor = Theme.WindowBack;
                Font = Theme.BaseFont;
                ForeColor = Theme.TextMain;
                Padding = new Padding(10, 8, 10, 8);

                TableLayoutPanel root = new TableLayoutPanel();
                root.Name = "fundRoot";
                root.Dock = DockStyle.Fill;
                root.ColumnCount = 1;
                root.RowCount = 3;
                root.BackColor = Theme.WindowBack;
                root.Margin = new Padding(0);
                root.Padding = new Padding(0);
                root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
                root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                root.RowStyles.Add(new RowStyle(SizeType.Absolute, 96F));
                root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

                root.Controls.Add(BuildViewBar(), 0, 0);
                root.Controls.Add(BuildCards(), 0, 1);
                root.Controls.Add(BuildTabs(), 0, 2);
                Controls.Add(root);
            }
            finally
            {
                ResumeLayout(true);
            }
        }

        private static RadioButton MakeRadio(string name, string text, bool isChecked)
        {
            RadioButton rb = new RadioButton();
            rb.Name = name;
            rb.Text = text;
            rb.AutoSize = true;
            rb.Checked = isChecked;
            rb.Font = Theme.BaseFont;
            rb.ForeColor = Theme.TextMain;
            rb.BackColor = Theme.WindowBack;
            rb.UseVisualStyleBackColor = true;
            rb.Margin = new Padding(2, 7, 12, 0);
            rb.Cursor = Cursors.Hand;
            return rb;
        }

        private Label MakeInlineLabel(string text, int topMargin, bool bold)
        {
            Label l = new Label();
            l.AutoSize = true;
            l.Text = text;
            l.Font = bold ? _boldFont : Theme.BaseFont;
            l.ForeColor = Theme.TextMain;
            l.BackColor = Theme.WindowBack;
            l.Margin = new Padding(0, topMargin, 4, 0);
            return l;
        }

        private static Button MakeActionButton(string name, string text, EventHandler click, bool primary)
        {
            Button b = Theme.MakeButton(text, click, primary);
            b.Name = name;
            return b;
        }

        private Control BuildViewBar()
        {
            FlowLayoutPanel bar = new FlowLayoutPanel();
            bar.Name = "fundViewBar";
            bar.Dock = DockStyle.Fill;
            bar.AutoSize = true;
            bar.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            bar.WrapContents = true;
            bar.BackColor = Theme.WindowBack;
            bar.Padding = new Padding(2, 2, 2, 4);
            bar.Margin = new Padding(0);

            Label title = MakeInlineLabel("账别视图：", 7, true);
            title.Margin = new Padding(0, 7, 8, 0);
            bar.Controls.Add(title);

            _rbViewJG = MakeRadio("rbViewJG", "党建经费收支", true);
            _rbViewDF = MakeRadio("rbViewDF", "党费收支", false);
            _rbViewAll = MakeRadio("rbViewAll", "全部（合并查看）", false);
            bar.Controls.Add(_rbViewJG);
            bar.Controls.Add(_rbViewDF);
            bar.Controls.Add(_rbViewAll);
            return bar;
        }

        private Control BuildCards()
        {
            TableLayoutPanel cards = new TableLayoutPanel();
            cards.Name = "fundCards";
            cards.Dock = DockStyle.Fill;
            cards.ColumnCount = 4;
            cards.RowCount = 1;
            cards.BackColor = Theme.WindowBack;
            cards.Padding = new Padding(0);
            cards.Margin = new Padding(0, 0, 0, 4);
            for (int i = 0; i < 4; i++) cards.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            cards.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            for (int i = 0; i < 4; i++)
            {
                Panel card = new Panel();
                card.Name = "fundCard" + i;
                card.Dock = DockStyle.Fill;
                card.BackColor = Theme.CardBack;
                card.Margin = new Padding(i == 0 ? 0 : 4, 2, i == 3 ? 0 : 4, 4);
                card.Padding = new Padding(10, 6, 10, 4);

                TableLayoutPanel inner = new TableLayoutPanel();
                inner.Name = "fundCardInner" + i;
                inner.Dock = DockStyle.Fill;
                inner.ColumnCount = 1;
                inner.RowCount = 3;
                inner.BackColor = Theme.CardBack;
                inner.Margin = new Padding(0);
                inner.Padding = new Padding(0);
                inner.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
                inner.RowStyles.Add(new RowStyle(SizeType.Absolute, 21F));
                inner.RowStyles.Add(new RowStyle(SizeType.Absolute, 34F));
                inner.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

                Label title = new Label();
                title.Name = "lblCardTitle" + i;
                title.Dock = DockStyle.Fill;
                title.AutoEllipsis = true;
                title.TextAlign = ContentAlignment.MiddleLeft;
                title.Font = Theme.BaseFont;
                title.ForeColor = Theme.TextMuted;
                title.BackColor = Theme.CardBack;
                title.Margin = new Padding(0);
                title.Text = "";

                Label value = new Label();
                value.Name = "lblCardValue" + i;
                value.Dock = DockStyle.Fill;
                value.AutoEllipsis = true;
                value.TextAlign = ContentAlignment.MiddleLeft;
                value.Font = _cardValueFont;
                value.ForeColor = Theme.Primary;
                value.BackColor = Theme.CardBack;
                value.Margin = new Padding(0);
                value.Text = "0.00";

                Label sub = new Label();
                sub.Name = "lblCardSub" + i;
                sub.Dock = DockStyle.Fill;
                sub.AutoEllipsis = true;
                sub.TextAlign = ContentAlignment.MiddleLeft;
                sub.Font = Theme.BaseFont;
                sub.ForeColor = Theme.TextMuted;
                sub.BackColor = Theme.CardBack;
                sub.Margin = new Padding(0);
                sub.Text = "";

                inner.Controls.Add(title, 0, 0);
                inner.Controls.Add(value, 0, 1);
                inner.Controls.Add(sub, 0, 2);
                card.Controls.Add(inner);
                cards.Controls.Add(card, i, 0);
                _cardTitles[i] = title;
                _cardValues[i] = value;
                _cardSubs[i] = sub;
            }
            return cards;
        }

        private Control BuildTabs()
        {
            _tabs = new TabControl();
            _tabs.Name = "fundTabs";
            _tabs.Dock = DockStyle.Fill;
            _tabs.Font = Theme.BaseFont;
            _tabs.Padding = new Point(14, 6);
            _tabs.Margin = new Padding(0, 2, 0, 0);

            string[] titles = new string[] { "收支明细", "收支分类汇总", "历年结余与当年结余" };
            for (int i = 0; i < titles.Length; i++)
            {
                TabPage tp = new TabPage(titles[i]);
                tp.Name = "tabFund" + i;
                tp.BackColor = Theme.WindowBack;
                tp.Padding = new Padding(4, 6, 4, 4);
                tp.UseVisualStyleBackColor = false;
                _tabPages[i] = tp;
                _tabs.TabPages.Add(tp);
            }
            _tabPages[TabTransactions].Controls.Add(BuildTransactionsTab());
            _tabPages[TabCategorySummary].Controls.Add(BuildCategorySummaryTab());
            _tabPages[TabYearlyBalance].Controls.Add(BuildYearlyBalanceTab());
            return _tabs;
        }

        private static DateTimePicker MakeDatePicker(string name)
        {
            DateTimePicker dtp = new DateTimePicker();
            dtp.Name = name;
            dtp.Format = DateTimePickerFormat.Custom;
            dtp.CustomFormat = "yyyy-MM-dd";
            dtp.Font = Theme.BaseFont;
            dtp.Width = 112;
            dtp.Margin = new Padding(0, 5, 6, 0);
            return dtp;
        }

        private static DataGridViewTextBoxColumn MakeTextColumn(string prop, string header, float fillWeight,
            DataGridViewContentAlignment align, int minWidth, string format = null)
        {
            DataGridViewTextBoxColumn col = Theme.TextCol(prop, header, fillWeight, align, format);
            col.MinimumWidth = Theme.ScalePixels(minWidth);
            col.SortMode = DataGridViewColumnSortMode.NotSortable;
            return col;
        }

        // ------------------------------------------------------------------ 子 Tab 1：收支明细

        private Control BuildTransactionsTab()
        {
            TableLayoutPanel lay = new TableLayoutPanel();
            lay.Name = "fundTransactionsLayout";
            lay.Dock = DockStyle.Fill;
            lay.ColumnCount = 1;
            lay.RowCount = 4;
            lay.BackColor = Theme.WindowBack;
            lay.Margin = new Padding(0);
            lay.Padding = new Padding(0);
            lay.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lay.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            lay.RowStyles.Add(new RowStyle(SizeType.Absolute, 30F));

            lay.Controls.Add(BuildTransactionFilterBar(), 0, 0);
            lay.Controls.Add(BuildTransactionToolbar(), 0, 1);
            lay.Controls.Add(BuildTransactionGrid(), 0, 2);
            lay.Controls.Add(BuildTransactionTotalsLabel(), 0, 3);
            return lay;
        }

        private Control BuildTransactionFilterBar()
        {
            FlowLayoutPanel bar = new FlowLayoutPanel();
            bar.Name = "fundTxFilterBar";
            bar.Dock = DockStyle.Fill;
            bar.AutoSize = true;
            bar.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            bar.WrapContents = true;
            bar.BackColor = Theme.WindowBack;
            bar.Padding = new Padding(4, 4, 4, 2);
            bar.Margin = new Padding(0);

            _chkUnlimited = new CheckBox();
            _chkUnlimited.Name = "chkTxUnlimited";
            _chkUnlimited.Text = "不限日期";
            _chkUnlimited.AutoSize = true;
            _chkUnlimited.Checked = true;
            _chkUnlimited.Font = Theme.BaseFont;
            _chkUnlimited.ForeColor = Theme.TextMain;
            _chkUnlimited.BackColor = Theme.WindowBack;
            _chkUnlimited.UseVisualStyleBackColor = true;
            _chkUnlimited.Margin = new Padding(0, 7, 10, 0);
            _chkUnlimited.Cursor = Cursors.Hand;
            bar.Controls.Add(_chkUnlimited);

            bar.Controls.Add(MakeInlineLabel("起始日期：", 8, false));
            DateTime today = DateTime.Today;
            int year = today.Year;
            if (year < YearMin) year = YearMin;
            if (year > YearMax) year = YearMax;
            _dtpFrom = MakeDatePicker("dtpTxFrom");
            _dtpTo = MakeDatePicker("dtpTxTo");
            _dtpFrom.Value = new DateTime(year, 1, 1);
            _dtpTo.Value = today;
            _dtpFrom.Enabled = false;
            _dtpTo.Enabled = false;
            _dtpFrom.Margin = new Padding(0, 5, 4, 0);
            _dtpTo.Margin = new Padding(0, 5, 12, 0);
            bar.Controls.Add(_dtpFrom);
            Label lblTo = MakeInlineLabel("至", 8, false);
            lblTo.Margin = new Padding(0, 8, 4, 0);
            bar.Controls.Add(lblTo);
            bar.Controls.Add(_dtpTo);

            bar.Controls.Add(MakeInlineLabel("收支方向：", 8, false));
            _cboDirectionFilter = new ComboBox();
            _cboDirectionFilter.Name = "cboTxDirection";
            _cboDirectionFilter.DropDownStyle = ComboBoxStyle.DropDownList;
            _cboDirectionFilter.Font = Theme.BaseFont;
            _cboDirectionFilter.Width = 92;
            _cboDirectionFilter.Margin = new Padding(0, 5, 12, 0);
            _cboDirectionFilter.Items.AddRange(new object[] { "全部", "收入", "支出" });
            _cboDirectionFilter.SelectedIndex = 0;
            bar.Controls.Add(_cboDirectionFilter);

            bar.Controls.Add(MakeInlineLabel("分类：", 8, false));
            _cboCategoryFilter = new ComboBox();
            _cboCategoryFilter.Name = "cboTxCategory";
            _cboCategoryFilter.DropDownStyle = ComboBoxStyle.DropDownList;
            _cboCategoryFilter.Font = Theme.BaseFont;
            _cboCategoryFilter.Width = 190;
            _cboCategoryFilter.DropDownWidth = 260;
            _cboCategoryFilter.Margin = new Padding(0, 5, 12, 0);
            bar.Controls.Add(_cboCategoryFilter);

            bar.Controls.Add(MakeInlineLabel("关键字：", 8, false));
            _txtKeyword = new TextBox();
            _txtKeyword.Name = "txtTxKeyword";
            _txtKeyword.Font = Theme.BaseFont;
            _txtKeyword.ForeColor = Theme.TextMain;
            _txtKeyword.BackColor = Color.White;
            _txtKeyword.BorderStyle = BorderStyle.FixedSingle;
            _txtKeyword.Width = 190;
            _txtKeyword.Margin = new Padding(0, 5, 8, 0);
            _txtKeyword.AccessibleDescription = "按摘要、凭证号、经办人、审批人、备注等关键字筛选";
            bar.Controls.Add(_txtKeyword);

            Button btnClear = MakeActionButton("btnTxClearFilters", "重置筛选", BtnClearFilters_Click, false);
            bar.Controls.Add(btnClear);
            return bar;
        }

        private Control BuildTransactionToolbar()
        {
            FlowLayoutPanel bar = new FlowLayoutPanel();
            bar.Name = "fundTxToolbar";
            bar.Dock = DockStyle.Fill;
            bar.AutoSize = true;
            bar.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            bar.WrapContents = true;
            bar.BackColor = Theme.WindowBack;
            bar.Padding = new Padding(4, 2, 4, 2);
            bar.Margin = new Padding(0);

            bar.Controls.Add(MakeActionButton("btnAddIncome", "新增收入", BtnAddIncome_Click, true));
            bar.Controls.Add(MakeActionButton("btnAddExpense", "新增支出", BtnAddExpense_Click, false));
            bar.Controls.Add(MakeActionButton("btnEditTransaction", "编辑", BtnEdit_Click, false));
            bar.Controls.Add(MakeActionButton("btnDeleteTransaction", "删除", BtnDelete_Click, false));
            bar.Controls.Add(MakeActionButton("btnOpeningBalance", "期初余额设置", BtnOpening_Click, false));
            bar.Controls.Add(MakeActionButton("btnManageCategories", "分类管理", BtnCategories_Click, false));
            bar.Controls.Add(MakeActionButton("btnExportTransactionsExcel", "导出收支Excel", BtnExportExcel_Click, false));
            bar.Controls.Add(MakeActionButton("btnExportTransactionsWord", "导出收支Word", BtnExportWord_Click, false));
            bar.Controls.Add(MakeActionButton("btnRefreshFunds", "刷新", BtnRefresh_Click, false));
            return bar;
        }

        private Control BuildTransactionGrid()
        {
            _gridTx = new DataGridView();
            _gridTx.Name = "dgvFundTransactions";
            _gridTx.Dock = DockStyle.Fill;
            _gridTx.Margin = new Padding(2, 4, 2, 4);
            Theme.StyleGrid(_gridTx);
            _gridTx.ClipboardCopyMode = DataGridViewClipboardCopyMode.EnableAlwaysIncludeHeaderText;
            _gridTx.Columns.Add(MakeTextColumn("BizDate", "日期", 78F, DataGridViewContentAlignment.MiddleCenter, 78));
            _gridTx.Columns.Add(MakeTextColumn("FundType", "账别", 56F, DataGridViewContentAlignment.MiddleCenter, 58));
            _gridTx.Columns.Add(MakeTextColumn("DirectionText", "收支方向", 58F, DataGridViewContentAlignment.MiddleCenter, 60));
            _gridTx.Columns.Add(MakeTextColumn("CategoryName", "分类", 74F, DataGridViewContentAlignment.MiddleLeft, 74));
            _gridTx.Columns.Add(MakeTextColumn("Summary", "摘要", 150F, DataGridViewContentAlignment.MiddleLeft, 110));
            DataGridViewTextBoxColumn cIncome = MakeTextColumn("Income", "收入(元)", 68F, DataGridViewContentAlignment.MiddleRight, 72);
            _gridTx.Columns.Add(cIncome);
            _colTxIncome = cIncome.Index;
            DataGridViewTextBoxColumn cExpense = MakeTextColumn("Expense", "支出(元)", 68F, DataGridViewContentAlignment.MiddleRight, 72);
            _gridTx.Columns.Add(cExpense);
            _colTxExpense = cExpense.Index;
            _gridTx.Columns.Add(MakeTextColumn("VoucherNo", "凭证号", 68F, DataGridViewContentAlignment.MiddleLeft, 70));
            _gridTx.Columns.Add(MakeTextColumn("HandlerName", "经办人", 56F, DataGridViewContentAlignment.MiddleLeft, 58));
            _gridTx.Columns.Add(MakeTextColumn("ApproverName", "审批人", 56F, DataGridViewContentAlignment.MiddleLeft, 58));
            _gridTx.Columns.Add(MakeTextColumn("PayMethod", "支付方式", 62F, DataGridViewContentAlignment.MiddleCenter, 68));
            _gridTx.Columns.Add(MakeTextColumn("VoucherCount", "凭证张数", 50F, DataGridViewContentAlignment.MiddleCenter, 56));
            _gridTx.Columns.Add(MakeTextColumn("ActivityTitle", "关联活动", 96F, DataGridViewContentAlignment.MiddleLeft, 96));
            _gridTx.Columns.Add(MakeTextColumn("Remark", "备注", 90F, DataGridViewContentAlignment.MiddleLeft, 80));
            return _gridTx;
        }

        private Control BuildTransactionTotalsLabel()
        {
            _lblTxTotals = new Label();
            _lblTxTotals.Name = "lblTxTotals";
            _lblTxTotals.Dock = DockStyle.Fill;
            _lblTxTotals.TextAlign = ContentAlignment.MiddleLeft;
            _lblTxTotals.Font = Theme.BaseFont;
            _lblTxTotals.ForeColor = Theme.TextMain;
            _lblTxTotals.BackColor = Theme.WindowBack;
            _lblTxTotals.Padding = new Padding(6, 0, 0, 0);
            _lblTxTotals.Margin = new Padding(0, 2, 0, 0);
            _lblTxTotals.Text = "共 0 笔，收入合计 0.00 元，支出合计 0.00 元，净额 0.00 元";
            return _lblTxTotals;
        }

        // ------------------------------------------------------------------ 子 Tab 2：收支分类汇总

        private NumericUpDown MakeYearNumeric(string name)
        {
            NumericUpDown n = new NumericUpDown();
            n.Name = name;
            n.Minimum = YearMin;
            n.Maximum = YearMax;
            int y = DateTime.Today.Year;
            if (y < YearMin) y = YearMin;
            if (y > YearMax) y = YearMax;
            n.Value = y;
            n.Width = 72;
            n.Font = Theme.BaseFont;
            n.TextAlign = HorizontalAlignment.Center;
            n.Margin = new Padding(0, 5, 6, 0);
            return n;
        }

        private Control BuildCategorySummaryTab()
        {
            TableLayoutPanel lay = new TableLayoutPanel();
            lay.Name = "fundCategorySummaryLayout";
            lay.Dock = DockStyle.Fill;
            lay.ColumnCount = 1;
            lay.RowCount = 6;
            lay.BackColor = Theme.WindowBack;
            lay.Margin = new Padding(0);
            lay.Padding = new Padding(0);
            lay.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lay.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lay.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));
            lay.RowStyles.Add(new RowStyle(SizeType.Absolute, 30F));

            FlowLayoutPanel bar = new FlowLayoutPanel();
            bar.Name = "fundCategorySummaryBar";
            bar.Dock = DockStyle.Fill;
            bar.AutoSize = true;
            bar.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            bar.WrapContents = true;
            bar.BackColor = Theme.WindowBack;
            bar.Padding = new Padding(4, 4, 4, 2);
            bar.Margin = new Padding(0);

            bar.Controls.Add(MakeInlineLabel("年份：", 8, false));
            _numCatYear = MakeYearNumeric("numCategoryYear");
            bar.Controls.Add(_numCatYear);
            _chkCatAllYears = new CheckBox();
            _chkCatAllYears.Name = "chkCategoryAllYears";
            _chkCatAllYears.Text = "全部年度";
            _chkCatAllYears.AutoSize = true;
            _chkCatAllYears.Checked = false;
            _chkCatAllYears.Font = Theme.BaseFont;
            _chkCatAllYears.ForeColor = Theme.TextMain;
            _chkCatAllYears.BackColor = Theme.WindowBack;
            _chkCatAllYears.UseVisualStyleBackColor = true;
            _chkCatAllYears.Margin = new Padding(8, 7, 14, 0);
            _chkCatAllYears.Cursor = Cursors.Hand;
            bar.Controls.Add(_chkCatAllYears);
            bar.Controls.Add(MakeActionButton("btnExportCategoryExcel", "导出分类汇总Excel", BtnExportCategoryExcel_Click, false));
            lay.Controls.Add(bar, 0, 0);

            Label titleIncome = Theme.SectionTitle("收入分类汇总");
            titleIncome.Margin = new Padding(4, 8, 4, 2);
            lay.Controls.Add(titleIncome, 0, 1);
            _gridCatIncome = MakeCategoryGrid("dgvCategoryIncome", "占收入比例");
            lay.Controls.Add(_gridCatIncome, 0, 2);

            Label titleExpense = Theme.SectionTitle("支出分类汇总");
            titleExpense.Margin = new Padding(4, 10, 4, 2);
            lay.Controls.Add(titleExpense, 0, 3);
            _gridCatExpense = MakeCategoryGrid("dgvCategoryExpense", "占支出比例");
            lay.Controls.Add(_gridCatExpense, 0, 4);

            _lblCatSummary = new Label();
            _lblCatSummary.Name = "lblCategorySummary";
            _lblCatSummary.Dock = DockStyle.Fill;
            _lblCatSummary.TextAlign = ContentAlignment.MiddleLeft;
            _lblCatSummary.Font = Theme.BaseFont;
            _lblCatSummary.ForeColor = Theme.TextMain;
            _lblCatSummary.BackColor = Theme.WindowBack;
            _lblCatSummary.Padding = new Padding(6, 0, 0, 0);
            _lblCatSummary.Margin = new Padding(0, 2, 0, 0);
            _lblCatSummary.Text = "";
            lay.Controls.Add(_lblCatSummary, 0, 5);
            return lay;
        }

        private static DataGridView MakeCategoryGrid(string name, string percentHeader)
        {
            DataGridView g = new DataGridView();
            g.Name = name;
            g.Dock = DockStyle.Fill;
            g.Margin = new Padding(2, 2, 2, 6);
            Theme.StyleGrid(g);
            g.ClipboardCopyMode = DataGridViewClipboardCopyMode.EnableAlwaysIncludeHeaderText;
            g.Columns.Add(MakeTextColumn("CategoryName", "分类", 46F, DataGridViewContentAlignment.MiddleLeft, 120));
            g.Columns.Add(MakeTextColumn("Count", "笔数", 14F, DataGridViewContentAlignment.MiddleRight, 64));
            g.Columns.Add(MakeTextColumn("Amount", "金额(元)", 24F, DataGridViewContentAlignment.MiddleRight, 110));
            g.Columns.Add(MakeTextColumn("Percent", percentHeader, 18F, DataGridViewContentAlignment.MiddleRight, 96));
            return g;
        }

        // ------------------------------------------------------------------ 子 Tab 3：历年结余与当年结余

        private Control BuildYearlyBalanceTab()
        {
            TableLayoutPanel lay = new TableLayoutPanel();
            lay.Name = "fundYearlyBalanceLayout";
            lay.Dock = DockStyle.Fill;
            lay.ColumnCount = 1;
            lay.RowCount = 6;
            lay.BackColor = Theme.WindowBack;
            lay.Margin = new Padding(0);
            lay.Padding = new Padding(0);
            lay.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lay.RowStyles.Add(new RowStyle(SizeType.Absolute, 56F));
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lay.RowStyles.Add(new RowStyle(SizeType.Absolute, 200F));
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lay.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            FlowLayoutPanel toolbar = new FlowLayoutPanel();
            toolbar.Name = "fundBalanceToolbar";
            toolbar.Dock = DockStyle.Fill;
            toolbar.AutoSize = true;
            toolbar.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            toolbar.WrapContents = true;
            toolbar.BackColor = Theme.WindowBack;
            toolbar.Padding = new Padding(4, 4, 4, 2);
            toolbar.Margin = new Padding(0);
            toolbar.Controls.Add(MakeInlineLabel("选定年度：", 8, false));
            _numBalanceYear = MakeYearNumeric("numBalanceYear");
            toolbar.Controls.Add(_numBalanceYear);
            toolbar.Controls.Add(MakeActionButton("btnExportYearlyExcel", "导出结余汇总与逐年Excel", BtnExportYearlyExcel_Click, false));
            toolbar.Controls.Add(MakeActionButton("btnExportBalanceWord", "导出结余Word", BtnExportBalanceWord_Click, false));
            lay.Controls.Add(toolbar, 0, 0);

            Label info = new Label();
            info.Name = "lblBalanceCaliber";
            info.Dock = DockStyle.Fill;
            info.AutoSize = false;
            info.TextAlign = ContentAlignment.MiddleLeft;
            info.Font = Theme.BaseFont;
            info.ForeColor = Theme.WarnFg;
            info.BackColor = Theme.WarnBg;
            info.Padding = new Padding(10, 4, 10, 4);
            info.Margin = new Padding(2, 4, 2, 4);
            info.Text = "口径说明：历年结余=年初滚存结转（期初+以前年度累计收支净额）；当年净结余=当年收入−当年支出；年末累计结余=历年结余+当年净结余。按各账别独立期初与收支计算。";
            lay.Controls.Add(info, 0, 1);

            Label titleA = Theme.SectionTitle("选定年度结余汇总");
            titleA.Margin = new Padding(4, 8, 4, 2);
            lay.Controls.Add(titleA, 0, 2);

            lay.Controls.Add(BuildBalanceTable(), 0, 3);

            FlowLayoutPanel scopeBar = new FlowLayoutPanel();
            scopeBar.Name = "fundYearlyScopeBar";
            scopeBar.Dock = DockStyle.Fill;
            scopeBar.AutoSize = true;
            scopeBar.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            scopeBar.WrapContents = true;
            scopeBar.BackColor = Theme.WindowBack;
            scopeBar.Padding = new Padding(4, 3, 4, 2);
            scopeBar.Margin = new Padding(0);

            _lblYearlyTitle = new Label();
            _lblYearlyTitle.Name = "lblYearlyTitle";
            _lblYearlyTitle.AutoSize = true;
            _lblYearlyTitle.Text = "逐年结余一览（两账合并口径）";
            _lblYearlyTitle.Font = _boldFont;
            _lblYearlyTitle.ForeColor = Theme.TextMain;
            _lblYearlyTitle.BackColor = Theme.WindowBack;
            _lblYearlyTitle.Margin = new Padding(0, 8, 18, 0);
            scopeBar.Controls.Add(_lblYearlyTitle);

            Label scopeLabel = MakeInlineLabel("逐年表口径：", 8, false);
            scopeLabel.Margin = new Padding(0, 8, 2, 0);
            scopeBar.Controls.Add(scopeLabel);
            _rbBalanceAll = MakeRadio("rbYearlyAll", "两账合并", true);
            _rbBalanceJG = MakeRadio("rbYearlyJG", "仅党建经费", false);
            _rbBalanceDF = MakeRadio("rbYearlyDF", "仅党费", false);
            scopeBar.Controls.Add(_rbBalanceAll);
            scopeBar.Controls.Add(_rbBalanceJG);
            scopeBar.Controls.Add(_rbBalanceDF);
            lay.Controls.Add(scopeBar, 0, 4);

            _gridYearly = new DataGridView();
            _gridYearly.Name = "dgvYearlyBalance";
            _gridYearly.Dock = DockStyle.Fill;
            _gridYearly.Margin = new Padding(2, 2, 2, 2);
            Theme.StyleGrid(_gridYearly);
            _gridYearly.Columns.Add(MakeTextColumn("Year", "年份", 42F, DataGridViewContentAlignment.MiddleCenter, 56));
            _gridYearly.Columns.Add(MakeTextColumn("CarryIn", "年初结余(历年滚存)", 90F, DataGridViewContentAlignment.MiddleRight, 110, "0.00"));
            _gridYearly.Columns.Add(MakeTextColumn("YearIncome", "当年收入", 78F, DataGridViewContentAlignment.MiddleRight, 96, "0.00"));
            _gridYearly.Columns.Add(MakeTextColumn("YearExpense", "当年支出", 78F, DataGridViewContentAlignment.MiddleRight, 96, "0.00"));
            _gridYearly.Columns.Add(MakeTextColumn("YearNet", "当年净结余", 78F, DataGridViewContentAlignment.MiddleRight, 96, "0.00"));
            _gridYearly.Columns.Add(MakeTextColumn("YearEndTotal", "年末累计结余", 90F, DataGridViewContentAlignment.MiddleRight, 104, "0.00"));
            lay.Controls.Add(_gridYearly, 0, 5);
            return lay;
        }

        private Control BuildBalanceTable()
        {
            TableLayoutPanel t = new TableLayoutPanel();
            t.Name = "balanceIndicatorsTable";
            t.Dock = DockStyle.Fill;
            t.BackColor = Color.FromArgb(214, 219, 224);
            t.Padding = new Padding(1);
            t.Margin = new Padding(2, 2, 2, 6);
            t.ColumnCount = 4;
            t.RowCount = 6;
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 36F));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 21.33F));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 21.33F));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 21.34F));
            t.RowStyles.Add(new RowStyle(SizeType.Absolute, 30F));
            for (int r = 1; r <= 5; r++) t.RowStyles.Add(new RowStyle(SizeType.Percent, 20F));

            string[] headers = new string[] { "指标", "党建经费", "党费", "两账合并" };
            for (int c = 0; c < 4; c++)
            {
                Label lbl = MakeTableCell(headers[c], c == 0 ? ContentAlignment.MiddleLeft : ContentAlignment.MiddleRight, _boldFont, Theme.MutedBg);
                t.Controls.Add(WrapCell(lbl), c, 0);
            }

            string[] rowTitles = new string[]
            {
                "历年结余（年初滚存结转）",
                "当年收入",
                "当年支出",
                "当年净结余（收入−支出）",
                "年末累计结余（历年结余+当年净结余）"
            };
            _balanceCells = new Label[5, 3];
            for (int r = 0; r < 5; r++)
            {
                bool highlight = r == 4;
                Color bg = highlight ? Theme.WarnBg : Color.White;
                Font f = highlight ? _boldFont : Theme.BaseFont;
                Label rowHead = MakeTableCell(rowTitles[r], ContentAlignment.MiddleLeft, f, bg);
                rowHead.Name = "lblBalanceIndicator" + r;
                t.Controls.Add(WrapCell(rowHead), 0, r + 1);
                for (int c = 0; c < 3; c++)
                {
                    Label v = MakeTableCell("0.00", ContentAlignment.MiddleRight, f, bg);
                    v.Name = "lblBalanceValue_" + r + "_" + c;
                    _balanceCells[r, c] = v;
                    t.Controls.Add(WrapCell(v), c + 1, r + 1);
                }
            }
            return t;
        }

        private static Label MakeTableCell(string text, ContentAlignment align, Font font, Color back)
        {
            Label l = new Label();
            l.Text = text;
            l.Dock = DockStyle.Fill;
            l.TextAlign = align;
            l.BackColor = back;
            l.ForeColor = Theme.TextMain;
            l.Font = font;
            l.Padding = new Padding(10, 0, 10, 0);
            l.AutoEllipsis = true;
            l.Margin = new Padding(0);
            return l;
        }

        private static Panel WrapCell(Label label)
        {
            Panel p = new Panel();
            p.Dock = DockStyle.Fill;
            p.Margin = new Padding(0, 0, 1, 1);
            p.Padding = new Padding(0);
            p.BackColor = label.BackColor;
            p.Controls.Add(label);
            return p;
        }

        // ================================================================== 事件挂接

        private void HookSharedEvents()
        {
            _rbViewJG.CheckedChanged += ViewRadio_CheckedChanged;
            _rbViewDF.CheckedChanged += ViewRadio_CheckedChanged;
            _rbViewAll.CheckedChanged += ViewRadio_CheckedChanged;

            _tabs.SelectedIndexChanged += Tabs_SelectedIndexChanged;

            _chkUnlimited.CheckedChanged += ChkUnlimited_CheckedChanged;
            _dtpFrom.ValueChanged += DateFilter_Changed;
            _dtpTo.ValueChanged += DateFilter_Changed;
            _cboDirectionFilter.SelectedIndexChanged += TransactionFilter_Changed;
            _cboCategoryFilter.SelectedIndexChanged += TransactionFilter_Changed;
            _txtKeyword.TextChanged += TransactionFilter_Changed;
            _gridTx.CellFormatting += GridTx_CellFormatting;
            _gridTx.CellDoubleClick += GridTx_CellDoubleClick;

            _numCatYear.ValueChanged += CategorySummaryFilter_Changed;
            _chkCatAllYears.CheckedChanged += ChkCatAllYears_CheckedChanged;

            _numBalanceYear.ValueChanged += BalanceYearFilter_Changed;
            _rbBalanceAll.CheckedChanged += BalanceScope_CheckedChanged;
            _rbBalanceJG.CheckedChanged += BalanceScope_CheckedChanged;
            _rbBalanceDF.CheckedChanged += BalanceScope_CheckedChanged;
        }

        // ================================================================== 加载调度

        private void EnsureTabLoadedSafely(int index)
        {
            if (_disposed || _tabs == null) return;
            if (_tabs.TabPages.Count == 0) return;
            // TabControl 的句柄尚未创建时 SelectedIndex 仍为 -1，此处回退到第一个子页，避免首次进入时明细列表不加载。
            if (index < 0 || index >= _tabs.TabPages.Count) index = 0;
            if (_tabs.SelectedIndex != index)
            {
                bool prev = _suppressEvents;
                _suppressEvents = true;
                try { _tabs.SelectedIndex = index; }
                finally { _suppressEvents = prev; }
            }
            bool need;
            if (index == TabTransactions) need = _needLoadTransactions;
            else if (index == TabCategorySummary) need = _needLoadCategorySummary;
            else need = _needLoadYearlyBalance;
            if (!need) return;
            LoadTab(index);
        }

        private void LoadTab(int index)
        {
            if (index == TabTransactions) LoadTransactions(_pendingSelectTransactionId);
            else if (index == TabCategorySummary) LoadCategorySummary();
            else if (index == TabYearlyBalance) LoadYearlyBalance();
        }

        private void Tabs_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_initializing || _disposed || _suppressEvents) return;
            try
            {
                EnsureTabLoadedSafely(_tabs.SelectedIndex);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载经费子页失败");
                Alert("加载失败：" + ex.Message);
            }
        }

        private void ReloadAllSafely()
        {
            if (_disposed || _tabs == null) return;
            try
            {
                _pendingSelectTransactionId = null;
                _needLoadTransactions = true;
                _needLoadCategorySummary = true;
                _needLoadYearlyBalance = true;
                RefreshCards();
                EnsureTabLoadedSafely(_tabs.SelectedIndex);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "刷新经费数据失败");
                Alert("刷新失败：" + ex.Message);
            }
        }

        private void ReloadTransactionsSafely(long? selectId)
        {
            if (_disposed) return;
            try
            {
                LoadTransactions(selectId);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载收支明细失败");
                Alert("加载收支明细失败：" + ex.Message);
            }
        }

        // ================================================================== 顶部账别视图与结余卡片

        private void ViewRadio_CheckedChanged(object sender, EventArgs e)
        {
            RadioButton rb = sender as RadioButton;
            if (rb == null || !rb.Checked || _initializing || _suppressEvents || _disposed) return;
            string newFund;
            if (ReferenceEquals(rb, _rbViewDF)) newFund = FundTypes.DF;
            else if (ReferenceEquals(rb, _rbViewAll)) newFund = null;
            else newFund = FundTypes.JG;
            if (newFund == _viewFundType) return;
            _viewFundType = newFund;
            _pendingSelectTransactionId = null;
            _needLoadTransactions = true;
            _needLoadCategorySummary = true;
            _needLoadYearlyBalance = true;
            try
            {
                RefreshCards();
                EnsureTabLoadedSafely(_tabs.SelectedIndex);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "切换账别视图失败");
                Alert("切换账别视图失败：" + ex.Message);
            }
        }

        private void RefreshCards()
        {
            if (_cardValues == null || _cardTitles == null || _cardSubs == null) return;
            if (_cardValues[0] == null) return;

            FundAccountSummary jg = _fundService.GetAccountSummary(FundTypes.JG);
            FundAccountSummary df = _fundService.GetAccountSummary(FundTypes.DF);
            if (jg == null) jg = new FundAccountSummary();
            if (df == null) df = new FundAccountSummary();

            if (_viewFundType == FundTypes.JG)
            {
                SetCard(0, "期初结转（元）", jg.Opening, "全账口径 · 不随筛选变化");
                SetCard(1, "累计收入（元）", jg.TotalIncome, "党建经费全部收入流水合计");
                SetCard(2, "累计支出（元）", jg.TotalExpense, "党建经费全部支出流水合计");
                SetCard(3, "当前账面结余（元）", jg.Balance, "期初 + 累计收入 − 累计支出");
            }
            else if (_viewFundType == FundTypes.DF)
            {
                SetCard(0, "期初结转（元）", df.Opening, "全账口径 · 不随筛选变化");
                SetCard(1, "累计收入（元）", df.TotalIncome, "党费全部收入流水合计");
                SetCard(2, "累计支出（元）", df.TotalExpense, "党费全部支出流水合计");
                SetCard(3, "当前账面结余（元）", df.Balance, "期初 + 累计收入 − 累计支出");
            }
            else
            {
                SetCard(0, "党建经费结余（元）", jg.Balance, "全账口径：党建经费全部流水");
                SetCard(1, "党费结余（元）", df.Balance, "全账口径：党费全部流水");
                SetCard(2, "两账合计结余（元）", jg.Balance + df.Balance, "党建经费结余 + 党费结余");
                SetCard(3, "两账合计收入（元）", jg.TotalIncome + df.TotalIncome, "党建经费 + 党费累计收入");
            }
        }

        private void SetCard(int index, string title, decimal value, string sub)
        {
            _cardTitles[index].Text = title;
            _cardValues[index].Text = MoneyHelper.FormatMoney2(value);
            _cardValues[index].ForeColor = value < 0m ? Theme.AlertFg : Theme.Primary;
            _cardSubs[index].Text = sub;
        }

        // ================================================================== 子 Tab 1：收支明细

        private bool TryGetTransactionFilterRange(out DateTime? from, out DateTime? to)
        {
            from = null;
            to = null;
            if (_chkUnlimited != null && _chkUnlimited.Checked) return true;
            DateTime f = _dtpFrom.Value.Date;
            DateTime t = _dtpTo.Value.Date;
            if (f > t) return false;
            from = f;
            to = t;
            return true;
        }

        private string GetSelectedDirectionFilter()
        {
            if (_cboDirectionFilter == null) return null;
            if (_cboDirectionFilter.SelectedIndex == 1) return FundDirections.In;
            if (_cboDirectionFilter.SelectedIndex == 2) return FundDirections.Out;
            return null;
        }

        private string GetKeywordFilter()
        {
            if (_txtKeyword == null) return null;
            string kw = (_txtKeyword.Text ?? "").Trim();
            return kw.Length == 0 ? null : kw;
        }

        private long? GetSelectedFilterCategoryId()
        {
            if (_cboCategoryFilter == null) return null;
            int idx = _cboCategoryFilter.SelectedIndex;
            if (idx > 0 && _filterCategoryOptions != null && idx < _filterCategoryOptions.Count)
            {
                FundCategory c = _filterCategoryOptions[idx];
                if (c != null) return c.Id;
            }
            return null;
        }

        private void LoadTransactions(long? preferredSelectionId)
        {
            _needLoadTransactions = true;
            long? keepId = preferredSelectionId ?? _pendingSelectTransactionId ?? SelectedTransactionId();
            _pendingSelectTransactionId = null;

            // 刷新分类下拉：当前账别全部启用+停用分类（历史流水可能引用停用分类），按 Id 保持原选择。
            long? prevCatId = GetSelectedFilterCategoryId();
            _filterCategoryLoading = true;
            try
            {
                _cboCategoryFilter.BeginUpdate();
                try
                {
                    _cboCategoryFilter.Items.Clear();
                    _filterCategoryOptions.Clear();
                    _cboCategoryFilter.Items.Add("全部分类");
                    _filterCategoryOptions.Add(null);
                    List<FundCategory> cats = _fundService.GetCategories(_viewFundType, null, false);
                    int selected = 0;
                    if (cats != null)
                    {
                        for (int i = 0; i < cats.Count; i++)
                        {
                            FundCategory c = cats[i];
                            if (c == null) continue;
                            string suffix = _viewFundType == null ? ((c.FundType ?? "") + "·" + (c.DirectionText ?? "")) : (c.DirectionText ?? "");
                            _cboCategoryFilter.Items.Add((c.Name ?? "") + "（" + suffix + "）");
                            _filterCategoryOptions.Add(c);
                            if (prevCatId.HasValue && c.Id == prevCatId.Value) selected = _filterCategoryOptions.Count - 1;
                        }
                    }
                    _cboCategoryFilter.SelectedIndex = selected;
                }
                finally
                {
                    _cboCategoryFilter.EndUpdate();
                }
            }
            finally
            {
                _filterCategoryLoading = false;
            }

            DateTime? from = null;
            DateTime? to = null;
            if (!TryGetTransactionFilterRange(out from, out to))
            {
                _txList = new List<FundTransaction>();
                _gridTx.Rows.Clear();
                _gridTx.ClearSelection();
                _lblTxTotals.Text = "日期范围无效：起始日期不能晚于截止日期，请调整日期筛选（或勾选「不限日期」）。";
                _lblTxTotals.ForeColor = Theme.AlertFg;
                _needLoadTransactions = false;
                return;
            }

            string direction = GetSelectedDirectionFilter();
            long? categoryId = GetSelectedFilterCategoryId();
            string keyword = GetKeywordFilter();
            List<FundTransaction> list = _fundService.GetTransactions(_viewFundType, from, to, direction, categoryId, keyword, false);
            if (list == null) list = new List<FundTransaction>();
            _txList = list;

            _gridTx.SuspendLayout();
            try
            {
                _gridTx.Rows.Clear();
                decimal inSum = 0m;
                decimal outSum = 0m;
                int filled = 0;
                for (int i = 0; i < list.Count; i++)
                {
                    FundTransaction t = list[i];
                    if (t == null) continue;
                    bool isIn = t.Direction == FundDirections.In;
                    bool isOut = t.Direction == FundDirections.Out;
                    if (isIn) inSum += t.Amount;
                    else if (isOut) outSum += t.Amount;
                    string catName = string.IsNullOrEmpty(t.CategoryName) ? (t.CategoryNameSnapshot ?? "") : t.CategoryName;
                    string activityTitle = string.IsNullOrEmpty(t.ActivityTitle) ? "" : t.ActivityTitle;
                    object[] cells = new object[]
                    {
                        t.BizDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
                        t.FundType ?? "",
                        t.DirectionText ?? "",
                        catName,
                        t.Summary ?? "",
                        isIn ? MoneyHelper.FormatMoney2(t.Amount) : "",
                        isOut ? MoneyHelper.FormatMoney2(t.Amount) : "",
                        t.VoucherNo ?? "",
                        t.HandlerName ?? "",
                        t.ApproverName ?? "",
                        t.PayMethod ?? "",
                        t.VoucherCount.ToString(CultureInfo.InvariantCulture),
                        activityTitle,
                        t.Remark ?? ""
                    };
                    int rowIndex = _gridTx.Rows.Add(cells);
                    _gridTx.Rows[rowIndex].Tag = t;
                    filled++;
                }
                _lblTxTotals.ForeColor = Theme.TextMain;
                _lblTxTotals.Text = string.Format(CultureInfo.InvariantCulture, "共 {0} 笔，收入合计 {1} 元，支出合计 {2} 元，净额 {3} 元",
                    filled, MoneyHelper.FormatMoney2(inSum), MoneyHelper.FormatMoney2(outSum), MoneyHelper.FormatMoney2(inSum - outSum));
            }
            finally
            {
                _gridTx.ResumeLayout();
            }
            SelectTransactionRow(keepId);
            _needLoadTransactions = false;
        }

        private FundTransaction SelectedTransaction()
        {
            if (_gridTx == null) return null;
            if (_gridTx.SelectedRows != null && _gridTx.SelectedRows.Count > 0)
            {
                FundTransaction t = _gridTx.SelectedRows[0].Tag as FundTransaction;
                if (t != null) return t;
            }
            if (_gridTx.CurrentRow != null) return _gridTx.CurrentRow.Tag as FundTransaction;
            return null;
        }

        private long? SelectedTransactionId()
        {
            FundTransaction t = SelectedTransaction();
            return t != null ? (long?)t.Id : null;
        }

        private void SelectTransactionRow(long? id)
        {
            if (_gridTx == null) return;
            DataGridViewRow target = null;
            if (id.HasValue)
            {
                foreach (DataGridViewRow row in _gridTx.Rows)
                {
                    FundTransaction t = row.Tag as FundTransaction;
                    if (t != null && t.Id == id.Value)
                    {
                        target = row;
                        break;
                    }
                }
            }
            if (target == null && _gridTx.Rows.Count > 0) target = _gridTx.Rows[0];
            _gridTx.ClearSelection();
            if (target == null) return;
            target.Selected = true;
            try { _gridTx.CurrentCell = target.Cells[0]; }
            catch (InvalidOperationException) { }
            catch (ArgumentOutOfRangeException) { }
        }

        private void GridTx_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (_disposed || _gridTx == null) return;
            if (e.RowIndex < 0 || e.RowIndex >= _gridTx.Rows.Count) return;
            if (e.ColumnIndex < 0 || e.CellStyle == null) return;
            Theme.ResetGridColors(e);
            if (e.ColumnIndex != _colTxIncome && e.ColumnIndex != _colTxExpense) return;
            FundTransaction t = _gridTx.Rows[e.RowIndex].Tag as FundTransaction;
            if (t == null) return;
            if (e.ColumnIndex == _colTxIncome && t.Direction == FundDirections.In)
            {
                e.CellStyle.ForeColor = Theme.OkFg;
                e.CellStyle.SelectionForeColor = Theme.OkFg;
            }
            else if (e.ColumnIndex == _colTxExpense && t.Direction == FundDirections.Out)
            {
                e.CellStyle.ForeColor = Theme.AlertFg;
                e.CellStyle.SelectionForeColor = Theme.AlertFg;
            }
        }

        private void GridTx_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;
            EditSelectedSafely();
        }

        private void DateFilter_Changed(object sender, EventArgs e)
        {
            if (_initializing || _suppressEvents || _disposed) return;
            if (_needLoadTransactions) return;
            ReloadTransactionsSafely(null);
        }

        private void ChkUnlimited_CheckedChanged(object sender, EventArgs e)
        {
            if (_dtpFrom != null) _dtpFrom.Enabled = !_chkUnlimited.Checked;
            if (_dtpTo != null) _dtpTo.Enabled = !_chkUnlimited.Checked;
            if (_initializing || _suppressEvents || _disposed) return;
            if (_needLoadTransactions) return;
            ReloadTransactionsSafely(null);
        }

        private void TransactionFilter_Changed(object sender, EventArgs e)
        {
            if (_initializing || _suppressEvents || _filterCategoryLoading || _disposed) return;
            if (_needLoadTransactions) return;
            ReloadTransactionsSafely(null);
        }

        private void BtnClearFilters_Click(object sender, EventArgs e)
        {
            if (_disposed) return;
            _suppressEvents = true;
            try
            {
                _chkUnlimited.Checked = true;
                _cboDirectionFilter.SelectedIndex = 0;
                if (_cboCategoryFilter.Items.Count > 0) _cboCategoryFilter.SelectedIndex = 0;
                _txtKeyword.Text = "";
                DateTime today = DateTime.Today;
                int year = today.Year;
                if (year < YearMin) year = YearMin;
                if (year > YearMax) year = YearMax;
                _dtpFrom.Value = new DateTime(year, 1, 1);
                _dtpTo.Value = today;
            }
            finally
            {
                _suppressEvents = false;
            }
            _dtpFrom.Enabled = !_chkUnlimited.Checked;
            _dtpTo.Enabled = !_chkUnlimited.Checked;
            ReloadTransactionsSafely(null);
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            ReloadAllSafely();
        }

        private void AfterTransactionSaved(FundTransaction saved)
        {
            if (_disposed || saved == null) return;
            long savedId = saved.Id;
            _pendingSelectTransactionId = savedId > 0 ? (long?)savedId : null;
            _needLoadTransactions = true;
            _needLoadCategorySummary = true;
            _needLoadYearlyBalance = true;
            bool visible = false;
            try
            {
                RefreshCards();
                EnsureTabLoadedSafely(TabTransactions);
                if (savedId > 0)
                {
                    for (int i = 0; i < _txList.Count; i++)
                    {
                        FundTransaction t = _txList[i];
                        if (t != null && t.Id == savedId) { visible = true; break; }
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "保存后刷新经费数据失败");
                Alert("记录已保存，但刷新页面数据失败：" + ex.Message + "\r\n请点击「刷新」重试。");
                return;
            }
            if (savedId > 0 && !visible)
            {
                Toast("记录已保存，但当前筛选条件（账别/日期/方向/分类/关键字）下不显示该笔记录。", "保存成功");
            }
        }

        private void AfterTransactionDeleted()
        {
            _pendingSelectTransactionId = null;
            _needLoadTransactions = true;
            _needLoadCategorySummary = true;
            _needLoadYearlyBalance = true;
            RefreshCards();
            EnsureTabLoadedSafely(_tabs.SelectedIndex);
        }

        private void BtnAddIncome_Click(object sender, EventArgs e)
        {
            try { OpenAdd(FundDirections.In); }
            catch (Exception ex) { Logger.Error(ex, "打开新增收入对话框失败"); Alert("无法新增收入：" + ex.Message); }
        }

        private void BtnAddExpense_Click(object sender, EventArgs e)
        {
            try { OpenAdd(FundDirections.Out); }
            catch (Exception ex) { Logger.Error(ex, "打开新增支出对话框失败"); Alert("无法新增支出：" + ex.Message); }
        }

        private void OpenAdd(string direction)
        {
            string defaultFund = _viewFundType ?? FundTypes.JG;
            using (FundTransactionEditForm f = new FundTransactionEditForm(defaultFund, direction, null))
            {
                if (f.ShowDialog(this) == DialogResult.OK && f.SavedTransaction != null)
                {
                    AfterTransactionSaved(f.SavedTransaction);
                }
            }
        }

        private void BtnEdit_Click(object sender, EventArgs e)
        {
            EditSelectedSafely();
        }

        private void EditSelectedSafely()
        {
            if (_disposed) return;
            try
            {
                FundTransaction t = SelectedTransaction();
                if (t == null)
                {
                    Alert("请先在列表中选中一笔收支记录。");
                    return;
                }
                FundTransaction fresh = _fundService.GetTransaction(t.Id);
                if (fresh == null)
                {
                    Alert("该记录不存在或已被删除，列表将刷新。");
                    ReloadAllSafely();
                    return;
                }
                using (FundTransactionEditForm f = new FundTransactionEditForm(fresh.FundType, fresh.Direction, fresh))
                {
                    if (f.ShowDialog(this) == DialogResult.OK && f.SavedTransaction != null)
                    {
                        AfterTransactionSaved(f.SavedTransaction);
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "编辑经费流水失败");
                Alert("编辑失败：" + ex.Message);
            }
        }

        private void BtnDelete_Click(object sender, EventArgs e)
        {
            if (_disposed) return;
            try
            {
                FundTransaction t = SelectedTransaction();
                if (t == null)
                {
                    Alert("请先在列表中选中要删除的收支记录。");
                    return;
                }
                string message = "确定要删除这笔收支记录吗？\r\n\r\n" +
                                 "日期：" + t.BizDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) + "\r\n" +
                                 "账别：" + (t.FundType ?? "") + "　收支方向：" + (t.DirectionText ?? "") + "\r\n" +
                                 "摘要：" + (t.Summary ?? "") + "\r\n" +
                                 "金额：" + MoneyHelper.FormatMoney2(t.Amount) + " 元\r\n\r\n" +
                                 "删除后该账别结余将重新计算，且无法撤销。";
                DialogResult r = MessageBox.Show(FindForm(), message, "确认删除", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
                if (r != DialogResult.Yes) return;
                _fundService.DeleteTransaction(t.Id);
                AfterTransactionDeleted();
                Toast("已删除该笔收支记录。", "删除成功");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "删除经费流水失败");
                Alert("删除失败：" + ex.Message);
            }
        }

        private void BtnOpening_Click(object sender, EventArgs e)
        {
            if (_disposed) return;
            try
            {
                using (OpeningBalanceEditForm f = new OpeningBalanceEditForm())
                {
                    if (f.ShowDialog(this) == DialogResult.OK)
                    {
                        _pendingSelectTransactionId = SelectedTransactionId();
                        _needLoadTransactions = true;
                        _needLoadCategorySummary = true;
                        _needLoadYearlyBalance = true;
                        RefreshCards();
                        EnsureTabLoadedSafely(_tabs.SelectedIndex);
                        Toast("期初余额已保存：党建经费 " + MoneyHelper.FormatMoney2(f.OpeningJG) + " 元，党费 " + MoneyHelper.FormatMoney2(f.OpeningDF) + " 元。", "保存成功");
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "设置期初余额失败");
                Alert("设置期初余额失败：" + ex.Message);
            }
        }

        private void BtnCategories_Click(object sender, EventArgs e)
        {
            if (_disposed) return;
            try
            {
                using (CategoryManageForm f = new CategoryManageForm(0, _viewFundType))
                {
                    f.ShowDialog(this);
                }
                // 分类可能已被改名、启停、增删：重新加载当前子 Tab，保留当前选中的流水。
                _pendingSelectTransactionId = SelectedTransactionId();
                _needLoadTransactions = true;
                _needLoadCategorySummary = true;
                _needLoadYearlyBalance = true;
                RefreshCards();
                EnsureTabLoadedSafely(_tabs.SelectedIndex);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "打开分类管理失败");
                Alert("分类管理出现错误：" + ex.Message);
            }
        }

        // ================================================================== 子 Tab 2：收支分类汇总

        private int? GetCategorySummaryYear()
        {
            if (_chkCatAllYears != null && _chkCatAllYears.Checked) return null;
            if (_numCatYear == null) return null;
            return (int)_numCatYear.Value;
        }

        private void LoadCategorySummary()
        {
            _needLoadCategorySummary = true;
            int? year = GetCategorySummaryYear();
            DateTime? from = null;
            DateTime? to = null;
            if (year.HasValue)
            {
                from = new DateTime(year.Value, 1, 1);
                to = new DateTime(year.Value, 12, 31);
            }
            List<FundTransaction> list = _fundService.GetTransactions(_viewFundType, from, to, null, null, null, true);
            if (list == null) list = new List<FundTransaction>();

            Dictionary<long, string> currentNames = new Dictionary<long, string>();
            List<FundCategory> cats = _fundService.GetCategories(_viewFundType, null, false);
            if (cats != null)
            {
                for (int i = 0; i < cats.Count; i++)
                {
                    FundCategory c = cats[i];
                    if (c == null) continue;
                    if (!currentNames.ContainsKey(c.Id) && !string.IsNullOrEmpty(c.Name)) currentNames[c.Id] = c.Name;
                }
            }

            List<CategorySummaryItem> income = BuildCategorySummaryItems(list, FundDirections.In, currentNames);
            List<CategorySummaryItem> expense = BuildCategorySummaryItems(list, FundDirections.Out, currentNames);
            _catIncomeRows.Clear();
            _catIncomeRows.AddRange(income);
            _catExpenseRows.Clear();
            _catExpenseRows.AddRange(expense);
            FillCategoryGrid(_gridCatIncome, _catIncomeRows);
            FillCategoryGrid(_gridCatExpense, _catExpenseRows);

            int incCount = 0;
            decimal incAmount = 0m;
            int expCount = 0;
            decimal expAmount = 0m;
            for (int i = 0; i < income.Count; i++) { incCount += income[i].Count; incAmount += income[i].Amount; }
            for (int i = 0; i < expense.Count; i++) { expCount += expense[i].Count; expAmount += expense[i].Amount; }

            string scopeText = year.HasValue ? (year.Value.ToString("D4", CultureInfo.InvariantCulture) + " 年度") : "全部年度";
            string fundText = _viewFundType == null ? "全部账别" : _viewFundType;
            _lblCatSummary.ForeColor = Theme.TextMain;
            _lblCatSummary.Text = string.Format(CultureInfo.InvariantCulture,
                "统计范围：{0} · 账别：{1}　｜　收入共 {2} 笔，合计 {3} 元；支出共 {4} 笔，合计 {5} 元",
                scopeText, fundText, incCount, MoneyHelper.FormatMoney2(incAmount), expCount, MoneyHelper.FormatMoney2(expAmount));
            _needLoadCategorySummary = false;
        }

        private static List<CategorySummaryItem> BuildCategorySummaryItems(List<FundTransaction> list, string direction, Dictionary<long, string> currentNames)
        {
            Dictionary<long, CategorySummaryItem> map = new Dictionary<long, CategorySummaryItem>();
            decimal total = 0m;
            for (int i = 0; i < list.Count; i++)
            {
                FundTransaction t = list[i];
                if (t == null || t.Direction != direction) continue;
                CategorySummaryItem item;
                if (!map.TryGetValue(t.CategoryId, out item))
                {
                    item = new CategorySummaryItem();
                    item.CategoryId = t.CategoryId;
                    string currentName;
                    if (currentNames != null && currentNames.TryGetValue(t.CategoryId, out currentName) && !string.IsNullOrEmpty(currentName))
                    {
                        item.CategoryName = currentName;
                    }
                    else if (!string.IsNullOrEmpty(t.CategoryName))
                    {
                        item.CategoryName = t.CategoryName;
                    }
                    else if (!string.IsNullOrEmpty(t.CategoryNameSnapshot))
                    {
                        item.CategoryName = t.CategoryNameSnapshot;
                    }
                    else
                    {
                        item.CategoryName = "（未知分类）";
                    }
                    map[t.CategoryId] = item;
                }
                item.Count++;
                item.Amount += t.Amount;
                total += t.Amount;
            }
            List<CategorySummaryItem> rows = new List<CategorySummaryItem>(map.Values);
            for (int i = 0; i < rows.Count; i++)
            {
                rows[i].Percent = total > 0m ? rows[i].Amount / total : 0m;
            }
            rows.Sort(delegate(CategorySummaryItem a, CategorySummaryItem b)
            {
                int c = b.Amount.CompareTo(a.Amount);
                if (c != 0) return c;
                c = b.Count.CompareTo(a.Count);
                if (c != 0) return c;
                c = string.Compare(a.CategoryName ?? "", b.CategoryName ?? "", StringComparison.Ordinal);
                if (c != 0) return c;
                return a.CategoryId.CompareTo(b.CategoryId);
            });
            return rows;
        }

        private static string FormatPercent(decimal ratio)
        {
            return (ratio * 100m).ToString("0.00", CultureInfo.InvariantCulture) + "%";
        }

        private void FillCategoryGrid(DataGridView grid, List<CategorySummaryItem> rows)
        {
            if (grid == null) return;
            grid.SuspendLayout();
            try
            {
                grid.Rows.Clear();
                int totalCount = 0;
                decimal totalAmount = 0m;
                for (int i = 0; i < rows.Count; i++)
                {
                    CategorySummaryItem it = rows[i];
                    if (it == null) continue;
                    totalCount += it.Count;
                    totalAmount += it.Amount;
                    int idx = grid.Rows.Add(it.CategoryName ?? "", it.Count.ToString(CultureInfo.InvariantCulture),
                        MoneyHelper.FormatMoney2(it.Amount), FormatPercent(it.Percent));
                    grid.Rows[idx].Tag = it;
                }
                int tIdx = grid.Rows.Add("合计", totalCount.ToString(CultureInfo.InvariantCulture),
                    MoneyHelper.FormatMoney2(totalAmount), FormatPercent(totalAmount > 0m ? 1m : 0m));
                DataGridViewRow totalRow = grid.Rows[tIdx];
                totalRow.DefaultCellStyle.Font = _boldFont;
                totalRow.DefaultCellStyle.BackColor = Theme.MutedBg;
                totalRow.DefaultCellStyle.SelectionBackColor = Theme.MutedBg;
                totalRow.DefaultCellStyle.SelectionForeColor = Theme.TextMain;
            }
            finally
            {
                grid.ResumeLayout();
            }
        }

        private void CategorySummaryFilter_Changed(object sender, EventArgs e)
        {
            if (_initializing || _suppressEvents || _disposed) return;
            if (_needLoadCategorySummary) return;
            try
            {
                LoadCategorySummary();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载分类汇总失败");
                Alert("加载分类汇总失败：" + ex.Message);
            }
        }

        private void ChkCatAllYears_CheckedChanged(object sender, EventArgs e)
        {
            if (_numCatYear != null) _numCatYear.Enabled = !_chkCatAllYears.Checked;
            if (_initializing || _suppressEvents || _disposed) return;
            if (_needLoadCategorySummary) return;
            try
            {
                LoadCategorySummary();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载分类汇总失败");
                Alert("加载分类汇总失败：" + ex.Message);
            }
        }

        // ================================================================== 子 Tab 3：历年结余与当年结余

        private string GetYearlyScopeFundType()
        {
            if (_rbBalanceJG != null && _rbBalanceJG.Checked) return FundTypes.JG;
            if (_rbBalanceDF != null && _rbBalanceDF.Checked) return FundTypes.DF;
            return null;
        }

        private static string YearlyScopeText(string fundTypeOrNull)
        {
            if (fundTypeOrNull == FundTypes.JG) return "仅党建经费";
            if (fundTypeOrNull == FundTypes.DF) return "仅党费";
            return "两账合并";
        }

        private void LoadYearlyBalance()
        {
            _needLoadYearlyBalance = true;
            int year = _numBalanceYear != null ? (int)_numBalanceYear.Value : DateTime.Today.Year;

            FundBalanceIndicators jg = _fundService.BuildBalanceIndicators(FundTypes.JG, year);
            FundBalanceIndicators df = _fundService.BuildBalanceIndicators(FundTypes.DF, year);
            if (jg == null) jg = new FundBalanceIndicators();
            if (df == null) df = new FundBalanceIndicators();
            FundBalanceIndicators all = new FundBalanceIndicators();
            all.CarryIn = jg.CarryIn + df.CarryIn;
            all.YearIncome = jg.YearIncome + df.YearIncome;
            all.YearExpense = jg.YearExpense + df.YearExpense;
            all.YearNet = jg.YearNet + df.YearNet;
            all.YearEndTotal = jg.YearEndTotal + df.YearEndTotal;

            SetBalanceRow(0, jg.CarryIn, df.CarryIn, all.CarryIn);
            SetBalanceRow(1, jg.YearIncome, df.YearIncome, all.YearIncome);
            SetBalanceRow(2, jg.YearExpense, df.YearExpense, all.YearExpense);
            SetBalanceRow(3, jg.YearNet, df.YearNet, all.YearNet);
            SetBalanceRow(4, jg.YearEndTotal, df.YearEndTotal, all.YearEndTotal);

            string scope = GetYearlyScopeFundType();
            List<YearlyBalanceRow> rows = _fundService.BuildYearlyRows(scope);
            if (rows == null) rows = new List<YearlyBalanceRow>();
            _gridYearly.DataSource = null;
            _gridYearly.DataSource = rows;
            _lblYearlyTitle.Text = "逐年结余一览（" + YearlyScopeText(scope) + "口径）";
            _needLoadYearlyBalance = false;
        }

        private void SetBalanceRow(int row, decimal jg, decimal df, decimal all)
        {
            if (_balanceCells == null) return;
            SetBalanceCell(_balanceCells[row, 0], jg);
            SetBalanceCell(_balanceCells[row, 1], df);
            SetBalanceCell(_balanceCells[row, 2], all);
        }

        private static void SetBalanceCell(Label label, decimal value)
        {
            if (label == null) return;
            label.Text = MoneyHelper.FormatMoney2(value);
            label.ForeColor = value < 0m ? Theme.AlertFg : Theme.TextMain;
        }

        private void BalanceYearFilter_Changed(object sender, EventArgs e)
        {
            if (_initializing || _suppressEvents || _disposed) return;
            if (_needLoadYearlyBalance) return;
            try
            {
                LoadYearlyBalance();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载年度结余失败");
                Alert("加载年度结余失败：" + ex.Message);
            }
        }

        private void BalanceScope_CheckedChanged(object sender, EventArgs e)
        {
            RadioButton rb = sender as RadioButton;
            if (rb == null || !rb.Checked) return;
            if (_initializing || _suppressEvents || _disposed) return;
            if (_needLoadYearlyBalance) return;
            try
            {
                LoadYearlyBalance();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载逐年结余失败");
                Alert("加载逐年结余失败：" + ex.Message);
            }
        }

        // ================================================================== 导出

        private string AskSavePath(string title, string filter, string defaultFileName)
        {
            using (SaveFileDialog dlg = new SaveFileDialog())
            {
                dlg.Title = title;
                dlg.Filter = filter;
                dlg.OverwritePrompt = true;
                dlg.AddExtension = true;
                dlg.FileName = string.IsNullOrEmpty(defaultFileName) ? "导出" : defaultFileName;
                try
                {
                    if (!Directory.Exists(AppPaths.ExportDir)) Directory.CreateDirectory(AppPaths.ExportDir);
                    dlg.InitialDirectory = AppPaths.ExportDir;
                }
                catch (Exception ex)
                {
                    Logger.Error(ex, "准备导出目录失败");
                }
                if (dlg.ShowDialog(this) != DialogResult.OK) return null;
                return dlg.FileName;
            }
        }

        private void AfterExport(string path, string what)
        {
            if (_disposed) return;
            string shown = path ?? "";
            string message = what + "导出成功！\r\n\r\n文件位置：" + shown + "\r\n\r\n是否立即打开文件？";
            DialogResult r = MessageBox.Show(FindForm(), message, "导出成功", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
            if (r == DialogResult.Yes && !string.IsNullOrEmpty(shown))
            {
                try
                {
                    Process.Start(new ProcessStartInfo(shown) { UseShellExecute = true });
                }
                catch (Exception ex)
                {
                    Logger.Error(ex, "打开导出文件失败");
                    Alert("无法打开文件：" + ex.Message);
                }
            }
        }

        private void BtnExportExcel_Click(object sender, EventArgs e)
        {
            if (_disposed) return;
            try
            {
                DateTime? from;
                DateTime? to;
                if (!TryGetTransactionFilterRange(out from, out to))
                {
                    Alert("起始日期不能晚于截止日期，请先调整日期筛选。");
                    return;
                }
                string name = ExcelExportService.SuggestFundLedgerFileName(_viewFundType, from, to);
                string path = AskSavePath("导出收支明细 Excel", "Excel 工作簿 (*.xlsx)|*.xlsx", name);
                if (path == null) return;
                ExcelExportService svc = new ExcelExportService();
                string saved = svc.ExportFundLedgerExcel(path, _viewFundType, from, to);
                AfterExport(string.IsNullOrEmpty(saved) ? path : saved, "收支明细 Excel ");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "导出收支明细 Excel 失败");
                Alert("导出收支明细 Excel 失败：" + ex.Message);
            }
        }

        private void BtnExportWord_Click(object sender, EventArgs e)
        {
            if (_disposed) return;
            try
            {
                DateTime? from;
                DateTime? to;
                if (!TryGetTransactionFilterRange(out from, out to))
                {
                    Alert("起始日期不能晚于截止日期，请先调整日期筛选。");
                    return;
                }
                string direction = GetSelectedDirectionFilter();
                long? categoryId = GetSelectedFilterCategoryId();
                string keyword = GetKeywordFilter();
                string name = WordExportService.SuggestFundDetailFileName();
                string path = AskSavePath("导出收支明细 Word", "Word 文档 (*.docx)|*.docx", name);
                if (path == null) return;
                WordExportService svc = new WordExportService();
                string saved = svc.ExportFundDetailWord(_viewFundType, from, to, direction, categoryId, keyword, path);
                AfterExport(string.IsNullOrEmpty(saved) ? path : saved, "收支明细 Word ");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "导出收支明细 Word 失败");
                Alert("导出收支明细 Word 失败：" + ex.Message);
            }
        }

        private void BtnExportCategoryExcel_Click(object sender, EventArgs e)
        {
            if (_disposed) return;
            try
            {
                int? year = GetCategorySummaryYear();
                DateTime? from = null;
                DateTime? to = null;
                if (year.HasValue)
                {
                    from = new DateTime(year.Value, 1, 1);
                    to = new DateTime(year.Value, 12, 31);
                }
                string name = ExcelExportService.SuggestFundCategorySummaryFileName(_viewFundType, from, to);
                string path = AskSavePath("导出收支分类汇总 Excel", "Excel 工作簿 (*.xlsx)|*.xlsx", name);
                if (path == null) return;
                ExcelExportService svc = new ExcelExportService();
                string saved = svc.ExportFundCategorySummaryExcel(path, _viewFundType, from, to);
                AfterExport(string.IsNullOrEmpty(saved) ? path : saved, "收支分类汇总 Excel ");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "导出分类汇总 Excel 失败");
                Alert("导出分类汇总 Excel 失败：" + ex.Message);
            }
        }

        private void BtnExportYearlyExcel_Click(object sender, EventArgs e)
        {
            if (_disposed) return;
            try
            {
                int year = _numBalanceYear != null ? (int)_numBalanceYear.Value : DateTime.Today.Year;
                string name = ExcelExportService.SuggestFundYearlyFileName(year);
                string path = AskSavePath("导出结余汇总与逐年 Excel", "Excel 工作簿 (*.xlsx)|*.xlsx", name);
                if (path == null) return;
                ExcelExportService svc = new ExcelExportService();
                string saved = svc.ExportFundYearlyExcel(path, year);
                AfterExport(string.IsNullOrEmpty(saved) ? path : saved, "结余汇总与逐年 Excel ");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "导出结余汇总与逐年 Excel 失败");
                Alert("导出结余汇总与逐年 Excel 失败：" + ex.Message);
            }
        }

        private void BtnExportBalanceWord_Click(object sender, EventArgs e)
        {
            if (_disposed) return;
            try
            {
                int year = _numBalanceYear != null ? (int)_numBalanceYear.Value : DateTime.Today.Year;
                string name = WordExportService.SuggestFundBalanceFileName(year);
                string path = AskSavePath("导出结余 Word", "Word 文档 (*.docx)|*.docx", name);
                if (path == null) return;
                WordExportService svc = new WordExportService();
                string saved = svc.ExportFundBalanceWord(year, path);
                AfterExport(string.IsNullOrEmpty(saved) ? path : saved, "结余 Word ");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "导出结余 Word 失败");
                Alert("导出结余 Word 失败：" + ex.Message);
            }
        }

        // ================================================================== 内部类型

        private sealed class CategorySummaryItem
        {
            public long CategoryId { get; set; }
            public string CategoryName { get; set; }
            public int Count { get; set; }
            public decimal Amount { get; set; }
            public decimal Percent { get; set; }
        }
    }
}
