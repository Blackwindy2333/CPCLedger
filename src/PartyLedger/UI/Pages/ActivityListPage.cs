using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Services;
using PartyLedger.Utils;

namespace PartyLedger.UI
{
    /// <summary>
    /// 学习会议活动页（支部党员大会、党小组会、党课、主题党日、组织生活会、民主评议党员、集中学习等，默认不含支委会）。
    /// 上半部分为筛选条件 + 活动列表（状态着色），下半部分为“要素与正文 / 出席名单与评议结果 / 关联经费收支”三页只读详情。
    /// </summary>
    public class ActivityListPage : AppPageBase, IActivityTarget
    {
        private sealed class FilterItem
        {
            public string Text { get; private set; }
            public string Value { get; private set; }
            public bool IncludeCommittee { get; private set; }

            public FilterItem(string text, string value, bool includeCommittee = false)
            {
                Text = text ?? "";
                Value = value ?? "";
                IncludeCommittee = includeCommittee;
            }

            public override string ToString()
            {
                return Text;
            }
        }

        // ── 状态数据 ────────────────────────────────────────────────
        private readonly List<Activity> _activities = new List<Activity>();
        private Activity _current;
        private Activity _currentDetail;
        private bool _filling;
        private bool _suppressFilterEvents;

        // ── 页面骨架 ────────────────────────────────────────────────
        private Label _lblTitle;
        private FlowLayoutPanel _toolbar;
        private DataGridView _dgv;
        private TabControl _tabs;
        private Label _lblSummary;

        // ── 筛选控件 ────────────────────────────────────────────────
        private DateTimePicker _dtpFrom;
        private DateTimePicker _dtpTo;
        private CheckBox _chkDateAll;
        private ComboBox _cboType;
        private ComboBox _cboStatus;
        private TextBox _txtKeyword;
        private Button _btnQuery;
        private Button _btnReset;

        // ── 工具栏按钮 ──────────────────────────────────────────────
        private Button _btnNew;
        private Button _btnEdit;
        private Button _btnDelete;
        private Button _btnCopyAsPlan;
        private Button _btnExportWord;
        private Button _btnExportBatchWord;
        private Button _btnExportExcel;
        private Button _btnRefresh;
        private Font _fontBold;

        // ── 详情：要素与正文 ────────────────────────────────────────
        private TableLayoutPanel _detailTable;
        private int _detailRow;
        private TextBox _txtDTitle;
        private TextBox _txtDType;
        private TextBox _txtDStatus;
        private TextBox _txtDStart;
        private TextBox _txtDEnd;
        private TextBox _txtDLocation;
        private TextBox _txtDHost;
        private TextBox _txtDRecorder;
        private TextBox _txtDTeacher;
        private TextBox _txtDLecture;
        private TextBox _txtDGroup;
        private TextBox _txtDGuests;
        private TextBox _txtDAdjust;
        private TextBox _txtDOrgLife;
        private TextBox _txtDCount;
        private TextBox _txtDRemark;
        private TextBox _txtDTopics;
        private TextBox _txtDContent;
        private TextBox _txtDDecision;
        private TextBox _txtDDuty;
        private TextBox _txtDImpl;
        private TextBox _txtDCreated;
        private TextBox _txtDUpdated;

        // ── 详情：出席名单 / 评议 / 经费 ─────────────────────────────
        private Label _lblAttendeesTitle;
        private Label _lblReviewsTitle;
        private Label _lblFundSummary;
        private DataGridView _dgvAttendeesDetail;
        private DataGridView _dgvReviewsDetail;
        private DataGridView _dgvFundDetail;

        public override PageKey Key { get { return PageKey.Activities; } }

        public ActivityListPage(INavigator navigator)
            : base(navigator)
        {
            Name = "ActivityListPage";
            AutoScroll = false;
            _fontBold = new Font(Theme.BaseFont, FontStyle.Bold);
            BuildUi();
            InitializeFilters();
            ClearDetails();
            UpdateCommandStates();
            UpdateSummaryLabel();
        }

        // ════════════════════════════════════════════════════════════
        // 界面构建
        // ════════════════════════════════════════════════════════════

        private void BuildUi()
        {
            var root = new TableLayoutPanel
            {
                Name = "rootLayout",
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 5,
                BackColor = Theme.WindowBack,
                Padding = new Padding(10, 8, 10, 6)
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 55F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 45F));

            var titleBar = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                BackColor = Theme.WindowBack,
                Margin = new Padding(0, 0, 0, 2)
            };
            _lblTitle = new Label
            {
                Name = "lblTitle",
                Text = "学习会议活动",
                AutoSize = true,
                Font = new Font(Theme.BaseFont.FontFamily, 12.5F, FontStyle.Bold),
                ForeColor = Theme.Primary,
                Margin = new Padding(0, 2, 12, 2)
            };
            var lblSub = new Label
            {
                Name = "lblSubTitle",
                Text = "（不含支部委员会会议；支委会会议请在「支部委员会会议台账」页管理）",
                AutoSize = true,
                Font = Theme.BaseFont,
                ForeColor = Theme.TextMuted,
                Margin = new Padding(0, 7, 0, 2)
            };
            titleBar.Controls.Add(_lblTitle);
            titleBar.Controls.Add(lblSub);

            root.Controls.Add(titleBar, 0, 0);
            root.Controls.Add(BuildFilterBar(), 0, 1);
            root.Controls.Add(BuildToolbar(), 0, 2);
            root.Controls.Add(BuildMainGrid(), 0, 3);
            root.Controls.Add(BuildDetails(), 0, 4);

            Controls.Add(root);
        }

        private static Label MakeFieldLabel(string text)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                ForeColor = Theme.TextMain,
                Margin = new Padding(0, 8, 2, 3),
                UseMnemonic = false
            };
        }

        private Control BuildFilterBar()
        {
            var bar = new FlowLayoutPanel
            {
                Name = "filterBar",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                BackColor = Theme.WindowBack,
                Padding = new Padding(0, 2, 0, 2),
                Margin = new Padding(0)
            };
            bar.Controls.Add(MakeFieldLabel("开始日期："));
            _dtpFrom = new DateTimePicker
            {
                Name = "dtpFrom",
                Format = DateTimePickerFormat.Custom,
                CustomFormat = "yyyy-MM-dd",
                Width = 114,
                Margin = new Padding(0, 5, 8, 3),
                Value = new DateTime(DateTime.Today.Year, 1, 1)
            };
            _dtpFrom.ValueChanged += OnFilterDateChanged;
            bar.Controls.Add(_dtpFrom);
            bar.Controls.Add(MakeFieldLabel("结束日期："));
            _dtpTo = new DateTimePicker
            {
                Name = "dtpTo",
                Format = DateTimePickerFormat.Custom,
                CustomFormat = "yyyy-MM-dd",
                Width = 114,
                Margin = new Padding(0, 5, 8, 3),
                Value = new DateTime(DateTime.Today.Year, 12, 31)
            };
            _dtpTo.ValueChanged += OnFilterDateChanged;
            bar.Controls.Add(_dtpTo);

            _chkDateAll = new CheckBox
            {
                Name = "chkDateAll",
                Text = "不限日期",
                AutoSize = true,
                Margin = new Padding(0, 7, 10, 3)
            };
            _chkDateAll.CheckedChanged += OnDateAllChanged;
            bar.Controls.Add(_chkDateAll);

            bar.Controls.Add(MakeFieldLabel("类型："));
            _cboType = new ComboBox
            {
                Name = "cboType",
                DropDownStyle = ComboBoxStyle.DropDownList,
                Width = 176,
                Margin = new Padding(0, 4, 8, 3)
            };
            _cboType.SelectedIndexChanged += OnFilterSelectionChanged;
            bar.Controls.Add(_cboType);

            bar.Controls.Add(MakeFieldLabel("状态："));
            _cboStatus = new ComboBox
            {
                Name = "cboStatus",
                DropDownStyle = ComboBoxStyle.DropDownList,
                Width = 100,
                Margin = new Padding(0, 4, 8, 3)
            };
            _cboStatus.SelectedIndexChanged += OnFilterSelectionChanged;
            bar.Controls.Add(_cboStatus);

            bar.Controls.Add(MakeFieldLabel("关键字："));
            _txtKeyword = new TextBox
            {
                Name = "txtKeyword",
                Width = 168,
                MaxLength = 80,
                Margin = new Padding(0, 5, 8, 3),
                Text = ""
            };
            _txtKeyword.KeyDown += OnKeywordKeyDown;
            bar.Controls.Add(_txtKeyword);

            _btnQuery = Theme.MakeButton("查询", OnQueryClick, true);
            _btnQuery.Name = "btnQuery";
            bar.Controls.Add(_btnQuery);
            _btnReset = Theme.MakeButton("重置", OnResetClick);
            _btnReset.Name = "btnReset";
            bar.Controls.Add(_btnReset);

            return bar;
        }

        private Control BuildToolbar()
        {
            _toolbar = new FlowLayoutPanel
            {
                Name = "toolbar",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                BackColor = Theme.WindowBack,
                Padding = new Padding(0, 2, 0, 2),
                Margin = new Padding(0, 2, 0, 2)
            };

            _btnNew = Theme.MakeButton("新增活动", OnNewClick, true);
            _btnNew.Name = "btnNew";
            _btnEdit = Theme.MakeButton("编辑", OnEditClick);
            _btnEdit.Name = "btnEdit";
            _btnDelete = Theme.MakeButton("删除", OnDeleteClick);
            _btnDelete.Name = "btnDelete";
            _btnCopyAsPlan = Theme.MakeButton("复制为计划", OnCopyAsPlanClick);
            _btnCopyAsPlan.Name = "btnCopyAsPlan";
            _btnExportWord = Theme.MakeButton("导出Word", OnExportWordClick);
            _btnExportWord.Name = "btnExportWord";
            _btnExportBatchWord = Theme.MakeButton("批量导出Word", OnExportBatchWordClick);
            _btnExportBatchWord.Name = "btnExportBatchWord";
            _btnExportExcel = Theme.MakeButton("导出会议目录Excel", OnExportExcelClick);
            _btnExportExcel.Name = "btnExportExcel";
            _btnRefresh = Theme.MakeButton("刷新", OnRefreshClick);
            _btnRefresh.Name = "btnRefresh";

            _toolbar.Controls.Add(_btnNew);
            _toolbar.Controls.Add(_btnEdit);
            _toolbar.Controls.Add(_btnDelete);
            _toolbar.Controls.Add(_btnCopyAsPlan);
            _toolbar.Controls.Add(_btnExportWord);
            _toolbar.Controls.Add(_btnExportBatchWord);
            _toolbar.Controls.Add(_btnExportExcel);
            _toolbar.Controls.Add(_btnRefresh);
            return _toolbar;
        }

        private Control BuildMainGrid()
        {
            _dgv = new DataGridView
            {
                Name = "dgvActivities",
                Dock = DockStyle.Fill,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                AllowUserToResizeRows = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = true,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                Margin = new Padding(0, 2, 0, 6)
            };
            Theme.StyleGrid(_dgv);
            _dgv.MultiSelect = true;

            var cStatus = Theme.FixedTextCol("Status", "状态", 64, DataGridViewContentAlignment.MiddleCenter);
            cStatus.DefaultCellStyle.Font = _fontBold;
            var cStart = Theme.FixedTextCol("StartTime", "开始时间", 126);
            cStart.DefaultCellStyle.Format = "yyyy-MM-dd HH:mm";
            var cType = Theme.FixedTextCol("TypeName", "类型", 100);
            var cTitle = Theme.TextCol("Title", "名称", 170F);
            var cLoc = Theme.FixedTextCol("Location", "地点", 96);
            var cHost = Theme.FixedTextCol("HostName", "主持人", 62);
            var cRec = Theme.FixedTextCol("RecorderName", "记录人", 62);
            var cExp = Theme.FixedTextCol("ExpectedCount", "应到", 44, DataGridViewContentAlignment.MiddleCenter);
            var cAct = Theme.FixedTextCol("ActualCount", "实到", 44, DataGridViewContentAlignment.MiddleCenter);
            var cAbs = Theme.FixedTextCol("AbsentCount", "缺席", 44, DataGridViewContentAlignment.MiddleCenter);
            var cOrg = Theme.FixedTextCol("CountAsOrgLife", "计入组织生活", 96, DataGridViewContentAlignment.MiddleCenter);
            var cTopics = Theme.TextCol("Topics", "议题摘要", 160F);
            _dgv.Columns.AddRange(new DataGridViewColumn[]
            {
                cStatus, cStart, cType, cTitle, cLoc, cHost, cRec, cExp, cAct, cAbs, cOrg, cTopics
            });
            cTitle.ToolTipText = "";
            _dgv.ShowCellToolTips = true;
            _dgv.CellFormatting += GridCellFormatting;
            _dgv.SelectionChanged += GridSelectionChanged;
            _dgv.CellDoubleClick += GridCellDoubleClick;
            _dgv.KeyDown += GridKeyDown;
            _dgv.DataError += GridDataError;
            return _dgv;
        }

        private Control BuildDetails()
        {
            var host = new Panel
            {
                Name = "detailHost",
                Dock = DockStyle.Fill,
                BackColor = Theme.WindowBack,
                Padding = new Padding(0, 2, 0, 0),
                Margin = new Padding(0)
            };
            _tabs = new TabControl
            {
                Name = "tabsActivityDetail",
                Dock = DockStyle.Fill,
                Font = Theme.BaseFont
            };
            _tabs.TabPages.Add(BuildPreviewTab());
            _tabs.TabPages.Add(BuildAttendanceTab());
            _tabs.TabPages.Add(BuildFundsTab());

            _lblSummary = new Label
            {
                Name = "lblSummary",
                Dock = DockStyle.Bottom,
                AutoSize = false,
                Height = 22,
                AutoEllipsis = true,
                TextAlign = ContentAlignment.MiddleLeft,
                ForeColor = Theme.TextMuted,
                BackColor = Theme.WindowBack,
                Padding = new Padding(2, 3, 0, 0)
            };
            host.Controls.Add(_tabs);
            host.Controls.Add(_lblSummary);
            return host;
        }

        private TabPage BuildPreviewTab()
        {
            var page = new TabPage("要素与正文")
            {
                Name = "tabPreview",
                BackColor = Color.White,
                AutoScroll = true
            };
            _detailTable = new TableLayoutPanel
            {
                Name = "detailTable",
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 0,
                BackColor = Color.White,
                Padding = new Padding(10, 8, 12, 10)
            };
            _detailTable.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _detailTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            _detailRow = 0;

            _txtDTitle = AddDetailRow("txtDTitle", "会议名称");
            _txtDType = AddDetailRow("txtDType", "活动类型");
            _txtDStatus = AddDetailRow("txtDStatus", "状态");
            _txtDStart = AddDetailRow("txtDStart", "开始时间");
            _txtDEnd = AddDetailRow("txtDEnd", "结束时间");
            _txtDLocation = AddDetailRow("txtDLocation", "地点");
            _txtDHost = AddDetailRow("txtDHost", "主持人");
            _txtDRecorder = AddDetailRow("txtDRecorder", "记录人");
            _txtDTeacher = AddDetailRow("txtDTeacher", "授课人");
            _txtDLecture = AddDetailRow("txtDLecture", "授课形式");
            _txtDGroup = AddDetailRow("txtDGroup", "党小组名称");
            _txtDGuests = AddDetailRow("txtDGuests", "列席人员");
            _txtDAdjust = AddDetailRow("txtDAdjust", "应到基数调整说明");
            _txtDOrgLife = AddDetailRow("txtDOrgLife", "计入组织生活");
            _txtDCount = AddDetailRow("txtDCount", "人数统计");
            _txtDRemark = AddDetailRow("txtDRemark", "备注");
            _txtDTopics = AddDetailRow("txtDTopics", "会议议题", true, 58);
            _txtDContent = AddDetailRow("txtDContent", "主要内容", true, 108);
            _txtDDecision = AddDetailRow("txtDDecision", "会议议定事项（决议）", true, 72);
            _txtDDuty = AddDetailRow("txtDDuty", "责任分工与完成时限", true, 58);
            _txtDImpl = AddDetailRow("txtDImpl", "落实情况备注", true, 58);
            _txtDCreated = AddDetailRow("txtDCreated", "创建时间");
            _txtDUpdated = AddDetailRow("txtDUpdated", "更新时间");

            page.Controls.Add(_detailTable);
            return page;
        }

        private TextBox AddDetailRow(string name, string label, bool multiline = false, int height = 24)
        {
            int row = _detailRow;
            _detailRow++;
            _detailTable.RowCount = _detailRow;
            _detailTable.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var lbl = new Label
            {
                Text = label,
                AutoSize = true,
                ForeColor = Theme.TextMuted,
                BackColor = Color.White,
                Margin = new Padding(0, 6, 12, 4),
                TextAlign = ContentAlignment.TopLeft,
                UseMnemonic = false
            };
            var box = new TextBox
            {
                Name = name,
                ReadOnly = true,
                TabStop = false,
                BorderStyle = multiline ? BorderStyle.FixedSingle : BorderStyle.None,
                BackColor = Color.White,
                ForeColor = Theme.TextMain,
                Font = Theme.BaseFont,
                Multiline = multiline,
                Margin = new Padding(0, 2, 0, 4),
                Tag = row,
                Text = "—"
            };
            if (multiline)
            {
                box.Height = height;
                box.ScrollBars = ScrollBars.Vertical;
                box.WordWrap = true;
                box.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            }
            else
            {
                box.AutoSize = false;
                box.Height = 22;
                box.Dock = DockStyle.Fill;
            }
            _detailTable.Controls.Add(lbl, 0, row);
            _detailTable.Controls.Add(box, 1, row);
            return box;
        }

        private void SetDetailRowVisible(TextBox box, bool visible)
        {
            if (box == null) return;
            box.Visible = visible;
            if (_detailTable == null) return;
            int row;
            if (box.Tag != null && int.TryParse(box.Tag.ToString(), out row))
            {
                Control lbl = _detailTable.GetControlFromPosition(0, row);
                if (lbl != null) lbl.Visible = visible;
            }
        }

        private TabPage BuildAttendanceTab()
        {
            var page = new TabPage("出席名单与评议结果")
            {
                Name = "tabAttendance",
                BackColor = Color.White,
                Padding = new Padding(6)
            };
            var table = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 4,
                BackColor = Color.White
            };
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));

            _lblAttendeesTitle = new Label
            {
                Name = "lblAttendeesTitle",
                AutoSize = true,
                Font = _fontBold,
                ForeColor = Theme.TextMain,
                BackColor = Color.White,
                Margin = new Padding(0, 0, 0, 4),
                Text = "出席名单（请选择一条活动记录）"
            };
            _lblReviewsTitle = new Label
            {
                Name = "lblReviewsTitle",
                AutoSize = true,
                Font = _fontBold,
                ForeColor = Theme.TextMain,
                BackColor = Color.White,
                Margin = new Padding(0, 6, 0, 4),
                Text = "民主评议结果（请选择一条活动记录）"
            };
            _dgvAttendeesDetail = BuildAttendeesGrid();
            _dgvReviewsDetail = BuildReviewsGrid();

            table.Controls.Add(_lblAttendeesTitle, 0, 0);
            table.Controls.Add(_dgvAttendeesDetail, 0, 1);
            table.Controls.Add(_lblReviewsTitle, 0, 2);
            table.Controls.Add(_dgvReviewsDetail, 0, 3);
            page.Controls.Add(table);
            return page;
        }

        private DataGridView CreateDetailGrid(string name)
        {
            var g = new DataGridView
            {
                Name = name,
                Dock = DockStyle.Fill,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                AllowUserToResizeRows = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
            };
            Theme.StyleGrid(g);
            return g;
        }

        private DataGridView BuildAttendeesGrid()
        {
            DataGridView g = CreateDetailGrid("dgvAttendeesDetail");
            g.Columns.Add(Theme.TextCol("MemberName", "姓名", 180F));
            g.Columns.Add(Theme.FixedTextCol("ShouldAttendText", "应到", 56, DataGridViewContentAlignment.MiddleCenter));
            g.Columns.Add(Theme.FixedTextCol("IsPresentText", "实到（出席）", 96, DataGridViewContentAlignment.MiddleCenter));
            g.Columns.Add(Theme.TextCol("AbsenceReason", "缺席原因", 260F));
            g.Columns.Add(Theme.FixedTextCol("DisplayState", "状态", 84, DataGridViewContentAlignment.MiddleCenter));
            g.CellFormatting += AttendeeDetailCellFormatting;
            return g;
        }

        private DataGridView BuildReviewsGrid()
        {
            DataGridView g = CreateDetailGrid("dgvReviewsDetail");
            g.Columns.Add(Theme.FixedTextCol("MemberName", "姓名", 84));
            g.Columns.Add(Theme.FixedTextCol("Grade", "等次", 72, DataGridViewContentAlignment.MiddleCenter));
            g.Columns.Add(Theme.FixedTextCol("ExcellentVotes", "优秀票", 58, DataGridViewContentAlignment.MiddleCenter));
            g.Columns.Add(Theme.FixedTextCol("QualifiedVotes", "合格票", 58, DataGridViewContentAlignment.MiddleCenter));
            g.Columns.Add(Theme.FixedTextCol("BasicQualifiedVotes", "基本合格票", 82, DataGridViewContentAlignment.MiddleCenter));
            g.Columns.Add(Theme.FixedTextCol("UnqualifiedVotes", "不合格票", 68, DataGridViewContentAlignment.MiddleCenter));
            g.Columns.Add(Theme.TextCol("Opinion", "评定意见", 200F));
            g.Columns.Add(Theme.TextCol("Remark", "备注", 110F));
            g.CellFormatting += ReviewDetailCellFormatting;
            return g;
        }

        private DataGridView BuildFundsGrid()
        {
            DataGridView g = CreateDetailGrid("dgvFundDetail");
            DataGridViewTextBoxColumn cDate = Theme.FixedTextCol("BizDate", "日期", 88, DataGridViewContentAlignment.MiddleCenter);
            cDate.DefaultCellStyle.Format = "yyyy-MM-dd";
            g.Columns.Add(cDate);
            g.Columns.Add(Theme.FixedTextCol("FundType", "账别", 76));
            g.Columns.Add(Theme.FixedTextCol("DirectionText", "方向", 52, DataGridViewContentAlignment.MiddleCenter));
            g.Columns.Add(Theme.FixedTextCol("CategoryName", "分类", 112));
            g.Columns.Add(Theme.TextCol("Summary", "摘要", 180F));
            DataGridViewTextBoxColumn cAmount = Theme.FixedTextCol("Amount", "金额（元）", 92, DataGridViewContentAlignment.MiddleRight);
            cAmount.DefaultCellStyle.Format = "0.00";
            g.Columns.Add(cAmount);
            g.Columns.Add(Theme.FixedTextCol("VoucherNo", "凭证号", 82));
            g.Columns.Add(Theme.FixedTextCol("HandlerName", "经办人", 70));
            g.Columns.Add(Theme.FixedTextCol("ApproverName", "审批人", 70));
            g.Columns.Add(Theme.TextCol("Remark", "备注", 110F));
            g.CellFormatting += FundDetailCellFormatting;
            return g;
        }

        private TabPage BuildFundsTab()
        {
            var page = new TabPage("关联经费收支")
            {
                Name = "tabFunds",
                BackColor = Color.White,
                Padding = new Padding(6)
            };
            var table = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                BackColor = Color.White
            };
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _lblFundSummary = new Label
            {
                Name = "lblFundSummary",
                Text = "该活动当前未关联经费收支。",
                AutoSize = false,
                Dock = DockStyle.Fill,
                Height = 24,
                AutoEllipsis = true,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = _fontBold,
                ForeColor = Theme.TextMuted,
                BackColor = Color.White,
                Margin = new Padding(0, 0, 0, 4),
                UseMnemonic = false
            };
            _dgvFundDetail = BuildFundsGrid();
            var lblHint = new Label
            {
                Name = "lblFundHint",
                Text = "说明：此处只读；经费收支的新增、修改、删除请到「经费收支」页办理。删除活动不会删除关联收支，仅解除关联。",
                AutoSize = false,
                Dock = DockStyle.Fill,
                Height = 22,
                AutoEllipsis = true,
                TextAlign = ContentAlignment.MiddleLeft,
                ForeColor = Theme.TextMuted,
                BackColor = Color.White,
                Margin = new Padding(0, 4, 0, 0),
                UseMnemonic = false
            };

            table.Controls.Add(_lblFundSummary, 0, 0);
            table.Controls.Add(_dgvFundDetail, 0, 1);
            table.Controls.Add(lblHint, 0, 2);
            page.Controls.Add(table);
            return page;
        }

        // ════════════════════════════════════════════════════════════
        // 初始化筛选条件
        // ════════════════════════════════════════════════════════════

        private void InitializeFilters()
        {
            _suppressFilterEvents = true;
            try
            {
                _cboType.Items.Clear();
                _cboType.Items.Add(new FilterItem("全部（不含支委会）", "", false));
                _cboType.Items.Add(new FilterItem("全部（含支委会）", ActivityService.AllIncludeCommittee, true));

                List<ActivityTypeDict> types = null;
                try
                {
                    types = AppServices.Activities.GetActivityTypeFilterOptions();
                }
                catch (Exception ex)
                {
                    Logger.Warn("读取活动类型筛选选项失败：" + ex.Message);
                }
                bool anyFromDb = false;
                if (types != null)
                {
                    foreach (ActivityTypeDict t in types)
                    {
                        if (t == null || string.IsNullOrWhiteSpace(t.TypeCode)) continue;
                        if (IsCommitteeType(t.TypeCode)) continue;
                        if (ContainsTypeItem(t.TypeCode)) continue;
                        _cboType.Items.Add(new FilterItem(
                            string.IsNullOrWhiteSpace(t.TypeName) ? t.TypeCode : t.TypeName,
                            t.TypeCode,
                            false));
                        anyFromDb = true;
                    }
                }
                if (!anyFromDb) AddFallbackTypeItems();
                _cboType.SelectedIndex = 0;

                _cboStatus.Items.Clear();
                _cboStatus.Items.Add(new FilterItem("全部状态", ""));
                _cboStatus.Items.Add(new FilterItem("计划中", ActivityStatus.Plan));
                _cboStatus.Items.Add(new FilterItem("已开展", ActivityStatus.Done));
                _cboStatus.Items.Add(new FilterItem("已取消", ActivityStatus.Cancelled));
                _cboStatus.SelectedIndex = 0;
            }
            finally
            {
                _suppressFilterEvents = false;
            }
        }

        private bool ContainsTypeItem(string typeCode)
        {
            foreach (object o in _cboType.Items)
            {
                FilterItem it = o as FilterItem;
                if (it != null && string.Equals(it.Value, typeCode, StringComparison.OrdinalIgnoreCase)) return true;
            }
            return false;
        }

        private void AddFallbackTypeItems()
        {
            string[,] fallback = new string[,]
            {
                { "BranchAssembly", "支部党员大会" },
                { "GroupMeeting", "党小组会" },
                { "PartyLecture", "党课" },
                { "ThemePartyDay", "主题党日" },
                { "OrgLifeMeeting", "组织生活会" },
                { "DemocraticReview", "民主评议党员" },
                { "GroupStudy", "集中学习" },
                { "Other", "其他活动" }
            };
            for (int i = 0; i < fallback.GetLength(0); i++)
            {
                string code = fallback[i, 0];
                if (IsCommitteeType(code)) continue;
                if (ContainsTypeItem(code)) continue;
                _cboType.Items.Add(new FilterItem(fallback[i, 1], code, false));
            }
        }

        private static bool IsCommitteeType(string typeCode)
        {
            return string.Equals(typeCode, ActivityTypes.BranchCommittee, StringComparison.OrdinalIgnoreCase);
        }

        // ════════════════════════════════════════════════════════════
        // 筛选读取
        // ════════════════════════════════════════════════════════════

        private DateTime? CurrentFrom()
        {
            if (_chkDateAll != null && _chkDateAll.Checked) return null;
            if (_dtpFrom == null) return null;
            return _dtpFrom.Value.Date;
        }

        private DateTime? CurrentTo()
        {
            if (_chkDateAll != null && _chkDateAll.Checked) return null;
            if (_dtpTo == null) return null;
            return _dtpTo.Value.Date;
        }

        private string CurrentTypeFilter()
        {
            FilterItem it = _cboType != null ? _cboType.SelectedItem as FilterItem : null;
            return it != null ? (it.Value ?? "") : "";
        }

        private string CurrentStatus()
        {
            FilterItem it = _cboStatus != null ? _cboStatus.SelectedItem as FilterItem : null;
            return it != null ? (it.Value ?? "") : "";
        }

        private string CurrentKeyword()
        {
            return _txtKeyword != null ? (_txtKeyword.Text ?? "").Trim() : "";
        }

        private int FindTypeItemFor(Activity target)
        {
            if (_cboType == null) return -1;
            if (target == null || IsCommitteeType(target.TypeCode)) return _cboType.Items.Count > 1 ? 1 : 0;
            for (int i = 0; i < _cboType.Items.Count; i++)
            {
                FilterItem it = _cboType.Items[i] as FilterItem;
                if (it != null && !it.IncludeCommittee && string.IsNullOrEmpty(it.Value) == false
                    && string.Equals(it.Value, target.TypeCode, StringComparison.OrdinalIgnoreCase)) return i;
            }
            // 类型不在筛选选项中（例如已停用）时，放宽到“全部（含支委会）”保证记录可见
            return _cboType.Items.Count > 1 ? 1 : 0;
        }

        // ════════════════════════════════════════════════════════════
        // 筛选事件
        // ════════════════════════════════════════════════════════════

        private void OnFilterDateChanged(object sender, EventArgs e)
        {
            if (_suppressFilterEvents || _dgv == null) return;
            ReloadData(GetSelectedId());
        }

        private void OnDateAllChanged(object sender, EventArgs e)
        {
            bool enableDates = _chkDateAll != null && !_chkDateAll.Checked;
            if (_dtpFrom != null) _dtpFrom.Enabled = enableDates;
            if (_dtpTo != null) _dtpTo.Enabled = enableDates;
            if (_suppressFilterEvents || _dgv == null) return;
            ReloadData(GetSelectedId());
        }

        private void OnFilterSelectionChanged(object sender, EventArgs e)
        {
            if (_suppressFilterEvents || _dgv == null) return;
            ReloadData(GetSelectedId());
        }

        private void OnKeywordKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                ReloadData(null);
            }
        }

        private void OnQueryClick(object sender, EventArgs e)
        {
            ReloadData(null);
        }

        private void OnResetClick(object sender, EventArgs e)
        {
            _suppressFilterEvents = true;
            try
            {
                if (_chkDateAll != null) _chkDateAll.Checked = false;
                if (_dtpFrom != null)
                {
                    _dtpFrom.Enabled = true;
                    _dtpFrom.Value = new DateTime(DateTime.Today.Year, 1, 1);
                }
                if (_dtpTo != null)
                {
                    _dtpTo.Enabled = true;
                    _dtpTo.Value = new DateTime(DateTime.Today.Year, 12, 31);
                }
                if (_cboType != null && _cboType.Items.Count > 0) _cboType.SelectedIndex = 0;
                if (_cboStatus != null && _cboStatus.Items.Count > 0) _cboStatus.SelectedIndex = 0;
                if (_txtKeyword != null) _txtKeyword.Text = "";
            }
            finally
            {
                _suppressFilterEvents = false;
            }
            ReloadData(null);
        }

        private void OnRefreshClick(object sender, EventArgs e)
        {
            try
            {
                ReloadData(GetSelectedId());
                if (Navigator != null) Navigator.RefreshAll();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "刷新学习会议活动页失败");
                Alert("刷新失败：" + ex.Message, "刷新失败");
            }
        }

        // ════════════════════════════════════════════════════════════
        // 列表刷新与选中
        // ════════════════════════════════════════════════════════════

        private int SelectedRowIndex()
        {
            if (_dgv == null) return -1;
            if (_dgv.CurrentRow != null)
            {
                int i = _dgv.CurrentRow.Index;
                if (i >= 0 && i < _activities.Count) return i;
            }
            if (_dgv.SelectedRows != null && _dgv.SelectedRows.Count > 0)
            {
                int i = _dgv.SelectedRows[0].Index;
                if (i >= 0 && i < _activities.Count) return i;
            }
            return -1;
        }

        private long? GetSelectedId()
        {
            int idx = SelectedRowIndex();
            if (idx < 0) return null;
            return _activities[idx].Id;
        }

        private List<Activity> GetSelectedActivities()
        {
            var list = new List<Activity>();
            if (_dgv == null) return list;
            for (int i = 0; i < _dgv.Rows.Count && i < _activities.Count; i++)
            {
                if (_dgv.Rows[i].Selected) list.Add(_activities[i]);
            }
            return list;
        }

        private bool SelectRowById(long activityId)
        {
            if (_dgv == null) return false;
            int idx = _activities.FindIndex(x => x != null && x.Id == activityId);
            if (idx < 0) return false;
            _filling = true;
            try
            {
                _dgv.ClearSelection();
                try { _dgv.CurrentCell = _dgv.Rows[idx].Cells[0]; }
                catch (Exception ex) { Logger.Warn("设置当前活动行失败：" + ex.Message); }
                _dgv.Rows[idx].Selected = true;
                try
                {
                    if (idx < _dgv.RowCount) _dgv.FirstDisplayedScrollingRowIndex = idx;
                }
                catch (Exception ex) { Logger.Warn("滚动到活动行失败：" + ex.Message); }
            }
            finally
            {
                _filling = false;
            }
            _current = _activities[idx];
            UpdateDetails();
            UpdateCommandStates();
            UpdateSummaryLabel();
            return true;
        }

        private static object[] BuildRowValues(Activity a)
        {
            return new object[]
            {
                EnumText.ActivityStatusText(a.Status),
                a.StartTime,
                string.IsNullOrWhiteSpace(a.TypeName) ? (a.TypeCode ?? "") : a.TypeName,
                a.Title ?? "",
                a.Location ?? "",
                a.HostName ?? "",
                a.RecorderName ?? "",
                a.ExpectedCount,
                a.ActualCount,
                a.AbsentCount,
                a.CountAsOrgLife ? "是" : "否",
                Summarize(a.Topics, 60)
            };
        }

        private static string Summarize(string text, int maxLength)
        {
            if (string.IsNullOrWhiteSpace(text)) return "";
            string s = text.Replace("\r\n", " ").Replace('\r', ' ').Replace('\n', ' ').Replace('\t', ' ');
            s = string.Join(" ", s.Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries));
            if (s.Length > maxLength) s = s.Substring(0, maxLength) + "…";
            return s;
        }

        private void ReloadData(long? selectId)
        {
            if (_dgv == null || _cboType == null) return;
            long? wantId = selectId ?? GetSelectedId();
            DateTime? from = CurrentFrom();
            DateTime? to = CurrentTo();

            if (from.HasValue && to.HasValue && from.Value > to.Value)
            {
                _activities.Clear();
                _current = null;
                _currentDetail = null;
                _filling = true;
                try { _dgv.Rows.Clear(); }
                finally { _filling = false; }
                UpdateDetails();
                UpdateCommandStates();
                ShowSummary("日期筛选无效：开始日期不能晚于结束日期，请调整后再查询。", true);
                return;
            }

            List<Activity> loaded;
            try
            {
                loaded = AppServices.Activities.GetActivities(from, to, CurrentTypeFilter(), CurrentStatus(), CurrentKeyword(), true);
                if (loaded == null) loaded = new List<Activity>();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载学习会议活动列表失败");
                _activities.Clear();
                _current = null;
                _currentDetail = null;
                _filling = true;
                try { _dgv.Rows.Clear(); }
                finally { _filling = false; }
                UpdateDetails();
                UpdateCommandStates();
                ShowSummary("加载活动列表失败：" + ex.Message, true);
                return;
            }

            bool fillError = false;
            _filling = true;
            try
            {
                _activities.Clear();
                _activities.AddRange(loaded.Where(x => x != null));
                _dgv.Rows.Clear();
                foreach (Activity a in _activities)
                {
                    if (a.Attendees == null) a.Attendees = new List<ActivityAttendee>();
                    int idx = _dgv.Rows.Add(BuildRowValues(a));
                    DataGridViewRow row = _dgv.Rows[idx];
                    row.Tag = a;
                    row.Cells["col_Title"].ToolTipText = a.Title ?? "";
                    row.Cells["col_Location"].ToolTipText = a.Location ?? "";
                    row.Cells["col_Topics"].ToolTipText = a.Topics ?? "";
                    row.Cells["col_TypeName"].ToolTipText = a.TypeName ?? "";
                }
                int sel = -1;
                if (wantId.HasValue && wantId.Value > 0) sel = _activities.FindIndex(x => x.Id == wantId.Value);
                if (sel < 0 && _activities.Count > 0) sel = 0;
                if (sel >= 0)
                {
                    try { _dgv.CurrentCell = _dgv.Rows[sel].Cells[0]; }
                    catch (Exception ex) { Logger.Warn("设置活动列表当前行失败：" + ex.Message); }
                    _dgv.Rows[sel].Selected = true;
                    try { _dgv.FirstDisplayedScrollingRowIndex = sel; }
                    catch (Exception ex) { Logger.Warn("滚动活动列表失败：" + ex.Message); }
                }
            }
            catch (Exception ex)
            {
                fillError = true;
                Logger.Error(ex, "填充学习会议活动列表失败");
                ShowSummary("加载活动列表失败：" + ex.Message, true);
            }
            finally
            {
                _filling = false;
            }

            int curIdx = SelectedRowIndex();
            _current = curIdx >= 0 && curIdx < _activities.Count ? _activities[curIdx] : null;
            UpdateDetails();
            UpdateCommandStates();
            if (!fillError) UpdateSummaryLabel();
        }

        private void ShowSummary(string text, bool isError)
        {
            if (_lblSummary == null) return;
            _lblSummary.Text = text ?? "";
            _lblSummary.ForeColor = isError ? Theme.AlertFg : Theme.TextMuted;
        }

        private void UpdateSummaryLabel()
        {
            if (_lblSummary == null) return;
            if (_activities.Count == 0)
            {
                ShowSummary("共 0 条记录。可调整筛选条件后点击「查询」。", false);
                return;
            }
            int selected = 0;
            if (_dgv != null)
            {
                foreach (DataGridViewRow r in _dgv.Rows)
                {
                    if (r.Selected) selected++;
                }
            }
            string text = string.Format(CultureInfo.InvariantCulture, "共 {0} 条记录，已选中 {1} 行。", _activities.Count, selected);
            if (_current != null) text += "当前：" + (_current.Title ?? "");
            ShowSummary(text, false);
        }

        private void UpdateCommandStates()
        {
            bool hasCurrent = _current != null;
            bool hasRows = _activities.Count > 0;
            if (_btnEdit != null) _btnEdit.Enabled = hasCurrent;
            if (_btnDelete != null) _btnDelete.Enabled = hasCurrent;
            if (_btnCopyAsPlan != null) _btnCopyAsPlan.Enabled = hasCurrent;
            if (_btnExportWord != null) _btnExportWord.Enabled = hasCurrent;
            if (_btnExportBatchWord != null) _btnExportBatchWord.Enabled = hasRows;
            if (_btnExportExcel != null) _btnExportExcel.Enabled = hasRows;
            if (_btnNew != null) _btnNew.Enabled = true;
            if (_btnRefresh != null) _btnRefresh.Enabled = true;
        }

        // ════════════════════════════════════════════════════════════
        // 主表事件
        // ════════════════════════════════════════════════════════════

        private void GridSelectionChanged(object sender, EventArgs e)
        {
            if (_filling || _dgv == null) return;
            int idx = SelectedRowIndex();
            Activity a = idx >= 0 && idx < _activities.Count ? _activities[idx] : null;
            bool changed = !ReferenceEquals(a, _current);
            _current = a;
            if (changed) UpdateDetails();
            UpdateCommandStates();
            UpdateSummaryLabel();
        }

        private void GridCellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _activities.Count) return;
            EditAt(e.RowIndex);
        }

        private void GridKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                EditSelected();
            }
            else if (e.KeyCode == Keys.Delete)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                DeleteSelected();
            }
        }

        private void GridDataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            Logger.Warn("活动列表数据显示异常：" + (e.Exception != null ? e.Exception.Message : ""));
            e.ThrowException = false;
        }

        private void GridCellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (_dgv == null || e.RowIndex < 0 || e.RowIndex >= _activities.Count) return;
            Activity a = _activities[e.RowIndex];
            if (a == null) return;
            Theme.ResetGridColors(e);
            string status = a.Status ?? "";
            string colName = e.ColumnIndex >= 0 && e.ColumnIndex < _dgv.Columns.Count ? _dgv.Columns[e.ColumnIndex].Name : "";
            if (colName == "col_Status")
            {
                if (status == ActivityStatus.Done)
                {
                    e.CellStyle.ForeColor = Theme.OkFg;
                    e.CellStyle.SelectionForeColor = Theme.OkFg;
                }
                else if (status == ActivityStatus.Cancelled)
                {
                    Theme.GridColors(e, Theme.MutedBg, Theme.MutedFg);
                }
                else
                {
                    Color planColor = Color.FromArgb(25, 118, 210);
                    e.CellStyle.ForeColor = planColor;
                    e.CellStyle.SelectionForeColor = planColor;
                }
                return;
            }
            if (colName == "col_AbsentCount")
            {
                if (a.AbsentCount > 0)
                {
                    e.CellStyle.ForeColor = Theme.AlertFg;
                    e.CellStyle.SelectionForeColor = Theme.AlertFg;
                }
                return;
            }
            if (status == ActivityStatus.Cancelled)
            {
                e.CellStyle.ForeColor = Theme.TextMuted;
                e.CellStyle.SelectionForeColor = Theme.TextMuted;
            }
        }

        private void AttendeeDetailCellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (_dgvAttendeesDetail == null || e.RowIndex < 0 || e.RowIndex >= _dgvAttendeesDetail.Rows.Count) return;
            Theme.ResetGridColors(e);
            ActivityAttendee at = _dgvAttendeesDetail.Rows[e.RowIndex].Tag as ActivityAttendee;
            if (at == null || !at.MemberId.HasValue) return;
            // 第 2 列“实到（出席）”、第 4 列“状态”
            if (e.ColumnIndex != 2 && e.ColumnIndex != 4) return;
            if (at.ShouldAttend && !at.IsPresent)
            {
                e.CellStyle.ForeColor = Theme.AlertFg;
                e.CellStyle.SelectionForeColor = Theme.AlertFg;
            }
            else if (at.ShouldAttend && at.IsPresent)
            {
                e.CellStyle.ForeColor = Theme.OkFg;
                e.CellStyle.SelectionForeColor = Theme.OkFg;
            }
        }

        private void ReviewDetailCellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (_dgvReviewsDetail == null || e.RowIndex < 0 || e.RowIndex >= _dgvReviewsDetail.Rows.Count) return;
            Theme.ResetGridColors(e);
            DemocraticReview rv = _dgvReviewsDetail.Rows[e.RowIndex].Tag as DemocraticReview;
            if (rv == null) return;
            if (e.ColumnIndex != 1) return; // 等次列
            string grade = rv.Grade ?? "";
            if (grade == "优秀")
            {
                e.CellStyle.ForeColor = Theme.OkFg;
                e.CellStyle.SelectionForeColor = Theme.OkFg;
            }
            else if (grade == "基本合格")
            {
                e.CellStyle.ForeColor = Theme.WarnFg;
                e.CellStyle.SelectionForeColor = Theme.WarnFg;
            }
            else if (grade == "不合格")
            {
                e.CellStyle.ForeColor = Theme.AlertFg;
                e.CellStyle.SelectionForeColor = Theme.AlertFg;
            }
        }

        private void FundDetailCellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (_dgvFundDetail == null || e.RowIndex < 0 || e.RowIndex >= _dgvFundDetail.Rows.Count) return;
            Theme.ResetGridColors(e);
            FundTransaction t = _dgvFundDetail.Rows[e.RowIndex].Tag as FundTransaction;
            if (t == null) return;
            // 第 2 列“方向”、第 5 列“金额（元）”
            if (e.ColumnIndex != 2 && e.ColumnIndex != 5) return;
            if (t.Direction == FundDirections.Out)
            {
                e.CellStyle.ForeColor = Theme.AlertFg;
                e.CellStyle.SelectionForeColor = Theme.AlertFg;
            }
            else if (t.Direction == FundDirections.In)
            {
                e.CellStyle.ForeColor = Theme.OkFg;
                e.CellStyle.SelectionForeColor = Theme.OkFg;
            }
        }

        // ════════════════════════════════════════════════════════════
        // 详情填充
        // ════════════════════════════════════════════════════════════

        private static string OrDash(string text)
        {
            return string.IsNullOrWhiteSpace(text) ? "—" : text;
        }

        private static void SetBox(TextBox box, string value)
        {
            if (box == null) return;
            box.Text = value ?? "";
            try
            {
                box.SelectionStart = 0;
                box.SelectionLength = 0;
            }
            catch (Exception)
            {
                // 只读文本框尚未创建句柄时忽略光标重置
            }
        }

        private static string VoteText(int? votes)
        {
            return votes.HasValue ? votes.Value.ToString(CultureInfo.InvariantCulture) : "—";
        }

        private void ClearDetails()
        {
            TextBox[] boxes = new TextBox[]
            {
                _txtDTitle, _txtDType, _txtDStatus, _txtDStart, _txtDEnd, _txtDLocation, _txtDHost, _txtDRecorder,
                _txtDTeacher, _txtDLecture, _txtDGroup, _txtDGuests, _txtDAdjust, _txtDOrgLife, _txtDCount, _txtDRemark,
                _txtDTopics, _txtDContent, _txtDDecision, _txtDDuty, _txtDImpl, _txtDCreated, _txtDUpdated
            };
            foreach (TextBox b in boxes)
            {
                if (b != null) b.Text = "—";
            }
            if (_dgvAttendeesDetail != null) _dgvAttendeesDetail.Rows.Clear();
            if (_dgvReviewsDetail != null) _dgvReviewsDetail.Rows.Clear();
            if (_dgvFundDetail != null) _dgvFundDetail.Rows.Clear();
            if (_lblAttendeesTitle != null) _lblAttendeesTitle.Text = "出席名单（请选择一条活动记录）";
            if (_lblReviewsTitle != null) _lblReviewsTitle.Text = "民主评议结果（请选择一条活动记录）";
            if (_lblFundSummary != null)
            {
                _lblFundSummary.Text = "该活动当前未关联经费收支。";
                _lblFundSummary.ForeColor = Theme.TextMuted;
            }
        }

        private void UpdateDetails()
        {
            if (_tabs == null) return;
            Activity a = _current;
            if (a == null)
            {
                _currentDetail = null;
                ClearDetails();
                return;
            }
            Activity detail = a;
            try
            {
                Activity full = AppServices.Activities.GetActivity(a.Id);
                if (full != null) detail = full;
            }
            catch (Exception ex)
            {
                Logger.Warn("读取活动详情失败 Id=" + a.Id + "：" + ex.Message);
            }
            _currentDetail = detail;
            try { FillPreview(detail); }
            catch (Exception ex) { Logger.Warn("填充活动要素与正文失败 Id=" + a.Id + "：" + ex.Message); }
            try { FillAttendance(detail); }
            catch (Exception ex) { Logger.Warn("填充出席名单与评议结果失败 Id=" + a.Id + "：" + ex.Message); }
            try { FillFunds(detail); }
            catch (Exception ex) { Logger.Warn("填充关联经费收支失败 Id=" + a.Id + "：" + ex.Message); }
        }

        private void FillPreview(Activity a)
        {
            bool committee = IsCommitteeType(a.TypeCode);
            SetBox(_txtDTitle, OrDash(a.Title));
            SetBox(_txtDType, OrDash(string.IsNullOrWhiteSpace(a.TypeName) ? a.TypeCode : a.TypeName));
            SetBox(_txtDStatus, EnumText.ActivityStatusText(a.Status));
            SetBox(_txtDStart, a.StartTime == DateTime.MinValue ? "—" : a.StartTime.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture));
            SetBox(_txtDEnd, a.EndTime.HasValue ? a.EndTime.Value.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture) : "—");
            SetBox(_txtDLocation, OrDash(a.Location));
            SetBox(_txtDHost, OrDash(a.HostName));
            SetBox(_txtDRecorder, OrDash(a.RecorderName));
            SetBox(_txtDTeacher, OrDash(a.TeacherName));
            SetBox(_txtDLecture, OrDash(a.LectureForm));
            SetBox(_txtDGroup, OrDash(a.GroupName));
            SetBox(_txtDGuests, OrDash(a.GuestsText));
            SetBox(_txtDAdjust, OrDash(a.ExpectedAdjustNote));
            SetBox(_txtDOrgLife, a.CountAsOrgLife ? "是" : "否");
            SetBox(_txtDCount, string.Format(CultureInfo.InvariantCulture, "应到 {0} 人｜实到 {1} 人｜缺席 {2} 人（自动统计）", a.ExpectedCount, a.ActualCount, a.AbsentCount));
            SetBox(_txtDRemark, OrDash(a.Remark));
            SetBox(_txtDTopics, OrDash(a.Topics));
            SetBox(_txtDContent, OrDash(a.Content));
            SetBox(_txtDDecision, OrDash(a.Decision));
            SetBox(_txtDDuty, OrDash(a.DutyAndDeadline));
            SetBox(_txtDImpl, OrDash(a.ImplementationNote));
            SetBox(_txtDCreated, OrDash(a.CreatedAt));
            SetBox(_txtDUpdated, OrDash(a.UpdatedAt));

            // 授课人/授课形式/党小组仅非支委会活动使用；责任分工与落实情况仅支委会活动使用
            SetDetailRowVisible(_txtDTeacher, !committee);
            SetDetailRowVisible(_txtDLecture, !committee);
            SetDetailRowVisible(_txtDGroup, !committee);
            SetDetailRowVisible(_txtDDuty, committee);
            SetDetailRowVisible(_txtDImpl, committee);
        }

        private void FillAttendance(Activity a)
        {
            _dgvAttendeesDetail.Rows.Clear();
            _dgvReviewsDetail.Rows.Clear();

            List<ActivityAttendee> attendees = a.Attendees ?? new List<ActivityAttendee>();
            foreach (ActivityAttendee at in attendees)
            {
                if (at == null) continue;
                bool isMember = at.MemberId.HasValue;
                string shouldText = isMember ? (at.ShouldAttend ? "是" : "否") : "—";
                string presentText = isMember ? (at.IsPresent ? "是" : "否") : "—";
                string stateText = isMember ? at.DisplayState : "不统计";
                int idx = _dgvAttendeesDetail.Rows.Add(
                    at.MemberName ?? "",
                    shouldText,
                    presentText,
                    at.AbsenceReason ?? "",
                    stateText);
                DataGridViewRow row = _dgvAttendeesDetail.Rows[idx];
                row.Tag = at;
                row.Cells[0].ToolTipText = at.MemberName ?? "";
                row.Cells[3].ToolTipText = at.AbsenceReason ?? "";
                row.Cells[4].ToolTipText = stateText;
            }
            _lblAttendeesTitle.Text = string.Format(CultureInfo.InvariantCulture, "出席名单（应到 {0} 人｜实到 {1} 人｜缺席 {2} 人）", a.ExpectedCount, a.ActualCount, a.AbsentCount);

            List<DemocraticReview> reviews = a.Reviews ?? new List<DemocraticReview>();
            foreach (DemocraticReview rv in reviews)
            {
                if (rv == null) continue;
                int idx = _dgvReviewsDetail.Rows.Add(
                    rv.MemberName ?? "",
                    string.IsNullOrWhiteSpace(rv.Grade) ? "未评定" : rv.Grade,
                    VoteText(rv.ExcellentVotes),
                    VoteText(rv.QualifiedVotes),
                    VoteText(rv.BasicQualifiedVotes),
                    VoteText(rv.UnqualifiedVotes),
                    rv.Opinion ?? "",
                    rv.Remark ?? "");
                DataGridViewRow row = _dgvReviewsDetail.Rows[idx];
                row.Tag = rv;
                row.Cells[0].ToolTipText = rv.MemberName ?? "";
                row.Cells[6].ToolTipText = rv.Opinion ?? "";
                row.Cells[7].ToolTipText = rv.Remark ?? "";
            }
            _lblReviewsTitle.Text = string.Format(CultureInfo.InvariantCulture, "民主评议结果（{0} 条）", reviews.Count);
        }

        private void FillFunds(Activity a)
        {
            _dgvFundDetail.Rows.Clear();
            ActivityFundSummary summary;
            try
            {
                summary = AppServices.Activities.GetActivityFundSummary(a.Id);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "读取活动关联经费收支失败 Id=" + a.Id);
                _lblFundSummary.Text = "读取关联经费收支失败：" + ex.Message;
                _lblFundSummary.ForeColor = Theme.AlertFg;
                return;
            }
            int count = 0;
            int incomeCount = 0;
            int expenseCount = 0;
            decimal incomeTotal = 0m;
            decimal expenseTotal = 0m;
            if (summary != null)
            {
                count = summary.Count;
                incomeCount = summary.IncomeCount;
                expenseCount = summary.ExpenseCount;
                incomeTotal = summary.IncomeTotal;
                expenseTotal = summary.ExpenseTotal;
                List<FundTransaction> list = summary.Transactions ?? new List<FundTransaction>();
                foreach (FundTransaction t in list)
                {
                    if (t == null) continue;
                    string category = !string.IsNullOrWhiteSpace(t.CategoryName) ? t.CategoryName : (t.CategoryNameSnapshot ?? "");
                    int idx = _dgvFundDetail.Rows.Add(
                        t.BizDate,
                        t.FundType ?? "",
                        EnumText.DirectionText(t.Direction),
                        category,
                        t.Summary ?? "",
                        t.Amount,
                        t.VoucherNo ?? "",
                        t.HandlerName ?? "",
                        t.ApproverName ?? "",
                        t.Remark ?? "");
                    DataGridViewRow row = _dgvFundDetail.Rows[idx];
                    row.Tag = t;
                    row.Cells[4].ToolTipText = t.Summary ?? "";
                    row.Cells[9].ToolTipText = t.Remark ?? "";
                }
            }
            if (count <= 0 && _dgvFundDetail.Rows.Count == 0)
            {
                _lblFundSummary.Text = "该活动当前未关联经费收支。";
                _lblFundSummary.ForeColor = Theme.TextMuted;
            }
            else
            {
                _lblFundSummary.Text = string.Format(
                    CultureInfo.InvariantCulture,
                    "关联经费收支：共 {0} 笔（收入 {1} 笔，合计 ¥{2}；支出 {3} 笔，合计 ¥{4}）。",
                    count, incomeCount, MoneyHelper.FormatMoney2(incomeTotal), expenseCount, MoneyHelper.FormatMoney2(expenseTotal));
                _lblFundSummary.ForeColor = Theme.TextMain;
            }
        }

        // ════════════════════════════════════════════════════════════
        // 页面生命周期 / 导航
        // ════════════════════════════════════════════════════════════

        public override void OnActivated()
        {
            if (_dgv == null) return;
            try
            {
                ReloadData(GetSelectedId());
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "激活学习会议活动页失败");
                ShowSummary("刷新活动列表失败：" + ex.Message, true);
            }
        }

        public override void HandleShortcutNew()
        {
            OnNewClick(null, EventArgs.Empty);
        }

        public void FocusActivity(long activityId)
        {
            if (activityId <= 0 || _dgv == null) return;
            try
            {
                Activity target = null;
                try { target = AppServices.Activities.GetActivity(activityId); }
                catch (Exception ex) { Logger.Warn("定位活动时读取记录失败 Id=" + activityId + "：" + ex.Message); }

                bool exists = _activities.Any(x => x != null && x.Id == activityId);
                if (!exists && target != null)
                {
                    _suppressFilterEvents = true;
                    try
                    {
                        if (_chkDateAll != null && !_chkDateAll.Checked) _chkDateAll.Checked = true;
                        if (_dtpFrom != null) _dtpFrom.Enabled = false;
                        if (_dtpTo != null) _dtpTo.Enabled = false;
                        int typeIdx = FindTypeItemFor(target);
                        if (typeIdx >= 0 && typeIdx < _cboType.Items.Count) _cboType.SelectedIndex = typeIdx;
                        if (_cboStatus != null && _cboStatus.Items.Count > 0) _cboStatus.SelectedIndex = 0;
                        if (_txtKeyword != null) _txtKeyword.Text = "";
                    }
                    finally
                    {
                        _suppressFilterEvents = false;
                    }
                }
                ReloadData(activityId);
                if (!SelectRowById(activityId))
                {
                    // 仍未找到（记录可能已被删除或不满足放宽后的条件），保持当前列表
                    UpdateSummaryLabel();
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "定位活动失败 Id=" + activityId);
            }
        }

        // ════════════════════════════════════════════════════════════
        // 新增 / 编辑 / 复制为计划 / 删除
        // ════════════════════════════════════════════════════════════

        private void OnNewClick(object sender, EventArgs e)
        {
            OpenEditor(null, false, "活动已保存。");
        }

        private void OnEditClick(object sender, EventArgs e)
        {
            EditSelected();
        }

        private void EditSelected()
        {
            int idx = SelectedRowIndex();
            if (idx < 0 || idx >= _activities.Count)
            {
                Alert("请先选择要编辑的活动。");
                return;
            }
            EditAt(idx);
        }

        private void EditAt(int idx)
        {
            if (idx < 0 || idx >= _activities.Count) return;
            Activity listed = _activities[idx];
            Activity fresh = null;
            try
            {
                fresh = AppServices.Activities.GetActivity(listed.Id);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "读取活动失败 Id=" + listed.Id);
                Alert("读取活动信息失败：" + ex.Message, "无法编辑");
                return;
            }
            if (fresh == null)
            {
                Alert("该活动不存在或已被删除，请刷新列表后重试。");
                ReloadData(null);
                return;
            }
            OpenEditor(fresh, false, "活动修改已保存。");
        }

        private void OpenEditor(Activity existing, bool forceCommittee, string savedMessage)
        {
            bool committee = forceCommittee || (existing != null && IsCommitteeType(existing.TypeCode));
            long savedId = 0;
            bool ok = false;
            try
            {
                using (ActivityEditForm form = new ActivityEditForm(committee, existing))
                {
                    ok = form.ShowDialog(FindForm()) == DialogResult.OK;
                    if (ok) savedId = form.SavedActivityId;
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "打开活动编辑窗口失败");
                Alert("打开活动编辑窗口失败：" + ex.Message, "无法编辑");
                return;
            }
            if (ok && savedId > 0) AfterChange(savedId, savedMessage);
        }

        private void OnCopyAsPlanClick(object sender, EventArgs e)
        {
            CopySelectedAsPlan();
        }

        private void CopySelectedAsPlan()
        {
            int idx = SelectedRowIndex();
            if (idx < 0 || idx >= _activities.Count)
            {
                Alert("请先选择要复制的活动。");
                return;
            }
            Activity src = _activities[idx];
            Activity draft = null;
            try
            {
                draft = AppServices.Activities.CopyAsPlan(src.Id);
            }
            catch (BusinessException bex)
            {
                Alert(bex.Message, "无法复制");
                return;
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "复制活动为计划失败 Id=" + src.Id);
                Alert("复制为计划失败：" + ex.Message, "无法复制");
                return;
            }
            if (draft == null)
            {
                Alert("未能生成计划草稿，请刷新列表后重试。", "无法复制");
                return;
            }
            OpenEditor(draft, false, "已复制为新的计划草稿并保存。");
        }

        private void OnDeleteClick(object sender, EventArgs e)
        {
            DeleteSelected();
        }

        private void DeleteSelected()
        {
            int idx = SelectedRowIndex();
            if (idx < 0 || idx >= _activities.Count)
            {
                Alert("请先选择要删除的活动。");
                return;
            }
            Activity a = _activities[idx];
            string confirm = null;
            try { confirm = AppServices.Activities.GetDeleteActivityConfirmMessage(a.Id); }
            catch (Exception ex) { Logger.Warn("生成删除确认信息失败：" + ex.Message); }
            if (string.IsNullOrWhiteSpace(confirm))
                confirm = "确认删除活动「" + (a.Title ?? "") + "」吗？";
            DialogResult r = MessageBox.Show(FindForm(), confirm, "删除确认", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (r != DialogResult.Yes) return;

            try
            {
                AppServices.Activities.DeleteActivity(a.Id);
            }
            catch (BusinessException bex)
            {
                Alert(bex.Message, "删除失败");
                ReloadData(GetSelectedId());
                return;
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "删除活动失败 Id=" + a.Id);
                Alert("删除活动失败：" + ex.Message, "删除失败");
                ReloadData(GetSelectedId());
                return;
            }

            int count = _activities.Count;
            long? nextId = null;
            if (count > 1)
            {
                int nextIdx = idx + 1 < count ? idx + 1 : idx - 1;
                if (nextIdx >= 0 && nextIdx < count) nextId = _activities[nextIdx].Id;
            }
            AfterChange(nextId, "已删除活动「" + (a.Title ?? "") + "」。");
        }

        private void AfterChange(long? selectId, string message)
        {
            try { ReloadData(selectId); }
            catch (Exception ex) { Logger.Error(ex, "保存或删除后刷新活动列表失败"); }
            try
            {
                if (Navigator != null) Navigator.RefreshAll();
            }
            catch (Exception ex)
            {
                Logger.Warn("刷新导航状态失败：" + ex.Message);
            }
            if (!string.IsNullOrEmpty(message)) Toast(message);
        }

        // ════════════════════════════════════════════════════════════
        // 导出：Word
        // ════════════════════════════════════════════════════════════

        private void OnExportWordClick(object sender, EventArgs e)
        {
            int idx = SelectedRowIndex();
            if (idx < 0 || idx >= _activities.Count)
            {
                Alert("请先选择要导出的一条活动记录。");
                return;
            }
            Activity a = _activities[idx];
            try
            {
                WordExportLayout? layout = WordExportOptionsForm.ShowOptions(FindForm(), false, new List<Activity> { a });
                if (!layout.HasValue) return;

                string suggested;
                try { suggested = WordExportService.SuggestMeetingFileName(a); }
                catch (Exception) { suggested = "会议记录.docx"; }
                string path = PickSavePath(suggested, "Word 文档 (*.docx)|*.docx", "docx", "导出 Word 会议记录");
                if (string.IsNullOrEmpty(path)) return;

                string outPath = AppServices.WordExport.ExportMeetingWord(a.Id, layout.Value, path);
                if (string.IsNullOrEmpty(outPath)) outPath = path;
                OfferOpenExportedFile(outPath, "会议记录");
            }
            catch (BusinessException bex)
            {
                Alert(bex.Message, "导出失败");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "导出会议记录 Word 失败 Id=" + a.Id);
                Alert("导出 Word 失败：" + ex.Message, "导出失败");
            }
        }

        private void OnExportBatchWordClick(object sender, EventArgs e)
        {
            try
            {
                List<Activity> selected = GetSelectedActivities();
                // 多选（≥2 行）按勾选行导出；否则按当前筛选出的全部记录导出
                List<Activity> scope = selected.Count > 1 ? selected : new List<Activity>(_activities);
                if (scope.Count == 0)
                {
                    Alert("当前列表没有可导出的活动记录。");
                    return;
                }
                WordExportLayout? layout = WordExportOptionsForm.ShowOptions(FindForm(), false, scope);
                if (!layout.HasValue) return;

                string suggested;
                try { suggested = WordExportService.SuggestMeetingBatchFileName(); }
                catch (Exception) { suggested = "会议记录汇编.docx"; }
                string path = PickSavePath(suggested, "Word 文档 (*.docx)|*.docx", "docx", "导出 Word 会议记录汇编");
                if (string.IsNullOrEmpty(path)) return;

                List<long> ids = scope.Select(x => x.Id).ToList();
                string outPath = AppServices.WordExport.ExportMeetingsWord(ids, layout.Value, path);
                if (string.IsNullOrEmpty(outPath)) outPath = path;
                OfferOpenExportedFile(outPath, scope.Count + " 篇会议记录汇编");
            }
            catch (BusinessException bex)
            {
                Alert(bex.Message, "导出失败");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "批量导出会议记录 Word 失败");
                Alert("导出 Word 失败：" + ex.Message, "导出失败");
            }
        }

        // ════════════════════════════════════════════════════════════
        // 导出：Excel
        // ════════════════════════════════════════════════════════════

        private void OnExportExcelClick(object sender, EventArgs e)
        {
            try
            {
                if (_activities.Count == 0)
                {
                    Alert("当前列表没有可导出的活动记录。");
                    return;
                }
                DateTime? from = CurrentFrom();
                DateTime? to = CurrentTo();
                string suggested;
                try { suggested = ExcelExportService.SuggestActivityDirectoryFileName(from, to); }
                catch (Exception) { suggested = "通用会议活动目录_" + DateTime.Now.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture) + ".xlsx"; }
                string path = PickSavePath(suggested, "Excel 工作簿 (*.xlsx)|*.xlsx", "xlsx", "导出会议活动目录 Excel");
                if (string.IsNullOrEmpty(path)) return;

                // 导出当前列表（保持当前筛选排序与人数统计口径）
                string outPath = AppServices.ExcelExport.ExportActivityDirectoryExcel(path, new List<Activity>(_activities));
                if (string.IsNullOrEmpty(outPath)) outPath = path;
                OfferOpenExportedFile(outPath, "会议活动目录");
            }
            catch (BusinessException bex)
            {
                Alert(bex.Message, "导出失败");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "导出会议活动目录 Excel 失败");
                Alert("导出 Excel 失败：" + ex.Message, "导出失败");
            }
        }

        private string PickSavePath(string suggested, string filter, string defaultExt, string title)
        {
            string safe = suggested ?? "";
            try { safe = MaskHelper.SafeFileName(safe); }
            catch (Exception) { }
            if (string.IsNullOrWhiteSpace(safe)) safe = "导出文件." + defaultExt;
            using (var dlg = new SaveFileDialog())
            {
                dlg.Title = title;
                dlg.Filter = filter;
                dlg.DefaultExt = defaultExt;
                dlg.AddExtension = true;
                dlg.OverwritePrompt = true;
                dlg.FileName = safe;
                try
                {
                    string dir = AppPaths.ExportDir;
                    if (!string.IsNullOrEmpty(dir))
                    {
                        if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                        dlg.InitialDirectory = dir;
                    }
                }
                catch (Exception ex)
                {
                    Logger.Warn("准备导出目录失败：" + ex.Message);
                }
                if (dlg.ShowDialog(FindForm()) != DialogResult.OK) return null;
                return dlg.FileName;
            }
        }

        private void OfferOpenExportedFile(string path, string what)
        {
            if (string.IsNullOrEmpty(path)) return;
            DialogResult open = MessageBox.Show(
                FindForm(),
                what + "导出成功！\r\n\r\n文件位置：" + path + "\r\n\r\n是否立即打开文件？",
                "导出成功",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Information);
            if (open == DialogResult.Yes)
            {
                try
                {
                    Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
                }
                catch (Exception ex)
                {
                    Logger.Warn("打开导出文件失败：" + ex.Message);
                    Alert("无法自动打开文件，请到导出目录手动打开：\r\n" + path, "无法打开文件");
                }
                return;
            }
            DialogResult openDir = MessageBox.Show(
                FindForm(),
                "是否打开导出文件所在文件夹？",
                "导出成功",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);
            if (openDir == DialogResult.Yes)
            {
                string folder = null;
                try { folder = Path.GetDirectoryName(path); }
                catch (Exception) { }
                try
                {
                    if (!string.IsNullOrEmpty(folder))
                        Process.Start(new ProcessStartInfo("explorer.exe", "\"" + folder + "\"") { UseShellExecute = true });
                }
                catch (Exception ex)
                {
                    Logger.Warn("打开导出目录失败：" + ex.Message);
                    Alert("无法打开导出目录，请手动前往：\r\n" + (folder ?? ""), "无法打开文件夹");
                }
            }
        }
    }
}
