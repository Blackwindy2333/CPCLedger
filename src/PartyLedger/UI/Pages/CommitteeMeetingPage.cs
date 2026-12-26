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
    /// 支部委员会会议台账页：支委会会议专属列表（会议时间、名称、扩大会、主持人、记录人、应到/实到/缺席人数、
    /// 出席人员、缺席及原因、议题），下方常驻显示“会议议定事项（决议） / 责任分工与完成时限 / 落实情况备注”
    /// 三个只读框、会议地点/列席人员/主要内容，以及关联经费收支只读列表；支持 Word 与 Excel 台账导出。
    /// </summary>
    public class CommitteeMeetingPage : AppPageBase, IActivityTarget
    {
        // ── 状态数据 ────────────────────────────────────────────────
        private readonly List<Activity> _activities = new List<Activity>();
        private Activity _current;
        private Activity _currentDetail;
        private bool _filling;
        private bool _suppressFilterEvents;
        private Font _fontBold;

        // ── 页面骨架 ────────────────────────────────────────────────
        private Label _lblTitle;
        private FlowLayoutPanel _toolbar;
        private DataGridView _dgv;
        private Label _lblSummary;

        // ── 筛选控件 ────────────────────────────────────────────────
        private DateTimePicker _dtpFrom;
        private DateTimePicker _dtpTo;
        private CheckBox _chkDateAll;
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

        // ── 详情区 ──────────────────────────────────────────────────
        private TextBox _txtDecision;
        private TextBox _txtDuty;
        private TextBox _txtImplementation;
        private TextBox _txtLocation;
        private TextBox _txtGuests;
        private TextBox _txtContent;
        private Label _lblFundSummary;
        private DataGridView _dgvFundDetail;

        public override PageKey Key { get { return PageKey.Committee; } }

        public CommitteeMeetingPage(INavigator navigator)
            : base(navigator)
        {
            Name = "CommitteeMeetingPage";
            AutoScroll = false;
            _fontBold = new Font(Theme.BaseFont, FontStyle.Bold);
            BuildUi();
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
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 42F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 58F));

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
                Text = "支部委员会会议台账",
                AutoSize = true,
                Font = new Font(Theme.BaseFont.FontFamily, 12.5F, FontStyle.Bold),
                ForeColor = Theme.Primary,
                Margin = new Padding(0, 2, 12, 2)
            };
            var lblSub = new Label
            {
                Name = "lblSubTitle",
                Text = "（支委会会议专属台账：议定事项、责任分工、落实情况及关联经费收支）",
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
                Margin = new Padding(0, 7, 12, 3)
            };
            _chkDateAll.CheckedChanged += OnDateAllChanged;
            bar.Controls.Add(_chkDateAll);

            bar.Controls.Add(MakeFieldLabel("关键字："));
            _txtKeyword = new TextBox
            {
                Name = "txtKeyword",
                Width = 200,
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

            _btnNew = Theme.MakeButton("新增支委会", OnNewClick, true);
            _btnNew.Name = "btnNew";
            _btnEdit = Theme.MakeButton("编辑", OnEditClick);
            _btnEdit.Name = "btnEdit";
            _btnDelete = Theme.MakeButton("删除", OnDeleteClick);
            _btnDelete.Name = "btnDelete";
            _btnCopyAsPlan = Theme.MakeButton("复制为计划", OnCopyAsPlanClick);
            _btnCopyAsPlan.Name = "btnCopyAsPlan";
            _btnExportWord = Theme.MakeButton("导出会议记录Word", OnExportWordClick);
            _btnExportWord.Name = "btnExportWord";
            _btnExportBatchWord = Theme.MakeButton("批量导出Word汇编", OnExportBatchWordClick);
            _btnExportBatchWord.Name = "btnExportBatchWord";
            _btnExportExcel = Theme.MakeButton("导出支委会台账Excel", OnExportExcelClick);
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
                Name = "dgvCommittee",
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

            var cStart = Theme.FixedTextCol("StartTime", "会议时间", 126);
            cStart.DefaultCellStyle.Format = "yyyy-MM-dd HH:mm";
            var cTitle = Theme.TextCol("Title", "会议名称", 150F);
            cTitle.MinimumWidth = Theme.ScalePixels(110);
            var cExpanded = Theme.FixedTextCol("ExpandedText", "扩大会", 54, DataGridViewContentAlignment.MiddleCenter);
            var cStatus = Theme.FixedTextCol("Status", "状态", 62, DataGridViewContentAlignment.MiddleCenter);
            cStatus.DefaultCellStyle.Font = _fontBold;
            var cHost = Theme.FixedTextCol("HostName", "主持人", 60);
            var cRecorder = Theme.FixedTextCol("RecorderName", "记录人", 62);
            var cExpected = Theme.FixedTextCol("ExpectedCount", "应到人数", 64, DataGridViewContentAlignment.MiddleCenter);
            var cActual = Theme.FixedTextCol("ActualCount", "实到人数", 64, DataGridViewContentAlignment.MiddleCenter);
            var cAbsent = Theme.FixedTextCol("AbsentCount", "缺席人数", 64, DataGridViewContentAlignment.MiddleCenter);
            var cPresent = Theme.TextCol("PresentNames", "出席人员", 140F);
            cPresent.MinimumWidth = Theme.ScalePixels(70);
            var cAbsentText = Theme.TextCol("AbsentText", "缺席及原因", 124F);
            cAbsentText.MinimumWidth = Theme.ScalePixels(90);
            var cTopics = Theme.TextCol("Topics", "议题", 200F);
            cTopics.MinimumWidth = Theme.ScalePixels(100);

            _dgv.Columns.AddRange(new DataGridViewColumn[]
            {
                cStart, cTitle, cExpanded, cStatus, cHost, cRecorder, cExpected, cActual, cAbsent, cPresent, cAbsentText, cTopics
            });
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
                BackColor = Color.White,
                Padding = new Padding(0),
                Margin = new Padding(0)
            };
            var layout = new TableLayoutPanel
            {
                Name = "detailLayout",
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                BackColor = Color.White,
                Padding = new Padding(8, 6, 8, 4),
                Margin = new Padding(0)
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            layout.Controls.Add(BuildResolutionPanel(), 0, 0);
            layout.Controls.Add(BuildInfoPanel(), 1, 0);

            _lblSummary = new Label
            {
                Name = "lblSummary",
                Dock = DockStyle.Bottom,
                AutoSize = false,
                Height = 22,
                AutoEllipsis = true,
                TextAlign = ContentAlignment.MiddleLeft,
                ForeColor = Theme.TextMuted,
                BackColor = Color.White,
                Padding = new Padding(8, 2, 0, 0)
            };
            host.Controls.Add(layout);
            host.Controls.Add(_lblSummary);
            return host;
        }

        private GroupBox MakeDetailGroup(string name, string title, string boxName, out TextBox box)
        {
            box = new TextBox
            {
                Name = boxName,
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                TabStop = false,
                BorderStyle = BorderStyle.None,
                BackColor = Color.White,
                ForeColor = Theme.TextMain,
                Font = Theme.BaseFont,
                ScrollBars = ScrollBars.Vertical,
                WordWrap = true,
                Text = "—"
            };
            var grp = new GroupBox
            {
                Name = name,
                Text = title,
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                ForeColor = Theme.Primary,
                Font = _fontBold,
                Padding = new Padding(8, 6, 8, 8),
                Margin = new Padding(0, 0, 0, 5)
            };
            grp.Controls.Add(box);
            return grp;
        }

        private Control BuildResolutionPanel()
        {
            var left = new TableLayoutPanel
            {
                Name = "resolutionLayout",
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                BackColor = Color.White,
                Margin = new Padding(0, 0, 8, 0),
                Padding = new Padding(0)
            };
            left.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            left.RowStyles.Add(new RowStyle(SizeType.Percent, 36F));
            left.RowStyles.Add(new RowStyle(SizeType.Percent, 32F));
            left.RowStyles.Add(new RowStyle(SizeType.Percent, 32F));

            TextBox boxDecision;
            GroupBox grpDecision = MakeDetailGroup("grpDecision", "会议议定事项（决议）", "txtDecision", out boxDecision);
            _txtDecision = boxDecision;
            TextBox boxDuty;
            GroupBox grpDuty = MakeDetailGroup("grpDuty", "责任分工与完成时限", "txtDutyAndDeadline", out boxDuty);
            _txtDuty = boxDuty;
            TextBox boxImpl;
            GroupBox grpImpl = MakeDetailGroup("grpImpl", "落实情况备注", "txtImplementationNote", out boxImpl);
            _txtImplementation = boxImpl;

            left.Controls.Add(grpDecision, 0, 0);
            left.Controls.Add(grpDuty, 0, 1);
            left.Controls.Add(grpImpl, 0, 2);
            return left;
        }

        private static Label MakeInfoCaption(string text)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                ForeColor = Theme.TextMuted,
                BackColor = Color.White,
                Margin = new Padding(0, 6, 10, 4),
                UseMnemonic = false
            };
        }

        private static TextBox MakeInfoValueBox(string name)
        {
            return new TextBox
            {
                Name = name,
                ReadOnly = true,
                TabStop = false,
                BorderStyle = BorderStyle.None,
                BackColor = Color.White,
                ForeColor = Theme.TextMain,
                Font = Theme.BaseFont,
                AutoSize = false,
                Height = 22,
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 3, 0, 3),
                Text = "—"
            };
        }

        private Control BuildInfoPanel()
        {
            var right = new TableLayoutPanel
            {
                Name = "infoLayout",
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 5,
                BackColor = Color.White,
                Margin = new Padding(8, 0, 0, 0),
                Padding = new Padding(0)
            };
            right.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            right.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            right.RowStyles.Add(new RowStyle(SizeType.Absolute, 96F));
            right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            right.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            _txtLocation = MakeInfoValueBox("txtLocation");
            _txtLocation.Margin = new Padding(0, 3, 0, 1);
            right.Controls.Add(MakeInfoCaption("会议地点"), 0, 0);
            right.Controls.Add(_txtLocation, 1, 0);

            _txtGuests = MakeInfoValueBox("txtGuests");
            _txtGuests.Margin = new Padding(0, 3, 0, 1);
            right.Controls.Add(MakeInfoCaption("列席人员"), 0, 1);
            right.Controls.Add(_txtGuests, 1, 1);

            _txtContent = new TextBox
            {
                Name = "txtContent",
                Multiline = true,
                ReadOnly = true,
                TabStop = false,
                ScrollBars = ScrollBars.Vertical,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = Color.White,
                ForeColor = Theme.TextMain,
                Font = Theme.BaseFont,
                WordWrap = true,
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 2, 0, 4),
                Text = "—"
            };
            Label lblContent = MakeInfoCaption("主要内容");
            lblContent.Margin = new Padding(0, 8, 10, 4);
            right.Controls.Add(lblContent, 0, 2);
            right.Controls.Add(_txtContent, 1, 2);

            _lblFundSummary = new Label
            {
                Name = "lblFundSummary",
                Text = "该支委会会议当前未关联经费收支。",
                AutoSize = false,
                Dock = DockStyle.Fill,
                Height = 24,
                AutoEllipsis = true,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = _fontBold,
                ForeColor = Theme.TextMuted,
                BackColor = Color.White,
                Margin = new Padding(0, 6, 0, 3),
                UseMnemonic = false
            };
            right.Controls.Add(_lblFundSummary, 0, 3);
            right.SetColumnSpan(_lblFundSummary, 2);

            _dgvFundDetail = BuildFundsGrid();
            right.Controls.Add(_dgvFundDetail, 0, 4);
            right.SetColumnSpan(_dgvFundDetail, 2);
            return right;
        }

        private DataGridView BuildFundsGrid()
        {
            var g = new DataGridView
            {
                Name = "dgvFundDetail",
                Dock = DockStyle.Fill,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                AllowUserToResizeRows = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
            };
            Theme.StyleGrid(g);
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

        // ════════════════════════════════════════════════════════════
        // 筛选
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

        private string CurrentKeyword()
        {
            return _txtKeyword != null ? (_txtKeyword.Text ?? "").Trim() : "";
        }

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
                Logger.Error(ex, "刷新支委会会议台账页失败");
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
                catch (Exception ex) { Logger.Warn("设置当前支委会会议行失败：" + ex.Message); }
                _dgv.Rows[idx].Selected = true;
                try
                {
                    if (idx < _dgv.RowCount) _dgv.FirstDisplayedScrollingRowIndex = idx;
                }
                catch (Exception ex) { Logger.Warn("滚动到支委会会议行失败：" + ex.Message); }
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

        private static string Summarize(string text, int maxLength)
        {
            if (string.IsNullOrWhiteSpace(text)) return "";
            string s = text.Replace("\r\n", " ").Replace('\r', ' ').Replace('\n', ' ').Replace('\t', ' ');
            s = string.Join(" ", s.Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries));
            if (s.Length > maxLength) s = s.Substring(0, maxLength) + "…";
            return s;
        }

        private static object[] BuildRowValues(Activity a)
        {
            return new object[]
            {
                a.StartTime,
                a.Title ?? "",
                a.IsExpanded ? "是" : "否",
                EnumText.ActivityStatusText(a.Status),
                a.HostName ?? "",
                a.RecorderName ?? "",
                a.ExpectedCount,
                a.ActualCount,
                a.AbsentCount,
                a.PresentNamesText ?? "",
                a.AbsentText ?? "",
                Summarize(a.Topics, 80)
            };
        }

        private void ReloadData(long? selectId)
        {
            if (_dgv == null) return;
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
                loaded = AppServices.Activities.GetCommitteeMeetings(from, to, CurrentKeyword());
                if (loaded == null) loaded = new List<Activity>();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载支委会会议台账失败");
                _activities.Clear();
                _current = null;
                _currentDetail = null;
                _filling = true;
                try { _dgv.Rows.Clear(); }
                finally { _filling = false; }
                UpdateDetails();
                UpdateCommandStates();
                ShowSummary("加载支委会会议台账失败：" + ex.Message, true);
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
                    row.Cells["col_HostName"].ToolTipText = a.HostName ?? "";
                    row.Cells["col_RecorderName"].ToolTipText = a.RecorderName ?? "";
                    row.Cells["col_PresentNames"].ToolTipText = a.PresentNamesText ?? "";
                    row.Cells["col_AbsentText"].ToolTipText = a.AbsentText ?? "";
                    row.Cells["col_Topics"].ToolTipText = a.Topics ?? "";
                }
                int sel = -1;
                if (wantId.HasValue && wantId.Value > 0) sel = _activities.FindIndex(x => x.Id == wantId.Value);
                if (sel < 0 && _activities.Count > 0) sel = 0;
                if (sel >= 0)
                {
                    try { _dgv.CurrentCell = _dgv.Rows[sel].Cells[0]; }
                    catch (Exception ex) { Logger.Warn("设置支委会列表当前行失败：" + ex.Message); }
                    _dgv.Rows[sel].Selected = true;
                    try { _dgv.FirstDisplayedScrollingRowIndex = sel; }
                    catch (Exception ex) { Logger.Warn("滚动支委会列表失败：" + ex.Message); }
                }
            }
            catch (Exception ex)
            {
                fillError = true;
                Logger.Error(ex, "填充支委会会议台账失败");
                ShowSummary("加载支委会会议台账失败：" + ex.Message, true);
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
                ShowSummary("共 0 条支委会会议记录。可调整筛选条件后点击「查询」，或点击「新增支委会」登记会议。", false);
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
            string text = string.Format(CultureInfo.InvariantCulture, "共 {0} 条支委会会议记录，已选中 {1} 行。", _activities.Count, selected);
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
            Logger.Warn("支委会列表数据显示异常：" + (e.Exception != null ? e.Exception.Message : ""));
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

        private void ClearDetails()
        {
            SetBox(_txtDecision, "—");
            SetBox(_txtDuty, "—");
            SetBox(_txtImplementation, "—");
            SetBox(_txtLocation, "—");
            SetBox(_txtGuests, "—");
            SetBox(_txtContent, "—");
            if (_dgvFundDetail != null) _dgvFundDetail.Rows.Clear();
            if (_lblFundSummary != null)
            {
                _lblFundSummary.Text = "该支委会会议当前未关联经费收支。";
                _lblFundSummary.ForeColor = Theme.TextMuted;
            }
        }

        private void UpdateDetails()
        {
            if (_txtDecision == null) return;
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
                Logger.Warn("读取支委会会议详情失败 Id=" + a.Id + "：" + ex.Message);
            }
            _currentDetail = detail;
            try
            {
                SetBox(_txtDecision, OrDash(detail.Decision));
                SetBox(_txtDuty, OrDash(detail.DutyAndDeadline));
                SetBox(_txtImplementation, OrDash(detail.ImplementationNote));
                SetBox(_txtLocation, OrDash(detail.Location));
                SetBox(_txtGuests, OrDash(detail.GuestsText));
                SetBox(_txtContent, OrDash(detail.Content));
            }
            catch (Exception ex)
            {
                Logger.Warn("填充支委会会议详情失败 Id=" + a.Id + "：" + ex.Message);
            }
            try { FillFunds(detail); }
            catch (Exception ex) { Logger.Warn("填充支委会关联经费收支失败 Id=" + a.Id + "：" + ex.Message); }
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
                Logger.Error(ex, "读取支委会活动关联经费收支失败 Id=" + a.Id);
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
                _lblFundSummary.Text = "该支委会会议当前未关联经费收支。";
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
                Logger.Error(ex, "激活支委会会议台账页失败");
                ShowSummary("刷新支委会会议台账失败：" + ex.Message, true);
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
                catch (Exception ex) { Logger.Warn("定位支委会会议时读取记录失败 Id=" + activityId + "：" + ex.Message); }

                bool exists = _activities.Any(x => x != null && x.Id == activityId);
                if (!exists && target != null)
                {
                    _suppressFilterEvents = true;
                    try
                    {
                        if (_chkDateAll != null && !_chkDateAll.Checked) _chkDateAll.Checked = true;
                        if (_dtpFrom != null) _dtpFrom.Enabled = false;
                        if (_dtpTo != null) _dtpTo.Enabled = false;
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
                    UpdateSummaryLabel();
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "定位支委会会议失败 Id=" + activityId);
            }
        }

        // ════════════════════════════════════════════════════════════
        // 新增 / 编辑 / 复制为计划 / 删除
        // ════════════════════════════════════════════════════════════

        private void OnNewClick(object sender, EventArgs e)
        {
            OpenEditor(null, "支委会会议已保存。");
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
                Alert("请先选择要编辑的支委会会议。");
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
                Logger.Error(ex, "读取支委会会议失败 Id=" + listed.Id);
                Alert("读取会议信息失败：" + ex.Message, "无法编辑");
                return;
            }
            if (fresh == null)
            {
                Alert("该会议不存在或已被删除，请刷新列表后重试。");
                ReloadData(null);
                return;
            }
            OpenEditor(fresh, "支委会会议修改已保存。");
        }

        /// <summary>以支委会模式（committeeMode=true）打开会议编辑窗口；existing 为 null 或 Id&lt;=0 时表示新增。</summary>
        private void OpenEditor(Activity existing, string savedMessage)
        {
            long savedId = 0;
            bool ok = false;
            try
            {
                using (ActivityEditForm form = new ActivityEditForm(true, existing))
                {
                    ok = form.ShowDialog(FindForm()) == DialogResult.OK;
                    if (ok) savedId = form.SavedActivityId;
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "打开支委会会议编辑窗口失败");
                Alert("打开会议编辑窗口失败：" + ex.Message, "无法编辑");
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
                Alert("请先选择要复制的支委会会议。");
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
                Logger.Error(ex, "复制支委会会议为计划失败 Id=" + src.Id);
                Alert("复制为计划失败：" + ex.Message, "无法复制");
                return;
            }
            if (draft == null)
            {
                Alert("未能生成计划草稿，请刷新列表后重试。", "无法复制");
                return;
            }
            OpenEditor(draft, "已复制为新的计划草稿并保存。");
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
                Alert("请先选择要删除的支委会会议。");
                return;
            }
            Activity a = _activities[idx];
            string confirm = null;
            try { confirm = AppServices.Activities.GetDeleteActivityConfirmMessage(a.Id); }
            catch (Exception ex) { Logger.Warn("生成删除确认信息失败：" + ex.Message); }
            if (string.IsNullOrWhiteSpace(confirm))
                confirm = "确认删除会议「" + (a.Title ?? "") + "」吗？";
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
                Logger.Error(ex, "删除支委会会议失败 Id=" + a.Id);
                Alert("删除失败：" + ex.Message, "删除失败");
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
            AfterChange(nextId, "已删除会议「" + (a.Title ?? "") + "」。");
        }

        private void AfterChange(long? selectId, string message)
        {
            try { ReloadData(selectId); }
            catch (Exception ex) { Logger.Error(ex, "保存或删除后刷新支委会会议列表失败"); }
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
                Alert("请先选择要导出的一条支委会会议记录。");
                return;
            }
            Activity a = _activities[idx];
            try
            {
                WordExportLayout? layout = WordExportOptionsForm.ShowOptions(FindForm(), true, new List<Activity> { a });
                if (!layout.HasValue) return;

                string suggested;
                try { suggested = WordExportService.SuggestCommitteeMeetingFileName(a); }
                catch (Exception) { suggested = "支委会会议记录.docx"; }
                string path = PickSavePath(suggested, "Word 文档 (*.docx)|*.docx", "docx", "导出支委会会议记录 Word");
                if (string.IsNullOrEmpty(path)) return;

                string outPath = AppServices.WordExport.ExportCommitteeMeetingWord(a.Id, layout.Value, path);
                if (string.IsNullOrEmpty(outPath)) outPath = path;
                OfferOpenExportedFile(outPath, "支委会会议记录");
            }
            catch (BusinessException bex)
            {
                Alert(bex.Message, "导出失败");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "导出支委会会议记录 Word 失败 Id=" + a.Id);
                Alert("导出 Word 失败：" + ex.Message, "导出失败");
            }
        }

        private void OnExportBatchWordClick(object sender, EventArgs e)
        {
            try
            {
                List<Activity> selected = GetSelectedActivities();
                // 多选（≥2 行）按勾选行导出；否则按当前筛选出的全部支委会会议导出
                List<Activity> scope = selected.Count > 1 ? selected : new List<Activity>(_activities);
                if (scope.Count == 0)
                {
                    Alert("当前列表没有可导出的支委会会议记录。");
                    return;
                }
                WordExportLayout? layout = WordExportOptionsForm.ShowOptions(FindForm(), true, scope);
                if (!layout.HasValue) return;

                string suggested;
                try { suggested = WordExportService.SuggestCommitteeMeetingBatchFileName(); }
                catch (Exception) { suggested = "支部委员会会议记录汇编.docx"; }
                string path = PickSavePath(suggested, "Word 文档 (*.docx)|*.docx", "docx", "导出支委会 Word 会议记录汇编");
                if (string.IsNullOrEmpty(path)) return;

                List<long> ids = scope.Select(x => x.Id).ToList();
                string outPath = AppServices.WordExport.ExportCommitteeMeetingsWord(ids, layout.Value, path);
                if (string.IsNullOrEmpty(outPath)) outPath = path;
                OfferOpenExportedFile(outPath, scope.Count + " 篇支委会会议记录汇编");
            }
            catch (BusinessException bex)
            {
                Alert(bex.Message, "导出失败");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "批量导出支委会会议记录 Word 失败");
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
                    Alert("当前列表没有可导出的支委会会议记录。");
                    return;
                }
                string suggested;
                try { suggested = ExcelExportService.SuggestCommitteeLedgerFileName(); }
                catch (Exception) { suggested = "支部委员会会议台账_" + DateTime.Now.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture) + ".xlsx"; }
                string path = PickSavePath(suggested, "Excel 工作簿 (*.xlsx)|*.xlsx", "xlsx", "导出支委会会议台账 Excel");
                if (string.IsNullOrEmpty(path)) return;

                // 导出当前列表（保持当前筛选结果、排序与人数统计口径）
                string outPath = AppServices.ExcelExport.ExportCommitteeLedgerExcel(path, new List<Activity>(_activities));
                if (string.IsNullOrEmpty(outPath)) outPath = path;
                OfferOpenExportedFile(outPath, "支部委员会会议台账");
            }
            catch (BusinessException bex)
            {
                Alert(bex.Message, "导出失败");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "导出支委会会议台账 Excel 失败");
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
