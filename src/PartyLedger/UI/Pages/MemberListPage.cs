using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Data;
using PartyLedger.Models;
using PartyLedger.Services;
using PartyLedger.Utils;

namespace PartyLedger.UI
{
    /// <summary>
    /// 党员信息管理页（计划 §7.2 第 2 节）。
    /// 上方：搜索（姓名/身份证号/联系电话/工作单位）+ 党员状态筛选 + 工具栏（新增/编辑/删除/考勤豁免/导入Excel/下载模板/导出名册及党费明细Excel/身份证脱敏切换/刷新）。
    /// 中部：11 列只读党员列表（本月党费着色：已缴绿色、未缴浅黄底深黄字、"/" 灰色、未录入/— 灰字）。
    /// 下方：随选中行实时刷新的 3 个只读 Tab —— 基本档案（完整身份证号 + 复制）、党费缴纳情况（按年 12 个月 + 合计）、参会与民主评议（历年记录，双击可打开对应会议/活动）。
    /// </summary>
    public class MemberListPage : AppPageBase, IMemberTarget
    {
        // ── 内部小类型 ──────────────────────────────────────────────
        private sealed class RosterOption
        {
            public readonly string Text;
            public readonly string Value;
            public RosterOption(string text, string value) { Text = text; Value = value; }
            public override string ToString() { return Text; }
        }

        private sealed class AttendRow
        {
            public Activity Activity;
            public ActivityAttendee Attendee;
        }

        // ── 状态 ────────────────────────────────────────────────────
        private readonly List<Member> _members = new List<Member>();
        private Member _selected;
        private long _selectedId;
        private int _dueYear;
        private bool _maskIdCard = true;
        private bool _filling;
        private bool _dialogOpen;
        private RosterOption _optOnRoster;
        private RosterOption _optTransferred;
        private RosterOption _optAll;

        // ── 主界面控件 ──────────────────────────────────────────────
        private TextBox _txtKeyword;
        private ComboBox _cmbRoster;
        private Label _lblCount;
        private DataGridView _dgvMembers;
        private TabControl _tabs;

        private Button _btnAdd;
        private Button _btnEdit;
        private Button _btnDelete;
        private Button _btnExempt;
        private Button _btnImport;
        private Button _btnTemplate;
        private Button _btnExport;
        private Button _btnMask;
        private Button _btnRefresh;

        // ── Tab1 基本档案 ───────────────────────────────────────────
        private Label _lblProfileHint;
        private Button _btnCopyIdCard;
        private DataGridView _dgvProfile;

        // ── Tab2 党费缴纳情况 ───────────────────────────────────────
        private NumericUpDown _numYear;
        private Label _lblDuesSummary;
        private Label _lblDuesWarn;
        private DataGridView _dgvDues;
        private Button _btnGoDues;

        // ── Tab3 参会与民主评议 ─────────────────────────────────────
        private Label _lblAttendTitle;
        private DataGridView _dgvAttend;
        private Label _lblReviewTitle;
        private DataGridView _dgvReviews;

        // ════════════════════════════════════════════════════════════
        // 构造
        // ════════════════════════════════════════════════════════════

        public MemberListPage(INavigator navigator) : base(navigator)
        {
            Name = "MemberListPage";
            _dueYear = DateTime.Today.Year;
            LoadMaskSetting();
            _filling = true;
            try
            {
                BuildUi();
            }
            finally
            {
                _filling = false;
            }
            UpdateMaskButton();
            ReloadMembers(0);
        }

        public override PageKey Key { get { return PageKey.Members; } }

        public override void OnActivated()
        {
            try
            {
                LoadMaskSetting();
                UpdateMaskButton();
                ReloadMembers(_selectedId);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "激活党员信息页失败");
            }
        }

        public override void HandleShortcutNew()
        {
            AddMemberClick(this, EventArgs.Empty);
        }

        // ════════════════════════════════════════════════════════════
        // 对外公共方法（IMemberTarget / 主窗体菜单调用）
        // ════════════════════════════════════════════════════════════

        /// <summary>IMemberTarget：定位并选中指定党员（不在当前筛选结果中时自动清空条件并切到「全部党员」）。</summary>
        public void FocusMember(long memberId)
        {
            ShowMember(memberId);
        }

        /// <summary>定位并选中指定党员；不在当前列表时放宽筛选后重新加载定位。</summary>
        public void ShowMember(long memberId)
        {
            if (IsDisposed || memberId <= 0) return;
            int idx = FindRowIndex(memberId);
            if (idx >= 0)
            {
                SelectRow(idx);
                return;
            }
            _filling = true;
            try
            {
                if (_txtKeyword != null) _txtKeyword.Text = "";
                if (_cmbRoster != null) _cmbRoster.SelectedItem = _optAll;
            }
            finally
            {
                _filling = false;
            }
            ReloadMembers(memberId);
            if (FindRowIndex(memberId) < 0) Logger.Warn("党员列表定位失败：未找到 Id=" + memberId);
        }

        /// <summary>设置并持久化身份证号脱敏显示开关，刷新列表。</summary>
        public void ToggleMask()
        {
            bool newVal = !_maskIdCard;
            try
            {
                AppServices.Settings.Set(AppSettingKeys.IdCardMaskInList, newVal ? "1" : "0");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "保存身份证号脱敏显示设置失败");
                Alert("保存脱敏显示设置失败：" + ex.Message, "身份证号脱敏");
                return;
            }
            _maskIdCard = newVal;
            UpdateMaskButton();
            Logger.Info("身份证号列表脱敏显示已" + (_maskIdCard ? "开启" : "关闭"));
            ReloadMembers(_selectedId);
            // 通知主窗体刷新菜单勾选/状态栏（RefreshCurrentPage 会再次调用 OnActivated 重读设置，无副作用）
            try { Navigator.RefreshCurrentPage(); }
            catch (Exception ex) { Logger.Warn("同步主窗体脱敏菜单状态失败：" + ex.Message); }
        }

        /// <summary>选择 .xlsx 文件并打开导入预览对话框（校验、跳过/覆盖、导入、导出错误报告在预览窗体完成）。</summary>
        public void OpenImportExcelDialog()
        {
            try
            {
                string path = null;
                using (var ofd = new OpenFileDialog())
                {
                    ofd.Title = "选择要导入的党员 Excel 文件";
                    ofd.Filter = "Excel 工作簿 (*.xlsx)|*.xlsx|所有文件 (*.*)|*.*";
                    ofd.CheckFileExists = true;
                    ofd.CheckPathExists = true;
                    ofd.Multiselect = false;
                    try
                    {
                        string dir = AppPaths.ExportDir;
                        if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir)) ofd.InitialDirectory = dir;
                    }
                    catch (Exception ex)
                    {
                        Logger.Warn("准备导入对话框初始目录失败：" + ex.Message);
                    }
                    if (ofd.ShowDialog(FindForm()) != DialogResult.OK) return;
                    path = ofd.FileName;
                }

                long focusId = _selectedId;
                using (var f = new ExcelImportPreviewForm(path))
                {
                    f.ShowDialog(FindForm());
                    if (f.Changed && f.Result != null)
                    {
                        Logger.Info("党员 Excel 导入完成：新增 " + f.Result.InsertedCount.ToString(CultureInfo.InvariantCulture) +
                                    " 人，覆盖更新 " + f.Result.UpdatedCount.ToString(CultureInfo.InvariantCulture) + " 人。");
                        if (f.Result.InsertedIds != null && f.Result.InsertedIds.Count == 1) focusId = f.Result.InsertedIds[0];
                        ReloadAndFocus(focusId);
                    }
                    else if (f.ImportSucceeded)
                    {
                        // 没有实际写入（例如全部通过才导入但被中止）：仅刷新列表状态
                        ReloadMembers(_selectedId);
                    }
                }
            }
            catch (BusinessException ex)
            {
                Alert(ex.Message, "导入党员");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "打开党员导入预览失败");
                Alert("打开导入预览失败：" + ex.Message, "导入党员");
            }
        }

        /// <summary>导出当前筛选列表的《党员名册及年度党费明细.xlsx》（先确认年度与敏感信息，再选保存位置）。</summary>
        public void ExportRosterExcel()
        {
            try
            {
                ExportRosterCore();
            }
            catch (BusinessException ex)
            {
                Alert(ex.Message, "导出党员名册");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "导出党员名册及年度党费明细失败");
                Alert("导出失败：" + ex.Message, "导出党员名册");
            }
        }

        // ════════════════════════════════════════════════════════════
        // 界面构建
        // ════════════════════════════════════════════════════════════

        private static Label ToolLabel(string text)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                Margin = new Padding(4, 8, 2, 3),
                UseMnemonic = false
            };
        }

        private Button MakeToolButton(string text, EventHandler click, bool primary, string name)
        {
            Button b = Theme.MakeButton(text, click, primary);
            b.Name = name;
            return b;
        }

        private void BuildUi()
        {
            var root = new TableLayoutPanel
            {
                Name = "rootLayout",
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                BackColor = Theme.WindowBack,
                Padding = new Padding(8, 6, 8, 8)
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 52F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 48F));

            // ── 工具栏 ────────────────────────────────────────────
            FlowLayoutPanel toolbar = Theme.Toolbar();
            toolbar.Name = "memberToolbar";
            toolbar.Dock = DockStyle.Fill;

            toolbar.Controls.Add(ToolLabel("搜索（姓名/身份证号/电话/单位）："));
            _txtKeyword = new TextBox
            {
                Name = "txtKeyword",
                Width = 190,
                Margin = new Padding(0, 5, 8, 3)
            };
            _txtKeyword.TextChanged += KeywordChanged;
            toolbar.Controls.Add(_txtKeyword);

            toolbar.Controls.Add(ToolLabel("党员状态："));
            _optOnRoster = new RosterOption("在册党员（未转出）", "OnRoster");
            _optTransferred = new RosterOption("已转出党员", "Transferred");
            _optAll = new RosterOption("全部党员", "All");
            _cmbRoster = new ComboBox
            {
                Name = "cmbRoster",
                DropDownStyle = ComboBoxStyle.DropDownList,
                Width = 150,
                Margin = new Padding(0, 5, 8, 3)
            };
            _cmbRoster.Items.Add(_optOnRoster);
            _cmbRoster.Items.Add(_optTransferred);
            _cmbRoster.Items.Add(_optAll);
            _cmbRoster.SelectedIndex = 0;
            _cmbRoster.SelectedIndexChanged += RosterChanged;
            toolbar.Controls.Add(_cmbRoster);

            _btnAdd = MakeToolButton("新增", AddMemberClick, true, "btnAdd");
            _btnEdit = MakeToolButton("编辑", delegate { EditSelectedMember(); }, false, "btnEdit");
            _btnDelete = MakeToolButton("删除", DeleteSelectedMember, false, "btnDelete");
            _btnExempt = MakeToolButton("考勤豁免", ExemptClick, false, "btnExempt");
            _btnImport = MakeToolButton("导入Excel", ImportClick, false, "btnImport");
            _btnTemplate = MakeToolButton("下载导入模板", TemplateClick, false, "btnTemplate");
            _btnExport = MakeToolButton("导出名册及党费明细Excel", ExportClick, false, "btnExport");
            _btnMask = MakeToolButton("身份证脱敏：已开启", MaskClick, false, "btnMask");
            _btnRefresh = MakeToolButton("刷新", RefreshClick, false, "btnRefresh");

            toolbar.Controls.Add(_btnAdd);
            toolbar.Controls.Add(_btnEdit);
            toolbar.Controls.Add(_btnDelete);
            toolbar.Controls.Add(_btnExempt);
            toolbar.Controls.Add(_btnImport);
            toolbar.Controls.Add(_btnTemplate);
            toolbar.Controls.Add(_btnExport);
            toolbar.Controls.Add(_btnMask);
            toolbar.Controls.Add(_btnRefresh);

            _lblCount = new Label
            {
                Name = "lblMemberCount",
                AutoSize = true,
                ForeColor = Theme.TextMuted,
                Margin = new Padding(8, 8, 2, 3),
                UseMnemonic = false
            };
            toolbar.Controls.Add(_lblCount);
            root.Controls.Add(toolbar, 0, 0);

            // ── 党员列表 ──────────────────────────────────────────
            _dgvMembers = new DataGridView
            {
                Name = "dgvMembers",
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 0, 0, 4)
            };
            Theme.StyleGrid(_dgvMembers);
            _dgvMembers.Columns.Add(Theme.TextCol("Name", "姓名", 64F));
            _dgvMembers.Columns.Add(Theme.TextCol("IdCard", "身份证号", 132F, DataGridViewContentAlignment.MiddleCenter));
            _dgvMembers.Columns.Add(Theme.TextCol("Phone", "联系电话", 86F, DataGridViewContentAlignment.MiddleCenter));
            _dgvMembers.Columns.Add(Theme.TextCol("WorkUnit", "工作单位", 118F));
            _dgvMembers.Columns.Add(Theme.TextCol("AdminDuty", "行政职务", 66F));
            _dgvMembers.Columns.Add(Theme.TextCol("WorkUnitAddress", "单位地址", 108F));
            _dgvMembers.Columns.Add(Theme.TextCol("JoinDate", "入党时间", 76F, DataGridViewContentAlignment.MiddleCenter));
            // 两个日期列标题均为 7 个汉字；除权重外再给最低列宽兜底，避免高 DPI
            // 下表头被折成“前 6 字 + 尾字”两行。
            var colJoinBranch = Theme.TextCol("JoinBranchDate", "进入本支部日期", 120F, DataGridViewContentAlignment.MiddleCenter);
            colJoinBranch.MinimumWidth = Theme.ScalePixels(116);
            _dgvMembers.Columns.Add(colJoinBranch);
            var colLeaveBranch = Theme.TextCol("LeaveBranchDate", "转出本支部日期", 120F, DataGridViewContentAlignment.MiddleCenter);
            colLeaveBranch.MinimumWidth = Theme.ScalePixels(116);
            _dgvMembers.Columns.Add(colLeaveBranch);
            _dgvMembers.Columns.Add(Theme.TextCol("MonthDues", "本月党费", 62F, DataGridViewContentAlignment.MiddleCenter));
            _dgvMembers.Columns.Add(Theme.TextCol("Remark", "备注", 100F));
            _dgvMembers.CellFormatting += MainGridFormatting;
            _dgvMembers.SelectionChanged += MainGridSelectionChanged;
            _dgvMembers.CellDoubleClick += MainGridDoubleClick;
            _dgvMembers.DataError += delegate { };
            root.Controls.Add(_dgvMembers, 0, 1);

            // ── 详情 Tab ──────────────────────────────────────────
            _tabs = new TabControl
            {
                Name = "tabsMember",
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 2, 0, 0)
            };
            _tabs.TabPages.Add(BuildProfileTab());
            _tabs.TabPages.Add(BuildDuesTab());
            _tabs.TabPages.Add(BuildAttendanceTab());
            root.Controls.Add(_tabs, 0, 2);

            Controls.Add(root);
        }

        private TabPage BuildProfileTab()
        {
            var tab = new TabPage("基本档案")
            {
                Name = "tabProfile",
                BackColor = Theme.CardBack,
                Padding = new Padding(6, 4, 6, 6)
            };
            var lay = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                BackColor = Theme.CardBack
            };
            lay.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lay.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            var bar = new FlowLayoutPanel
            {
                Name = "profileBar",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                BackColor = Theme.CardBack,
                Margin = new Padding(0, 0, 0, 2)
            };
            _lblProfileHint = new Label
            {
                Name = "lblProfileHint",
                Text = "请在上方党员列表中选择一名党员查看基本档案。",
                AutoSize = true,
                ForeColor = Theme.TextMuted,
                Margin = new Padding(2, 8, 10, 3),
                UseMnemonic = false
            };
            _btnCopyIdCard = Theme.MakeButton("复制身份证号", CopyIdCardClick);
            _btnCopyIdCard.Name = "btnCopyIdCard";
            bar.Controls.Add(_lblProfileHint);
            bar.Controls.Add(_btnCopyIdCard);
            lay.Controls.Add(bar, 0, 0);

            _dgvProfile = new DataGridView
            {
                Name = "dgvProfile",
                Dock = DockStyle.Fill,
                Margin = new Padding(0)
            };
            Theme.StyleGrid(_dgvProfile);
            _dgvProfile.ColumnHeadersHeight = Theme.ScalePixels(_dgvProfile, 26);
            _dgvProfile.RowTemplate.Height = Theme.ScalePixels(_dgvProfile, 26);
            _dgvProfile.Columns.Add(Theme.FixedTextCol("Item", "项目", 140, DataGridViewContentAlignment.MiddleLeft));
            _dgvProfile.Columns.Add(Theme.TextCol("Value", "内容", 100F));
            _dgvProfile.Columns[0].DefaultCellStyle.BackColor = Color.FromArgb(248, 249, 251);
            _dgvProfile.DataError += delegate { };
            lay.Controls.Add(_dgvProfile, 0, 1);

            tab.Controls.Add(lay);
            return tab;
        }

        private TabPage BuildDuesTab()
        {
            var tab = new TabPage("党费缴纳情况")
            {
                Name = "tabDues",
                BackColor = Theme.CardBack,
                Padding = new Padding(6, 4, 6, 6)
            };
            var lay = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 5,
                BackColor = Theme.CardBack
            };
            lay.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lay.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var bar = new FlowLayoutPanel
            {
                Name = "duesBar",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                BackColor = Theme.CardBack,
                Margin = new Padding(0, 0, 0, 2)
            };
            bar.Controls.Add(new Label
            {
                Text = "年份：",
                AutoSize = true,
                Margin = new Padding(2, 8, 2, 3),
                UseMnemonic = false
            });
            _numYear = new NumericUpDown
            {
                Name = "numDuesYear",
                Minimum = 2000,
                Maximum = 2100,
                Width = 80,
                Margin = new Padding(0, 5, 8, 3),
                Value = Math.Max(2000, Math.Min(2100, _dueYear))
            };
            _numYear.ValueChanged += DuesYearChanged;
            bar.Controls.Add(_numYear);
            var lblYearTip = new Label
            {
                Text = "（切换年份后下方 12 个月记录与合计自动刷新；双击某个月份可前往党费登记）",
                AutoSize = true,
                ForeColor = Theme.TextMuted,
                Margin = new Padding(2, 8, 2, 3),
                UseMnemonic = false
            };
            bar.Controls.Add(lblYearTip);
            lay.Controls.Add(bar, 0, 0);

            _lblDuesSummary = new Label
            {
                Name = "lblDuesSummary",
                Text = "",
                AutoSize = true,
                ForeColor = Theme.TextMain,
                Margin = new Padding(2, 2, 2, 2),
                UseMnemonic = false
            };
            lay.Controls.Add(_lblDuesSummary, 0, 1);

            _lblDuesWarn = new Label
            {
                Name = "lblDuesWarn",
                Text = "",
                AutoSize = true,
                ForeColor = Theme.WarnFg,
                Margin = new Padding(2, 0, 2, 2),
                UseMnemonic = false,
                Visible = false
            };
            lay.Controls.Add(_lblDuesWarn, 0, 2);

            _dgvDues = new DataGridView
            {
                Name = "dgvDues",
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 2, 0, 4)
            };
            Theme.StyleGrid(_dgvDues);
            _dgvDues.Columns.Add(Theme.FixedTextCol("Month", "月份", 96, DataGridViewContentAlignment.MiddleCenter));
            _dgvDues.Columns.Add(Theme.TextCol("Amount", "缴费金额（元）", 82F, DataGridViewContentAlignment.MiddleCenter));
            _dgvDues.Columns.Add(Theme.TextCol("Paid", "是否缴纳", 80F, DataGridViewContentAlignment.MiddleCenter));
            _dgvDues.Columns.Add(Theme.TextCol("DuesStatus", "状态", 80F, DataGridViewContentAlignment.MiddleCenter));
            _dgvDues.CellFormatting += DuesGridFormatting;
            _dgvDues.CellDoubleClick += DuesGridDoubleClick;
            _dgvDues.DataError += delegate { };
            lay.Controls.Add(_dgvDues, 0, 3);

            var footer = new FlowLayoutPanel
            {
                Name = "duesFooter",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                BackColor = Theme.CardBack,
                Margin = new Padding(0, 2, 0, 0)
            };
            _btnGoDues = Theme.MakeButton("前往党费按月登记修改", GoDuesClick);
            _btnGoDues.Name = "btnGoDues";
            footer.Controls.Add(_btnGoDues);
            lay.Controls.Add(footer, 0, 4);

            tab.Controls.Add(lay);
            return tab;
        }

        private TabPage BuildAttendanceTab()
        {
            var tab = new TabPage("参会与民主评议")
            {
                Name = "tabAttendance",
                BackColor = Theme.CardBack,
                Padding = new Padding(6, 4, 6, 6)
            };
            var lay = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 4,
                BackColor = Theme.CardBack
            };
            lay.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lay.RowStyles.Add(new RowStyle(SizeType.Percent, 56F));
            lay.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            lay.RowStyles.Add(new RowStyle(SizeType.Percent, 44F));

            _lblAttendTitle = Theme.SectionTitle("参会记录");
            _lblAttendTitle.Name = "lblAttendTitle";
            _lblAttendTitle.ForeColor = Theme.TextMain;
            _lblAttendTitle.Margin = new Padding(2, 2, 2, 2);
            lay.Controls.Add(_lblAttendTitle, 0, 0);

            _dgvAttend = new DataGridView
            {
                Name = "dgvAttend",
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 0, 0, 4)
            };
            Theme.StyleGrid(_dgvAttend);
            _dgvAttend.Columns.Add(Theme.FixedTextCol("Date", "日期", 88, DataGridViewContentAlignment.MiddleCenter));
            _dgvAttend.Columns.Add(Theme.FixedTextCol("Type", "类型", 132, DataGridViewContentAlignment.MiddleCenter));
            _dgvAttend.Columns.Add(Theme.TextCol("Title", "会议 / 活动名称", 100F));
            _dgvAttend.Columns.Add(Theme.FixedTextCol("Present", "是否出席", 82, DataGridViewContentAlignment.MiddleCenter));
            _dgvAttend.Columns.Add(Theme.TextCol("Reason", "缺席原因", 72F));
            _dgvAttend.CellFormatting += AttendGridFormatting;
            _dgvAttend.CellDoubleClick += AttendGridDoubleClick;
            _dgvAttend.DataError += delegate { };
            lay.Controls.Add(_dgvAttend, 0, 1);

            _lblReviewTitle = Theme.SectionTitle("历年民主评议结果");
            _lblReviewTitle.Name = "lblReviewTitle";
            _lblReviewTitle.ForeColor = Theme.TextMain;
            _lblReviewTitle.Margin = new Padding(2, 4, 2, 2);
            lay.Controls.Add(_lblReviewTitle, 0, 2);

            _dgvReviews = new DataGridView
            {
                Name = "dgvReviews",
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 0, 0, 0)
            };
            Theme.StyleGrid(_dgvReviews);
            _dgvReviews.Columns.Add(Theme.FixedTextCol("ReviewDate", "评议时间", 88, DataGridViewContentAlignment.MiddleCenter));
            _dgvReviews.Columns.Add(Theme.TextCol("ReviewTitle", "会议名称", 100F));
            _dgvReviews.Columns.Add(Theme.FixedTextCol("Grade", "评定等次", 84, DataGridViewContentAlignment.MiddleCenter));
            _dgvReviews.Columns.Add(Theme.FixedTextCol("Votes", "票数（优/合/基/不）", 150, DataGridViewContentAlignment.MiddleCenter));
            _dgvReviews.Columns.Add(Theme.TextCol("Opinion", "评定意见", 100F));
            _dgvReviews.CellFormatting += ReviewsGridFormatting;
            _dgvReviews.CellDoubleClick += ReviewsGridDoubleClick;
            _dgvReviews.DataError += delegate { };
            lay.Controls.Add(_dgvReviews, 0, 3);

            tab.Controls.Add(lay);
            return tab;
        }

        // ════════════════════════════════════════════════════════════
        // 设置 / 脱敏 / 按钮状态
        // ════════════════════════════════════════════════════════════

        private void LoadMaskSetting()
        {
            try
            {
                _maskIdCard = AppServices.Settings.GetBool(AppSettingKeys.IdCardMaskInList, true);
            }
            catch (Exception ex)
            {
                Logger.Warn("读取身份证号脱敏设置失败：" + ex.Message);
                _maskIdCard = true;
            }
        }

        private void UpdateMaskButton()
        {
            if (_btnMask == null) return;
            _btnMask.Text = _maskIdCard ? "身份证脱敏：已开启" : "身份证脱敏：已关闭";
        }

        private string GetRosterFilter()
        {
            RosterOption o = _cmbRoster != null ? _cmbRoster.SelectedItem as RosterOption : null;
            return o != null ? o.Value : "OnRoster";
        }

        private void UpdateButtonStates()
        {
            bool has = _selected != null;
            if (_btnEdit != null) _btnEdit.Enabled = has;
            if (_btnDelete != null) _btnDelete.Enabled = has;
            if (_btnExempt != null) _btnExempt.Enabled = has;
            if (_btnExport != null) _btnExport.Enabled = _members.Count > 0;
            if (_btnCopyIdCard != null) _btnCopyIdCard.Enabled = has;
            if (_btnGoDues != null) _btnGoDues.Enabled = has;
        }

        // ════════════════════════════════════════════════════════════
        // 列表加载 / 选择
        // ════════════════════════════════════════════════════════════

        private void ReloadMembers(long selectId)
        {
            if (_dgvMembers == null) return;
            List<Member> list = null;
            Exception error = null;
            string keyword = _txtKeyword != null ? (_txtKeyword.Text ?? "").Trim() : "";
            string roster = GetRosterFilter();
            try
            {
                list = AppServices.Members.GetAll(keyword.Length == 0 ? null : keyword, roster);
                if (list == null) list = new List<Member>();
                AppServices.Members.FillCurrentMonthDuesStatus(list, DateHelper.ToMonthDb(DateTime.Today));
            }
            catch (Exception ex)
            {
                error = ex;
                Logger.Error(ex, "加载党员列表失败");
                list = new List<Member>();
            }

            _filling = true;
            try
            {
                _members.Clear();
                for (int i = 0; i < list.Count; i++) if (list[i] != null) _members.Add(list[i]);
                BindMainGrid();
                int idx = selectId > 0 ? FindRowIndex(selectId) : -1;
                if (idx < 0 && _dgvMembers.Rows.Count > 0) idx = 0;
                if (idx >= 0) SelectRowCore(idx);
            }
            finally
            {
                _filling = false;
            }
            SyncSelectionFromGrid();
            UpdateSummary(error);
        }

        private void ReloadAndFocus(long id)
        {
            ReloadMembers(id);
            if (id > 0 && FindRowIndex(id) < 0)
            {
                _filling = true;
                try
                {
                    if (_txtKeyword != null) _txtKeyword.Text = "";
                    if (_cmbRoster != null) _cmbRoster.SelectedItem = _optAll;
                }
                finally
                {
                    _filling = false;
                }
                ReloadMembers(id);
            }
        }

        private void BindMainGrid()
        {
            _dgvMembers.SuspendLayout();
            try
            {
                _dgvMembers.Rows.Clear();
                for (int i = 0; i < _members.Count; i++)
                {
                    Member m = _members[i];
                    if (m == null) continue;
                    string idCard = m.IdCard ?? "";
                    if (_maskIdCard && idCard.Length > 0)
                    {
                        try { idCard = IdCardHelper.Mask(idCard); }
                        catch { /* 脱敏失败时保留原值 */ }
                    }
                    string join = m.JoinDate.HasValue ? m.JoinDate.Value.ToString(DateHelper.DateFmt, CultureInfo.InvariantCulture) : "—";
                    string joinBranch = m.JoinBranchDate.HasValue ? m.JoinBranchDate.Value.ToString(DateHelper.DateFmt, CultureInfo.InvariantCulture) : "—";
                    string leave = m.LeaveBranchDate.HasValue ? m.LeaveBranchDate.Value.ToString(DateHelper.DateFmt, CultureInfo.InvariantCulture) : "—";
                    string monthDues = MemberService.FormatCurrentMonthDuesStatus(m);
                    int idx = _dgvMembers.Rows.Add(new object[]
                    {
                        m.Name ?? "",
                        idCard,
                        m.Phone ?? "",
                        m.WorkUnit ?? "",
                        m.AdminDuty ?? "",
                        m.WorkUnitAddress ?? "",
                        join,
                        joinBranch,
                        leave,
                        monthDues,
                        m.Remark ?? ""
                    });
                    _dgvMembers.Rows[idx].Tag = m;
                }
                _dgvMembers.ClearSelection();
                _dgvMembers.CurrentCell = null;
            }
            finally
            {
                _dgvMembers.ResumeLayout();
            }
        }

        private void UpdateSummary(Exception error)
        {
            if (_lblCount == null) return;
            if (error != null)
            {
                _lblCount.ForeColor = Theme.AlertFg;
                _lblCount.Text = "加载党员列表失败：" + error.Message;
                return;
            }
            int onRoster = 0;
            for (int i = 0; i < _members.Count; i++) if (_members[i] != null && _members[i].IsOnRoster) onRoster++;
            _lblCount.ForeColor = Theme.TextMuted;
            _lblCount.Text = "共 " + _members.Count.ToString(CultureInfo.InvariantCulture) + " 名党员（其中在册 " + onRoster.ToString(CultureInfo.InvariantCulture) + " 名）";
        }

        private int FindRowIndex(long id)
        {
            if (id <= 0 || _dgvMembers == null) return -1;
            for (int i = 0; i < _dgvMembers.Rows.Count; i++)
            {
                Member m = _dgvMembers.Rows[i].Tag as Member;
                if (m != null && m.Id == id) return i;
            }
            return -1;
        }

        private void SelectRowCore(int idx)
        {
            if (idx < 0 || idx >= _dgvMembers.Rows.Count) return;
            _dgvMembers.ClearSelection();
            DataGridViewRow row = _dgvMembers.Rows[idx];
            row.Selected = true;
            _dgvMembers.CurrentCell = row.Cells[0];
            try { _dgvMembers.FirstDisplayedScrollingRowIndex = idx; }
            catch { /* 行尚未显示时忽略 */ }
        }

        private void SelectRow(int idx)
        {
            if (idx < 0 || idx >= _dgvMembers.Rows.Count) return;
            _filling = true;
            try { SelectRowCore(idx); }
            finally { _filling = false; }
            SyncSelectionFromGrid();
        }

        private void SyncSelectionFromGrid()
        {
            Member m = null;
            if (_dgvMembers.CurrentRow != null) m = _dgvMembers.CurrentRow.Tag as Member;
            if (m == null && _dgvMembers.SelectedRows.Count > 0) m = _dgvMembers.SelectedRows[0].Tag as Member;
            _selected = m;
            _selectedId = m != null ? m.Id : 0;
            UpdateButtonStates();
            RefreshProfile();
            RefreshDuesTab();
            RefreshAttendanceTab();
        }

        // ════════════════════════════════════════════════════════════
        // 主列表事件与着色
        // ════════════════════════════════════════════════════════════

        private void KeywordChanged(object sender, EventArgs e)
        {
            if (_filling) return;
            ReloadMembers(_selectedId);
        }

        private void RosterChanged(object sender, EventArgs e)
        {
            if (_filling) return;
            ReloadMembers(_selectedId);
        }

        private void RefreshClick(object sender, EventArgs e)
        {
            LoadMaskSetting();
            UpdateMaskButton();
            ReloadMembers(_selectedId);
        }

        private void MaskClick(object sender, EventArgs e)
        {
            ToggleMask();
        }

        private void MainGridSelectionChanged(object sender, EventArgs e)
        {
            if (_filling) return;
            SyncSelectionFromGrid();
        }

        private void MainGridDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _dgvMembers.Rows.Count) return;
            EditSelectedMember();
        }

        private void MainGridFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (_dgvMembers == null || e.RowIndex < 0 || e.RowIndex >= _dgvMembers.Rows.Count) return;
            Theme.ResetGridColors(e);
            Member m = _dgvMembers.Rows[e.RowIndex].Tag as Member;
            if (m == null || e.ColumnIndex < 0 || e.ColumnIndex >= _dgvMembers.Columns.Count) return;
            string colName = _dgvMembers.Columns[e.ColumnIndex].Name;
            if (colName != "col_MonthDues") return;
            DuesState? st = m.CurrentMonthDuesStatus;
            if (!st.HasValue)
            {
                // 未录入（在册）/ —（已转出）：灰字
                e.CellStyle.ForeColor = Theme.MutedFg;
                e.CellStyle.SelectionForeColor = Theme.MutedFg;
            }
            else if (st.Value == DuesState.Slash)
            {
                Theme.GridColors(e, Theme.MutedBg, Theme.MutedFg);
            }
            else if (st.Value == DuesState.Paid)
            {
                Theme.GridColors(e, Theme.OkBg, Theme.OkFg);
            }
            else if (st.Value == DuesState.Unpaid)
            {
                Theme.GridColors(e, Theme.WarnBg, Theme.WarnFg);
            }
        }

        // ════════════════════════════════════════════════════════════
        // Tab1：基本档案
        // ════════════════════════════════════════════════════════════

        private static string DateOrDash(DateTime? d)
        {
            return d.HasValue ? d.Value.ToString(DateHelper.DateFmt, CultureInfo.InvariantCulture) : "—";
        }

        private void RefreshProfile()
        {
            if (_dgvProfile == null) return;
            _dgvProfile.Rows.Clear();
            Member m = _selected;
            if (m == null)
            {
                if (_lblProfileHint != null)
                {
                    _lblProfileHint.Text = "请在上方党员列表中选择一名党员查看基本档案。";
                    _lblProfileHint.Visible = true;
                }
                if (_btnCopyIdCard != null) _btnCopyIdCard.Enabled = false;
                return;
            }
            if (_lblProfileHint != null)
            {
                _lblProfileHint.Text = "基本档案（只读）：" + (m.Name ?? "");
                _lblProfileHint.Visible = true;
            }
            if (_btnCopyIdCard != null) _btnCopyIdCard.Enabled = true;

            string monthDues = MemberService.FormatCurrentMonthDuesStatus(m);
            AddProfileRow("姓名", m.Name ?? "");
            AddProfileRow("身份证号", m.IdCard ?? "");
            AddProfileRow("联系电话", m.Phone ?? "");
            AddProfileRow("工作单位", m.WorkUnit ?? "");
            AddProfileRow("行政职务", m.AdminDuty ?? "");
            AddProfileRow("单位地址", m.WorkUnitAddress ?? "");
            AddProfileRow("入党时间", DateOrDash(m.JoinDate));
            AddProfileRow("进入本支部日期", DateOrDash(m.JoinBranchDate));
            AddProfileRow("转出本支部日期", DateOrDash(m.LeaveBranchDate));
            AddProfileRow("党员状态", m.IsOnRoster ? "在册（未转出）" : "已转出");
            AddProfileRow("本月党费", monthDues);
            AddProfileRow("备注", m.Remark ?? "");
            _dgvProfile.ClearSelection();
            _dgvProfile.CurrentCell = null;
        }

        private void AddProfileRow(string item, string value)
        {
            int idx = _dgvProfile.Rows.Add(new object[] { item, value ?? "" });
            _dgvProfile.Rows[idx].Tag = item;
        }

        private void CopyIdCardClick(object sender, EventArgs e)
        {
            if (_selected == null)
            {
                Alert("请先在党员列表中选择一名党员。", "复制身份证号");
                return;
            }
            string id = (_selected.IdCard ?? "").Trim();
            if (id.Length == 0)
            {
                Alert("该党员未登记身份证号。", "复制身份证号");
                return;
            }
            try
            {
                try
                {
                    Clipboard.SetText(id);
                }
                catch
                {
                    System.Threading.Thread.Sleep(80);
                    Clipboard.SetText(id);
                }
                Toast("已复制该党员的身份证号到剪贴板。", "复制成功");
            }
            catch (Exception ex)
            {
                Logger.Warn("复制身份证号失败：" + ex.Message);
                Alert("复制失败（剪贴板可能被其他程序占用，请重试）：" + ex.Message, "复制身份证号");
            }
        }

        // ════════════════════════════════════════════════════════════
        // Tab2：党费缴纳情况
        // ════════════════════════════════════════════════════════════

        private void DuesYearChanged(object sender, EventArgs e)
        {
            if (_filling || _numYear == null || _dgvDues == null) return;
            int y = (int)_numYear.Value;
            if (y == _dueYear) return;
            _dueYear = y;
            RefreshDuesTab();
        }

        private void RefreshDuesTab()
        {
            if (_dgvDues == null) return;
            _dgvDues.SuspendLayout();
            try
            {
                _dgvDues.Rows.Clear();
            }
            finally
            {
                _dgvDues.ResumeLayout();
            }
            if (_lblDuesWarn != null)
            {
                _lblDuesWarn.Visible = false;
                _lblDuesWarn.Text = "";
            }
            if (_lblDuesSummary != null)
            {
                _lblDuesSummary.Text = "";
                _lblDuesSummary.ForeColor = Theme.TextMain;
            }
            Member m = _selected;
            if (m == null)
            {
                if (_lblDuesSummary != null)
                {
                    _lblDuesSummary.ForeColor = Theme.TextMuted;
                    _lblDuesSummary.Text = "请在上方党员列表中选择一名党员查看党费缴纳情况。";
                }
                if (_btnGoDues != null) _btnGoDues.Enabled = false;
                return;
            }
            if (_btnGoDues != null) _btnGoDues.Enabled = true;
            int year = _dueYear;
            try
            {
                MemberDuesYearSummary summary = AppServices.Dues.GetMemberYearSummary(m.Id, year);
                if (summary != null && summary.Rows != null && summary.Rows.Count > 0)
                {
                    _dgvDues.SuspendLayout();
                    try
                    {
                        for (int i = 0; i < summary.Rows.Count; i++)
                        {
                            DuesMonthCellView c = summary.Rows[i];
                            if (c == null) continue;
                            string paidText = c.IsSlash ? "—" : (c.IsPaid ? "已缴纳" : "未缴纳");
                            int idx = _dgvDues.Rows.Add(new object[]
                            {
                                c.YearMonth ?? "",
                                c.AmountDisplay ?? "",
                                paidText,
                                c.StatusText ?? ""
                            });
                            _dgvDues.Rows[idx].Tag = c;
                        }
                        _dgvDues.ClearSelection();
                        _dgvDues.CurrentCell = null;
                    }
                    finally
                    {
                        _dgvDues.ResumeLayout();
                    }
                    string sum = string.Format(CultureInfo.InvariantCulture,
                        "{0} 年：已缴 {1} 个月，未缴 {2} 个月（含未录入），“/” {3} 个月；已缴金额合计：{4} 元。",
                        year, summary.PaidMonths, summary.UnpaidMonths, summary.SlashMonths,
                        summary.PaidAmountSum.ToString("0.##", CultureInfo.InvariantCulture));
                    if (_lblDuesSummary != null)
                    {
                        _lblDuesSummary.ForeColor = Theme.TextMain;
                        _lblDuesSummary.Text = sum;
                    }
                    if (summary.UnfilledPaidCount > 0 && _lblDuesWarn != null)
                    {
                        _lblDuesWarn.ForeColor = Theme.WarnFg;
                        _lblDuesWarn.Text = "提示：有 " + summary.UnfilledPaidCount.ToString(CultureInfo.InvariantCulture) + " 个月标记为已缴但未填写金额，建议前往「党费管理」补充。";
                        _lblDuesWarn.Visible = true;
                    }
                }
                else if (_lblDuesSummary != null)
                {
                    _lblDuesSummary.ForeColor = Theme.TextMuted;
                    _lblDuesSummary.Text = year.ToString(CultureInfo.InvariantCulture) + " 年暂无党费记录。";
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载党员党费缴纳情况失败：memberId=" + m.Id + ", year=" + year);
                _dgvDues.Rows.Clear();
                if (_lblDuesSummary != null)
                {
                    _lblDuesSummary.ForeColor = Theme.AlertFg;
                    _lblDuesSummary.Text = "加载党费缴纳情况失败：" + ex.Message;
                }
            }
        }

        private void DuesGridFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (_dgvDues == null || e.RowIndex < 0 || e.RowIndex >= _dgvDues.Rows.Count) return;
            Theme.ResetGridColors(e);
            DuesMonthCellView c = _dgvDues.Rows[e.RowIndex].Tag as DuesMonthCellView;
            if (c == null) return;
            if (c.IsSlash)
            {
                Theme.GridColors(e, Theme.MutedBg, Theme.MutedFg);
            }
            else if (c.IsPaid)
            {
                Theme.GridColors(e, Theme.OkBg, Theme.OkFg);
            }
            else
            {
                Theme.GridColors(e, Theme.WarnBg, Theme.WarnFg);
            }
        }

        private void DuesGridDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _dgvDues.Rows.Count) return;
            DuesMonthCellView c = _dgvDues.Rows[e.RowIndex].Tag as DuesMonthCellView;
            if (c == null || _selected == null) return;
            GoDuesForMonth(c.YearMonth);
        }

        private void GoDuesClick(object sender, EventArgs e)
        {
            if (_selected == null)
            {
                Alert("请先在党员列表中选择一名党员。", "党费管理");
                return;
            }
            string ym = _dueYear.ToString("0000", CultureInfo.InvariantCulture) + "-" +
                        DateTime.Today.Month.ToString("00", CultureInfo.InvariantCulture);
            GoDuesForMonth(ym);
        }

        private void GoDuesForMonth(string yearMonth)
        {
            if (_selected == null) return;
            string ym = yearMonth;
            if (string.IsNullOrEmpty(ym) || ym.Length < 7)
            {
                ym = _dueYear.ToString("0000", CultureInfo.InvariantCulture) + "-" +
                     DateTime.Today.Month.ToString("00", CultureInfo.InvariantCulture);
            }
            try
            {
                Navigator.GoDues(_selected.Id, ym);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "从党员页跳转党费管理失败：" + ym);
                Alert("跳转到党费管理失败：" + ex.Message, "党费管理");
            }
        }

        // ════════════════════════════════════════════════════════════
        // Tab3：参会与民主评议
        // ════════════════════════════════════════════════════════════

        private static string ActivityTypeName(Activity a)
        {
            if (a == null) return "";
            if (!string.IsNullOrWhiteSpace(a.TypeName)) return a.TypeName;
            if (string.Equals(a.TypeCode, ActivityTypes.BranchCommittee, StringComparison.OrdinalIgnoreCase))
                return ActivityService.CommitteeTypeName;
            return a.TypeCode ?? "";
        }

        private static ActivityAttendee FindAttendee(Activity a, Member m)
        {
            if (a == null || m == null) return null;
            return FindAttendee(a.Attendees, m);
        }

        private static ActivityAttendee FindAttendee(List<ActivityAttendee> list, Member m)
        {
            if (list == null || m == null) return null;
            for (int i = 0; i < list.Count; i++)
            {
                ActivityAttendee x = list[i];
                if (x == null) continue;
                if (x.MemberId.HasValue && x.MemberId.Value == m.Id) return x;
            }
            string name = (m.Name ?? "").Trim();
            for (int i = 0; i < list.Count; i++)
            {
                ActivityAttendee x = list[i];
                if (x == null || x.MemberId.HasValue) continue;
                if (name.Length > 0 && string.Equals((x.MemberName ?? "").Trim(), name, StringComparison.Ordinal)) return x;
            }
            return null;
        }

        private void RefreshAttendanceTab()
        {
            if (_dgvAttend == null || _dgvReviews == null) return;
            _dgvAttend.Rows.Clear();
            _dgvReviews.Rows.Clear();
            Member m = _selected;
            if (m == null)
            {
                _lblAttendTitle.Text = "参会记录（请先在上方党员列表中选择一名党员）";
                _lblReviewTitle.Text = "历年民主评议结果（请先在上方党员列表中选择一名党员）";
                _lblAttendTitle.ForeColor = Theme.TextMuted;
                _lblReviewTitle.ForeColor = Theme.TextMuted;
                return;
            }

            // ── 参会记录 ─────────────────────────────────────────
            try
            {
                List<Activity> acts = AppServices.Activities.GetByMemberAttendance(m.Id);
                if (acts == null) acts = new List<Activity>();
                int count = 0;
                _dgvAttend.SuspendLayout();
                try
                {
                    for (int i = 0; i < acts.Count; i++)
                    {
                        Activity a = acts[i];
                        if (a == null) continue;
                        ActivityAttendee att = FindAttendee(a, m);
                        if (att == null)
                        {
                            // 列表接口未带出参会子表时，回读单条活动详情再匹配一次
                            try
                            {
                                Activity detail = AppServices.Activities.GetActivity(a.Id);
                                if (detail != null)
                                {
                                    if (detail.StartTime != default(DateTime) && a.StartTime == default(DateTime)) a.StartTime = detail.StartTime;
                                    if (string.IsNullOrWhiteSpace(a.TypeName)) a.TypeName = detail.TypeName;
                                    if (string.IsNullOrWhiteSpace(a.Title)) a.Title = detail.Title;
                                    att = FindAttendee(detail, m);
                                }
                            }
                            catch (Exception ex)
                            {
                                Logger.Warn("读取活动详情失败（党员参会记录）：activityId=" + a.Id + "；" + ex.Message);
                            }
                        }
                        if (att == null) continue;
                        string present = att.ShouldAttend ? (att.IsPresent ? "出席" : "缺席") : "不计应到";
                        string reason = (att.ShouldAttend && !att.IsPresent) ? (att.AbsenceReason ?? "") : "";
                        int idx = _dgvAttend.Rows.Add(new object[]
                        {
                            a.StartTime.ToString(DateHelper.DateFmt, CultureInfo.InvariantCulture),
                            ActivityTypeName(a),
                            a.Title ?? "",
                            present,
                            reason
                        });
                        _dgvAttend.Rows[idx].Tag = new AttendRow { Activity = a, Attendee = att };
                        count++;
                    }
                    _dgvAttend.ClearSelection();
                    _dgvAttend.CurrentCell = null;
                }
                finally
                {
                    _dgvAttend.ResumeLayout();
                }
                _lblAttendTitle.ForeColor = Theme.TextMain;
                _lblAttendTitle.Text = count > 0
                    ? "参会记录（共 " + count.ToString(CultureInfo.InvariantCulture) + " 条；双击一行可打开对应会议/活动查看）"
                    : "参会记录（暂无参会记录）";
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载党员参会记录失败：memberId=" + m.Id);
                _lblAttendTitle.ForeColor = Theme.AlertFg;
                _lblAttendTitle.Text = "参会记录（加载失败：" + ex.Message + "）";
            }

            // ── 历年民主评议 ─────────────────────────────────────
            try
            {
                List<DemocraticReview> revs = new DemocraticReviewRepo(AppServices.Db).GetByMember(m.Id);
                if (revs == null) revs = new List<DemocraticReview>();
                int rcount = 0;
                _dgvReviews.SuspendLayout();
                try
                {
                    for (int i = 0; i < revs.Count; i++)
                    {
                        DemocraticReview r = revs[i];
                        if (r == null) continue;
                        string when = r.ActivityStartTime.HasValue ? r.ActivityStartTime.Value.ToString(DateHelper.DateFmt, CultureInfo.InvariantCulture) : "";
                        int idx = _dgvReviews.Rows.Add(new object[]
                        {
                            when,
                            r.ActivityTitle ?? "",
                            r.Grade ?? "",
                            r.VotesText ?? "",
                            r.Opinion ?? ""
                        });
                        _dgvReviews.Rows[idx].Tag = r;
                        rcount++;
                    }
                    _dgvReviews.ClearSelection();
                    _dgvReviews.CurrentCell = null;
                }
                finally
                {
                    _dgvReviews.ResumeLayout();
                }
                _lblReviewTitle.ForeColor = Theme.TextMain;
                _lblReviewTitle.Text = rcount > 0
                    ? "历年民主评议结果（共 " + rcount.ToString(CultureInfo.InvariantCulture) + " 条；双击一行可打开对应会议查看）"
                    : "历年民主评议结果（暂无民主评议记录）";
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载党员民主评议记录失败：memberId=" + m.Id);
                _lblReviewTitle.ForeColor = Theme.AlertFg;
                _lblReviewTitle.Text = "历年民主评议结果（加载失败：" + ex.Message + "）";
            }
        }

        private void AttendGridFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (_dgvAttend == null || e.RowIndex < 0 || e.RowIndex >= _dgvAttend.Rows.Count) return;
            Theme.ResetGridColors(e);
            AttendRow ar = _dgvAttend.Rows[e.RowIndex].Tag as AttendRow;
            if (ar == null || ar.Attendee == null) return;
            string colName = e.ColumnIndex >= 0 && e.ColumnIndex < _dgvAttend.Columns.Count ? _dgvAttend.Columns[e.ColumnIndex].Name : "";
            if (!ar.Attendee.ShouldAttend)
            {
                if (colName == "col_Present")
                {
                    e.CellStyle.ForeColor = Theme.MutedFg;
                    e.CellStyle.SelectionForeColor = Theme.MutedFg;
                }
                return;
            }
            if (ar.Attendee.IsPresent)
            {
                if (colName == "col_Present")
                {
                    e.CellStyle.ForeColor = Theme.OkFg;
                    e.CellStyle.SelectionForeColor = Theme.OkFg;
                }
                return;
            }
            Theme.GridColors(e, Theme.WarnBg, Theme.WarnFg);
        }

        private void ReviewsGridFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (_dgvReviews == null || e.RowIndex < 0 || e.RowIndex >= _dgvReviews.Rows.Count) return;
            Theme.ResetGridColors(e);
            DemocraticReview r = _dgvReviews.Rows[e.RowIndex].Tag as DemocraticReview;
            if (r == null) return;
            string colName = e.ColumnIndex >= 0 && e.ColumnIndex < _dgvReviews.Columns.Count ? _dgvReviews.Columns[e.ColumnIndex].Name : "";
            if (colName != "col_Grade") return;
            string g = (r.Grade ?? "").Trim();
            if (g == "优秀")
            {
                e.CellStyle.ForeColor = Theme.OkFg;
                e.CellStyle.SelectionForeColor = Theme.OkFg;
            }
            else if (g == "不合格")
            {
                e.CellStyle.ForeColor = Theme.AlertFg;
                e.CellStyle.SelectionForeColor = Theme.AlertFg;
            }
        }

        private void AttendGridDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _dgvAttend.Rows.Count) return;
            AttendRow ar = _dgvAttend.Rows[e.RowIndex].Tag as AttendRow;
            if (ar == null || ar.Activity == null) return;
            OpenActivity(ar.Activity.Id);
        }

        private void ReviewsGridDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _dgvReviews.Rows.Count) return;
            DemocraticReview r = _dgvReviews.Rows[e.RowIndex].Tag as DemocraticReview;
            if (r == null || r.ActivityId <= 0) return;
            OpenActivity(r.ActivityId);
        }

        private void OpenActivity(long activityId)
        {
            try
            {
                Navigator.GoActivity(activityId);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "从党员页打开会议/活动失败：activityId=" + activityId);
                Alert("打开会议/活动失败：" + ex.Message, "参会记录");
            }
        }

        // ════════════════════════════════════════════════════════════
        // 党员增删改 / 考勤豁免
        // ════════════════════════════════════════════════════════════

        private void AddMemberClick(object sender, EventArgs e)
        {
            if (_dialogOpen) return;
            try
            {
                _dialogOpen = true;
                using (var f = new MemberEditForm())
                {
                    f.ShowDialog(FindForm());
                    if (f.Saved && f.SavedMemberId > 0)
                    {
                        Logger.Info("新增党员成功：Id=" + f.SavedMemberId);
                        _dialogOpen = false;
                        ReloadAndFocus(f.SavedMemberId);
                    }
                }
            }
            catch (BusinessException ex)
            {
                Alert(ex.Message, "新增党员失败");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "新增党员失败");
                Alert("新增党员失败：" + ex.Message, "新增党员失败");
            }
            finally
            {
                _dialogOpen = false;
            }
        }

        private void EditSelectedMember()
        {
            if (_dialogOpen) return;
            if (_selected == null)
            {
                Alert("请先在党员列表中选择一名党员。", "编辑党员");
                return;
            }
            long id = _selected.Id;
            try
            {
                _dialogOpen = true;
                Member fresh = AppServices.Members.GetById(id);
                if (fresh == null)
                {
                    Alert("该党员档案不存在或已被删除，列表将刷新。", "编辑党员");
                    _dialogOpen = false;
                    ReloadMembers(0);
                    return;
                }
                using (var f = new MemberEditForm(fresh))
                {
                    f.ShowDialog(FindForm());
                    if (f.Saved)
                    {
                        Logger.Info("编辑党员成功：Id=" + f.SavedMemberId);
                        _dialogOpen = false;
                        ReloadAndFocus(f.SavedMemberId > 0 ? f.SavedMemberId : id);
                    }
                }
            }
            catch (BusinessException ex)
            {
                Alert(ex.Message, "编辑党员失败");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "编辑党员失败：Id=" + id);
                Alert("编辑党员失败：" + ex.Message, "编辑党员失败");
            }
            finally
            {
                _dialogOpen = false;
            }
        }

        private void DeleteSelectedMember(object sender, EventArgs e)
        {
            if (_dialogOpen) return;
            if (_selected == null)
            {
                Alert("请先在党员列表中选择一名党员。", "删除党员");
                return;
            }
            long id = _selected.Id;
            string name = _selected.Name ?? "";
            bool deleted = false;
            try
            {
                _dialogOpen = true;
                Member fresh = AppServices.Members.GetById(id);
                if (fresh == null)
                {
                    Alert("该党员档案不存在或已被删除，列表将刷新。", "删除党员");
                    _dialogOpen = false;
                    ReloadMembers(0);
                    return;
                }
                MemberLinkedCounts counts = AppServices.Members.GetLinkedCounts(id);
                string msg = MemberService.BuildDeleteConfirmMessage(fresh.Name ?? name, counts) + "\r\n\r\n删除后不可恢复，确认继续吗？";
                if (MessageBox.Show(FindForm(), msg, "删除党员", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
                AppServices.Members.DeleteMember(id);
                deleted = true;
                Logger.Info("已删除党员档案：Id=" + id + "；级联清理 党费=" + counts.Dues + " 条、出席=" + counts.Attendees + " 条、评议=" + counts.Reviews + " 条、豁免=" + counts.Exemptions + " 条");
                _dialogOpen = false;
                ReloadMembers(0);
            }
            catch (BusinessException ex)
            {
                Alert(ex.Message, "删除党员失败");
                try { ReloadMembers(0); } catch { }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "删除党员失败：Id=" + id);
                Alert("删除党员失败：" + ex.Message, "删除党员失败");
            }
            finally
            {
                _dialogOpen = false;
            }
            if (deleted)
            {
                try { Toast("已删除党员「" + (name ?? "") + "」的档案及其关联记录。", "删除成功"); }
                catch (Exception ex) { Logger.Warn("显示删除成功提示失败：" + ex.Message); }
            }
        }

        private void ExemptClick(object sender, EventArgs e)
        {
            if (_dialogOpen) return;
            if (_selected == null)
            {
                Alert("请先在党员列表中选择一名党员。", "考勤豁免");
                return;
            }
            long id = _selected.Id;
            try
            {
                _dialogOpen = true;
                using (var f = new ExemptionManageForm(_selected))
                {
                    f.ShowDialog(FindForm());
                    if (f.Changed)
                    {
                        Logger.Info("考勤豁免区间已变更：党员Id=" + id);
                        _dialogOpen = false;
                        ReloadMembers(id);
                    }
                }
            }
            catch (BusinessException ex)
            {
                Alert(ex.Message, "考勤豁免");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "打开考勤豁免管理失败：党员Id=" + id);
                Alert("打开考勤豁免管理失败：" + ex.Message, "考勤豁免");
            }
            finally
            {
                _dialogOpen = false;
            }
        }

        // ════════════════════════════════════════════════════════════
        // 导入 / 模板 / 导出
        // ════════════════════════════════════════════════════════════

        private void ImportClick(object sender, EventArgs e)
        {
            OpenImportExcelDialog();
        }

        private void ExportClick(object sender, EventArgs e)
        {
            ExportRosterExcel();
        }

        private void TemplateClick(object sender, EventArgs e)
        {
            try
            {
                string suggested = MemberImportService.SuggestTemplateFileName();
                string path = PickSavePath(suggested, "Excel 工作簿 (*.xlsx)|*.xlsx", "xlsx", "下载党员导入模板");
                if (path == null) return;
                Cursor = Cursors.WaitCursor;
                try
                {
                    string saved = AppServices.MemberImport.DownloadTemplate(path);
                    Logger.Info("已下载党员导入模板：" + saved);
                    OfferOpenExportedFile(saved, "党员导入模板");
                }
                finally
                {
                    Cursor = Cursors.Default;
                }
            }
            catch (BusinessException ex)
            {
                Alert(ex.Message, "下载导入模板失败");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "下载党员导入模板失败");
                Alert("下载导入模板失败：" + ex.Message, "下载导入模板失败");
            }
        }

        private void ExportRosterCore()
        {
            List<Member> exportList = new List<Member>();
            for (int i = 0; i < _members.Count; i++) if (_members[i] != null) exportList.Add(_members[i]);
            if (exportList.Count == 0)
            {
                Alert("当前列表没有可导出的党员，请调整搜索条件或先新增党员。", "导出党员名册");
                return;
            }
            int defaultYear = _dueYear >= 2000 && _dueYear <= 2100 ? _dueYear : DateTime.Today.Year;
            int? year = AskRosterYear(defaultYear);
            if (!year.HasValue) return;
            if (!ConfirmSensitiveExport()) return;

            string suggested = ExcelExportService.SuggestRosterFileName(year.Value);
            // 默认文件名带上年度，便于区分不同年份的导出
            if (!string.IsNullOrEmpty(suggested) && suggested.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
            {
                suggested = suggested.Substring(0, suggested.Length - 5) + "_" + year.Value.ToString("0000", CultureInfo.InvariantCulture) + ".xlsx";
            }
            string path = PickSavePath(suggested, "Excel 工作簿 (*.xlsx)|*.xlsx", "xlsx", "导出党员名册及年度党费明细");
            if (path == null) return;

            Cursor = Cursors.WaitCursor;
            try
            {
                string saved = AppServices.ExcelExport.ExportMemberRoster(path, year.Value, exportList);
                Logger.Info("已导出党员名册及年度党费明细：党员 " + exportList.Count.ToString(CultureInfo.InvariantCulture) + " 名，年度 " + year.Value.ToString(CultureInfo.InvariantCulture) + "；" + saved);
                OfferOpenExportedFile(saved, "党员名册及年度党费明细");
            }
            finally
            {
                Cursor = Cursors.Default;
            }
        }

        private bool ConfirmSensitiveExport()
        {
            bool need = true;
            try { need = AppServices.Settings.GetBool(AppSettingKeys.ExportSensitiveConfirm, true); }
            catch (Exception ex) { Logger.Warn("读取导出敏感信息确认设置失败：" + ex.Message); }
            if (!need) return true;
            string msg = "本次导出将生成包含党员姓名、身份证号、联系电话等敏感信息的 Excel 文件，请妥善保管，不要随意外传。\r\n\r\n是否继续导出？";
            return MessageBox.Show(FindForm(), msg, "导出敏感信息确认", MessageBoxButtons.OKCancel, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) == DialogResult.OK;
        }

        private int? AskRosterYear(int defaultYear)
        {
            using (var f = new Form())
            {
                Theme.ApplyDialogForm(f, "导出党员名册及年度党费明细", 400, 150);
                f.StartPosition = FormStartPosition.CenterParent;
                var body = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    ColumnCount = 1,
                    RowCount = 2,
                    Padding = new Padding(14, 12, 14, 8),
                    BackColor = Theme.WindowBack
                };
                body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
                body.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                body.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
                var lbl = new Label
                {
                    Text = "请选择《党员年度党费明细》工作表所属年份：",
                    AutoSize = true,
                    ForeColor = Theme.TextMain,
                    Margin = new Padding(0, 2, 0, 8),
                    UseMnemonic = false
                };
                body.Controls.Add(lbl, 0, 0);
                var flow = new FlowLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    AutoSize = true,
                    WrapContents = false,
                    Margin = new Padding(0)
                };
                var num = new NumericUpDown
                {
                    Name = "numRosterYear",
                    Minimum = 2000,
                    Maximum = 2100,
                    Width = 90,
                    Margin = new Padding(0, 5, 12, 0),
                    Value = Math.Max(2000, Math.Min(2100, defaultYear))
                };
                Button btnOk = Theme.MakeButton("确定", null, true);
                btnOk.DialogResult = DialogResult.OK;
                Button btnCancel = Theme.MakeButton("取消", null, false);
                btnCancel.DialogResult = DialogResult.Cancel;
                flow.Controls.Add(num);
                flow.Controls.Add(btnOk);
                flow.Controls.Add(btnCancel);
                body.Controls.Add(flow, 0, 1);
                f.Controls.Add(body);
                f.AcceptButton = btnOk;
                f.CancelButton = btnCancel;
                if (f.ShowDialog(FindForm()) != DialogResult.OK) return null;
                return Convert.ToInt32(num.Value);
            }
        }

        private string PickSavePath(string suggested, string filter, string defaultExt, string title)
        {
            string safe = suggested ?? "";
            try { safe = MaskHelper.SafeFileName(safe); }
            catch { /* 文件名清理失败时保留原值 */ }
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
            DialogResult open = MessageBox.Show(FindForm(),
                what + "导出成功！\r\n\r\n文件位置：" + path + "\r\n\r\n是否立即打开文件？",
                "导出成功", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
            if (open == DialogResult.Yes)
            {
                try
                {
                    Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
                }
                catch (Exception ex)
                {
                    Logger.Warn("打开导出文件失败：" + ex.Message);
                    MessageBox.Show(FindForm(), "无法自动打开文件，请到导出目录手动打开：\r\n" + path, "无法打开文件", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                return;
            }
            DialogResult openDir = MessageBox.Show(FindForm(), "是否打开导出文件所在文件夹？", "导出成功", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (openDir == DialogResult.Yes)
            {
                string folder = null;
                try { folder = Path.GetDirectoryName(path); }
                catch { /* 忽略 */ }
                try
                {
                    if (!string.IsNullOrEmpty(folder))
                        Process.Start(new ProcessStartInfo("explorer.exe", "\"" + folder + "\"") { UseShellExecute = true });
                }
                catch (Exception ex)
                {
                    Logger.Warn("打开导出目录失败：" + ex.Message);
                    MessageBox.Show(FindForm(), "无法打开导出目录，请手动前往：\r\n" + (folder ?? ""), "无法打开文件夹", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }
    }
}
