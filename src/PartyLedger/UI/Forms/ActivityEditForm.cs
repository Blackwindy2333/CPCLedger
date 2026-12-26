using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Data;
using PartyLedger.Models;
using PartyLedger.Services;
using PartyLedger.Utils;

namespace PartyLedger.UI
{
    /// <summary>
    /// 学习/会议活动编辑窗体（普通模式）与支部委员会会议编辑窗体（committeeMode = true）。
    /// 普通模式：基本信息、出席人员、议题正文与决议、（仅「民主评议党员」类型时）民主评议明细 共 4 个 Tab。
    /// 支委模式：基本信息（类型固定为支部委员会会议）、出席人员（含一键带入支委委员）、议题正文与决议、支委落实与分工 共 4 个 Tab；
    /// 不显示党课字段，不提供民主评议明细。
    /// 仅为人数自动统计，不做任何法定人数 / 表决门槛判断或提示。
    /// 保存流程：结束网格编辑 → 汇总字段 → ActivityService.Validate（错误阻断；软提示 YesNo）→ ActivityService.SaveActivity（单事务保存主表+出席+评议）。
    /// </summary>
    public class ActivityEditForm : Form
    {
        private sealed class TypeOption
        {
            public string Code;
            public string Name;
            public bool DefaultCountAsOrgLife;
            public override string ToString() { return Name ?? ""; }
        }

        private sealed class StatusOption
        {
            public string Value;
            public string Text;
            public override string ToString() { return Text ?? ""; }
        }

        // ------------------------------------------------------------------ 状态字段

        private readonly bool _committeeMode;
        private readonly bool _isEdit;
        private readonly string _existingTypeCode;
        private readonly Activity _work;
        private readonly BindingList<ActivityAttendee> _attendees;
        private readonly BindingList<DemocraticReview> _reviews;
        private List<Member> _rosterMembers;
        private bool _loading;
        private bool _suppressTypeChange;
        private string _lastNonReviewType = "";

        // 基本信息
        private TabControl _tabMain;
        private TabPage _tabBasic;
        private TabPage _tabAttendees;
        private TabPage _tabContent;
        private TabPage _tabCommittee;
        private TabPage _tabReview;
        private ComboBox _cboType;
        private ComboBox _cboStatus;
        private ComboBox _cboLectureForm;
        private TextBox _txtTitle;
        private TextBox _txtLocation;
        private TextBox _txtHost;
        private TextBox _txtRecorder;
        private TextBox _txtTeacher;
        private TextBox _txtGuests;
        private TextBox _txtGroupName;
        private TextBox _txtExpectedAdjustNote;
        private TextBox _txtRemark;
        private DateTimePicker _dtpStartDate;
        private DateTimePicker _dtpStartTime;
        private DateTimePicker _dtpEndDate;
        private DateTimePicker _dtpEndTime;
        private CheckBox _chkHasEnd;
        private CheckBox _chkExpanded;
        private CheckBox _chkCountAsOrgLife;

        // 出席人员
        private DataGridView _dgvAttendees;
        private TextBox _txtQuickReason;
        private Label _lblAttendeeStats;
        private Label _lblAttendeePreview;
        private Label _lblBringMsg;

        // 正文与决议
        private TextBox _txtTopics;
        private TextBox _txtContent;
        private TextBox _txtDecision;
        private TextBox _txtDuty;
        private TextBox _txtImplementation;

        // 民主评议
        private DataGridView _dgvReviews;

        private Button _btnSave;
        private Button _btnCancel;

        // ------------------------------------------------------------------ 公开属性

        /// <summary>保存成功后的活动 Id。</summary>
        public long SavedActivityId { get; private set; }

        /// <summary>保存成功后的活动对象（含出席人员与民主评议明细）。</summary>
        public Activity Result { get { return _work; } }

        // ------------------------------------------------------------------ 构造

        /// <summary>
        /// 活动编辑窗体。
        /// </summary>
        /// <param name="committeeMode">true = 支部委员会会议模式（固定类型 BranchCommittee、显示扩大会议与支委落实分工页）；false = 普通学习/会议活动模式。</param>
        /// <param name="existing">传入已有活动则为编辑；传入 Id=0 的草稿（如「复制为计划」）则作为新增的预填数据；null 为新增。</param>
        public ActivityEditForm(bool committeeMode, Activity existing = null)
        {
            _work = CloneActivity(existing);
            bool existingIsCommittee = existing != null && string.Equals(existing.TypeCode, ActivityTypes.BranchCommittee, StringComparison.Ordinal);
            _committeeMode = committeeMode || existingIsCommittee;
            _isEdit = existing != null && existing.Id > 0;
            _existingTypeCode = existing != null ? (existing.TypeCode ?? "") : "";

            _attendees = new BindingList<ActivityAttendee>(_work.Attendees.ToList());
            _reviews = new BindingList<DemocraticReview>(_work.Reviews.ToList());

            Theme.ApplyForm(this);
            Text = _committeeMode
                ? (_isEdit ? "编辑支部委员会会议" : "新增支部委员会会议")
                : (_isEdit ? "编辑学习会议活动" : "新增学习会议活动");
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = true;
            MinimizeBox = false;
            ShowInTaskbar = false;
            KeyPreview = true;
            ClientSize = new Size(1040, 700);
            MinimumSize = new Size(760, 460);

            Load += delegate
            {
                try
                {
                    Rectangle wa = Screen.FromControl(this).WorkingArea;
                    int maxH = wa.Height - 16;
                    if (Height > maxH) Height = Math.Max(460, maxH);
                    int maxW = wa.Width - 16;
                    if (Width > maxW) Width = Math.Max(780, maxW);
                }
                catch (Exception)
                {
                }
            };

            BuildUi();
            InitValues();
        }

        private static Activity CloneActivity(Activity src)
        {
            if (src == null)
            {
                Activity fresh = new Activity();
                fresh.StartTime = TruncateToMinute(DateTime.Now);
                return fresh;
            }
            Activity a = new Activity();
            a.Id = src.Id;
            a.TypeCode = src.TypeCode ?? "";
            a.TypeName = src.TypeName ?? "";
            a.Title = src.Title ?? "";
            a.Status = string.IsNullOrEmpty(src.Status) ? ActivityStatus.Plan : src.Status;
            a.IsExpanded = src.IsExpanded;
            a.GroupName = src.GroupName ?? "";
            a.StartTime = src.StartTime == default(DateTime) ? TruncateToMinute(DateTime.Now) : TruncateToMinute(src.StartTime);
            a.EndTime = src.EndTime.HasValue ? TruncateToMinute(src.EndTime.Value) : (DateTime?)null;
            a.Location = src.Location ?? "";
            a.HostName = src.HostName ?? "";
            a.RecorderName = src.RecorderName ?? "";
            a.TeacherName = src.TeacherName ?? "";
            a.LectureForm = src.LectureForm ?? "";
            a.GuestsText = src.GuestsText ?? "";
            a.ExpectedAdjustNote = src.ExpectedAdjustNote ?? "";
            a.CountAsOrgLife = src.CountAsOrgLife;
            a.Topics = src.Topics ?? "";
            a.Content = src.Content ?? "";
            a.Decision = src.Decision ?? "";
            a.DutyAndDeadline = src.DutyAndDeadline ?? "";
            a.ImplementationNote = src.ImplementationNote ?? "";
            a.Remark = src.Remark ?? "";
            a.CreatedAt = src.CreatedAt ?? "";
            a.UpdatedAt = src.UpdatedAt ?? "";
            a.Attendees = new List<ActivityAttendee>();
            if (src.Attendees != null)
            {
                foreach (ActivityAttendee x in src.Attendees)
                {
                    if (x == null) continue;
                    a.Attendees.Add(new ActivityAttendee
                    {
                        Id = x.Id,
                        ActivityId = x.ActivityId,
                        MemberId = x.MemberId,
                        MemberName = x.MemberName ?? "",
                        ShouldAttend = x.ShouldAttend,
                        IsPresent = x.IsPresent,
                        AbsenceReason = x.AbsenceReason ?? "",
                        SortOrder = x.SortOrder,
                        CreatedAt = x.CreatedAt ?? ""
                    });
                }
            }
            a.Reviews = new List<DemocraticReview>();
            if (src.Reviews != null)
            {
                foreach (DemocraticReview r in src.Reviews)
                {
                    if (r == null) continue;
                    a.Reviews.Add(new DemocraticReview
                    {
                        Id = r.Id,
                        ActivityId = r.ActivityId,
                        MemberId = r.MemberId,
                        MemberName = r.MemberName ?? "",
                        Grade = r.Grade ?? "",
                        ExcellentVotes = r.ExcellentVotes,
                        QualifiedVotes = r.QualifiedVotes,
                        BasicQualifiedVotes = r.BasicQualifiedVotes,
                        UnqualifiedVotes = r.UnqualifiedVotes,
                        Opinion = r.Opinion ?? "",
                        Remark = r.Remark ?? "",
                        CreatedAt = r.CreatedAt ?? "",
                        UpdatedAt = r.UpdatedAt ?? "",
                        ActivityTitle = r.ActivityTitle,
                        ActivityStartTime = r.ActivityStartTime
                    });
                }
            }
            return a;
        }

        private static DateTime TruncateToMinute(DateTime dt)
        {
            return new DateTime(dt.Year, dt.Month, dt.Day, dt.Hour, dt.Minute, 0);
        }

        // ------------------------------------------------------------------ 整体布局

        private void BuildUi()
        {
            TableLayoutPanel root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                BackColor = Theme.WindowBack,
                Padding = new Padding(10, 8, 10, 8)
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _tabMain = new TabControl { Name = "tabMain", Dock = DockStyle.Fill, Font = Theme.BaseFont };
            _tabBasic = BuildBasicTab();
            _tabAttendees = BuildAttendeesTab();
            _tabContent = BuildContentTab();
            _tabMain.TabPages.Add(_tabBasic);
            _tabMain.TabPages.Add(_tabAttendees);
            _tabMain.TabPages.Add(_tabContent);
            if (_committeeMode)
            {
                _tabCommittee = BuildCommitteeTab();
                _tabMain.TabPages.Add(_tabCommittee);
            }
            else
            {
                _tabReview = BuildReviewTab();
            }
            root.Controls.Add(_tabMain, 0, 0);

            TableLayoutPanel bottom = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = Theme.WindowBack,
                Margin = new Padding(0, 6, 0, 0)
            };
            bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            bottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            Label tip = new Label
            {
                Name = "lblSaveTip",
                Text = "带 * 的为必填项；保存时自动校验。状态设为「已开展」时须填写主要内容并说明缺席人员原因。",
                AutoSize = false,
                Height = 24,
                Dock = DockStyle.Fill,
                AutoEllipsis = true,
                TextAlign = ContentAlignment.MiddleLeft,
                ForeColor = Theme.TextMuted,
                Margin = new Padding(0, 0, 8, 0)
            };
            bottom.Controls.Add(tip, 0, 0);

            FlowLayoutPanel buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.RightToLeft,
                WrapContents = false,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = Theme.WindowBack,
                Margin = Padding.Empty
            };
            _btnCancel = Theme.MakeButton("取消");
            _btnCancel.Name = "btnCancel";
            _btnCancel.DialogResult = DialogResult.Cancel;
            _btnSave = Theme.MakeButton("保存", null, true);
            _btnSave.Name = "btnSave";
            _btnSave.DialogResult = DialogResult.None;
            _btnSave.Click += OnSaveClick;
            buttons.Controls.Add(_btnCancel);
            buttons.Controls.Add(_btnSave);
            bottom.Controls.Add(buttons, 1, 0);
            root.Controls.Add(bottom, 0, 1);

            Controls.Add(root);
            CancelButton = _btnCancel;
        }

        // ------------------------------------------------------------------ Tab1 基本信息

        private TabPage BuildBasicTab()
        {
            TabPage page = new TabPage("基本信息")
            {
                Name = "tabBasic",
                BackColor = Theme.WindowBack,
                AutoScroll = true,
                Padding = new Padding(4)
            };
            TableLayoutPanel grid = new TableLayoutPanel
            {
                Name = "basicGrid",
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 3,
                BackColor = Theme.WindowBack,
                Padding = new Padding(10, 10, 10, 10)
            };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            int row = 0;

            _cboType = new ComboBox { Name = "cboType", DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(0, 4, 0, 4) };
            _cboType.SelectedIndexChanged += OnTypeChanged;
            AddBasicRow(grid, ref row, "会议类型*：", _cboType, _committeeMode ? "固定为支部委员会会议" : "取自活动类型字典的启用项");

            _txtTitle = MakeTextBox("txtTitle", 200);
            AddBasicRow(grid, ref row, "会议名称*：", _txtTitle, "必填，不超过 200 字");

            _cboStatus = new ComboBox { Name = "cboStatus", DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(0, 4, 0, 4) };
            AddBasicRow(grid, ref row, "状态：", _cboStatus, "计划中 / 已开展 / 已取消");

            _dtpStartDate = MakeDatePicker("dtpStartDate", "yyyy-MM-dd", false, 128);
            _dtpStartTime = MakeDatePicker("dtpStartTime", "HH:mm", true, 70);
            AddBasicRow(grid, ref row, "开始时间*：", MakeInlinePanel(_dtpStartDate, _dtpStartTime), "日期 + 时:分（24 小时制）");

            _chkHasEnd = new CheckBox { Name = "chkHasEnd", Text = "设置结束时间", AutoSize = true, ForeColor = Theme.TextMain, Margin = new Padding(0, 5, 10, 0) };
            _dtpEndDate = MakeDatePicker("dtpEndDate", "yyyy-MM-dd", false, 128);
            _dtpEndTime = MakeDatePicker("dtpEndTime", "HH:mm", true, 70);
            _chkHasEnd.CheckedChanged += delegate { EnableEndPickers(_chkHasEnd.Checked); };
            AddBasicRow(grid, ref row, "结束时间：", MakeInlinePanel(_chkHasEnd, _dtpEndDate, _dtpEndTime), "可选；填写时须晚于开始时间");

            _txtLocation = MakeTextBox("txtLocation", 200);
            AddBasicRow(grid, ref row, "会议地点：", _txtLocation, "");

            _txtHost = MakeTextBox("txtHost", 50);
            AddBasicRow(grid, ref row, "主持人：", _txtHost, _committeeMode ? "主持人（党支部书记，或受托副书记/委员）" : "");

            _txtRecorder = MakeTextBox("txtRecorder", 50);
            AddBasicRow(grid, ref row, "记录人：", _txtRecorder, "");

            if (!_committeeMode)
            {
                _txtTeacher = MakeTextBox("txtTeacher", 50);
                AddBasicRow(grid, ref row, "授课人：", _txtTeacher, "党课建议填写");

                _cboLectureForm = new ComboBox
                {
                    Name = "cboLectureForm",
                    DropDownStyle = ComboBoxStyle.DropDown,
                    Margin = new Padding(0, 4, 0, 4),
                    MaxLength = 50
                };
                _cboLectureForm.Items.AddRange(new object[] { "", "集中授课", "专题辅导", "研讨交流", "现场教学", "视频学习", "其他" });
                AddBasicRow(grid, ref row, "授课形式：", _cboLectureForm, "可下拉选择或直接输入");

                _txtGroupName = MakeTextBox("txtGroupName", 50);
                AddBasicRow(grid, ref row, "党小组名称：", _txtGroupName, "党小组会议建议填写");
            }

            _txtGuests = MakeTextBox("txtGuests", 200);
            AddBasicRow(grid, ref row, "列席人员：", _txtGuests, _committeeMode ? "列席人员（非支委委员列席，可注明单位/职务）" : "非本支部党员或外单位人员列席时填写");

            if (_committeeMode)
            {
                _chkExpanded = new CheckBox { Name = "chkIsExpanded", Text = "扩大会议", AutoSize = true, ForeColor = Theme.TextMain, Margin = new Padding(0, 6, 0, 0) };
                AddBasicRow(grid, ref row, "扩大会议：", _chkExpanded, "勾选后按「支部委员会扩大会议」称谓");
            }

            _chkCountAsOrgLife = new CheckBox { Name = "chkCountAsOrgLife", Text = "计入组织生活考勤", AutoSize = true, ForeColor = Theme.TextMain, Margin = new Padding(0, 6, 0, 0) };
            AddBasicRow(grid, ref row, "组织生活：", _chkCountAsOrgLife, "默认取活动类型字典值，可手工调整");

            _txtExpectedAdjustNote = MakeTextBox("txtExpectedAdjustNote", 200);
            AddBasicRow(grid, ref row, "应到基数调整说明：", _txtExpectedAdjustNote, "有「不计应到」人员时说明原因");

            _txtRemark = MakeTextBox("txtRemark", 500, true, 54);
            AddBasicRow(grid, ref row, "备注：", _txtRemark, "已取消时建议填写取消原因");

            page.Controls.Add(grid);
            return page;
        }

        private static void AddBasicRow(TableLayoutPanel grid, ref int row, string labelText, Control field, string hint)
        {
            grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Label lbl = new Label
            {
                Text = labelText,
                AutoSize = true,
                Anchor = AnchorStyles.Left | AnchorStyles.Top,
                ForeColor = Theme.TextMain,
                Margin = new Padding(0, 8, 10, 6)
            };
            grid.Controls.Add(lbl, 0, row);
            field.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            grid.Controls.Add(field, 1, row);
            if (!string.IsNullOrEmpty(hint))
            {
                Label h = new Label
                {
                    Text = hint,
                    AutoSize = true,
                    Anchor = AnchorStyles.Left | AnchorStyles.Top,
                    ForeColor = Theme.TextMuted,
                    Margin = new Padding(10, 8, 0, 0)
                };
                grid.Controls.Add(h, 2, row);
            }
            row++;
        }

        private static TextBox MakeTextBox(string name, int maxLength, bool multiline = false, int height = 0)
        {
            TextBox t = new TextBox
            {
                Name = name,
                MaxLength = maxLength,
                Multiline = multiline,
                ScrollBars = multiline ? ScrollBars.Vertical : ScrollBars.None,
                Margin = new Padding(0, 4, 0, 4)
            };
            if (multiline && height > 0) t.Height = height;
            return t;
        }

        private static DateTimePicker MakeDatePicker(string name, string format, bool timeOnly, int width)
        {
            return new DateTimePicker
            {
                Name = name,
                Format = DateTimePickerFormat.Custom,
                CustomFormat = format,
                ShowUpDown = timeOnly,
                Width = width,
                Margin = new Padding(0, 3, 6, 3)
            };
        }

        private static FlowLayoutPanel MakeInlinePanel(params Control[] controls)
        {
            FlowLayoutPanel p = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = false,
                BackColor = Theme.WindowBack,
                Margin = Padding.Empty,
                Padding = Padding.Empty
            };
            if (controls != null)
            {
                foreach (Control c in controls) p.Controls.Add(c);
            }
            return p;
        }

        private static TextBox MakeAreaBox(string name, int maxLength)
        {
            return new TextBox
            {
                Name = name,
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                MaxLength = maxLength,
                AcceptsReturn = true,
                HideSelection = false
            };
        }

        private static Label AreaLabel(string text)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                MaximumSize = new Size(190, 0),
                ForeColor = Theme.TextMain,
                Anchor = AnchorStyles.Left | AnchorStyles.Top,
                Margin = new Padding(0, 6, 10, 0)
            };
        }

        private void EnableEndPickers(bool on)
        {
            if (_dtpEndDate != null) _dtpEndDate.Enabled = on;
            if (_dtpEndTime != null) _dtpEndTime.Enabled = on;
        }

        // ------------------------------------------------------------------ 载入初值

        private void InitValues()
        {
            _loading = true;
            try
            {
                // ---- 活动类型（支委模式固定为支部委员会会议）
                List<TypeOption> options = new List<TypeOption>();
                if (_committeeMode)
                {
                    options.Add(new TypeOption { Code = ActivityTypes.BranchCommittee, Name = ActivityService.CommitteeTypeName, DefaultCountAsOrgLife = false });
                }
                else
                {
                    List<ActivityTypeDict> types = null;
                    try { types = AppServices.Activities.GetActivityTypeFilterOptions(); }
                    catch (Exception) { types = null; }
                    if (types != null)
                    {
                        foreach (ActivityTypeDict t in types)
                        {
                            if (t == null) continue;
                            if (string.Equals(t.TypeCode, ActivityTypes.BranchCommittee, StringComparison.Ordinal)) continue;
                            options.Add(new TypeOption { Code = t.TypeCode, Name = t.TypeName ?? t.TypeCode, DefaultCountAsOrgLife = t.DefaultCountAsOrgLife });
                        }
                    }
                    if (options.Count == 0) options.AddRange(BuildFallbackTypeOptions());
                }

                string wantCode = string.IsNullOrEmpty(_work.TypeCode) ? (options.Count > 0 ? options[0].Code : "") : _work.TypeCode;
                if (!_committeeMode && !string.IsNullOrEmpty(wantCode) && !options.Any(o => string.Equals(o.Code, wantCode, StringComparison.Ordinal)))
                {
                    // 历史记录的原类型已停用（或为支委会）：保留原类型代码，允许不修改类型直接保存。
                    string name = !string.IsNullOrWhiteSpace(_work.TypeName) ? _work.TypeName : wantCode;
                    bool defCount = _isEdit ? _work.CountAsOrgLife : true;
                    options.Add(new TypeOption { Code = wantCode, Name = name, DefaultCountAsOrgLife = defCount });
                }

                _cboType.Items.Clear();
                foreach (TypeOption o in options) _cboType.Items.Add(o);
                int typeIdx = -1;
                for (int i = 0; i < _cboType.Items.Count; i++)
                {
                    TypeOption o = _cboType.Items[i] as TypeOption;
                    if (o != null && string.Equals(o.Code, wantCode, StringComparison.Ordinal)) { typeIdx = i; break; }
                }
                if (typeIdx < 0 && _cboType.Items.Count > 0) typeIdx = 0;
                if (typeIdx >= 0) _cboType.SelectedIndex = typeIdx;
                _cboType.Enabled = !_committeeMode;
                _lastNonReviewType = (!_committeeMode && !string.IsNullOrEmpty(wantCode) && wantCode != ActivityTypes.DemocraticReview && wantCode != ActivityTypes.BranchCommittee) ? wantCode : "";

                // ---- 状态
                _cboStatus.Items.Clear();
                _cboStatus.Items.Add(new StatusOption { Value = ActivityStatus.Plan, Text = "计划中" });
                _cboStatus.Items.Add(new StatusOption { Value = ActivityStatus.Done, Text = "已开展" });
                _cboStatus.Items.Add(new StatusOption { Value = ActivityStatus.Cancelled, Text = "已取消" });
                string st = string.IsNullOrEmpty(_work.Status) ? ActivityStatus.Plan : _work.Status;
                int stIdx = 0;
                for (int i = 0; i < _cboStatus.Items.Count; i++)
                {
                    StatusOption so = _cboStatus.Items[i] as StatusOption;
                    if (so != null && so.Value == st) { stIdx = i; break; }
                }
                _cboStatus.SelectedIndex = stIdx;

                // ---- 起止时间
                DateTime start = _work.StartTime == default(DateTime) ? TruncateToMinute(DateTime.Now) : _work.StartTime;
                _dtpStartDate.Value = start.Date;
                _dtpStartTime.Value = new DateTime(2000, 1, 1, start.Hour, start.Minute, 0);
                if (_work.EndTime.HasValue)
                {
                    _chkHasEnd.Checked = true;
                    DateTime end = _work.EndTime.Value;
                    _dtpEndDate.Value = end.Date;
                    _dtpEndTime.Value = new DateTime(2000, 1, 1, end.Hour, end.Minute, 0);
                }
                else
                {
                    _chkHasEnd.Checked = false;
                    DateTime def = start.AddHours(1);
                    _dtpEndDate.Value = def.Date;
                    _dtpEndTime.Value = new DateTime(2000, 1, 1, def.Hour, def.Minute, 0);
                }
                EnableEndPickers(_chkHasEnd.Checked);

                // ---- 文本字段
                _txtTitle.Text = _work.Title ?? "";
                _txtLocation.Text = _work.Location ?? "";
                _txtHost.Text = _work.HostName ?? "";
                _txtRecorder.Text = _work.RecorderName ?? "";
                _txtGuests.Text = _work.GuestsText ?? "";
                _txtExpectedAdjustNote.Text = _work.ExpectedAdjustNote ?? "";
                _txtRemark.Text = _work.Remark ?? "";
                _txtTopics.Text = _work.Topics ?? "";
                _txtContent.Text = _work.Content ?? "";
                _txtDecision.Text = _work.Decision ?? "";
                if (!_committeeMode)
                {
                    _txtTeacher.Text = _work.TeacherName ?? "";
                    _cboLectureForm.Text = _work.LectureForm ?? "";
                    _txtGroupName.Text = _work.GroupName ?? "";
                }
                else
                {
                    _chkExpanded.Checked = _work.IsExpanded;
                    _txtDuty.Text = _work.DutyAndDeadline ?? "";
                    _txtImplementation.Text = _work.ImplementationNote ?? "";
                }

                TypeOption selectedType = _cboType.SelectedItem as TypeOption;
                bool defaultCount = selectedType != null && selectedType.DefaultCountAsOrgLife;
                _chkCountAsOrgLife.Checked = _isEdit ? _work.CountAsOrgLife : defaultCount;
            }
            finally
            {
                _loading = false;
            }

            UpdateAttendeeStats();
            EnsureReviewTabForType(CurrentTypeCode(), false, null);
        }

        private static List<TypeOption> BuildFallbackTypeOptions()
        {
            return new List<TypeOption>
            {
                new TypeOption { Code = ActivityTypes.BranchAssembly, Name = "支部党员大会", DefaultCountAsOrgLife = true },
                new TypeOption { Code = ActivityTypes.GroupMeeting, Name = "党小组会", DefaultCountAsOrgLife = true },
                new TypeOption { Code = ActivityTypes.PartyLecture, Name = "党课", DefaultCountAsOrgLife = true },
                new TypeOption { Code = ActivityTypes.ThemePartyDay, Name = "主题党日", DefaultCountAsOrgLife = true },
                new TypeOption { Code = ActivityTypes.OrgLifeMeeting, Name = "组织生活会", DefaultCountAsOrgLife = true },
                new TypeOption { Code = ActivityTypes.DemocraticReview, Name = "民主评议党员", DefaultCountAsOrgLife = true },
                new TypeOption { Code = ActivityTypes.GroupStudy, Name = "集中学习", DefaultCountAsOrgLife = false },
                new TypeOption { Code = ActivityTypes.Other, Name = "其他活动", DefaultCountAsOrgLife = false }
            };
        }

        private string CurrentTypeCode()
        {
            if (_committeeMode) return ActivityTypes.BranchCommittee;
            TypeOption o = _cboType != null ? _cboType.SelectedItem as TypeOption : null;
            return o != null ? (o.Code ?? "") : (_work.TypeCode ?? "");
        }

        private void OnTypeChanged(object sender, EventArgs e)
        {
            if (_loading || _suppressTypeChange) return;
            TypeOption opt = _cboType.SelectedItem as TypeOption;
            if (opt == null) return;

            bool isReview = string.Equals(opt.Code, ActivityTypes.DemocraticReview, StringComparison.Ordinal);
            if (isReview)
            {
                EnsureReviewTabForType(opt.Code, true, null);
            }
            else
            {
                bool switched = EnsureReviewTabForType(opt.Code, true, _lastNonReviewType);
                if (!switched) return;   // 用户取消切换：类型已回退，复选框保持原值
                _lastNonReviewType = opt.Code;
            }
            _chkCountAsOrgLife.Checked = opt.DefaultCountAsOrgLife;
        }

        /// <summary>
        /// 根据当前活动类型显示/隐藏「民主评议明细」Tab。返回 false 表示用户拒绝切换类型（已回退到原类型）。
        /// </summary>
        private bool EnsureReviewTabForType(string typeCode, bool askOnRemove, string revertToCode)
        {
            if (_committeeMode || _tabMain == null || _tabReview == null) return true;
            bool want = string.Equals(typeCode, ActivityTypes.DemocraticReview, StringComparison.Ordinal);
            bool present = _tabMain.TabPages.Contains(_tabReview);
            if (want)
            {
                if (!present) _tabMain.TabPages.Add(_tabReview);
                return true;
            }
            if (!present) return true;

            if (askOnRemove && _reviews.Count > 0)
            {
                string msg = "切换到其它活动类型后，已录入的 " + _reviews.Count + " 条民主评议明细将被清除（民主评议明细仅适用于「民主评议党员」类型）。是否继续？";
                DialogResult r = MessageBox.Show(this, msg, "切换活动类型确认", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
                if (r != DialogResult.Yes)
                {
                    // 回退到切换前选中的类型
                    string target = revertToCode;
                    int idx = -1;
                    if (!string.IsNullOrEmpty(target))
                    {
                        for (int i = 0; i < _cboType.Items.Count; i++)
                        {
                            TypeOption o = _cboType.Items[i] as TypeOption;
                            if (o != null && string.Equals(o.Code, target, StringComparison.Ordinal)) { idx = i; break; }
                        }
                    }
                    if (idx < 0)
                    {
                        for (int i = 0; i < _cboType.Items.Count; i++)
                        {
                            TypeOption o = _cboType.Items[i] as TypeOption;
                            if (o != null && string.Equals(o.Code, ActivityTypes.DemocraticReview, StringComparison.Ordinal)) { idx = i; break; }
                        }
                    }
                    if (idx >= 0)
                    {
                        _suppressTypeChange = true;
                        try { _cboType.SelectedIndex = idx; }
                        finally { _suppressTypeChange = false; }
                    }
                    return false;
                }
                _reviews.Clear();
                _work.Reviews = new List<DemocraticReview>();
            }

            if (present) _tabMain.TabPages.Remove(_tabReview);
            if (_tabMain.SelectedTab == null && _tabMain.TabPages.Count > 0) _tabMain.SelectedIndex = 0;
            return true;
        }

        // ------------------------------------------------------------------ Tab2 出席人员

        private TabPage BuildAttendeesTab()
        {
            TabPage page = new TabPage("出席人员")
            {
                Name = "tabAttendees",
                BackColor = Theme.WindowBack,
                Padding = new Padding(8)
            };
            TableLayoutPanel root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 5,
                BackColor = Theme.WindowBack
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            FlowLayoutPanel bar = new FlowLayoutPanel
            {
                Name = "attendeeToolbar",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                BackColor = Theme.WindowBack,
                Margin = new Padding(0, 0, 0, 2)
            };
            if (_committeeMode)
            {
                Button btnCommittee = Theme.MakeButton("一键带入支委委员", OnBringCommitteeClick, true);
                btnCommittee.Name = "btnBringCommittee";
                bar.Controls.Add(btnCommittee);
                Button btnRoster2 = Theme.MakeButton("带入在册党员", OnBringRosterClick);
                btnRoster2.Name = "btnBringRoster";
                bar.Controls.Add(btnRoster2);
            }
            else
            {
                Button btnRoster = Theme.MakeButton("一键带入在册党员", OnBringRosterClick, true);
                btnRoster.Name = "btnBringRoster";
                bar.Controls.Add(btnRoster);
            }
            Button btnAdd = Theme.MakeButton("添加人员...", OnAddMemberClick);
            btnAdd.Name = "btnAddMember";
            bar.Controls.Add(btnAdd);
            Button btnAddName = Theme.MakeButton("手动添加姓名行", OnAddNameRowClick);
            btnAddName.Name = "btnAddNameRow";
            bar.Controls.Add(btnAddName);
            Button btnRemove = Theme.MakeButton("删除选中行", OnRemoveAttendeeClick);
            btnRemove.Name = "btnRemoveAttendee";
            bar.Controls.Add(btnRemove);
            Button btnUp = Theme.MakeButton("上移", OnMoveUpClick);
            btnUp.Name = "btnMoveUp";
            bar.Controls.Add(btnUp);
            Button btnDown = Theme.MakeButton("下移", OnMoveDownClick);
            btnDown.Name = "btnMoveDown";
            bar.Controls.Add(btnDown);
            root.Controls.Add(bar, 0, 0);
            root.SetColumnSpan(bar, 1);

            _lblBringMsg = new Label
            {
                Name = "lblBringMsg",
                Dock = DockStyle.Fill,
                AutoSize = false,
                Height = 24,
                Visible = false,
                BackColor = Theme.WarnBg,
                ForeColor = Theme.WarnFg,
                Padding = new Padding(8, 4, 8, 4),
                Margin = new Padding(0, 0, 0, 4)
            };
            root.Controls.Add(_lblBringMsg, 0, 1);

            _dgvAttendees = new DataGridView { Name = "dgvAttendees", Dock = DockStyle.Fill, Margin = new Padding(0, 2, 0, 4) };
            Theme.StyleGrid(_dgvAttendees);
            _dgvAttendees.ReadOnly = false;
            _dgvAttendees.MultiSelect = true;
            _dgvAttendees.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            _dgvAttendees.AutoGenerateColumns = false;

            DataGridViewTextBoxColumn colName = Theme.TextCol("MemberName", "姓名", 110F);
            colName.Name = "colMemberName";
            colName.ReadOnly = true;
            colName.ToolTipText = "姓名（只读）；人员从党员档案选择/带入";

            DataGridViewCheckBoxColumn colShould = new DataGridViewCheckBoxColumn
            {
                Name = "colShouldAttend",
                DataPropertyName = "ShouldAttend",
                HeaderText = "应到",
                AutoSizeMode = DataGridViewAutoSizeColumnMode.None,
                Width = 62,
                ReadOnly = false
            };
            colShould.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            colShould.ToolTipText = "勾选=计入应到人数；不勾=不计应到（请在「应到基数调整说明」写明原因）";

            DataGridViewCheckBoxColumn colPresent = new DataGridViewCheckBoxColumn
            {
                Name = "colIsPresent",
                DataPropertyName = "IsPresent",
                HeaderText = "实到（出席）",
                AutoSizeMode = DataGridViewAutoSizeColumnMode.None,
                Width = 96,
                ReadOnly = false
            };
            colPresent.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            colPresent.ToolTipText = "勾选=实到/出席；取消勾选=缺席（须填写缺席原因）";

            DataGridViewTextBoxColumn colReason = Theme.TextCol("AbsenceReason", "缺席原因", 250F);
            colReason.Name = "colAbsenceReason";
            colReason.ReadOnly = false;
            colReason.MaxInputLength = 200;
            colReason.ToolTipText = "应到但未出席的人员请填写缺席原因（可直接在单元格输入，或用下方快速填写）";

            DataGridViewTextBoxColumn colState = Theme.FixedTextCol("DisplayState", "状态", 76, DataGridViewContentAlignment.MiddleCenter);
            colState.Name = "colDisplayState";
            colState.ReadOnly = true;

            _dgvAttendees.Columns.AddRange(new DataGridViewColumn[] { colName, colShould, colPresent, colReason, colState });
            _dgvAttendees.DataSource = _attendees;
            _dgvAttendees.CellValueChanged += OnAttendeeCellValueChanged;
            _dgvAttendees.CurrentCellDirtyStateChanged += OnAttendeeCellDirtyStateChanged;
            _dgvAttendees.CellFormatting += OnAttendeeCellFormatting;
            _dgvAttendees.DataError += delegate(object s, DataGridViewDataErrorEventArgs e)
            {
                e.ThrowException = false;
                e.Cancel = true;
            };
            root.Controls.Add(_dgvAttendees, 0, 2);

            FlowLayoutPanel quick = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                BackColor = Theme.WindowBack,
                Margin = new Padding(0, 2, 0, 2)
            };
            quick.Controls.Add(new Label { Text = "缺席原因快速填写：", AutoSize = true, ForeColor = Theme.TextMain, Margin = new Padding(0, 8, 4, 0) });
            _txtQuickReason = new TextBox { Name = "txtQuickReason", Width = 320, MaxLength = 200, Margin = new Padding(0, 5, 6, 3) };
            quick.Controls.Add(_txtQuickReason);
            Button btnApply = Theme.MakeButton("应用到选中的未出席行", OnApplyReasonClick);
            btnApply.Name = "btnApplyReason";
            quick.Controls.Add(btnApply);
            quick.Controls.Add(new Label { Text = "（可按住 Ctrl / Shift 在上表多选未出席行）", AutoSize = true, ForeColor = Theme.TextMuted, Margin = new Padding(2, 8, 0, 0) });
            root.Controls.Add(quick, 0, 3);

            TableLayoutPanel statPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 2,
                BackColor = Theme.WindowBack,
                Margin = new Padding(0, 2, 0, 0)
            };
            statPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            statPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            statPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            _lblAttendeeStats = new Label
            {
                Name = "lblAttendeeStats",
                Dock = DockStyle.Fill,
                AutoSize = true,
                Font = new Font(Theme.BaseFont, FontStyle.Bold),
                ForeColor = Theme.TextMain,
                Margin = new Padding(0, 2, 0, 2)
            };
            _lblAttendeePreview = new Label
            {
                Name = "lblAttendeePreview",
                Dock = DockStyle.Fill,
                AutoSize = false,
                Height = 40,
                ForeColor = Theme.TextMuted,
                Margin = Padding.Empty
            };
            statPanel.Controls.Add(_lblAttendeeStats, 0, 0);
            statPanel.Controls.Add(_lblAttendeePreview, 0, 1);
            root.Controls.Add(statPanel, 0, 4);

            page.Controls.Add(root);
            return page;
        }

        private void OnAttendeeCellDirtyStateChanged(object sender, EventArgs e)
        {
            if (_dgvAttendees == null || !_dgvAttendees.IsCurrentCellDirty) return;
            if (_dgvAttendees.CurrentCell is DataGridViewCheckBoxCell)
            {
                _dgvAttendees.CommitEdit(DataGridViewDataErrorContexts.Commit);
            }
        }

        private void OnAttendeeCellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;
            UpdateAttendeeStats();
            if (_dgvAttendees != null) _dgvAttendees.Invalidate();
        }

        private void OnAttendeeCellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _attendees.Count) return;
            ActivityAttendee a = _attendees[e.RowIndex];
            if (a == null || e.ColumnIndex < 0) return;
            Theme.ResetGridColors(e);
            DataGridViewColumn col = _dgvAttendees.Columns[e.ColumnIndex];
            string prop = col != null ? (col.DataPropertyName ?? "") : "";
            if (prop == "DisplayState")
            {
                if (!a.ShouldAttend) e.CellStyle.ForeColor = Theme.TextMuted;
                else if (a.IsPresent) e.CellStyle.ForeColor = Theme.OkFg;
                else e.CellStyle.ForeColor = Theme.AlertFg;
            }
            else if (a.ShouldAttend && !a.IsPresent)
            {
                // 应到但未出席的行：整行浅红底，未填缺席原因的更醒目
                Color back = string.IsNullOrWhiteSpace(a.AbsenceReason) ? Theme.AlertBg : Color.FromArgb(255, 248, 235);
                e.CellStyle.BackColor = back;
                e.CellStyle.SelectionBackColor = back;
            }
            else if (a.ShouldAttend && a.IsPresent && prop == "IsPresent")
            {
                e.CellStyle.ForeColor = Theme.OkFg;
            }
        }

        private void ComputeStats(out int expected, out int actual, out int absent)
        {
            expected = 0;
            actual = 0;
            absent = 0;
            foreach (ActivityAttendee a in _attendees)
            {
                if (a == null || !a.MemberId.HasValue) continue;
                if (a.ShouldAttend) expected++;
                if (a.IsPresent) actual++;
                if (a.ShouldAttend && !a.IsPresent) absent++;
            }
        }

        private void UpdateAttendeeStats()
        {
            if (_lblAttendeeStats == null || _lblAttendeePreview == null) return;
            int exp, act, abs;
            ComputeStats(out exp, out act, out abs);
            int notCounted = 0;
            List<string> present = new List<string>();
            List<string> absent = new List<string>();
            foreach (ActivityAttendee a in _attendees)
            {
                if (a == null) continue;
                if (a.MemberId.HasValue && a.IsPresent) present.Add(a.MemberName ?? "");
                if (!a.ShouldAttend) notCounted++;
                if (a.ShouldAttend && !a.IsPresent)
                {
                    string reason = string.IsNullOrWhiteSpace(a.AbsenceReason) ? "未填原因" : a.AbsenceReason.Trim();
                    absent.Add((a.MemberName ?? "") + "（" + reason + "）");
                }
            }
            _lblAttendeeStats.Text = "应到 " + exp.ToString(CultureInfo.InvariantCulture) + " 人　｜　实到 " + act.ToString(CultureInfo.InvariantCulture) +
                " 人　｜　缺席 " + abs.ToString(CultureInfo.InvariantCulture) + " 人" +
                (notCounted > 0 ? "　｜　不计应到 " + notCounted.ToString(CultureInfo.InvariantCulture) + " 人" : "") +
                "　（仅自动统计人数）";
            string line1 = "出席人员：" + (present.Count == 0 ? "无" : string.Join("、", present.ToArray()));
            string line2 = "缺席人员及原因：" + (absent.Count == 0 ? "无" : string.Join("、", absent.ToArray()));
            _lblAttendeePreview.Text = line1 + "\r\n" + line2;
            int width = _lblAttendeePreview.ClientSize.Width;
            if (width < 200) width = 900;
            Size sz = TextRenderer.MeasureText(_lblAttendeePreview.Text, Theme.BaseFont, new Size(width, 0), TextFormatFlags.WordBreak);
            int h = Math.Max(38, sz.Height + 4);
            if (_lblAttendeePreview.Height != h) _lblAttendeePreview.Height = h;
        }

        private void SetBringMessage(string message, bool isWarn)
        {
            if (_lblBringMsg == null) return;
            if (string.IsNullOrEmpty(message))
            {
                _lblBringMsg.Visible = false;
                _lblBringMsg.Text = "";
                return;
            }
            _lblBringMsg.Text = message;
            _lblBringMsg.BackColor = isWarn ? Theme.WarnBg : Theme.OkBg;
            _lblBringMsg.ForeColor = isWarn ? Theme.WarnFg : Theme.OkFg;
            _lblBringMsg.Visible = true;
            int width = _tabAttendees != null && _tabAttendees.ClientSize.Width > 200 ? _tabAttendees.ClientSize.Width - 60 : 880;
            Size sz = TextRenderer.MeasureText(message, Theme.BaseFont, new Size(width, 0), TextFormatFlags.WordBreak);
            _lblBringMsg.Height = Math.Max(24, sz.Height + 12);
        }

        private void ReloadAttendeesFromWork()
        {
            _attendees.RaiseListChangedEvents = false;
            try
            {
                _attendees.Clear();
                if (_work.Attendees != null)
                {
                    foreach (ActivityAttendee a in _work.Attendees)
                    {
                        if (a != null) _attendees.Add(a);
                    }
                }
            }
            finally
            {
                _attendees.RaiseListChangedEvents = true;
                _attendees.ResetBindings();
            }
            UpdateAttendeeStats();
            if (_dgvAttendees != null) _dgvAttendees.Invalidate();
        }

        private void SelectAttendeeRow(int index)
        {
            if (_dgvAttendees == null || index < 0 || index >= _dgvAttendees.Rows.Count) return;
            _dgvAttendees.ClearSelection();
            _dgvAttendees.Rows[index].Selected = true;
            if (_dgvAttendees.Rows[index].Cells.Count > 0) _dgvAttendees.CurrentCell = _dgvAttendees.Rows[index].Cells[0];
        }

        private void OnBringRosterClick(object sender, EventArgs e)
        {
            try
            {
                _dgvAttendees.EndEdit();
                _work.Attendees = _attendees.ToList();
                int added = AppServices.Activities.BuildDefaultAttendees(_work);
                ReloadAttendeesFromWork();
                string msg = added > 0
                    ? "已带入在册党员 " + added + " 人（已在名单中的党员不重复带入，也不覆盖已改的应到/实到/缺席原因）。"
                    : "没有新增的在册党员（在册党员均已在名单中，或党员名册为空）。";
                SetBringMessage(msg, added == 0);
            }
            catch (BusinessException ex)
            {
                Alert(ex.Message, "带入失败");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "一键带入在册党员失败");
                Alert("带入在册党员失败：" + ex.Message, "带入失败");
            }
        }

        private void OnBringCommitteeClick(object sender, EventArgs e)
        {
            try
            {
                _dgvAttendees.EndEdit();
                _work.Attendees = _attendees.ToList();
                ActivityService svc = AppServices.Activities;
                CommitteeBuildResult r = svc.BuildCommitteeAttendees(_work);
                string msg = svc.FormatCommitteeBuildMessage(r);
                ReloadAttendeesFromWork();
                int added = r != null && r.AddedNames != null ? r.AddedNames.Count : 0;
                int missing = r != null && r.MissingNames != null ? r.MissingNames.Count : 0;
                int ambiguous = r != null && r.AmbiguousNames != null ? r.AmbiguousNames.Count : 0;
                int skipped = r != null ? r.SkippedExisting : 0;
                bool hasProblem = missing > 0 || ambiguous > 0 || (added == 0 && skipped == 0);
                SetBringMessage(string.IsNullOrEmpty(msg) ? "未带入任何支委委员。" : msg, hasProblem);
            }
            catch (BusinessException ex)
            {
                Alert(ex.Message, "带入失败");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "按支委名单带入失败");
                Alert("按支委名单带入失败：" + ex.Message, "带入失败");
            }
        }

        private void OnAddMemberClick(object sender, EventArgs e)
        {
            try
            {
                _dgvAttendees.EndEdit();
                List<Member> all = new MemberRepo(AppServices.Db).GetAllForPick(true);
                if (all == null || all.Count == 0)
                {
                    Alert("党员档案为空，请先在「党员信息管理」中建档，或使用「手动添加姓名行」。");
                    return;
                }
                List<long> existingIds = new List<long>();
                foreach (ActivityAttendee a in _attendees)
                {
                    if (a != null && a.MemberId.HasValue) existingIds.Add(a.MemberId.Value);
                }
                using (MemberPickerDialog picker = new MemberPickerDialog(all, existingIds))
                {
                    if (picker.ShowDialog(this) != DialogResult.OK || picker.SelectedMember == null) return;
                    Member m = picker.SelectedMember;
                    _attendees.Add(new ActivityAttendee
                    {
                        MemberId = m.Id,
                        MemberName = m.Name ?? "",
                        ShouldAttend = true,
                        IsPresent = true,
                        AbsenceReason = "",
                        SortOrder = NextSortOrder()
                    });
                    UpdateAttendeeStats();
                    SelectAttendeeRow(_attendees.Count - 1);
                    SetBringMessage("已添加：" + (m.Name ?? "") + (m.LeaveBranchDate.HasValue ? "（已转出党员，可按需调整应到/实到）" : "") + "。", false);
                }
            }
            catch (BusinessException ex)
            {
                Alert(ex.Message, "添加失败");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "读取党员名单失败");
                Alert("读取党员名单失败：" + ex.Message, "添加失败");
            }
        }

        private void OnAddNameRowClick(object sender, EventArgs e)
        {
            try
            {
                _dgvAttendees.EndEdit();
            }
            catch (Exception)
            {
            }
            string input = Theme.AskText(this, "请输入姓名（无档案人员仅登记姓名，未关联档案不计入应到/实到）：", "手动添加姓名行", "");
            if (input == null) return;
            string name = input.Trim();
            if (name.Length == 0)
            {
                Alert("姓名不能为空。");
                return;
            }
            if (name.Length > 50)
            {
                Alert("姓名不能超过 50 个字符。");
                return;
            }

            long? memberId = null;
            bool ambiguous = false;
            try
            {
                List<Member> all = new MemberRepo(AppServices.Db).GetAllForPick(true) ?? new List<Member>();
                List<Member> matches = all.Where(m => m != null && string.Equals((m.Name ?? "").Trim(), name, StringComparison.Ordinal)).ToList();
                if (matches.Count == 1)
                {
                    long id = matches[0].Id;
                    if (_attendees.Any(x => x != null && x.MemberId.HasValue && x.MemberId.Value == id))
                    {
                        Alert("出席名单中已存在该党员：" + name + "。");
                        return;
                    }
                    memberId = id;
                }
                else if (matches.Count > 1)
                {
                    ambiguous = true;
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "手动添加姓名行时按姓名匹配党员档案失败");
                memberId = null;
            }

            _attendees.Add(new ActivityAttendee
            {
                MemberId = memberId,
                MemberName = name,
                ShouldAttend = memberId.HasValue,
                IsPresent = true,
                AbsenceReason = "",
                SortOrder = NextSortOrder()
            });
            UpdateAttendeeStats();
            SelectAttendeeRow(_attendees.Count - 1);
            string info;
            if (memberId.HasValue) info = "已添加：" + name + "（已按姓名关联党员档案，可按需调整应到/实到）。";
            else if (ambiguous) info = "已添加姓名行：" + name + "（存在多名同名党员，未自动关联档案，不计入应到/实到统计；如需计入请改用「添加人员...」选择对应党员）。";
            else info = "已添加姓名行：" + name + "（未关联党员档案，不计入应到/实到统计；如需计入请改用「添加人员...」选择对应党员）。";
            SetBringMessage(info, true);
        }

        private int NextSortOrder()
        {
            int max = -1;
            foreach (ActivityAttendee a in _attendees)
            {
                if (a != null && a.SortOrder > max) max = a.SortOrder;
            }
            return max + 1;
        }

        private List<int> GetSelectedAttendeeIndexes()
        {
            List<int> idx = new List<int>();
            if (_dgvAttendees == null) return idx;
            foreach (DataGridViewRow r in _dgvAttendees.SelectedRows)
            {
                if (r != null && r.Index >= 0 && r.Index < _attendees.Count && !idx.Contains(r.Index)) idx.Add(r.Index);
            }
            if (idx.Count == 0 && _dgvAttendees.CurrentRow != null)
            {
                int i = _dgvAttendees.CurrentRow.Index;
                if (i >= 0 && i < _attendees.Count) idx.Add(i);
            }
            idx.Sort();
            return idx;
        }

        private void OnRemoveAttendeeClick(object sender, EventArgs e)
        {
            _dgvAttendees.EndEdit();
            List<int> rows = GetSelectedAttendeeIndexes();
            if (rows.Count == 0)
            {
                Alert("请先在上表中选中要删除的名单行。");
                return;
            }
            string msg = rows.Count == 1
                ? "确定从出席名单中移除「" + (_attendees[rows[0]].MemberName ?? "") + "」吗？"
                : "确定从出席名单中移除选中的 " + rows.Count + " 行吗？";
            if (MessageBox.Show(this, msg, "移除确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
            for (int i = rows.Count - 1; i >= 0; i--)
            {
                if (rows[i] >= 0 && rows[i] < _attendees.Count) _attendees.RemoveAt(rows[i]);
            }
            UpdateAttendeeStats();
            _dgvAttendees.Invalidate();
            if (_attendees.Count > 0) SelectAttendeeRow(Math.Min(rows[0], _attendees.Count - 1));
            else _dgvAttendees.ClearSelection();
        }

        private void OnMoveUpClick(object sender, EventArgs e)
        {
            MoveSelectedAttendee(-1);
        }

        private void OnMoveDownClick(object sender, EventArgs e)
        {
            MoveSelectedAttendee(1);
        }

        private void MoveSelectedAttendee(int delta)
        {
            _dgvAttendees.EndEdit();
            int idx = _dgvAttendees.CurrentRow != null ? _dgvAttendees.CurrentRow.Index : -1;
            if (idx < 0 || idx >= _attendees.Count)
            {
                Alert("请先在上表中选中要移动的名单行。");
                return;
            }
            int target = idx + delta;
            if (target < 0 || target >= _attendees.Count) return;
            ActivityAttendee moving = _attendees[idx];
            _attendees.RaiseListChangedEvents = false;
            try
            {
                _attendees[idx] = _attendees[target];
                _attendees[target] = moving;
            }
            finally
            {
                _attendees.RaiseListChangedEvents = true;
                _attendees.ResetBindings();
            }
            SelectAttendeeRow(target);
            _dgvAttendees.Invalidate();
        }

        private void OnApplyReasonClick(object sender, EventArgs e)
        {
            _dgvAttendees.EndEdit();
            string reason = (_txtQuickReason.Text ?? "").Trim();
            if (reason.Length == 0)
            {
                Alert("请先在「缺席原因快速填写」中输入缺席原因。");
                _txtQuickReason.Focus();
                return;
            }
            if (reason.Length > 200)
            {
                Alert("缺席原因不能超过 200 个字符。");
                return;
            }
            List<int> rows = GetSelectedAttendeeIndexes();
            if (rows.Count == 0)
            {
                Alert("请先在上表中选中要填写缺席原因的未出席行（可按住 Ctrl / Shift 多选）。");
                return;
            }
            int applied = 0;
            int skipped = 0;
            foreach (int i in rows)
            {
                ActivityAttendee a = _attendees[i];
                if (a == null) continue;
                if (!a.ShouldAttend || a.IsPresent)
                {
                    skipped++;
                    continue;
                }
                a.AbsenceReason = reason;
                _attendees.ResetItem(i);
                applied++;
            }
            UpdateAttendeeStats();
            _dgvAttendees.Invalidate();
            if (applied == 0)
            {
                Alert("所选行均为出席或不计应到的人员，无需填写缺席原因。");
            }
            else
            {
                SetBringMessage("已为 " + applied + " 行未出席人员填写缺席原因" + (skipped > 0 ? "（另有 " + skipped + " 行出席/不计应到已跳过）" : "") + "。", false);
            }
        }

        // ------------------------------------------------------------------ Tab3 议题正文与决议

        private TabPage BuildContentTab()
        {
            TabPage page = new TabPage("议题正文与决议")
            {
                Name = "tabContent",
                BackColor = Theme.WindowBack,
                Padding = new Padding(8)
            };
            TableLayoutPanel root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                BackColor = Theme.WindowBack
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            FlowLayoutPanel bar = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                BackColor = Theme.WindowBack,
                Margin = new Padding(0, 0, 0, 4)
            };
            Button btnTemplate = Theme.MakeButton("插入规范开场白模板", OnInsertTemplateClick);
            btnTemplate.Name = "btnInsertTemplate";
            bar.Controls.Add(btnTemplate);
            Label hint = new Label
            {
                Text = _committeeMode
                    ? "按当前名单的应到/实到/缺席人数生成支委会开场白草稿，插入到「主要内容」光标处，可自由修改。"
                    : "按当前名单的应到/实到/缺席人数生成开场白草稿，插入到「主要内容」光标处，可自由修改。",
                AutoSize = true,
                ForeColor = Theme.TextMuted,
                Margin = new Padding(4, 8, 0, 0)
            };
            bar.Controls.Add(hint);
            root.Controls.Add(bar, 0, 0);

            TableLayoutPanel t = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 3,
                BackColor = Theme.WindowBack
            };
            t.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            t.RowStyles.Add(new RowStyle(SizeType.Absolute, 88F));
            t.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            t.RowStyles.Add(new RowStyle(SizeType.Absolute, 118F));

            _txtTopics = MakeAreaBox("txtTopics", 2000);
            _txtTopics.Dock = DockStyle.Fill;
            _txtTopics.Margin = new Padding(0, 4, 0, 6);
            t.Controls.Add(AreaLabel(_committeeMode
                ? "会议议题\r\n（例：一、第一议题学习……；二、研究支部季度工作安排……）"
                : "会议议题\r\n（本次会议学习/讨论的议题）"), 0, 0);
            t.Controls.Add(_txtTopics, 1, 0);

            _txtContent = MakeAreaBox("txtContent", 8000);
            _txtContent.Dock = DockStyle.Fill;
            _txtContent.Margin = new Padding(0, 4, 0, 6);
            t.Controls.Add(AreaLabel("主要内容\r\n（讨论发言要点、学习内容与会议过程等；状态为「已开展」时必填）"), 0, 1);
            t.Controls.Add(_txtContent, 1, 1);

            _txtDecision = MakeAreaBox("txtDecision", 4000);
            _txtDecision.Dock = DockStyle.Fill;
            _txtDecision.Margin = new Padding(0, 4, 0, 4);
            t.Controls.Add(AreaLabel("会议议定事项（决议）\r\n（逐条写明会议形成的决定事项）"), 0, 2);
            t.Controls.Add(_txtDecision, 1, 2);

            root.Controls.Add(t, 0, 1);
            page.Controls.Add(root);
            return page;
        }

        private void OnInsertTemplateClick(object sender, EventArgs e)
        {
            try
            {
                if (_dgvAttendees != null) _dgvAttendees.EndEdit();
            }
            catch (Exception)
            {
            }
            int exp, act, abs;
            ComputeStats(out exp, out act, out abs);
            string host = (_txtHost.Text ?? "").Trim();
            string hostPrefix = host.Length > 0 ? "主持人（" + host + "）：" : "主持人：";
            string tpl;
            if (_committeeMode)
            {
                string kind = (_chkExpanded != null && _chkExpanded.Checked) ? "支部委员会扩大会议" : "支部委员会会议";
                tpl = hostPrefix + "现在召开" + kind + "。今天会议应到委员" + exp.ToString(CultureInfo.InvariantCulture) +
                    "名，实到委员" + act.ToString(CultureInfo.InvariantCulture) + "名，缺席" + abs.ToString(CultureInfo.InvariantCulture) +
                    "名。本次会议的主要议题有：\r\n一、\r\n二、\r\n";
            }
            else
            {
                TypeOption opt = _cboType != null ? _cboType.SelectedItem as TypeOption : null;
                string typeName = opt != null && !string.IsNullOrWhiteSpace(opt.Name) ? opt.Name : "会议";
                tpl = hostPrefix + "现在召开" + typeName + "。今天应到 " + exp.ToString(CultureInfo.InvariantCulture) +
                    " 人，实到 " + act.ToString(CultureInfo.InvariantCulture) + " 人，缺席 " + abs.ToString(CultureInfo.InvariantCulture) +
                    " 人。本次会议的主要议题有：\r\n一、\r\n二、\r\n";
            }
            InsertAtCursor(_txtContent, tpl);
        }

        private static void InsertAtCursor(TextBox box, string text)
        {
            if (box == null) return;
            string cur = box.Text ?? "";
            int pos = box.SelectionStart;
            if (pos < 0) pos = 0;
            if (pos > cur.Length) pos = cur.Length;
            int selLen = box.SelectionLength;
            if (selLen < 0 || pos + selLen > cur.Length) selLen = 0;
            box.Text = cur.Substring(0, pos) + text + cur.Substring(pos + selLen);
            box.SelectionStart = pos + text.Length;
            box.SelectionLength = 0;
            box.Focus();
        }

        // ------------------------------------------------------------------ Tab4（支委模式）支委落实与分工

        private TabPage BuildCommitteeTab()
        {
            TabPage page = new TabPage("支委落实与分工")
            {
                Name = "tabCommittee",
                BackColor = Theme.WindowBack,
                Padding = new Padding(8)
            };
            TableLayoutPanel t = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 2,
                BackColor = Theme.WindowBack
            };
            t.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            t.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));
            t.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));

            _txtDuty = MakeAreaBox("txtDutyAndDeadline", 4000);
            _txtDuty.Dock = DockStyle.Fill;
            _txtDuty.Margin = new Padding(0, 4, 0, 8);
            t.Controls.Add(AreaLabel("责任分工与完成时限\r\n（逐条对应写明：事项 — 责任人/责任委员 — 完成时限）"), 0, 0);
            t.Controls.Add(_txtDuty, 1, 0);

            _txtImplementation = MakeAreaBox("txtImplementationNote", 4000);
            _txtImplementation.Dock = DockStyle.Fill;
            _txtImplementation.Margin = new Padding(0, 4, 0, 4);
            t.Controls.Add(AreaLabel("落实情况备注\r\n（记录会后议定事项办理进展与落实情况，可在会后补充修改）"), 0, 1);
            t.Controls.Add(_txtImplementation, 1, 1);

            page.Controls.Add(t);
            return page;
        }

        // ------------------------------------------------------------------ Tab「民主评议明细」（仅普通模式且类型为民主评议党员时显示）

        private TabPage BuildReviewTab()
        {
            TabPage page = new TabPage("民主评议明细")
            {
                Name = "tabReview",
                BackColor = Theme.WindowBack,
                Padding = new Padding(8)
            };
            TableLayoutPanel root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                BackColor = Theme.WindowBack
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            FlowLayoutPanel bar = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                BackColor = Theme.WindowBack,
                Margin = new Padding(0, 0, 0, 4)
            };
            Button btnAdd = Theme.MakeButton("新增评议", OnAddReviewClick, true);
            btnAdd.Name = "btnAddReview";
            bar.Controls.Add(btnAdd);
            Button btnEdit = Theme.MakeButton("编辑", OnEditReviewClick);
            btnEdit.Name = "btnEditReview";
            bar.Controls.Add(btnEdit);
            Button btnDelete = Theme.MakeButton("删除", OnDeleteReviewClick);
            btnDelete.Name = "btnDeleteReview";
            bar.Controls.Add(btnDelete);
            bar.Controls.Add(new Label
            {
                Text = "民主评议明细仅在活动类型为「民主评议党员」时可录入，随本活动一并保存。",
                AutoSize = true,
                ForeColor = Theme.TextMuted,
                Margin = new Padding(4, 8, 0, 0)
            });
            root.Controls.Add(bar, 0, 0);

            _dgvReviews = new DataGridView { Name = "dgvReviews", Dock = DockStyle.Fill, Margin = new Padding(0, 2, 0, 4) };
            Theme.StyleGrid(_dgvReviews);
            _dgvReviews.AutoGenerateColumns = false;
            _dgvReviews.Columns.AddRange(new DataGridViewColumn[]
            {
                Theme.TextCol("MemberName", "党员姓名", 90F),
                Theme.FixedTextCol("Grade", "等次", 78, DataGridViewContentAlignment.MiddleCenter),
                Theme.FixedTextCol("ExcellentVotes", "优秀票", 62, DataGridViewContentAlignment.MiddleCenter),
                Theme.FixedTextCol("QualifiedVotes", "合格票", 62, DataGridViewContentAlignment.MiddleCenter),
                Theme.FixedTextCol("BasicQualifiedVotes", "基本合格票", 82, DataGridViewContentAlignment.MiddleCenter),
                Theme.FixedTextCol("UnqualifiedVotes", "不合格票", 72, DataGridViewContentAlignment.MiddleCenter),
                Theme.TextCol("Opinion", "评定意见", 200F),
                Theme.TextCol("Remark", "备注", 100F)
            });
            _dgvReviews.DataSource = _reviews;
            _dgvReviews.CellFormatting += OnReviewCellFormatting;
            _dgvReviews.CellDoubleClick += OnReviewCellDoubleClick;
            root.Controls.Add(_dgvReviews, 0, 1);

            root.Controls.Add(new Label
            {
                Name = "lblReviewHint",
                Text = "提示：双击某行可编辑；等次必选（优秀 / 合格 / 基本合格 / 不合格），票数可不填（表示未统计）。",
                AutoSize = false,
                Height = 22,
                Dock = DockStyle.Fill,
                AutoEllipsis = true,
                ForeColor = Theme.TextMuted,
                Margin = new Padding(0, 2, 0, 0)
            }, 0, 2);

            page.Controls.Add(root);
            return page;
        }

        private void OnReviewCellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _reviews.Count || e.ColumnIndex < 0) return;
            DemocraticReview r = _reviews[e.RowIndex];
            if (r == null) return;
            Theme.ResetGridColors(e);
            DataGridViewColumn col = _dgvReviews.Columns[e.ColumnIndex];
            string prop = col != null ? (col.DataPropertyName ?? "") : "";
            if (prop == "Grade")
            {
                if (r.Grade == "优秀") e.CellStyle.ForeColor = Theme.OkFg;
                else if (r.Grade == "基本合格") e.CellStyle.ForeColor = Theme.WarnFg;
                else if (r.Grade == "不合格") e.CellStyle.ForeColor = Theme.AlertFg;
                else e.CellStyle.ForeColor = Theme.TextMain;
            }
            else if ((prop == "ExcellentVotes" || prop == "QualifiedVotes" || prop == "BasicQualifiedVotes" || prop == "UnqualifiedVotes") && e.Value == null)
            {
                e.CellStyle.ForeColor = Theme.TextMuted;
            }
        }

        private void OnReviewCellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _reviews.Count) return;
            SelectReviewRow(e.RowIndex);
            EditReviewAt(e.RowIndex);
        }

        private int CurrentReviewIndex()
        {
            if (_dgvReviews == null) return -1;
            if (_dgvReviews.CurrentRow != null && _dgvReviews.CurrentRow.Index >= 0 && _dgvReviews.CurrentRow.Index < _reviews.Count)
                return _dgvReviews.CurrentRow.Index;
            if (_dgvReviews.SelectedRows.Count > 0)
            {
                int i = _dgvReviews.SelectedRows[0].Index;
                if (i >= 0 && i < _reviews.Count) return i;
            }
            return -1;
        }

        private void SelectReviewRow(int index)
        {
            if (_dgvReviews == null || index < 0 || index >= _dgvReviews.Rows.Count) return;
            _dgvReviews.ClearSelection();
            _dgvReviews.Rows[index].Selected = true;
            if (_dgvReviews.Rows[index].Cells.Count > 0) _dgvReviews.CurrentCell = _dgvReviews.Rows[index].Cells[0];
        }

        private void EnsureRosterLoaded()
        {
            if (_rosterMembers != null) return;
            try
            {
                _rosterMembers = new MemberRepo(AppServices.Db).GetAllForPick(false) ?? new List<Member>();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载在册党员名单失败");
                _rosterMembers = new List<Member>();
            }
        }

        /// <summary>打开民主评议编辑框；返回 null 表示取消。</summary>
        private DemocraticReview ShowReviewDialog(DemocraticReview existing)
        {
            EnsureRosterLoaded();
            _work.Reviews = _reviews.ToList();
            using (DemocraticReviewEditForm dlg = new DemocraticReviewEditForm(_work, existing, _rosterMembers))
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return null;
                return dlg.Result;
            }
        }

        private void OnAddReviewClick(object sender, EventArgs e)
        {
            try
            {
                DemocraticReview r = ShowReviewDialog(null);
                if (r == null) return;
                if (_reviews.Any(x => x != null && x.MemberId == r.MemberId))
                {
                    Alert("该党员已存在民主评议记录，不能重复添加。");
                    return;
                }
                r.ActivityId = _work.Id;
                _reviews.Add(r);
                _work.Reviews = _reviews.ToList();
                SelectReviewRow(_reviews.Count - 1);
            }
            catch (BusinessException ex)
            {
                Alert(ex.Message, "提示");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "新增民主评议记录失败");
                Alert("新增民主评议记录失败：" + ex.Message, "提示");
            }
        }

        private void OnEditReviewClick(object sender, EventArgs e)
        {
            int idx = CurrentReviewIndex();
            if (idx < 0)
            {
                Alert("请先选择要编辑的民主评议记录。");
                return;
            }
            EditReviewAt(idx);
        }

        private void EditReviewAt(int idx)
        {
            if (idx < 0 || idx >= _reviews.Count) return;
            try
            {
                DemocraticReview updated = ShowReviewDialog(_reviews[idx]);
                if (updated == null) return;
                updated.ActivityId = _work.Id;
                _reviews[idx] = updated;
                _work.Reviews = _reviews.ToList();
                _dgvReviews.Invalidate();
                SelectReviewRow(idx);
            }
            catch (BusinessException ex)
            {
                Alert(ex.Message, "提示");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "编辑民主评议记录失败");
                Alert("编辑民主评议记录失败：" + ex.Message, "提示");
            }
        }

        private void OnDeleteReviewClick(object sender, EventArgs e)
        {
            int idx = CurrentReviewIndex();
            if (idx < 0)
            {
                Alert("请先选择要删除的民主评议记录。");
                return;
            }
            DemocraticReview r = _reviews[idx];
            string who = r != null && !string.IsNullOrWhiteSpace(r.MemberName) ? r.MemberName : "该党员";
            if (MessageBox.Show(this, "确定删除 " + who + " 的民主评议记录吗？", "删除确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
            _reviews.RemoveAt(idx);
            _work.Reviews = _reviews.ToList();
            _dgvReviews.Invalidate();
            if (_reviews.Count > 0) SelectReviewRow(Math.Min(idx, _reviews.Count - 1));
        }

        // ------------------------------------------------------------------ 保存

        private void CollectIntoWork()
        {
            TypeOption opt = _cboType.SelectedItem as TypeOption;
            if (_committeeMode)
            {
                _work.TypeCode = ActivityTypes.BranchCommittee;
                _work.TypeName = ActivityService.CommitteeTypeName;
            }
            else if (opt != null)
            {
                string code = opt.Code ?? "";
                _work.TypeCode = code;
                bool sameAsOld = _isEdit && string.Equals(code, _existingTypeCode, StringComparison.Ordinal);
                if (sameAsOld && !string.IsNullOrWhiteSpace(_work.TypeName))
                {
                    // 同类型编辑：保留历史类型名称快照（服务层亦会按此规则处理）
                }
                else
                {
                    _work.TypeName = opt.Name ?? "";
                }
            }

            _work.Title = (_txtTitle.Text ?? "").Trim();
            StatusOption st = _cboStatus.SelectedItem as StatusOption;
            _work.Status = st != null ? st.Value : ActivityStatus.Plan;

            DateTime start = _dtpStartDate.Value.Date + new TimeSpan(_dtpStartTime.Value.Hour, _dtpStartTime.Value.Minute, 0);
            _work.StartTime = TruncateToMinute(start);
            if (_chkHasEnd.Checked)
            {
                DateTime end = _dtpEndDate.Value.Date + new TimeSpan(_dtpEndTime.Value.Hour, _dtpEndTime.Value.Minute, 0);
                _work.EndTime = TruncateToMinute(end);
            }
            else
            {
                _work.EndTime = null;
            }

            _work.Location = (_txtLocation.Text ?? "").Trim();
            _work.HostName = (_txtHost.Text ?? "").Trim();
            _work.RecorderName = (_txtRecorder.Text ?? "").Trim();
            _work.GuestsText = (_txtGuests.Text ?? "").Trim();
            _work.ExpectedAdjustNote = (_txtExpectedAdjustNote.Text ?? "").Trim();
            _work.Remark = (_txtRemark.Text ?? "").Trim();
            _work.CountAsOrgLife = _chkCountAsOrgLife.Checked;
            _work.Topics = (_txtTopics.Text ?? "").Trim();
            _work.Content = (_txtContent.Text ?? "").Trim();
            _work.Decision = (_txtDecision.Text ?? "").Trim();

            if (_committeeMode)
            {
                _work.IsExpanded = _chkExpanded != null && _chkExpanded.Checked;
                _work.DutyAndDeadline = _txtDuty != null ? (_txtDuty.Text ?? "").Trim() : "";
                _work.ImplementationNote = _txtImplementation != null ? (_txtImplementation.Text ?? "").Trim() : "";
            }
            else
            {
                _work.TeacherName = _txtTeacher != null ? (_txtTeacher.Text ?? "").Trim() : "";
                _work.LectureForm = _cboLectureForm != null ? (_cboLectureForm.Text ?? "").Trim() : "";
                _work.GroupName = _txtGroupName != null ? (_txtGroupName.Text ?? "").Trim() : "";
            }

            List<ActivityAttendee> attendeeList = new List<ActivityAttendee>();
            int sort = 0;
            foreach (ActivityAttendee a in _attendees)
            {
                if (a == null) continue;
                a.SortOrder = sort++;
                a.MemberName = (a.MemberName ?? "").Trim();
                a.AbsenceReason = (a.AbsenceReason ?? "").Trim();
                if (_work.Id > 0) a.ActivityId = _work.Id;
                attendeeList.Add(a);
            }
            _work.Attendees = attendeeList;

            List<DemocraticReview> reviewList = new List<DemocraticReview>();
            if (!_committeeMode && string.Equals(CurrentTypeCode(), ActivityTypes.DemocraticReview, StringComparison.Ordinal))
            {
                foreach (DemocraticReview r in _reviews)
                {
                    if (r == null) continue;
                    r.Grade = (r.Grade ?? "").Trim();
                    r.Opinion = (r.Opinion ?? "").Trim();
                    r.Remark = (r.Remark ?? "").Trim();
                    if (_work.Id > 0) r.ActivityId = _work.Id;
                    reviewList.Add(r);
                }
            }
            _work.Reviews = reviewList;
        }

        private void OnSaveClick(object sender, EventArgs e)
        {
            try
            {
                if (_dgvAttendees != null)
                {
                    _dgvAttendees.EndEdit();
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "结束出席网格编辑失败");
                Alert("结束名单编辑失败：" + ex.Message, "保存失败");
                return;
            }

            try
            {
                CollectIntoWork();

                ActivityService svc = AppServices.Activities;
                List<string> errors;
                List<string> warnings;
                bool ok;
                try
                {
                    ok = svc.Validate(_work, out errors, out warnings);
                }
                catch (BusinessException bex)
                {
                    Alert(bex.Message, "校验未通过");
                    return;
                }

                if (!ok || (errors != null && errors.Count > 0))
                {
                    List<string> errs = errors ?? new List<string>();
                    string text = errs.Count == 0 ? "活动信息未通过校验，请检查后重试。" : string.Join("\r\n", errs.Select(x => "· " + x).ToArray());
                    MessageBox.Show(this, "请先修正以下问题后再保存：\r\n\r\n" + text, "校验未通过", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (warnings != null && warnings.Count > 0)
                {
                    string text = string.Join("\r\n", warnings.Select(x => "· " + x).ToArray());
                    DialogResult r = MessageBox.Show(this, "以下内容建议补充，是否仍要保存？\r\n\r\n" + text + "\r\n\r\n选择「是」继续保存，选择「否」返回修改。", "温馨提示", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                    if (r != DialogResult.Yes) return;
                }

                long id = svc.SaveActivity(_work);
                SavedActivityId = id;
            }
            catch (BusinessException bex)
            {
                Alert(bex.Message, "保存失败");
                return;
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "保存活动失败");
                Alert("保存失败：" + ex.Message, "保存失败");
                return;
            }

            DialogResult = DialogResult.OK;
            Close();
        }

        // ------------------------------------------------------------------ 消息辅助

        private void Alert(string message, string title = "提示")
        {
            MessageBox.Show(this, message, title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        // ------------------------------------------------------------------ 参会人员选择对话框（内部类）

        private sealed class MemberPickItem
        {
            public Member Member;
            public override string ToString()
            {
                if (Member == null) return "";
                string extra = "";
                if (!string.IsNullOrWhiteSpace(Member.WorkUnit)) extra = Member.WorkUnit.Trim();
                if (Member.LeaveBranchDate.HasValue) extra = (extra.Length > 0 ? extra + "，" : "") + "已转出";
                string name = Member.Name ?? "";
                return extra.Length > 0 ? name + "（" + extra + "）" : name;
            }
        }

        private sealed class MemberPickerDialog : Form
        {
            private readonly List<Member> _all;
            private readonly HashSet<long> _existingIds;
            private TextBox _txtSearch;
            private ListBox _lst;
            private Label _lblTip;
            private Button _btnOk;
            private Button _btnCancel;

            public Member SelectedMember { get; private set; }

            public MemberPickerDialog(IEnumerable<Member> members, IEnumerable<long> existingIds)
            {
                _all = members == null ? new List<Member>() : members.Where(m => m != null).ToList();
                _existingIds = new HashSet<long>(existingIds ?? Enumerable.Empty<long>());
                Theme.ApplyDialogForm(this, "添加参会人员", 420, 480);
                BuildUi();
                RefreshList();
            }

            private void BuildUi()
            {
                TableLayoutPanel root = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    ColumnCount = 1,
                    RowCount = 5,
                    Padding = new Padding(12, 10, 12, 10),
                    BackColor = Theme.WindowBack
                };
                root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
                root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
                root.RowStyles.Add(new RowStyle(SizeType.Absolute, 42F));
                root.Controls.Add(new Label
                {
                    Text = "从党员档案中选择要加入出席名单的人员（含已转出党员）：",
                    AutoSize = true,
                    ForeColor = Theme.TextMain,
                    Margin = new Padding(0, 0, 0, 4)
                }, 0, 0);
                _txtSearch = new TextBox { Name = "txtSearch", Dock = DockStyle.Fill, Margin = new Padding(0, 0, 0, 2) };
                _txtSearch.TextChanged += delegate { RefreshList(); };
                root.Controls.Add(_txtSearch, 0, 1);
                _lblTip = new Label { Name = "lblTip", AutoSize = true, ForeColor = Theme.TextMuted, Margin = new Padding(0, 0, 0, 4) };
                root.Controls.Add(_lblTip, 0, 2);
                _lst = new ListBox { Name = "lstMembers", Dock = DockStyle.Fill, IntegralHeight = false };
                _lst.DoubleClick += delegate { AcceptIfSelected(); };
                _lst.SelectedIndexChanged += delegate { UpdateOk(); };
                root.Controls.Add(_lst, 0, 3);

                FlowLayoutPanel buttons = new FlowLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    FlowDirection = FlowDirection.RightToLeft,
                    WrapContents = false,
                    BackColor = Theme.WindowBack,
                    Margin = new Padding(0, 6, 0, 0)
                };
                _btnCancel = Theme.MakeButton("取消");
                _btnCancel.DialogResult = DialogResult.Cancel;
                _btnOk = Theme.MakeButton("确定", null, true);
                _btnOk.DialogResult = DialogResult.None;
                _btnOk.Click += delegate { AcceptIfSelected(); };
                buttons.Controls.Add(_btnCancel);
                buttons.Controls.Add(_btnOk);
                root.Controls.Add(buttons, 0, 4);

                Controls.Add(root);
                AcceptButton = _btnOk;
                CancelButton = _btnCancel;
            }

            private void RefreshList()
            {
                string kw = (_txtSearch.Text ?? "").Trim();
                _lst.BeginUpdate();
                try
                {
                    _lst.Items.Clear();
                    foreach (Member m in _all)
                    {
                        if (m == null) continue;
                        if (_existingIds.Contains(m.Id)) continue;
                        if (kw.Length > 0)
                        {
                            bool hit = ((m.Name ?? "").IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0)
                                || ((m.WorkUnit ?? "").IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0)
                                || ((m.Phone ?? "").IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0);
                            if (!hit) continue;
                        }
                        _lst.Items.Add(new MemberPickItem { Member = m });
                    }
                }
                finally
                {
                    _lst.EndUpdate();
                }
                if (_lst.Items.Count > 0) _lst.SelectedIndex = 0;
                _lblTip.Text = _lst.Items.Count == 0
                    ? (kw.Length > 0 ? "没有匹配的党员（已在名单中的人员不再列出）。" : "没有可添加的党员：所有党员均已在出席名单中。")
                    : "共 " + _lst.Items.Count + " 人可选（可输入姓名/单位/电话筛选）。";
                UpdateOk();
            }

            private void UpdateOk()
            {
                if (_btnOk != null) _btnOk.Enabled = _lst != null && _lst.SelectedItem != null;
            }

            private void AcceptIfSelected()
            {
                MemberPickItem item = _lst.SelectedItem as MemberPickItem;
                if (item == null || item.Member == null) return;
                SelectedMember = item.Member;
                DialogResult = DialogResult.OK;
                Close();
            }
        }
    }
}
