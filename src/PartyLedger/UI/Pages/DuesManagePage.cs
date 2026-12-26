using System;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Utils;

namespace PartyLedger.UI
{
    /// <summary>
    /// 党费收缴管理页（5 个子 Tab：按月登记、年度矩阵、单人汇总、单月汇总、支部年度汇总）。
    /// 统计口径全部复用 DuesService / ExcelExportService / WordExportService，本页只负责交互、展示、导出触发。
    /// 本类是 partial 类，各 Tab 的构建、加载与交互分别位于 DuesManagePage.*.cs。
    /// </summary>
    public partial class DuesManagePage : AppPageBase, IDuesTarget
    {
        private const int YearMin = 1990;
        private const int YearMax = 2100;
        private const int TabRegister = 0;
        private const int TabMatrix = 1;
        private const int TabMember = 2;
        private const int TabMonth = 3;
        private const int TabBranch = 4;

        private const string RegisterHintText =
            "操作说明：金额手动输入、不舍入；“/”表示当月空缺，不计入基数与未缴，标“/”的行会自动取消“已缴”勾选；已缴但未填金额允许保存，但会提示补充。切换月份 / 年份 / 包含已转出行 / 刷新 / 关闭窗口时，如有未保存修改会先询问是否保存。";

        private enum DuesMessageKind
        {
            Info,
            Ok,
            Warn,
            Error
        }

        private bool _initializing = true;
        private bool _disposed;

        private int _year;
        private string _ym = "";
        private bool _includeTransferred;

        private FlowLayoutPanel _topBar;
        private NumericUpDown _numYear;
        private CheckBox _chkIncludeTransferred;
        private Label _lblPageMessage;
        private TabControl _tabs;
        private readonly TabPage[] _tabPages = new TabPage[5];

        private bool _needLoadRegister = true;
        private bool _needLoadMatrix = true;
        private bool _needLoadMemberTab = true;
        private bool _needLoadMonthTab = true;
        private bool _needLoadBranchTab = true;

        private bool _syncingYear;
        private bool _syncingMonth;
        private bool _syncingInclude;

        private Form _hookedForm;
        private Font _boldFont;

        public DuesManagePage(INavigator navigator) : base(navigator)
        {
            Name = "DuesManagePage";
            DateTime now = DateTime.Now;
            _year = ClampYear(now.Year);
            _ym = _year.ToString("0000", CultureInfo.InvariantCulture) + "-" + now.Month.ToString("00", CultureInfo.InvariantCulture);

            _initializing = true;
            try
            {
                DoubleBuffered = true;
                BuildLayout();
                HookSharedEvents();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "构建党费管理页失败");
                SetPageMessage("构建党费管理页失败：" + ex.Message, true);
            }
            finally
            {
                _initializing = false;
            }

            // 首次加载默认 Tab（只读数据库，出错时在页内提示，不向构造阶段抛异常、不弹模态框）
            try
            {
                EnsureCurrentTabLoadedSafely();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "首次加载党费管理页失败");
                SetPageMessage("加载党费管理页失败：" + ex.Message, true);
            }
        }

        /// <summary>MainForm 导航标识。</summary>
        public override PageKey Key
        {
            get { return PageKey.Dues; }
        }

        private Font BoldFont
        {
            get
            {
                if (_boldFont == null) _boldFont = new Font(Theme.BaseFont, FontStyle.Bold);
                return _boldFont;
            }
        }

        private static int ClampYear(int y)
        {
            if (y < YearMin) return YearMin;
            if (y > YearMax) return YearMax;
            return y;
        }

        private static Color MessageColor(DuesMessageKind kind)
        {
            switch (kind)
            {
                case DuesMessageKind.Ok: return Theme.OkFg;
                case DuesMessageKind.Warn: return Theme.OrangeFg;
                case DuesMessageKind.Error: return Theme.AlertFg;
                default: return Theme.TextMuted;
            }
        }

        // ------------------------------------------------------------------ 布局

        private void BuildLayout()
        {
            SuspendLayout();
            try
            {
                _tabs = new TabControl();
                _tabs.Name = "duesTabs";
                _tabs.Dock = DockStyle.Fill;
                _tabs.Font = Theme.BaseFont;
                _tabs.Padding = new Point(14, 6);

                string[] titles = new string[] { "按月登记", "年度矩阵", "单人汇总", "单月汇总", "支部年度汇总" };
                for (int i = 0; i < titles.Length; i++)
                {
                    TabPage tp = new TabPage(titles[i]);
                    tp.Name = "tabDues" + i.ToString(CultureInfo.InvariantCulture);
                    tp.BackColor = Theme.WindowBack;
                    tp.Padding = new Padding(4, 4, 4, 4);
                    tp.UseVisualStyleBackColor = false;
                    _tabPages[i] = tp;
                    _tabs.TabPages.Add(tp);
                }

                BuildRegisterTab(_tabPages[TabRegister]);
                BuildMatrixTab(_tabPages[TabMatrix]);
                BuildMemberTab(_tabPages[TabMember]);
                BuildMonthTab(_tabPages[TabMonth]);
                BuildBranchTab(_tabPages[TabBranch]);

                _topBar = BuildTopBar();

                // Fill 控件先加入，Top 控件后加入：Top 先占位，Fill 占据剩余区域
                Controls.Add(_tabs);
                Controls.Add(_topBar);
            }
            finally
            {
                ResumeLayout(true);
            }
        }

        private FlowLayoutPanel BuildTopBar()
        {
            FlowLayoutPanel bar = new FlowLayoutPanel();
            bar.Name = "flowDuesTop";
            bar.Dock = DockStyle.Top;
            bar.AutoSize = true;
            bar.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            bar.WrapContents = true;
            bar.FlowDirection = FlowDirection.LeftToRight;
            bar.BackColor = Color.White;
            bar.Padding = new Padding(8, 6, 8, 4);
            bar.Margin = Padding.Empty;

            Label lblYear = new Label();
            lblYear.Text = "年份：";
            lblYear.AutoSize = true;
            lblYear.Margin = new Padding(0, 7, 0, 0);

            _numYear = new NumericUpDown();
            _numYear.Name = "numDuesYear";
            _numYear.Minimum = YearMin;
            _numYear.Maximum = YearMax;
            _numYear.Value = ClampYear(_year);
            _numYear.Width = 66;
            _numYear.TextAlign = HorizontalAlignment.Center;
            _numYear.Margin = new Padding(0, 3, 12, 0);

            _chkIncludeTransferred = new CheckBox();
            _chkIncludeTransferred.Name = "chkDuesIncludeTransferred";
            _chkIncludeTransferred.Text = "统计时包含已转出党员";
            _chkIncludeTransferred.AutoSize = true;
            _chkIncludeTransferred.Checked = false;
            _chkIncludeTransferred.UseVisualStyleBackColor = true;
            _chkIncludeTransferred.Margin = new Padding(0, 5, 12, 0);

            Label lblHint = new Label();
            lblHint.Name = "lblDuesTopHint";
            lblHint.Text = "金额手动输入、不舍入；金额格输入 / 表示空缺，不计入未缴纳统计。";
            lblHint.AutoSize = true;
            lblHint.ForeColor = Theme.TextMuted;
            lblHint.Margin = new Padding(0, 7, 16, 0);

            _lblPageMessage = new Label();
            _lblPageMessage.Name = "lblDuesPageMessage";
            _lblPageMessage.Text = "";
            _lblPageMessage.AutoSize = true;
            _lblPageMessage.ForeColor = Theme.AlertFg;
            _lblPageMessage.Margin = new Padding(0, 7, 0, 0);

            bar.Controls.Add(lblYear);
            bar.Controls.Add(_numYear);
            bar.Controls.Add(_chkIncludeTransferred);
            bar.Controls.Add(lblHint);
            bar.Controls.Add(_lblPageMessage);
            return bar;
        }

        private void HookSharedEvents()
        {
            _tabs.SelectedIndexChanged += Tabs_SelectedIndexChanged;
            _numYear.ValueChanged += NumYear_ValueChanged;
            _chkIncludeTransferred.CheckedChanged += ChkIncludeTransferred_CheckedChanged;

            // 按月登记
            _dtMonth.ValueChanged += DtMonth_ValueChanged;
            _registerGrid.CurrentCellDirtyStateChanged += RegisterGrid_CurrentCellDirtyStateChanged;
            _registerGrid.CellValueChanged += RegisterGrid_CellValueChanged;
            _registerGrid.CellEndEdit += RegisterGrid_CellEndEdit;
            _registerGrid.EditingControlShowing += RegisterGrid_EditingControlShowing;
            _registerGrid.DataError += RegisterGrid_DataError;
            _registerGrid.CellFormatting += RegisterGrid_CellFormatting;

            // 年度矩阵
            _matrixGrid.CellFormatting += MatrixGrid_CellFormatting;
            _matrixGrid.CellToolTipTextNeeded += MatrixGrid_CellToolTipTextNeeded;

            // 单人汇总
            _memberGrid.CellFormatting += MemberGrid_CellFormatting;
            _cboMember.SelectedIndexChanged += CboMember_SelectedIndexChanged;
            _numMemberYear.ValueChanged += NumMemberYear_ValueChanged;

            // 单月汇总
            _dtSummaryMonth.ValueChanged += DtSummaryMonth_ValueChanged;
            _monthGrid.CellFormatting += MonthGrid_CellFormatting;

            // 支部年度汇总
            _branchMonthGrid.CellFormatting += BranchMonthGrid_CellFormatting;
            _branchMemberGrid.CellFormatting += BranchMemberGrid_CellFormatting;
        }

        // ------------------------------------------------------------------ 父窗体 / 生命周期

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            AttachHostForm();
        }

        protected override void OnParentChanged(EventArgs e)
        {
            base.OnParentChanged(e);
            AttachHostForm();
        }

        /// <summary>挂在所在父窗体的 FormClosing 上，关闭前询问是否保存未保存的党费修改。</summary>
        private void AttachHostForm()
        {
            if (_disposed) return;
            Form f = null;
            try { f = FindForm(); }
            catch (Exception) { f = null; }
            if (ReferenceEquals(f, _hookedForm)) return;
            if (_hookedForm != null)
            {
                try { _hookedForm.FormClosing -= HostForm_FormClosing; }
                catch (Exception) { }
            }
            _hookedForm = f;
            if (_hookedForm != null) _hookedForm.FormClosing += HostForm_FormClosing;
        }

        private void HostForm_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (_disposed) return;
            try
            {
                // 系统关机 / 任务管理器强制结束时不再阻塞（无法可靠交互）
                if (e.CloseReason == CloseReason.WindowsShutDown || e.CloseReason == CloseReason.TaskManagerClosing) return;
                if (!_registerLoaded || _loadingRegister) return;
                CommitRegisterEdits();
                if (!IsRegisterDirty()) return;

                DialogResult r = MessageBox.Show(FindForm(), "本月有未保存的党费修改，是否保存？", "党费登记",
                    MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
                if (r == DialogResult.Cancel)
                {
                    e.Cancel = true;
                    return;
                }
                if (r == DialogResult.Yes)
                {
                    if (!SaveRegisterInternal(false)) e.Cancel = true;
                }
                // 否：放弃修改并正常关闭
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "关闭窗口前处理党费未保存修改失败");
                e.Cancel = true;
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _disposed = true;
                if (_hookedForm != null)
                {
                    try { _hookedForm.FormClosing -= HostForm_FormClosing; }
                    catch (Exception) { }
                    _hookedForm = null;
                }
                if (_boldFont != null)
                {
                    try { _boldFont.Dispose(); }
                    catch (Exception) { }
                    _boldFont = null;
                }
            }
            base.Dispose(disposing);
        }

        // ------------------------------------------------------------------ 公共 API（MainForm / 其他页面）

        /// <summary>
        /// 供 MainForm 在切换页面前检测本月登记是否存在未保存修改。
        /// 包含仍处于编辑状态、尚未提交到数据行的金额文本。
        /// </summary>
        public bool HasUnsavedChanges
        {
            get { return !_disposed && _registerLoaded && !_loadingRegister && IsRegisterDirty(); }
        }

        /// <summary>
        /// 供 MainForm 在离开页面前调用：是=保存，否=放弃本次修改并允许离开，取消/保存失败=留在本页。
        /// 返回 true 表示可以继续导航。
        /// </summary>
        public bool SavePendingChanges()
        {
            return ConfirmLeaveRegister();
        }

        /// <summary>
        /// 进入页面或“刷新当前页”时由 MainForm 调用：标记各 Tab 需要重读数据库，并刷新当前 Tab。
        /// 若“按月登记”存在未保存修改，则保留用户编辑内容不重载（避免丢失未保存数据）。
        /// </summary>
        public override void OnActivated()
        {
            if (_disposed) return;
            try
            {
                SyncYearControls();
                _needLoadMatrix = true;
                _needLoadMemberTab = true;
                _needLoadMonthTab = true;
                _needLoadBranchTab = true;
                if (!IsRegisterDirty()) _needLoadRegister = true;
                EnsureCurrentTabLoadedSafely();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "刷新党费管理页失败");
                SetPageMessage("刷新党费管理页失败：" + ex.Message, true);
            }
        }

        /// <summary>快捷键 / 新建：切到“按月登记”并聚焦到金额列开始编辑。</summary>
        public override void HandleShortcutNew()
        {
            try
            {
                if (_tabs == null) return;
                if (_tabs.SelectedIndex != TabRegister) _tabs.SelectedIndex = TabRegister;
                EnsureCurrentTabLoadedSafely();
                if (_registerGrid != null && _registerRows != null && _registerRows.Count > 0)
                {
                    int idx = 0;
                    if (_registerGrid.CurrentCell != null)
                    {
                        int ri = _registerGrid.CurrentCell.RowIndex;
                        if (ri >= 0 && ri < _registerRows.Count) idx = ri;
                    }
                    _registerGrid.CurrentCell = _registerGrid.Rows[idx].Cells[_colAmount.Index];
                    _registerGrid.Focus();
                    _registerGrid.BeginEdit(true);
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "党费页快捷键处理失败");
            }
        }

        /// <summary>供 MainForm / 提醒入口调用：切换统计年份（范围外自动收敛；存在未保存的按月登记修改时先询问）。</summary>
        public void SelectYear(int year)
        {
            if (_disposed) return;
            try { RequestYearChange(year); }
            catch (Exception ex) { Logger.Error(ex, "SelectYear 失败"); }
        }

        /// <summary>供 MainForm / 提醒入口调用：切换到指定月份（yyyy-MM；格式无效时忽略；存在未保存修改时先询问）。</summary>
        public void SelectMonth(string yearMonth)
        {
            if (_disposed) return;
            try
            {
                string ym = (yearMonth ?? "").Trim();
                if (DateHelper.IsValidMonth(ym) && ym.Length == 7) RequestMonthChange(ym);
            }
            catch (Exception ex) { Logger.Error(ex, "SelectMonth 失败"); }
        }

        /// <summary>供 MainForm 调用：切换到指定子 Tab（0=按月登记，1=年度矩阵，2=单人汇总，3=单月汇总，4=支部年度汇总）。</summary>
        public void SelectTab(int index)
        {
            if (_disposed || _tabs == null) return;
            try
            {
                if (index < 0) index = 0;
                if (index >= _tabs.TabPages.Count) index = _tabs.TabPages.Count - 1;
                if (_tabs.SelectedIndex != index) _tabs.SelectedIndex = index;
                EnsureCurrentTabLoadedSafely();
            }
            catch (Exception ex) { Logger.Error(ex, "SelectTab 失败"); }
        }

        /// <summary>
        /// 实现 IDuesTarget：MainForm.GoDues(memberId, yearMonth) 调用。
        /// 切到“按月登记”，定位到指定党员在该月的缴费金额格；若该党员已转出且当前不含已转出，自动勾选“统计时包含已转出党员”后重试。
        /// </summary>
        public void FocusMemberMonth(long memberId, string yearMonth)
        {
            if (_disposed || _tabs == null) return;
            try
            {
                string ym = (yearMonth ?? "").Trim();
                if (!DateHelper.IsValidMonth(ym) || ym.Length != 7)
                {
                    SetRegisterMessageSafe("跳转失败：月份“" + yearMonth + "”格式无效（应为 yyyy-MM）。", DuesMessageKind.Warn);
                    return;
                }
                DateTime d;
                try { d = DateHelper.MonthStart(ym); }
                catch (Exception) { SetRegisterMessageSafe("跳转失败：月份“" + yearMonth + "”格式无效（应为 yyyy-MM）。", DuesMessageKind.Warn); return; }
                if (d.Year < YearMin || d.Year > YearMax)
                {
                    SetRegisterMessageSafe("跳转失败：年份超出支持范围（" + YearMin + "-" + YearMax + "）。", DuesMessageKind.Warn);
                    return;
                }

                if (_tabs.SelectedIndex != TabRegister) _tabs.SelectedIndex = TabRegister;
                EnsureCurrentTabLoadedSafely();

                if (ym != _ym)
                {
                    if (!ConfirmLeaveRegister())
                    {
                        SyncMonthControls();
                        SyncYearControls();
                        return;
                    }
                    bool yearChanged = d.Year != _year;
                    _ym = ym;
                    _year = ClampYear(d.Year);
                    _needLoadRegister = true;
                    if (yearChanged)
                    {
                        _needLoadMatrix = true;
                        _needLoadMemberTab = true;
                        _needLoadBranchTab = true;
                    }
                    SyncMonthControls();
                    SyncYearControls();
                    EnsureCurrentTabLoadedSafely();
                }
                else if (_needLoadRegister)
                {
                    EnsureCurrentTabLoadedSafely();
                }

                if (!_registerLoaded)
                {
                    SetRegisterMessageSafe("未能加载 " + _ym + " 的党费登记，请稍后重试。", DuesMessageKind.Warn);
                    return;
                }

                int idx = FindRegisterRowIndex(memberId);
                if (idx < 0 && !_includeTransferred)
                {
                    // 该党员可能已转出（且本月仍无记录）：自动切换为“包含已转出党员”再试一次
                    Member m = null;
                    try { m = AppServices.Members.GetById(memberId); }
                    catch (Exception ex) { Logger.Warn("定位党费登记时读取党员档案失败：" + ex.Message); }
                    if (m != null && m.LeaveBranchDate.HasValue)
                    {
                        if (!ConfirmLeaveRegister())
                        {
                            SyncIncludeControls();
                            return;
                        }
                        _includeTransferred = true;
                        SyncIncludeControls();
                        MarkAllTabsDirty();
                        EnsureCurrentTabLoadedSafely();
                        idx = _registerLoaded ? FindRegisterRowIndex(memberId) : -1;
                        if (idx >= 0)
                        {
                            SetPageMessage("该党员已转出，已自动勾选“统计时包含已转出党员”。", false);
                        }
                    }
                }

                if (idx >= 0 && idx < _registerGrid.Rows.Count)
                {
                    _registerGrid.ClearSelection();
                    _registerGrid.CurrentCell = _registerGrid.Rows[idx].Cells[_colAmount.Index];
                    _registerGrid.Rows[idx].Selected = true;
                    try { _registerGrid.FirstDisplayedScrollingRowIndex = idx; }
                    catch (Exception) { }
                    _registerGrid.Focus();
                    SetRegisterMessageSafe("已定位到 " + _registerRows[idx].MemberName + " 的 " + _ym + " 党费登记格。", DuesMessageKind.Info);
                }
                else if (_registerLoaded)
                {
                    SetRegisterMessageSafe("未找到该党员在 " + _ym + " 的党费登记行：该党员可能已被删除，或已转出且本月尚无缴费记录。", DuesMessageKind.Warn);
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "定位党费登记格失败：" + memberId + " " + ymSafe(yearMonth));
                SetRegisterMessageSafe("定位党费登记格失败：" + ex.Message, DuesMessageKind.Error);
            }
        }

        private static string ymSafe(string s)
        {
            return s ?? "";
        }

        private int FindRegisterRowIndex(long memberId)
        {
            if (_registerRows == null) return -1;
            for (int i = 0; i < _registerRows.Count; i++)
            {
                if (_registerRows[i].MemberId == memberId) return i;
            }
            return -1;
        }

        private void SetRegisterMessageSafe(string text, DuesMessageKind kind)
        {
            if (_lblRegisterMessage != null)
            {
                SetRegisterMessage(text, kind);
            }
            else
            {
                SetPageMessage(text, kind == DuesMessageKind.Error || kind == DuesMessageKind.Warn);
            }
        }

        private void SetPageMessage(string text, bool isError)
        {
            if (_lblPageMessage == null) return;
            _lblPageMessage.Text = text ?? "";
            _lblPageMessage.ForeColor = isError ? Theme.AlertFg : Theme.OkFg;
        }

        // ------------------------------------------------------------------ 公共栏：年份 / 包含已转出 / 月份联动

        private void Tabs_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_initializing || _tabs == null) return;
            EnsureCurrentTabLoadedSafely();
        }

        private void NumYear_ValueChanged(object sender, EventArgs e)
        {
            if (_initializing || _syncingYear || _numYear == null) return;
            RequestYearChange((int)_numYear.Value);
        }

        private void NumMemberYear_ValueChanged(object sender, EventArgs e)
        {
            if (_initializing || _syncingYear || _numMemberYear == null) return;
            RequestYearChange((int)_numMemberYear.Value);
        }

        private void DtMonth_ValueChanged(object sender, EventArgs e)
        {
            if (_initializing || _syncingMonth || _dtMonth == null) return;
            RequestMonthChange(DateHelper.ToMonthDb(_dtMonth.Value));
        }

        private void ChkIncludeTransferred_CheckedChanged(object sender, EventArgs e)
        {
            if (_initializing || _syncingInclude || _chkIncludeTransferred == null) return;
            RequestIncludeChange(_chkIncludeTransferred.Checked);
        }

        private void RequestYearChange(int wanted)
        {
            wanted = ClampYear(wanted);
            if (wanted == _year)
            {
                SyncYearControls();
                return;
            }
            try
            {
                if (!ConfirmLeaveRegister())
                {
                    SyncYearControls();
                    SyncMonthControls();
                    return;
                }
                _year = wanted;
                string monthPart = _ym.Length >= 7 ? _ym.Substring(4) : "-01";
                _ym = wanted.ToString("0000", CultureInfo.InvariantCulture) + monthPart;
                SyncYearControls();
                SyncMonthControls();
                _needLoadRegister = true;
                _needLoadMatrix = true;
                _needLoadMemberTab = true;
                _needLoadBranchTab = true;
                EnsureCurrentTabLoadedSafely();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "切换党费统计年份失败：" + wanted);
                SyncYearControls();
                SyncMonthControls();
                SetPageMessage("切换年份失败：" + ex.Message, true);
            }
        }

        private void RequestMonthChange(string newYm)
        {
            if (!DateHelper.IsValidMonth(newYm) || newYm.Length != 7)
            {
                SyncMonthControls();
                return;
            }
            if (string.Equals(newYm, _ym, StringComparison.Ordinal))
            {
                SyncMonthControls();
                SyncYearControls();
                return;
            }
            try
            {
                DateTime d;
                try { d = DateHelper.MonthStart(newYm); }
                catch (Exception) { SyncMonthControls(); return; }
                if (d.Year < YearMin || d.Year > YearMax)
                {
                    SyncMonthControls();
                    return;
                }
                if (!ConfirmLeaveRegister())
                {
                    SyncMonthControls();
                    SyncYearControls();
                    return;
                }
                bool yearChanged = d.Year != _year;
                _ym = newYm;
                _year = ClampYear(d.Year);
                _needLoadRegister = true;
                if (yearChanged)
                {
                    _needLoadMatrix = true;
                    _needLoadMemberTab = true;
                    _needLoadBranchTab = true;
                }
                SyncMonthControls();
                SyncYearControls();
                EnsureCurrentTabLoadedSafely();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "切换党费登记月份失败：" + newYm);
                SyncMonthControls();
                SyncYearControls();
                SetRegisterMessageSafe("切换月份失败：" + ex.Message, DuesMessageKind.Error);
            }
        }

        private void RequestIncludeChange(bool wanted)
        {
            if (wanted == _includeTransferred)
            {
                SyncIncludeControls();
                return;
            }
            try
            {
                if (!ConfirmLeaveRegister())
                {
                    SyncIncludeControls();
                    return;
                }
                _includeTransferred = wanted;
                SyncIncludeControls();
                MarkAllTabsDirty();
                EnsureCurrentTabLoadedSafely();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "切换统计范围（包含已转出党员）失败");
                SyncIncludeControls();
                SetPageMessage("切换统计范围失败：" + ex.Message, true);
            }
        }

        /// <summary>让所有子 Tab 在下次显示时重新读取数据库。</summary>
        private void MarkAllTabsDirty()
        {
            _needLoadRegister = true;
            _needLoadMatrix = true;
            _needLoadMemberTab = true;
            _needLoadMonthTab = true;
            _needLoadBranchTab = true;
        }

        private void SyncYearControls()
        {
            bool prev = _syncingYear;
            _syncingYear = true;
            try
            {
                int want = ClampYear(_year);
                if (_numYear != null && _numYear.Value != want) _numYear.Value = want;
                if (_numMemberYear != null && _numMemberYear.Value != want) _numMemberYear.Value = want;
            }
            catch (Exception ex)
            {
                Logger.Warn("同步年份选择器失败：" + ex.Message);
            }
            finally
            {
                _syncingYear = prev;
            }
        }

        private void SyncMonthControls()
        {
            bool prev = _syncingMonth;
            _syncingMonth = true;
            try
            {
                if (_dtMonth != null)
                {
                    DateTime want = SafeMonthDateTime(_ym);
                    if (want < _dtMonth.MinDate.Date) want = _dtMonth.MinDate.Date;
                    if (want > _dtMonth.MaxDate.Date) want = _dtMonth.MaxDate.Date;
                    if (_dtMonth.Value.Date != want.Date) _dtMonth.Value = want;
                }
            }
            catch (Exception ex)
            {
                Logger.Warn("同步月份选择器失败：" + ex.Message);
            }
            finally
            {
                _syncingMonth = prev;
            }
        }

        private DateTime SafeMonthDateTime(string ym)
        {
            try
            {
                if (DateHelper.IsValidMonth(ym) && ym.Length == 7) return DateHelper.MonthStart(ym);
            }
            catch (Exception) { }
            return new DateTime(ClampYear(DateTime.Now.Year), 1, 1);
        }

        private void SyncIncludeControls()
        {
            bool prev = _syncingInclude;
            _syncingInclude = true;
            try
            {
                if (_chkIncludeTransferred != null && _chkIncludeTransferred.Checked != _includeTransferred)
                    _chkIncludeTransferred.Checked = _includeTransferred;
            }
            finally
            {
                _syncingInclude = prev;
            }
        }

        // ------------------------------------------------------------------ 分派加载

        private void EnsureCurrentTabLoadedSafely()
        {
            if (_disposed || _tabs == null || _tabs.TabPages.Count < 5) return;
            int tab = _tabs.SelectedIndex;
            try
            {
                if (tab == TabRegister)
                {
                    if (_needLoadRegister) LoadRegisterSafe();
                }
                else if (tab == TabMatrix)
                {
                    if (_needLoadMatrix) LoadMatrixSafe();
                }
                else if (tab == TabMember)
                {
                    if (_needLoadMemberTab) LoadMemberTabSafe();
                }
                else if (tab == TabMonth)
                {
                    if (_needLoadMonthTab) LoadMonthTabSafe();
                }
                else if (tab == TabBranch)
                {
                    if (_needLoadBranchTab) LoadBranchTabSafe();
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载党费页面失败");
                SetPageMessage("加载党费页面失败：" + ex.Message, true);
            }
        }
    }
}
