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
        // ------------------------------------------------------------------ 按月登记：字段

        private DateTimePicker _dtMonth;
        private Button _btnSaveRegister;
        private DataGridView _registerGrid;
        private DataGridViewCheckBoxColumn _colIsPaid;
        private DataGridViewTextBoxColumn _colAmount;
        private DataGridViewTextBoxColumn _colStatusPreview;
        private DataGridViewTextBoxColumn _colRemarkHint;
        private DataGridViewTextBoxColumn _colTransfer;
        private Label _lblRegisterSummary;
        private Label _lblRegisterMessage;

        private List<RegisterRow> _registerRows = new List<RegisterRow>();
        private List<RegisterSnapshot> _registerBaseline = new List<RegisterSnapshot>();
        private bool _registerLoaded;
        private bool _loadingRegister;

        /// <summary>按月登记网格的一行（绑定到 DataGridView，必须是可读写属性）。</summary>
        private sealed class RegisterRow
        {
            public long MemberId { get; set; }
            public string MemberName { get; set; }
            public string TransferText { get; set; }
            public string AmountText { get; set; }
            public bool IsPaid { get; set; }
            public bool InScope { get; set; }
            public bool IsTransferred { get; set; }

            public RegisterRow()
            {
                MemberName = "";
                TransferText = "";
                AmountText = "";
                InScope = true;
            }

            /// <summary>实时状态预览（只读列）：已缴 / 未缴 / “/” / 格式无效。</summary>
            public string StatusPreview
            {
                get
                {
                    bool isSlash; decimal? amount; string err;
                    if (!TryParseRegisterAmountCore(AmountText, out isSlash, out amount, out err)) return "格式无效";
                    if (isSlash) return "/";
                    return IsPaid ? "已缴" : "未缴";
                }
            }

            /// <summary>备注提示（只读列）。</summary>
            public string RemarkHint
            {
                get
                {
                    bool isSlash; decimal? amount; string err;
                    if (!TryParseRegisterAmountCore(AmountText, out isSlash, out amount, out err))
                        return "金额格式不正确，请修正（该行暂不计入汇总）";
                    if (isSlash) return "空缺“/”不计入基数与未缴（已缴勾选忽略）";
                    if (IsPaid && !amount.HasValue) return "已缴未填金额请补充";
                    if (!InScope) return "不在统计范围（已转出且本月有记录，仅保留显示）";
                    if (amount.HasValue && !IsPaid) return "已填金额但未标已缴";
                    return "";
                }
            }
        }

        /// <summary>加载/保存后的基线快照，用于判断是否有未保存修改。</summary>
        private sealed class RegisterSnapshot
        {
            public long MemberId { get; set; }
            public string AmountCanonical { get; set; }
            public bool IsPaid { get; set; }
        }

        // ------------------------------------------------------------------ 按月登记：构建

        private void BuildRegisterTab(TabPage page)
        {
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 4;
            root.BackColor = Theme.WindowBack;
            root.Padding = Padding.Empty;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            FlowLayoutPanel bar = Theme.Toolbar();
            bar.Name = "flowDuesRegisterBar";
            bar.Dock = DockStyle.Fill;

            Label lblMonth = new Label();
            lblMonth.Text = "登记月份：";
            lblMonth.AutoSize = true;
            lblMonth.Margin = new Padding(0, 7, 0, 0);

            _dtMonth = new DateTimePicker();
            _dtMonth.Name = "dtDuesMonth";
            _dtMonth.Format = DateTimePickerFormat.Custom;
            _dtMonth.CustomFormat = "yyyy-MM";
            _dtMonth.ShowUpDown = true;
            _dtMonth.Width = 84;
            _dtMonth.Value = SafeMonthDateTime(_ym);
            _dtMonth.Margin = new Padding(0, 3, 8, 0);

            _btnSaveRegister = Theme.MakeButton("保存本月登记", RegisterSaveClicked, true);
            _btnSaveRegister.Name = "btnDuesSaveRegister";

            Button btnMarkPaid = Theme.MakeButton("全部标为已缴纳(非“/”行)", RegisterMarkAllPaidClicked);
            btnMarkPaid.Name = "btnDuesMarkAllPaid";
            Button btnClearPaid = Theme.MakeButton("清除全部已缴标记", RegisterClearAllPaidClicked);
            btnClearPaid.Name = "btnDuesClearAllPaid";
            Button btnFill = Theme.MakeButton("本月党员全部填入同一金额", RegisterFillSameAmountClicked);
            btnFill.Name = "btnDuesFillSameAmount";
            Button btnRefresh = Theme.MakeButton("刷新", RegisterRefreshClicked);
            btnRefresh.Name = "btnDuesRefreshRegister";
            Button btnExcel = Theme.MakeButton("导出本月Excel", ExportRegisterMonthExcelClicked);
            btnExcel.Name = "btnDuesExportMonthExcel";
            Button btnWord = Theme.MakeButton("导出本月党费明细Word", ExportRegisterMonthWordClicked);
            btnWord.Name = "btnDuesExportMonthWord";

            bar.Controls.Add(lblMonth);
            bar.Controls.Add(_dtMonth);
            bar.Controls.Add(_btnSaveRegister);
            bar.Controls.Add(btnMarkPaid);
            bar.Controls.Add(btnClearPaid);
            bar.Controls.Add(btnFill);
            bar.Controls.Add(btnRefresh);
            bar.Controls.Add(btnExcel);
            bar.Controls.Add(btnWord);

            _registerGrid = new DataGridView();
            _registerGrid.Name = "duesRegisterGrid";
            Theme.StyleGrid(_registerGrid);
            _registerGrid.Dock = DockStyle.Fill;
            _registerGrid.Margin = new Padding(6, 2, 6, 2);
            _registerGrid.ReadOnly = false;
            _registerGrid.EditMode = DataGridViewEditMode.EditOnEnter;
            _registerGrid.AutoGenerateColumns = false;
            _registerGrid.AllowUserToResizeColumns = true;
            _registerGrid.ClipboardCopyMode = DataGridViewClipboardCopyMode.EnableWithoutHeaderText;

            DataGridViewTextBoxColumn colName = new DataGridViewTextBoxColumn();
            colName.Name = "colMemberName";
            colName.HeaderText = "姓名";
            colName.DataPropertyName = "MemberName";
            colName.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            colName.FillWeight = 1.7f;
            colName.MinimumWidth = Theme.ScalePixels(70);
            colName.ReadOnly = true;
            colName.SortMode = DataGridViewColumnSortMode.NotSortable;

            _colTransfer = new DataGridViewTextBoxColumn();
            _colTransfer.Name = "colTransferText";
            _colTransfer.HeaderText = "是否已转出";
            _colTransfer.DataPropertyName = "TransferText";
            _colTransfer.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _colTransfer.FillWeight = 0.9f;
            _colTransfer.MinimumWidth = Theme.ScalePixels(66);
            _colTransfer.ReadOnly = true;
            _colTransfer.SortMode = DataGridViewColumnSortMode.NotSortable;

            _colAmount = new DataGridViewTextBoxColumn();
            _colAmount.Name = "colAmount";
            _colAmount.HeaderText = "缴费金额（数字或 /）";
            _colAmount.DataPropertyName = "AmountText";
            _colAmount.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _colAmount.FillWeight = 1.6f;
            _colAmount.MinimumWidth = Theme.ScalePixels(110);
            _colAmount.ReadOnly = false;
            _colAmount.SortMode = DataGridViewColumnSortMode.NotSortable;
            _colAmount.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            _colAmount.DefaultCellStyle.BackColor = Color.FromArgb(255, 253, 240);

            _colIsPaid = new DataGridViewCheckBoxColumn();
            _colIsPaid.Name = "colIsPaid";
            _colIsPaid.HeaderText = "是否缴纳";
            _colIsPaid.DataPropertyName = "IsPaid";
            _colIsPaid.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _colIsPaid.FillWeight = 0.85f;
            _colIsPaid.MinimumWidth = Theme.ScalePixels(68);
            _colIsPaid.ReadOnly = false;
            _colIsPaid.SortMode = DataGridViewColumnSortMode.NotSortable;

            _colStatusPreview = new DataGridViewTextBoxColumn();
            _colStatusPreview.Name = "colStatusPreview";
            _colStatusPreview.HeaderText = "当前状态预览";
            _colStatusPreview.DataPropertyName = "StatusPreview";
            _colStatusPreview.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _colStatusPreview.FillWeight = 0.9f;
            _colStatusPreview.MinimumWidth = Theme.ScalePixels(80);
            _colStatusPreview.ReadOnly = true;
            _colStatusPreview.SortMode = DataGridViewColumnSortMode.NotSortable;
            _colStatusPreview.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;

            _colRemarkHint = new DataGridViewTextBoxColumn();
            _colRemarkHint.Name = "colRemarkHint";
            _colRemarkHint.HeaderText = "备注提示";
            _colRemarkHint.DataPropertyName = "RemarkHint";
            _colRemarkHint.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            _colRemarkHint.FillWeight = 2.8f;
            _colRemarkHint.MinimumWidth = Theme.ScalePixels(150);
            _colRemarkHint.ReadOnly = true;
            _colRemarkHint.SortMode = DataGridViewColumnSortMode.NotSortable;

            _registerGrid.Columns.AddRange(new DataGridViewColumn[] { colName, _colTransfer, _colAmount, _colIsPaid, _colStatusPreview, _colRemarkHint });
            _registerGrid.DataSource = _registerRows;

            _lblRegisterMessage = new Label();
            _lblRegisterMessage.Name = "lblDuesRegisterMessage";
            _lblRegisterMessage.Dock = DockStyle.Fill;
            _lblRegisterMessage.AutoSize = false;
            _lblRegisterMessage.Height = 26;
            _lblRegisterMessage.AutoEllipsis = true;
            _lblRegisterMessage.TextAlign = ContentAlignment.MiddleLeft;
            _lblRegisterMessage.ForeColor = Theme.TextMuted;
            _lblRegisterMessage.BackColor = Theme.WindowBack;
            _lblRegisterMessage.Padding = new Padding(8, 0, 8, 0);
            _lblRegisterMessage.Margin = new Padding(0, 2, 0, 2);
            _lblRegisterMessage.Text = "";

            _lblRegisterSummary = new Label();
            _lblRegisterSummary.Name = "lblDuesRegisterSummary";
            _lblRegisterSummary.Dock = DockStyle.Fill;
            _lblRegisterSummary.AutoSize = false;
            _lblRegisterSummary.Height = 36;
            _lblRegisterSummary.TextAlign = ContentAlignment.MiddleLeft;
            _lblRegisterSummary.BackColor = Color.White;
            _lblRegisterSummary.BorderStyle = BorderStyle.FixedSingle;
            _lblRegisterSummary.Font = BoldFont;
            _lblRegisterSummary.ForeColor = Theme.TextMain;
            _lblRegisterSummary.Padding = new Padding(10, 0, 10, 0);
            _lblRegisterSummary.Margin = new Padding(6, 0, 6, 6);
            _lblRegisterSummary.Text = "尚未加载";

            root.Controls.Add(bar, 0, 0);
            root.Controls.Add(_registerGrid, 0, 1);
            root.Controls.Add(_lblRegisterMessage, 0, 2);
            root.Controls.Add(_lblRegisterSummary, 0, 3);
            page.Controls.Add(root);
        }

        // ------------------------------------------------------------------ 按月登记：加载

        private void LoadRegisterSafe()
        {
            try
            {
                LoadRegisterCore();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载党费登记失败：" + _ym);
                _registerLoaded = false;
                _needLoadRegister = true;
                _registerRows = new List<RegisterRow>();
                _registerBaseline = new List<RegisterSnapshot>();
                try { BindRegisterRows(); }
                catch (Exception) { }
                if (_lblRegisterSummary != null)
                {
                    _lblRegisterSummary.Text = "加载失败，暂无数据";
                    _lblRegisterSummary.ForeColor = Theme.AlertFg;
                }
                SetRegisterMessage("加载 " + _ym + " 党费登记失败：" + ex.Message, DuesMessageKind.Error);
            }
        }

        private void LoadRegisterCore()
        {
            _loadingRegister = true;
            try
            {
                DuesMonthEditModel model = AppServices.Dues.LoadMonthForEdit(_ym, _includeTransferred);
                List<DuesEditRow> dtoRows = model != null && model.Rows != null ? model.Rows : new List<DuesEditRow>();
                Dictionary<long, Member> members = new Dictionary<long, Member>();
                HashSet<long> scopeIds = new HashSet<long>();
                if (model != null && model.ScopeMembers != null)
                {
                    foreach (Member m in model.ScopeMembers)
                    {
                        if (m == null) continue;
                        members[m.Id] = m;
                        scopeIds.Add(m.Id);
                    }
                }
                if (model != null && model.ExtraMembers != null)
                {
                    foreach (Member m in model.ExtraMembers)
                    {
                        if (m == null) continue;
                        members[m.Id] = m;
                    }
                }

                List<RegisterRow> rows = new List<RegisterRow>();
                List<RegisterSnapshot> baseline = new List<RegisterSnapshot>();
                foreach (DuesEditRow dto in dtoRows)
                {
                    if (dto == null) continue;
                    Member m;
                    members.TryGetValue(dto.MemberId, out m);
                    if (m == null)
                    {
                        try { m = AppServices.Members.GetById(dto.MemberId); }
                        catch (Exception ex) { Logger.Warn("加载党费登记时补查党员档案失败：" + ex.Message); }
                    }
                    RegisterRow row = new RegisterRow();
                    row.MemberId = dto.MemberId;
                    row.MemberName = string.IsNullOrEmpty(dto.MemberName) ? (m != null ? (m.Name ?? "") : "") : dto.MemberName;
                    bool transferred = m != null && m.LeaveBranchDate.HasValue;
                    row.IsTransferred = transferred;
                    row.TransferText = transferred ? "已转出" : "在册";
                    row.InScope = scopeIds.Contains(dto.MemberId);

                    string raw = dto.AmountText ?? "";
                    bool isSlash; decimal? amount; string err;
                    if (TryParseRegisterAmount(raw, out isSlash, out amount, out err))
                    {
                        row.AmountText = isSlash ? "/" : (amount.HasValue ? MoneyHelper.FormatDues(amount.Value) : "");
                        row.IsPaid = isSlash ? false : dto.IsPaid;
                    }
                    else
                    {
                        // 库内不应出现非法金额；若出现则原样显示，由用户修正后才能保存
                        row.AmountText = NormalizeWidth(raw);
                        row.IsPaid = dto.IsPaid;
                    }
                    rows.Add(row);
                    baseline.Add(new RegisterSnapshot
                    {
                        MemberId = row.MemberId,
                        AmountCanonical = CanonicalAmountText(row.AmountText),
                        IsPaid = row.IsPaid && !IsSlashText(row.AmountText)
                    });
                }

                _registerRows = rows;
                _registerBaseline = baseline;
                _registerLoaded = true;
                _needLoadRegister = false;
                BindRegisterRows();
                try { _registerGrid.ClearSelection(); }
                catch (Exception) { }
                UpdateRegisterSummaryBar();

                if (rows.Count == 0)
                {
                    SetRegisterMessage("当前范围内没有党员，无法登记党费。请先在“党员台账”添加党员，或勾选“统计时包含已转出党员”。", DuesMessageKind.Warn);
                }
                else
                {
                    int scopeCount = 0, extraCount = 0;
                    foreach (RegisterRow r in rows)
                    {
                        if (r.InScope) scopeCount++; else extraCount++;
                    }
                    SetRegisterMessage("已加载 " + _ym + "：统计范围 " + scopeCount.ToString(CultureInfo.InvariantCulture) + " 人" +
                        (extraCount > 0 ? "，另有 " + extraCount.ToString(CultureInfo.InvariantCulture) + " 条例外记录（不在统计范围，仅保留显示）" : "") + "。", DuesMessageKind.Info);
                }
            }
            finally
            {
                _loadingRegister = false;
            }
        }

        private void BindRegisterRows()
        {
            if (_registerGrid == null) return;
            _registerGrid.DataSource = null;
            _registerGrid.DataSource = _registerRows;
        }

        private void SetRegisterBaselineFromSaved(List<DuesEditRow> edits)
        {
            List<RegisterSnapshot> baseline = new List<RegisterSnapshot>();
            if (edits != null)
            {
                int n = Math.Min(_registerRows.Count, edits.Count);
                for (int i = 0; i < n; i++)
                {
                    RegisterRow r = _registerRows[i];
                    DuesEditRow e = edits[i];
                    r.AmountText = e.AmountText ?? "";
                    r.IsPaid = e.IsPaid;
                    baseline.Add(new RegisterSnapshot
                    {
                        MemberId = r.MemberId,
                        AmountCanonical = CanonicalAmountText(r.AmountText),
                        IsPaid = r.IsPaid && !IsSlashText(r.AmountText)
                    });
                }
            }
            _registerBaseline = baseline;
            if (_registerGrid != null)
            {
                try { _registerGrid.Invalidate(); }
                catch (Exception) { }
            }
        }

        // ------------------------------------------------------------------ 按月登记：金额解析辅助（静态）

        /// <summary>把全角数字/符号转为半角并去首尾空白。</summary>
        private static string NormalizeWidth(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return "";
            StringBuilder sb = new StringBuilder(raw.Length);
            for (int i = 0; i < raw.Length; i++)
            {
                char c = raw[i];
                if (c >= '０' && c <= '９') sb.Append((char)('0' + (c - '０')));
                else if (c == '．') sb.Append('.');
                else if (c == '／') sb.Append('/');
                else if (c == '，') sb.Append(',');
                else if (c == '－') sb.Append('-');
                else if (c == '　') sb.Append(' ');
                else sb.Append(c);
            }
            return sb.ToString().Trim();
        }

        private static bool TryParseRegisterAmountCore(string raw, out bool isSlash, out decimal? amount, out string error)
        {
            string norm = NormalizeWidth(raw);
            return MoneyHelper.TryParseDuesAmountInput(norm, out isSlash, out amount, out error);
        }

        private static bool TryParseRegisterAmount(string raw, out bool isSlash, out decimal? amount, out string error)
        {
            return TryParseRegisterAmountCore(raw, out isSlash, out amount, out error);
        }

        private static bool IsSlashText(string raw)
        {
            bool isSlash; decimal? amount; string err;
            return TryParseRegisterAmountCore(raw, out isSlash, out amount, out err) && isSlash;
        }

        /// <summary>规范金额文本：合法数字 → 0.## 规范串；“/” → "/"；空 → ""；非法 → 半角化原文。</summary>
        private static string CanonicalAmountText(string raw)
        {
            bool isSlash; decimal? amount; string err;
            if (TryParseRegisterAmountCore(raw, out isSlash, out amount, out err))
            {
                if (isSlash) return "/";
                return amount.HasValue ? MoneyHelper.FormatDues(amount.Value) : "";
            }
            return NormalizeWidth(raw);
        }

        private static string SafeOneLine(string text, int maxLen = 160)
        {
            if (string.IsNullOrEmpty(text)) return "";
            string s = text.Replace("\r\n", "；").Replace("\n", "；").Replace("\r", "；").Trim();
            if (s.Length > maxLen) s = s.Substring(0, maxLen) + "…";
            return s;
        }

        // ------------------------------------------------------------------ 按月登记：未保存检测 / 提交编辑

        /// <summary>把正在编辑的单元格内容提交到数据模型（不触发保存）。</summary>
        private void CommitRegisterEdits()
        {
            if (_registerGrid == null || _loadingRegister) return;
            try
            {
                if (_registerGrid.IsCurrentCellInEditMode) _registerGrid.EndEdit();
            }
            catch (Exception ex)
            {
                Logger.Warn("提交党费登记表格编辑失败：" + ex.Message);
            }
        }

        /// <summary>存在未保存修改（含正在编辑但尚未提交的金额文本）。</summary>
        private bool IsRegisterDirty()
        {
            if (!_registerLoaded || _loadingRegister) return false;
            if (_registerRows.Count != _registerBaseline.Count) return true;
            for (int i = 0; i < _registerRows.Count; i++)
            {
                RegisterRow row = _registerRows[i];
                RegisterSnapshot snap = _registerBaseline[i];
                if (row.MemberId != snap.MemberId) return true;
                string live = GetLiveAmountText(i, row);
                bool isSlash; decimal? amount; string err;
                bool valid = TryParseRegisterAmount(live, out isSlash, out amount, out err);
                string canon = CanonicalAmountText(live);
                if (!string.Equals(canon, snap.AmountCanonical ?? "", StringComparison.Ordinal)) return true;
                bool effectivePaid = row.IsPaid && !(valid && isSlash);
                if (effectivePaid != snap.IsPaid) return true;
            }
            return false;
        }

        private string GetLiveAmountText(int rowIndex, RegisterRow row)
        {
            if (_registerGrid != null && _registerGrid.IsCurrentCellInEditMode && _registerGrid.CurrentCell != null &&
                _registerGrid.CurrentCell.RowIndex == rowIndex && _colAmount != null && _registerGrid.CurrentCell.ColumnIndex == _colAmount.Index)
            {
                TextBox tb = _registerGrid.EditingControl as TextBox;
                if (tb != null) return tb.Text ?? "";
            }
            return row.AmountText ?? "";
        }

        /// <summary>
        /// 离开本月登记前调用：有未保存修改则询问「是=保存 / 否=放弃修改 / 取消=留在本页」。
        /// 返回 true 表示可以继续离开（已保存或用户选择放弃）；false 表示用户取消或保存失败需留在本页。
        /// 注意：此方法会增加只读的基线比较，不修改 _ym。
        /// </summary>
        private bool ConfirmLeaveRegister()
        {
            if (!_registerLoaded || _loadingRegister) return true;
            CommitRegisterEdits();
            if (!IsRegisterDirty()) return true;
            DialogResult r = MessageBox.Show(FindForm(), "本月有未保存的党费修改，是否保存？", "党费登记",
                MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
            if (r == DialogResult.Cancel) return false;
            if (r == DialogResult.Yes) return SaveRegisterInternal(false);
            // 否：放弃修改。把当前显示值记为基线，避免切页返回时仍被判定为“未保存”
            // 从而阻止数据库重载；下次激活或切换条件时会重新读取数据库。
            DiscardRegisterEdits();
            return true;
        }

        /// <summary>放弃未保存修改：提交编辑后以当前显示值重建基线，并安排下次激活重载。</summary>
        private void DiscardRegisterEdits()
        {
            CommitRegisterEdits();
            List<RegisterSnapshot> baseline = new List<RegisterSnapshot>();
            foreach (RegisterRow row in _registerRows)
            {
                string live = row.AmountText ?? "";
                baseline.Add(new RegisterSnapshot
                {
                    MemberId = row.MemberId,
                    AmountCanonical = CanonicalAmountText(live),
                    IsPaid = row.IsPaid && !IsSlashText(live)
                });
            }
            _registerBaseline = baseline;
            _needLoadRegister = true;
            if (_registerGrid != null)
            {
                try { _registerGrid.Invalidate(); }
                catch (Exception) { }
            }
        }

        // ------------------------------------------------------------------ 按月登记：表格事件

        private void RegisterGrid_CurrentCellDirtyStateChanged(object sender, EventArgs e)
        {
            if (_loadingRegister || _registerGrid == null) return;
            try
            {
                if (_registerGrid.IsCurrentCellDirty && _registerGrid.CurrentCell is DataGridViewCheckBoxCell)
                {
                    _registerGrid.CommitEdit(DataGridViewDataErrorContexts.Commit);
                }
            }
            catch (Exception ex)
            {
                Logger.Warn("提交党费登记复选框失败：" + ex.Message);
            }
        }

        private void RegisterGrid_EditingControlShowing(object sender, DataGridViewEditingControlShowingEventArgs e)
        {
            if (_registerGrid == null || _colAmount == null) return;
            TextBox tb = e.Control as TextBox;
            if (tb == null) return;
            int col = _registerGrid.CurrentCell != null ? _registerGrid.CurrentCell.ColumnIndex : -1;
            if (col != _colAmount.Index) return;
            tb.TextChanged -= RegisterAmountEditor_TextChanged;
            tb.TextChanged += RegisterAmountEditor_TextChanged;
            try { tb.SelectAll(); }
            catch (Exception) { }
        }

        private void RegisterAmountEditor_TextChanged(object sender, EventArgs e)
        {
            if (_loadingRegister || _registerGrid == null || _registerGrid.CurrentCell == null) return;
            if (_colAmount == null || _registerGrid.CurrentCell.ColumnIndex != _colAmount.Index) return;
            UpdateRegisterSummaryBar();
            RegisterRow row = null;
            int ri = _registerGrid.CurrentCell.RowIndex;
            if (ri >= 0 && ri < _registerRows.Count) row = _registerRows[ri];
            if (row != null)
            {
                bool isSlash; decimal? amount; string err; string live = "";
                TextBox tb = _registerGrid.EditingControl as TextBox;
                if (tb != null) live = tb.Text ?? "";
                if (TryParseRegisterAmount(live, out isSlash, out amount, out err) && isSlash)
                {
                    SetRegisterMessage("该行正在输入“/”（空缺）：提交后将自动取消“已缴”勾选。", DuesMessageKind.Info);
                }
            }
        }

        private void RegisterGrid_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (_loadingRegister || _registerGrid == null || e.RowIndex < 0 || e.RowIndex >= _registerRows.Count) return;
            RegisterRow row = _registerRows[e.RowIndex];
            string colName = _registerGrid.Columns[e.ColumnIndex].Name;
            if (colName == "colAmount")
            {
                bool isSlash; decimal? amount; string err;
                bool valid = TryParseRegisterAmount(row.AmountText, out isSlash, out amount, out err);
                if (valid)
                {
                    string canon = isSlash ? "/" : (amount.HasValue ? MoneyHelper.FormatDues(amount.Value) : "");
                    if (!string.Equals(canon, row.AmountText, StringComparison.Ordinal)) row.AmountText = canon;
                    if (isSlash && row.IsPaid) row.IsPaid = false;
                    if (!isSlash && amount.HasValue && !row.IsPaid)
                    {
                        // 仅提示，不自动勾选
                    }
                }
                try { _registerGrid.InvalidateRow(e.RowIndex); }
                catch (Exception) { }
                UpdateRegisterSummaryBar();
            }
            else if (colName == "colIsPaid")
            {
                bool isSlash; decimal? amount; string err;
                bool valid = TryParseRegisterAmount(row.AmountText, out isSlash, out amount, out err);
                if (valid && isSlash)
                {
                    if (row.IsPaid) row.IsPaid = false;
                    try { _registerGrid.InvalidateRow(e.RowIndex); }
                    catch (Exception) { }
                    SetRegisterMessage("“" + row.MemberName + "”该行金额为“/”（空缺），已缴勾选被忽略并取消。", DuesMessageKind.Warn);
                    UpdateRegisterSummaryBar();
                    return;
                }
                if (!valid)
                {
                    SetRegisterMessage("“" + row.MemberName + "”该行金额格式不正确，请先修正金额再勾选已缴。", DuesMessageKind.Warn);
                }
                else if (row.IsPaid && !amount.HasValue)
                {
                    SetRegisterMessage("“" + row.MemberName + "”已标为已缴但未填金额：可以保存，但请尽快补充金额。", DuesMessageKind.Warn);
                }
                try { _registerGrid.InvalidateRow(e.RowIndex); }
                catch (Exception) { }
                UpdateRegisterSummaryBar();
            }
        }

        private void RegisterGrid_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (_loadingRegister || _registerGrid == null || e.RowIndex < 0 || e.RowIndex >= _registerRows.Count) return;
            if (e.ColumnIndex == _colAmount.Index)
            {
                RegisterRow row = _registerRows[e.RowIndex];
                string canon = CanonicalAmountText(row.AmountText);
                if (!string.Equals(canon, row.AmountText, StringComparison.Ordinal)) row.AmountText = canon;
                if (IsSlashText(row.AmountText) && row.IsPaid) row.IsPaid = false;
                try { _registerGrid.InvalidateRow(e.RowIndex); }
                catch (Exception) { }
            }
            UpdateRegisterSummaryBar();
        }

        private void RegisterGrid_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            e.ThrowException = false;
            string name = "";
            if (e.RowIndex >= 0 && e.RowIndex < _registerRows.Count) name = _registerRows[e.RowIndex].MemberName;
            string detail = e.Exception != null ? e.Exception.Message : "请检查输入内容";
            SetRegisterMessage("输入无效" + (string.IsNullOrEmpty(name) ? "" : "（" + name + "）") + "：" + detail, DuesMessageKind.Error);
        }

        private void RegisterGrid_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _registerRows.Count || _registerGrid == null || _colStatusPreview == null) return;
            RegisterRow row = _registerRows[e.RowIndex];
            string colName = _registerGrid.Columns[e.ColumnIndex].Name;
            if (colName == "colStatusPreview")
            {
                bool isSlash; decimal? amount; string err;
                bool valid = TryParseRegisterAmount(row.AmountText, out isSlash, out amount, out err);
                if (!valid) Theme.GridColors(e, Theme.AlertBg, Theme.AlertFg);
                else if (isSlash) Theme.GridColors(e, Theme.MutedBg, Theme.MutedFg);
                else if (row.IsPaid) Theme.GridColors(e, Theme.OkBg, Theme.OkFg);
                else Theme.GridColors(e, Theme.WarnBg, Theme.WarnFg);
            }
            else if (colName == "colRemarkHint")
            {
                string hint = row.RemarkHint;
                if (string.IsNullOrEmpty(hint)) Theme.ResetGridColors(e);
                else if (hint.StartsWith("金额格式不正确", StringComparison.Ordinal)) Theme.GridColors(e, Theme.AlertBg, Theme.AlertFg);
                else if (hint.StartsWith("已填金额但未标已缴", StringComparison.Ordinal)) Theme.GridColors(e, Color.White, Theme.MutedFg);
                else Theme.GridColors(e, Theme.WarnBg, Theme.WarnFg);
            }
            else if (colName == "colAmount")
            {
                if (IsSlashText(row.AmountText)) e.CellStyle.ForeColor = Theme.MutedFg;
                else
                {
                    bool isSlash; decimal? amount; string err;
                    if (!TryParseRegisterAmount(row.AmountText, out isSlash, out amount, out err)) e.CellStyle.ForeColor = Theme.AlertFg;
                }
            }
            else if (colName == "colTransferText")
            {
                if (row.IsTransferred) Theme.GridColors(e, Theme.MutedBg, Theme.MutedFg);
            }
        }

        // ------------------------------------------------------------------ 按月登记：实时汇总条

        private void UpdateRegisterSummaryBar()
        {
            if (_lblRegisterSummary == null) return;
            if (!_registerLoaded)
            {
                return;
            }
            int baseCount = 0, paidCount = 0, unpaidCount = 0, slashCount = 0, invalidCount = 0, extraCount = 0;
            decimal paidSum = 0m;
            for (int i = 0; i < _registerRows.Count; i++)
            {
                RegisterRow r = _registerRows[i];
                if (!r.InScope) { extraCount++; continue; }
                string live = GetLiveAmountText(i, r);
                bool isSlash; decimal? amount; string err;
                if (!TryParseRegisterAmount(live, out isSlash, out amount, out err)) { invalidCount++; continue; }
                if (isSlash) { slashCount++; continue; }
                baseCount++;
                if (r.IsPaid)
                {
                    paidCount++;
                    if (amount.HasValue) paidSum += amount.Value;
                }
                else unpaidCount++;
            }
            bool dirty = IsRegisterDirty();
            StringBuilder sb = new StringBuilder();
            sb.Append("本月实时汇总（").Append(_ym).Append("）：");
            sb.Append("统计基数 ").Append(baseCount.ToString(CultureInfo.InvariantCulture)).Append(" 人");
            sb.Append(" ｜ 已缴 ").Append(paidCount.ToString(CultureInfo.InvariantCulture)).Append(" 人");
            sb.Append(" ｜ 未缴 ").Append(unpaidCount.ToString(CultureInfo.InvariantCulture)).Append(" 人");
            sb.Append(" ｜ “/” ").Append(slashCount.ToString(CultureInfo.InvariantCulture)).Append(" 人");
            sb.Append(" ｜ 已填已缴金额合计：").Append(MoneyHelper.FormatDues(paidSum)).Append(" 元");
            if (invalidCount > 0) sb.Append(" ｜ 金额格式无效 ").Append(invalidCount.ToString(CultureInfo.InvariantCulture)).Append(" 行（未计入）");
            if (extraCount > 0) sb.Append(" ｜ 不在统计范围 ").Append(extraCount.ToString(CultureInfo.InvariantCulture)).Append(" 行（已转出）");
            if (dirty) sb.Append("　（有未保存修改）");
            _lblRegisterSummary.Text = sb.ToString();
            _lblRegisterSummary.ForeColor = invalidCount > 0 ? Theme.AlertFg : (dirty ? Theme.WarnFg : Theme.TextMain);
        }

        private void SetRegisterMessage(string text, DuesMessageKind kind)
        {
            if (_lblRegisterMessage == null) return;
            _lblRegisterMessage.Text = text ?? "";
            _lblRegisterMessage.ForeColor = MessageColor(kind);
        }

        // ------------------------------------------------------------------ 按月登记：保存

        private void RegisterSaveClicked(object sender, EventArgs e)
        {
            SaveRegisterInternal(true);
        }

        private bool SaveRegisterInternal(bool interactive)
        {
            if (!_registerLoaded)
            {
                if (interactive) Alert("当前没有已成功加载的党费登记，暂不能保存。", "党费登记");
                return false;
            }
            CommitRegisterEdits();

            List<string> errors = new List<string>();
            List<DuesEditRow> edits = new List<DuesEditRow>();
            int firstBadRow = -1;
            for (int i = 0; i < _registerRows.Count; i++)
            {
                RegisterRow r = _registerRows[i];
                bool isSlash; decimal? amount; string err;
                if (!TryParseRegisterAmount(r.AmountText, out isSlash, out amount, out err))
                {
                    errors.Add((r.MemberName ?? "") + "：" + err);
                    if (firstBadRow < 0) firstBadRow = i;
                    continue;
                }
                string canon = isSlash ? "/" : (amount.HasValue ? MoneyHelper.FormatDues(amount.Value) : "");
                if (!string.Equals(canon, r.AmountText ?? "", StringComparison.Ordinal)) r.AmountText = canon;
                if (isSlash && r.IsPaid) r.IsPaid = false;
                DuesEditRow edit = new DuesEditRow();
                edit.MemberId = r.MemberId;
                edit.MemberName = r.MemberName ?? "";
                edit.AmountText = canon;
                edit.IsPaid = isSlash ? false : r.IsPaid;
                edits.Add(edit);
            }

            if (errors.Count > 0)
            {
                try { _registerGrid.Invalidate(); }
                catch (Exception) { }
                UpdateRegisterSummaryBar();
                string joined = string.Join("；", errors.ToArray());
                SetRegisterMessage("金额格式不正确（本次未保存任何数据）：" + SafeOneLine(joined, 150), DuesMessageKind.Error);
                if (firstBadRow >= 0 && _registerGrid != null && firstBadRow < _registerGrid.Rows.Count)
                {
                    try
                    {
                        _registerGrid.CurrentCell = _registerGrid.Rows[firstBadRow].Cells[_colAmount.Index];
                        _registerGrid.Focus();
                    }
                    catch (Exception) { }
                }
                if (interactive)
                {
                    MessageBox.Show(FindForm(), "以下行的缴费金额格式不正确，请修正后再保存（本次未保存任何数据）：\r\n\r\n" + string.Join("\r\n", errors.ToArray()),
                        "无法保存党费登记", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                return false;
            }

            bool ok; string message;
            try
            {
                ok = AppServices.Dues.SaveMonthBatch(_ym, edits, out message);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "保存党费登记异常：" + _ym);
                ok = false;
                message = "保存 " + _ym + " 党费登记失败：" + ex.Message;
            }

            if (!ok)
            {
                string msg = string.IsNullOrEmpty(message) ? "保存失败，数据库未做任何修改。" : message;
                SetRegisterMessage("保存失败（数据库未改动）：" + SafeOneLine(msg, 150), DuesMessageKind.Error);
                if (interactive) MessageBox.Show(FindForm(), msg, "保存失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            // 保存成功：所有其他 Tab 标脏，重新加载本月登记
            _needLoadMatrix = true;
            _needLoadMemberTab = true;
            _needLoadMonthTab = true;
            _needLoadBranchTab = true;
            bool reloaded = false;
            try
            {
                LoadRegisterCore();
                reloaded = true;
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "保存党费登记后重新加载失败：" + _ym);
                SetRegisterBaselineFromSaved(edits);
                _registerLoaded = true;
                _needLoadRegister = false;
                UpdateRegisterSummaryBar();
            }
            if (reloaded)
            {
                SetRegisterMessage("已保存 " + _ym + " 党费登记（" + DateTime.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture) + "）。" + SafeOneLine(message, 100), DuesMessageKind.Ok);
            }
            else
            {
                SetRegisterMessage("已保存 " + _ym + " 党费登记，但刷新显示失败，请稍后点“刷新”确认。", DuesMessageKind.Warn);
            }
            if (interactive)
            {
                Toast(string.IsNullOrEmpty(message) ? "保存成功。" : message, "保存成功");
            }
            return true;
        }

        // ------------------------------------------------------------------ 按月登记：批量操作

        private bool EnsureRegisterReadyForBatch()
        {
            if (!_registerLoaded)
            {
                Alert("当前没有已成功加载的党费登记，无法执行批量操作。", "党费登记");
                return false;
            }
            if (_registerRows == null || _registerRows.Count == 0)
            {
                Alert("当前没有可操作的党员行。", "党费登记");
                return false;
            }
            return true;
        }

        private void RefreshAfterBatch(string message, bool changed)
        {
            try { if (_registerGrid != null) _registerGrid.Invalidate(); }
            catch (Exception) { }
            UpdateRegisterSummaryBar();
            SetRegisterMessage(message, changed ? DuesMessageKind.Warn : DuesMessageKind.Info);
        }

        private void RegisterMarkAllPaidClicked(object sender, EventArgs e)
        {
            if (!EnsureRegisterReadyForBatch()) return;
            CommitRegisterEdits();
            int changed = 0, slashSkipped = 0;
            foreach (RegisterRow row in _registerRows)
            {
                bool isSlash; decimal? amount; string err;
                bool valid = TryParseRegisterAmount(row.AmountText, out isSlash, out amount, out err);
                if (valid && isSlash)
                {
                    slashSkipped++;
                    if (row.IsPaid) row.IsPaid = false;
                    continue;
                }
                if (!row.IsPaid)
                {
                    row.IsPaid = true;
                    changed++;
                }
            }
            string msg = changed > 0
                ? "已将非“/”行全部标为已缴纳（修改 " + changed.ToString(CultureInfo.InvariantCulture) + " 行" + (slashSkipped > 0 ? "，跳过 " + slashSkipped.ToString(CultureInfo.InvariantCulture) + " 行空缺“/”" : "") + "）。尚未保存，请点“保存本月登记”。"
                : "没有需要修改的行（非“/”行已全部为已缴纳" + (slashSkipped > 0 ? "，跳过 " + slashSkipped.ToString(CultureInfo.InvariantCulture) + " 行空缺“/”" : "") + "）。";
            RefreshAfterBatch(msg, changed > 0);
        }

        private void RegisterClearAllPaidClicked(object sender, EventArgs e)
        {
            if (!EnsureRegisterReadyForBatch()) return;
            CommitRegisterEdits();
            int changed = 0;
            foreach (RegisterRow row in _registerRows)
            {
                if (row.IsPaid)
                {
                    row.IsPaid = false;
                    changed++;
                }
            }
            string msg = changed > 0
                ? "已清除全部已缴标记（修改 " + changed.ToString(CultureInfo.InvariantCulture) + " 行）。尚未保存，请点“保存本月登记”。"
                : "当前没有已缴标记需要清除。";
            RefreshAfterBatch(msg, changed > 0);
        }

        private void RegisterFillSameAmountClicked(object sender, EventArgs e)
        {
            if (!EnsureRegisterReadyForBatch()) return;
            CommitRegisterEdits();
            string input = Theme.AskText(this,
                "请输入本月统一缴费金额（非负数字，如 50 或 12.5）：\r\n只填入非“/”行的金额列，不修改“是否缴纳”勾选。",
                "本月党员全部填入同一金额");
            if (input == null) return; // 取消
            string norm = NormalizeWidth(input).Replace("元", "").Replace(",", "").Replace(" ", "");
            decimal value;
            if (norm.Length == 0 || !decimal.TryParse(norm, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out value) || value < 0m)
            {
                Alert("“" + input + "”不是有效的缴费金额。请输入大于等于 0 的数字（例如 50 或 12.5），不要输入其他文字。", "金额格式不正确");
                return;
            }
            string amountText = MoneyHelper.FormatDues(value);
            int filled = 0, slashSkipped = 0;
            foreach (RegisterRow row in _registerRows)
            {
                bool isSlash; decimal? amount; string err;
                bool valid = TryParseRegisterAmount(row.AmountText, out isSlash, out amount, out err);
                if (valid && isSlash)
                {
                    slashSkipped++;
                    continue;
                }
                row.AmountText = amountText;
                filled++;
            }
            string msg = filled > 0
                ? "已将 " + filled.ToString(CultureInfo.InvariantCulture) + " 行金额填为 " + amountText + "（“是否缴纳”勾选未改动" + (slashSkipped > 0 ? "，保留 " + slashSkipped.ToString(CultureInfo.InvariantCulture) + " 行空缺“/”" : "") + "）。尚未保存，请点“保存本月登记”。"
                : "没有可填金额的行（当前全部为空缺“/”行）。";
            RefreshAfterBatch(msg, filled > 0);
        }

        private void RegisterRefreshClicked(object sender, EventArgs e)
        {
            try
            {
                CommitRegisterEdits();
                if (IsRegisterDirty())
                {
                    DialogResult r = MessageBox.Show(FindForm(), "本月有未保存的党费修改，刷新将放弃这些修改，是否继续？", "刷新党费登记",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
                    if (r != DialogResult.Yes) return;
                }
                _needLoadRegister = true;
                LoadRegisterSafe();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "刷新党费登记失败：" + _ym);
                SetRegisterMessage("刷新党费登记失败：" + ex.Message, DuesMessageKind.Error);
            }
        }
    }
}
