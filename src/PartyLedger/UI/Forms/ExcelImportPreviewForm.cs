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
    /// 党员 Excel 批量导入预览对话框（960×560）。
    /// 可接受 MemberImportService.ReadAndValidate 的返回值，或直接给一个 .xlsx 文件路径（在窗口显示时读取校验）。
    /// 单选 1：仅导入校验通过的行（默认） / 全部通过才导入（存在错误行时禁用确认导入）。
    /// 单选 2：跳过库内已存在身份证号（默认） / 覆盖更新已存在党员的档案字段（仅覆盖模板 10 个字段）。
    /// 确认导入调用 MemberImportService.ExecuteImport（单事务，行级重载）；可把未导入的行导出为错误报告 Excel。
    /// </summary>
    public class ExcelImportPreviewForm : Form
    {
        private enum RowState
        {
            New = 0,
            Update = 1,
            SkipExisting = 2,
            Error = 3,
            Blank = 4,
            ImportedNew = 5,
            ImportedUpdate = 6,
            NotImported = 7
        }

        private sealed class PlanStats
        {
            public int Total;
            public int NewCount;
            public int UpdateCount;
            public int SkipExistingCount;
            public int ErrorCount;
            public int ImportableCount;
        }

        private readonly List<MemberImportPreviewRow> _rows = new List<MemberImportPreviewRow>();
        private readonly string _sourceFilePath;
        private bool _overwriteExisting;
        private bool _fileRead;
        private bool _loadFailed;
        private bool _imported;
        private bool _loading;

        // ── 控件 ──────────────────────────────────────────────────
        private Label _lblSummary;
        private Label _lblPlan;
        private GroupBox _grpMode;
        private GroupBox _grpExisting;
        private RadioButton _rbOnlyValid;
        private RadioButton _rbAllPass;
        private RadioButton _rbSkip;
        private RadioButton _rbOverwrite;
        private DataGridView _dgv;
        private Label _lblResult;
        private Button _btnConfirm;
        private Button _btnExportError;
        private Button _btnClose;

        // ── 对外状态 ──────────────────────────────────────────────

        /// <summary>确认导入后服务返回的结果（含计数、提示与错误报告路径）；未导入时为 null。</summary>
        public MemberImportResult Result { get; private set; }

        /// <summary>是否已成功执行过一次导入（无论是否写入了行）。</summary>
        public bool ImportSucceeded { get; private set; }

        /// <summary>本次导入是否实际新增或覆盖更新了党员档案（调用方据此决定是否刷新列表）。</summary>
        public bool Changed { get; private set; }

        /// <summary>当前预览行的副本（按预览顺序）。</summary>
        public List<MemberImportPreviewRow> PreviewRows
        {
            get { return new List<MemberImportPreviewRow>(_rows); }
        }

        /// <summary>预览行中「校验未通过」的行数（不含已存在、不含空行）。</summary>
        public int ErrorCount
        {
            get
            {
                int n = 0;
                for (int i = 0; i < _rows.Count; i++)
                {
                    MemberImportPreviewRow r = _rows[i];
                    if (r != null && !r.IsBlank && !r.IsValid) n++;
                }
                return n;
            }
        }

        /// <summary>按当前导入范围与已存在处理策略，本次可实际写入（新增或覆盖更新）的行数。</summary>
        public int ImportableCount
        {
            get { return ComputeStats().ImportableCount; }
        }

        /// <summary>空预览（供冒烟测试构造显示/关闭使用）。</summary>
        public ExcelImportPreviewForm()
            : this(new List<MemberImportPreviewRow>(), null, false)
        {
        }

        /// <summary>直接给 .xlsx 文件路径：窗口首次显示时读取并校验（默认跳过已存在）。</summary>
        public ExcelImportPreviewForm(string filePath)
            : this(null, filePath, false)
        {
        }

        /// <summary>用已校验的预览行构造（overwriteExisting 默认 false = 跳过已存在）。</summary>
        public ExcelImportPreviewForm(List<MemberImportPreviewRow> previewRows)
            : this(previewRows, null, false)
        {
        }

        /// <summary>用已校验的预览行（或文件路径）与初始的“已存在”处理方式构造。</summary>
        public ExcelImportPreviewForm(List<MemberImportPreviewRow> previewRows, string sourceFilePath, bool overwriteExisting = false)
        {
            _sourceFilePath = string.IsNullOrWhiteSpace(sourceFilePath) ? null : sourceFilePath;
            _overwriteExisting = overwriteExisting;
            if (previewRows != null) _rows.AddRange(previewRows);

            Name = "ExcelImportPreviewForm";
            _loading = true;
            Theme.ApplyDialogForm(this, "党员 Excel 导入预览", 960, 560);
            BuildUi();
            _loading = false;
            RefreshView();
            UpdateButtons();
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
                RowCount = 6,
                BackColor = Theme.WindowBack,
                Padding = new Padding(12, 10, 12, 10)
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            // ── 摘要 ──────────────────────────────────────────────
            _lblSummary = new Label
            {
                Name = "lblSummary",
                Text = "共 0 行：可新增 0 行 / 库内已存在 0 行 / 错误 0 行",
                AutoSize = true,
                Font = new Font(Theme.BaseFont, FontStyle.Bold),
                ForeColor = Theme.TextMain,
                Margin = new Padding(2, 2, 2, 2),
                UseMnemonic = false
            };
            root.Controls.Add(_lblSummary, 0, 0);

            _lblPlan = new Label
            {
                Name = "lblPlan",
                Text = "",
                AutoSize = true,
                ForeColor = Theme.TextMuted,
                Margin = new Padding(2, 0, 2, 6),
                UseMnemonic = false
            };
            root.Controls.Add(_lblPlan, 0, 1);

            // ── 选项 ──────────────────────────────────────────────
            var options = new TableLayoutPanel
            {
                Name = "optionsLayout",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(0, 0, 0, 6)
            };
            options.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 42F));
            options.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 58F));
            options.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _grpMode = new GroupBox
            {
                Name = "grpMode",
                Text = "导入范围",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(8, 4, 8, 4),
                Margin = new Padding(0, 0, 8, 0)
            };
            var modeFlow = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(2, 2, 2, 2)
            };
            _rbOnlyValid = new RadioButton
            {
                Name = "rbOnlyValid",
                Text = "仅导入校验通过的行（默认）",
                AutoSize = true,
                Checked = true,
                Margin = new Padding(0, 2, 0, 4),
                UseMnemonic = false
            };
            _rbAllPass = new RadioButton
            {
                Name = "rbAllPass",
                Text = "全部通过才导入（存在错误行时不能确认导入）",
                AutoSize = true,
                Margin = new Padding(0, 2, 0, 2),
                UseMnemonic = false
            };
            _rbOnlyValid.CheckedChanged += ModeChanged;
            _rbAllPass.CheckedChanged += ModeChanged;
            modeFlow.Controls.Add(_rbOnlyValid);
            modeFlow.Controls.Add(_rbAllPass);
            _grpMode.Controls.Add(modeFlow);
            options.Controls.Add(_grpMode, 0, 0);

            _grpExisting = new GroupBox
            {
                Name = "grpExisting",
                Text = "库内已存在身份证号时",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(8, 4, 8, 4),
                Margin = new Padding(0)
            };
            var existFlow = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(2, 2, 2, 2)
            };
            _rbSkip = new RadioButton
            {
                Name = "rbSkip",
                Text = "跳过已存在（保留原党员档案）",
                AutoSize = true,
                Checked = !_overwriteExisting,
                Margin = new Padding(0, 2, 0, 4),
                UseMnemonic = false
            };
            _rbOverwrite = new RadioButton
            {
                Name = "rbOverwrite",
                Text = "覆盖更新已存在党员的档案字段（仅覆盖模板 10 个字段，保留原 Id 与关联记录）",
                AutoSize = true,
                Checked = _overwriteExisting,
                Margin = new Padding(0, 2, 0, 2),
                UseMnemonic = false
            };
            _rbSkip.CheckedChanged += ExistingPolicyChanged;
            _rbOverwrite.CheckedChanged += ExistingPolicyChanged;
            existFlow.Controls.Add(_rbSkip);
            existFlow.Controls.Add(_rbOverwrite);
            _grpExisting.Controls.Add(existFlow);
            options.Controls.Add(_grpExisting, 1, 0);
            root.Controls.Add(options, 0, 2);

            // ── 预览表格 ──────────────────────────────────────────
            _dgv = new DataGridView
            {
                Name = "dgvPreview",
                Dock = DockStyle.Fill,
                AutoGenerateColumns = false,
                AllowUserToResizeRows = false,
                MultiSelect = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                Margin = new Padding(0, 0, 0, 6)
            };
            Theme.StyleGrid(_dgv);
            _dgv.Columns.Add(Theme.FixedTextCol("RowNo", "Excel行号", 76, DataGridViewContentAlignment.MiddleCenter));
            _dgv.Columns.Add(Theme.FixedTextCol("Name", "姓名", 100, DataGridViewContentAlignment.MiddleLeft));
            _dgv.Columns.Add(Theme.FixedTextCol("IdCard", "身份证号（脱敏）", 190, DataGridViewContentAlignment.MiddleCenter));
            _dgv.Columns.Add(Theme.FixedTextCol("Status", "处理状态", 120, DataGridViewContentAlignment.MiddleCenter));
            _dgv.Columns.Add(Theme.TextCol("Message", "错误与提示说明", 100F));
            _dgv.CellFormatting += GridCellFormatting;
            _dgv.DataError += delegate { };
            root.Controls.Add(_dgv, 0, 3);

            // ── 结果文字 ──────────────────────────────────────────
            _lblResult = new Label
            {
                Name = "lblResult",
                Text = "",
                AutoSize = true,
                MaximumSize = new Size(910, 0),
                ForeColor = Theme.TextMain,
                Margin = new Padding(2, 0, 2, 4),
                UseMnemonic = false,
                Visible = false
            };
            root.Controls.Add(_lblResult, 0, 4);

            // ── 底部按钮 ──────────────────────────────────────────
            var footer = new FlowLayoutPanel
            {
                Name = "footerBar",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                FlowDirection = FlowDirection.RightToLeft,
                Margin = new Padding(0)
            };
            _btnClose = Theme.MakeButton("关闭", CloseClick);
            _btnClose.Name = "btnClose";
            _btnExportError = Theme.MakeButton("导出错误报告Excel", ExportErrorClick);
            _btnExportError.Name = "btnExportError";
            _btnConfirm = Theme.MakeButton("确认导入", ConfirmClick, true);
            _btnConfirm.Name = "btnConfirm";
            _btnConfirm.MinimumSize = new Size(92, 31);
            footer.Controls.Add(_btnClose);
            footer.Controls.Add(_btnExportError);
            footer.Controls.Add(_btnConfirm);
            root.Controls.Add(footer, 0, 5);

            Controls.Add(root);
            CancelButton = _btnClose;
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (_sourceFilePath != null && !_fileRead && !_imported)
            {
                bool ok = LoadFromFile(true);
                if (!ok && !IsDisposed)
                {
                    DialogResult = DialogResult.Cancel;
                    Close();
                }
            }
        }

        // ════════════════════════════════════════════════════════════
        // 数据加载 / 状态计算
        // ════════════════════════════════════════════════════════════

        /// <summary>从 _sourceFilePath 读取并校验（不会弹出确认框）；失败时抛出异常由调用方处理。</summary>
        private List<MemberImportPreviewRow> ReadRowsFromFile()
        {
            List<MemberImportPreviewRow> rows = AppServices.MemberImport.ReadAndValidate(_sourceFilePath, _overwriteExisting);
            return rows ?? new List<MemberImportPreviewRow>();
        }

        private bool LoadFromFile(bool showError)
        {
            if (_sourceFilePath == null) return false;
            _loading = true;
            Cursor = Cursors.WaitCursor;
            try
            {
                List<MemberImportPreviewRow> rows = ReadRowsFromFile();
                _rows.Clear();
                _rows.AddRange(rows);
                _fileRead = true;
                _loadFailed = false;
                return true;
            }
            catch (Exception ex)
            {
                _fileRead = true;
                _loadFailed = true;
                _rows.Clear();
                Logger.Error(ex, "读取党员导入文件失败：" + _sourceFilePath);
                if (showError)
                {
                    string msg = ex is BusinessException ? ex.Message : "读取导入文件失败：" + ex.Message;
                    MessageBox.Show(this, msg, "导入预览失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                return false;
            }
            finally
            {
                Cursor = Cursors.Default;
                _loading = false;
                RefreshView();
                UpdateButtons();
            }
        }

        private PlanStats ComputeStats()
        {
            var s = new PlanStats();
            for (int i = 0; i < _rows.Count; i++)
            {
                MemberImportPreviewRow r = _rows[i];
                if (r == null || r.IsBlank) continue;
                s.Total++;
                bool exists = r.ExistsInSystem;
                bool valid = r.IsValid;
                if (exists)
                {
                    if (_overwriteExisting)
                    {
                        if (valid) { s.UpdateCount++; s.ImportableCount++; }
                        else s.ErrorCount++;
                    }
                    else
                    {
                        s.SkipExistingCount++;
                    }
                }
                else
                {
                    if (valid) { s.NewCount++; s.ImportableCount++; }
                    else s.ErrorCount++;
                }
            }
            return s;
        }

        private RowState GetRowState(MemberImportPreviewRow r)
        {
            if (r == null || r.IsBlank) return RowState.Blank;
            bool exists = r.ExistsInSystem;
            bool valid = r.IsValid;
            if (_imported)
            {
                if (!valid) return RowState.Error;
                if (!string.IsNullOrEmpty(r.NotImportedReason))
                {
                    if (exists && !_overwriteExisting) return RowState.SkipExisting;
                    return RowState.NotImported;
                }
                if (exists && _overwriteExisting) return RowState.ImportedUpdate;
                if (!exists) return RowState.ImportedNew;
                return RowState.NotImported;
            }
            if (valid)
            {
                if (exists) return _overwriteExisting ? RowState.Update : RowState.SkipExisting;
                return RowState.New;
            }
            if (exists && !_overwriteExisting) return RowState.SkipExisting;
            return RowState.Error;
        }

        private static string StateStatusText(RowState state)
        {
            switch (state)
            {
                case RowState.New: return "新增";
                case RowState.Update: return "覆盖更新";
                case RowState.SkipExisting: return "已存在（跳过）";
                case RowState.Error: return "错误";
                case RowState.Blank: return "空行";
                case RowState.ImportedNew: return "已导入（新增）";
                case RowState.ImportedUpdate: return "已导入（覆盖更新）";
                case RowState.NotImported: return "未导入";
                default: return "";
            }
        }

        private static string StateMessage(RowState state, MemberImportPreviewRow r)
        {
            if (r == null) return "";
            string warning = (r.WarningText ?? "").Trim();
            switch (state)
            {
                case RowState.New:
                    return "校验通过，将新增。" + (warning.Length > 0 ? "提示：" + warning : "");
                case RowState.Update:
                    return "库内已存在该身份证号，将覆盖更新原党员档案的 10 个字段（保留原 Id 与党费、会议等关联记录）。" + (warning.Length > 0 ? "提示：" + warning : "");
                case RowState.SkipExisting:
                    string who = string.IsNullOrWhiteSpace(r.ExistingName) ? "" : "（" + r.ExistingName + "）";
                    return "库内已存在该身份证号" + who + "，按当前选择跳过，保留原档案。" + (warning.Length > 0 ? "提示：" + warning : "");
                case RowState.Error:
                    string err = (r.ErrorText ?? "").Trim();
                    if (err.Length == 0) err = "校验未通过。";
                    return err + (warning.Length > 0 ? "提示：" + warning : "");
                case RowState.Blank:
                    return "";
                case RowState.ImportedNew:
                    return "已成功新增到党员档案。" + (warning.Length > 0 ? "提示：" + warning : "");
                case RowState.ImportedUpdate:
                    return "已成功覆盖更新原党员档案的 10 个字段。" + (warning.Length > 0 ? "提示：" + warning : "");
                case RowState.NotImported:
                    return (string.IsNullOrEmpty(r.NotImportedReason) ? "本次未导入该行。" : r.NotImportedReason) + (warning.Length > 0 ? "提示：" + warning : "");
                default:
                    return "";
            }
        }

        private static string DisplayIdCard(MemberImportPreviewRow r)
        {
            if (r == null) return "";
            string id = !string.IsNullOrEmpty(r.IdCard) ? r.IdCard : (r.RawIdCard ?? "");
            id = (id ?? "").Trim();
            if (id.Length == 0) return "";
            try { return IdCardHelper.Mask(id); }
            catch { return id; }
        }

        // ════════════════════════════════════════════════════════════
        // 刷新界面
        // ════════════════════════════════════════════════════════════

        private void RefreshView()
        {
            // 摘要（静态口径）：可新增 = 校验通过且库内不存在；库内已存在 = ExistsInSystem；错误 = 校验失败且库内不存在
            int total = 0, canAdd = 0, exists = 0, bad = 0;
            for (int i = 0; i < _rows.Count; i++)
            {
                MemberImportPreviewRow r = _rows[i];
                if (r == null || r.IsBlank) continue;
                total++;
                if (r.ExistsInSystem) exists++;
                else if (r.IsValid) canAdd++;
                else bad++;
            }
            _lblSummary.Text = string.Format(CultureInfo.InvariantCulture,
                "共 {0} 行：可新增 {1} 行 / 库内已存在 {2} 行 / 错误 {3} 行{4}",
                total, canAdd, exists, bad, _imported ? "（已执行导入）" : "");

            PlanStats s = ComputeStats();
            string plan = "按当前选择：将新增 " + s.NewCount.ToString(CultureInfo.InvariantCulture) +
                          " 行、覆盖更新 " + s.UpdateCount.ToString(CultureInfo.InvariantCulture) + " 行";
            if (s.SkipExistingCount > 0) plan += "、跳过已存在 " + s.SkipExistingCount.ToString(CultureInfo.InvariantCulture) + " 行";
            if (s.ErrorCount > 0) plan += "、错误不导入 " + s.ErrorCount.ToString(CultureInfo.InvariantCulture) + " 行";
            plan += "。";
            if (!_imported)
            {
                if (_rbAllPass.Checked && s.ErrorCount > 0) plan += "当前为「全部通过才导入」，存在错误行，已禁用确认导入。";
                else if (s.ImportableCount == 0) plan += "当前没有可导入的有效行。";
            }
            _lblPlan.Text = plan;

            _dgv.SuspendLayout();
            try
            {
                _dgv.Rows.Clear();
                for (int i = 0; i < _rows.Count; i++)
                {
                    MemberImportPreviewRow r = _rows[i];
                    if (r == null) continue;
                    RowState st = GetRowState(r);
                    int idx = _dgv.Rows.Add(new object[]
                    {
                        r.RowNo > 0 ? r.RowNo.ToString(CultureInfo.InvariantCulture) : "",
                        r.Name ?? "",
                        DisplayIdCard(r),
                        StateStatusText(st),
                        StateMessage(st, r)
                    });
                    _dgv.Rows[idx].Tag = r;
                }
                _dgv.ClearSelection();
                _dgv.CurrentCell = null;
            }
            finally
            {
                _dgv.ResumeLayout();
            }
        }

        private void UpdateButtons()
        {
            if (_btnConfirm == null) return;
            PlanStats s = ComputeStats();
            bool allMustPass = _rbAllPass.Checked;
            bool canConfirm = !_imported && !_loading && !_loadFailed
                              && s.ImportableCount > 0
                              && (!allMustPass || s.ErrorCount == 0);
            _btnConfirm.Enabled = canConfirm;

            bool hasErrorRows = false;
            for (int i = 0; i < _rows.Count; i++)
            {
                MemberImportPreviewRow r = _rows[i];
                if (r != null && !r.IsBlank && (!r.IsValid || !string.IsNullOrEmpty(r.NotImportedReason))) { hasErrorRows = true; break; }
            }
            bool hasAutoReport = Result != null && !string.IsNullOrEmpty(Result.ErrorReportPath);
            _btnExportError.Enabled = !_loading && (hasErrorRows || hasAutoReport);

            bool editable = !_imported && !_loading && !_loadFailed;
            _rbOnlyValid.Enabled = editable;
            _rbAllPass.Enabled = editable;
            _rbSkip.Enabled = editable;
            _rbOverwrite.Enabled = editable;
        }

        private void GridCellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (_dgv == null || e.RowIndex < 0 || e.RowIndex >= _dgv.Rows.Count) return;
            Theme.ResetGridColors(e);
            MemberImportPreviewRow r = _dgv.Rows[e.RowIndex].Tag as MemberImportPreviewRow;
            if (r == null) return;
            RowState st = GetRowState(r);
            string colName = e.ColumnIndex >= 0 && e.ColumnIndex < _dgv.Columns.Count ? _dgv.Columns[e.ColumnIndex].Name : "";
            switch (st)
            {
                case RowState.Error:
                    Theme.GridColors(e, Theme.AlertBg, Theme.AlertFg);
                    break;
                case RowState.SkipExisting:
                    Theme.GridColors(e, Theme.WarnBg, Theme.WarnFg);
                    break;
                case RowState.NotImported:
                    Theme.GridColors(e, Theme.WarnBg, Theme.WarnFg);
                    break;
                case RowState.Update:
                case RowState.ImportedUpdate:
                    Theme.GridColors(e, Theme.OrangeBg, Theme.OrangeFg);
                    break;
                case RowState.New:
                    if (colName == "col_Status")
                    {
                        e.CellStyle.ForeColor = Theme.OkFg;
                        e.CellStyle.SelectionForeColor = Theme.OkFg;
                    }
                    break;
                case RowState.ImportedNew:
                    Theme.GridColors(e, Theme.OkBg, Theme.OkFg);
                    break;
                case RowState.Blank:
                    Theme.GridColors(e, Theme.MutedBg, Theme.MutedFg);
                    break;
            }
        }

        // ════════════════════════════════════════════════════════════
        // 选项事件
        // ════════════════════════════════════════════════════════════

        private void ModeChanged(object sender, EventArgs e)
        {
            if (_loading) return;
            var rb = sender as RadioButton;
            if (rb == null || !rb.Checked) return;
            RefreshView();
            UpdateButtons();
        }

        private void ExistingPolicyChanged(object sender, EventArgs e)
        {
            if (_loading) return;
            var rb = sender as RadioButton;
            if (rb == null || !rb.Checked) return;
            bool newPolicy = _rbOverwrite.Checked;
            if (newPolicy == _overwriteExisting) return;
            _overwriteExisting = newPolicy;

            if (_sourceFilePath != null && !_imported)
            {
                // 已有错误提示状态下切换策略：重新读取校验一次（服务按新策略判定哪些行可覆盖）
                _loading = true;
                Cursor = Cursors.WaitCursor;
                try
                {
                    List<MemberImportPreviewRow> rows = ReadRowsFromFile();
                    _rows.Clear();
                    _rows.AddRange(rows);
                    _fileRead = true;
                    _loadFailed = false;
                }
                catch (Exception ex)
                {
                    Logger.Error(ex, "切换已存在处理策略后重新校验失败");
                    string msg = ex is BusinessException ? ex.Message : "重新校验导入文件失败：" + ex.Message;
                    _loading = false;
                    Cursor = Cursors.Default;
                    MessageBox.Show(this, msg, "导入预览", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    _fileRead = true;
                    _loadFailed = true;
                    _rows.Clear();
                }
                finally
                {
                    Cursor = Cursors.Default;
                    _loading = false;
                }
            }
            RefreshView();
            UpdateButtons();
        }

        // ════════════════════════════════════════════════════════════
        // 确认导入
        // ════════════════════════════════════════════════════════════

        private void ConfirmClick(object sender, EventArgs e)
        {
            if (_imported || _loading || !_btnConfirm.Enabled) return;

            PlanStats s = ComputeStats();
            bool allMustPass = _rbAllPass.Checked;
            if (s.ImportableCount == 0)
            {
                AlertBox("当前没有可导入的有效行。", "无法导入", MessageBoxIcon.Warning);
                return;
            }
            if (allMustPass && s.ErrorCount > 0)
            {
                AlertBox("当前选择「全部通过才导入」，但预览中存在错误行，无法导入。\r\n请修正 Excel 后重新导入，或改为「仅导入校验通过的行」。", "无法导入", MessageBoxIcon.Warning);
                return;
            }

            string scope = allMustPass ? "全部通过才导入" : "仅导入校验通过的行";
            string policy = _overwriteExisting ? "覆盖更新已存在党员的档案字段（仅覆盖模板 10 个字段）" : "跳过库内已存在身份证号（保留原档案）";
            string q = "确认开始导入吗？\r\n\r\n导入范围：" + scope + "\r\n已存在处理：" + policy +
                       "\r\n\r\n将新增 " + s.NewCount.ToString(CultureInfo.InvariantCulture) + " 行，覆盖更新 " + s.UpdateCount.ToString(CultureInfo.InvariantCulture) + " 行" +
                       (s.SkipExistingCount > 0 ? "，跳过已存在 " + s.SkipExistingCount.ToString(CultureInfo.InvariantCulture) + " 行" : "") +
                       (s.ErrorCount > 0 ? "，错误不导入 " + s.ErrorCount.ToString(CultureInfo.InvariantCulture) + " 行" : "") +
                       "。\r\n\r\n导入将在单个事务中写入，是否继续？";
            DialogResult confirm = MessageBox.Show(this, q, "确认导入", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
            if (confirm != DialogResult.Yes) return;

            // 交给服务的执行列表：全部预览行，由 ExecuteImport 在执行时刻按数据库现状重新判定"已存在"、
            // 按 onlyValid（仅通过行 / 全部通过才导入）与 overwriteExisting（跳过 / 覆盖更新）决定每行去向。
            List<MemberImportPreviewRow> execRows = new List<MemberImportPreviewRow>(_rows);
            bool onlyValid = _rbOnlyValid.Checked;
            bool overwrite = _overwriteExisting;
            // 预计会有未导入行（错误行，或跳过已存在）时，让服务在导入的同时自动写出一份错误报告。
            string autoReportPath = null;
            bool mayHaveNotImported = false;
            for (int i = 0; i < _rows.Count; i++)
            {
                MemberImportPreviewRow r = _rows[i];
                if (r == null || r.IsBlank) continue;
                if (!r.IsValid || (r.ExistsInSystem && !overwrite)) { mayHaveNotImported = true; break; }
            }
            if (mayHaveNotImported)
            {
                try
                {
                    string dir = AppPaths.ExportDir;
                    if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                    autoReportPath = Path.Combine(dir, MemberImportService.SuggestErrorReportFileName());
                }
                catch (Exception ex)
                {
                    Logger.Warn("准备自动错误报告路径失败：" + ex.Message);
                    autoReportPath = null;
                }
            }

            _btnConfirm.Enabled = false;
            Cursor = Cursors.WaitCursor;
            try
            {
                MemberImportResult res = AppServices.MemberImport.ExecuteImport(execRows, onlyValid, overwrite, autoReportPath);
                if (res == null) throw new InvalidOperationException("导入服务未返回结果。");
                Result = res;
                ImportSucceeded = !res.Aborted;
                Changed = res.InsertedCount > 0 || res.UpdatedCount > 0;
                _imported = true;
            }
            catch (BusinessException ex)
            {
                if (!IsDisposed) AlertBox(ex.Message, "导入失败", MessageBoxIcon.Warning);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "执行党员批量导入失败");
                if (!IsDisposed) AlertBox("导入失败：" + ex.Message, "导入失败", MessageBoxIcon.Error);
            }
            finally
            {
                Cursor = Cursors.Default;
            }

            if (!IsDisposed)
            {
                RefreshView();
                UpdateButtons();
                if (ImportSucceeded && Result != null)
                {
                    _lblResult.Visible = true;
                    bool partial = Result.ErrorCount > 0 || Result.SkippedExistingCount > 0 || Result.SkippedErrorCount > 0;
                    _lblResult.ForeColor = partial ? Theme.WarnFg : Theme.OkFg;
                    string text = "导入结果：" + Result.Message;
                    if (!string.IsNullOrEmpty(Result.ErrorReportPath)) text += "\r\n未导入明细已自动导出错误报告：" + Result.ErrorReportPath;
                    _lblResult.Text = text;
                    MessageBox.Show(this, text, "导入结果", MessageBoxButtons.OK,
                        partial ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
                }
                else if (Result != null && Result.Aborted)
                {
                    _lblResult.Visible = true;
                    _lblResult.ForeColor = Theme.WarnFg;
                    string text = Result.Message;
                    if (!string.IsNullOrEmpty(Result.ErrorReportPath)) text += "\r\n未导入明细已自动导出错误报告：" + Result.ErrorReportPath;
                    _lblResult.Text = "导入结果：" + text;
                    MessageBox.Show(this, text, "导入结果", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        // ════════════════════════════════════════════════════════════
        // 导出错误报告
        // ════════════════════════════════════════════════════════════

        private void ExportErrorClick(object sender, EventArgs e)
        {
            bool hasErrorRows = false;
            for (int i = 0; i < _rows.Count; i++)
            {
                MemberImportPreviewRow r = _rows[i];
                if (r != null && !r.IsBlank && (!r.IsValid || !string.IsNullOrEmpty(r.NotImportedReason))) { hasErrorRows = true; break; }
            }
            if (!hasErrorRows && (Result == null || string.IsNullOrEmpty(Result.ErrorReportPath)))
            {
                AlertBox("当前没有需要导出的错误行。", "导出错误报告", MessageBoxIcon.Information);
                return;
            }

            // 导入时服务已自动生成过错误报告：可直接打开，也可另存到其他位置
            if (Result != null && !string.IsNullOrEmpty(Result.ErrorReportPath) && File.Exists(Result.ErrorReportPath))
            {
                DialogResult open = MessageBox.Show(this,
                    "导入时系统已自动生成错误报告：\r\n" + Result.ErrorReportPath + "\r\n\r\n是否直接打开该报告？\r\n（选择「否」可另存一份错误报告到其他位置）",
                    "错误报告", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
                if (open == DialogResult.Cancel) return;
                if (open == DialogResult.Yes)
                {
                    OpenFileOrFolder(Result.ErrorReportPath);
                    return;
                }
            }

            string suggested = MemberImportService.SuggestErrorReportFileName();
            string path = PickSavePath(suggested, "Excel 工作簿 (*.xlsx)|*.xlsx", "xlsx", "导出党员导入错误报告");
            if (path == null) return;

            Cursor = Cursors.WaitCursor;
            try
            {
                string saved = AppServices.MemberImport.ExportErrorReport(new List<MemberImportPreviewRow>(_rows), path);
                Logger.Info("已导出党员导入错误报告：" + saved);
                _lblResult.Visible = true;
                _lblResult.ForeColor = Theme.TextMain;
                _lblResult.Text = "错误报告已导出：" + saved;
                OfferOpenExportedFile(saved, "党员导入错误报告");
            }
            catch (BusinessException ex)
            {
                AlertBox(ex.Message, "导出失败", MessageBoxIcon.Warning);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "导出党员导入错误报告失败");
                AlertBox("导出错误报告失败：" + ex.Message, "导出失败", MessageBoxIcon.Error);
            }
            finally
            {
                Cursor = Cursors.Default;
            }
        }

        private void CloseClick(object sender, EventArgs e)
        {
            DialogResult = DialogResult.Cancel;
            Close();
        }

        // ════════════════════════════════════════════════════════════
        // 通用小工具
        // ════════════════════════════════════════════════════════════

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

        private void OpenFileOrFolder(string path)
        {
            if (string.IsNullOrEmpty(path)) return;
            try
            {
                Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                Logger.Warn("打开文件失败：" + ex.Message);
                AlertBox("无法自动打开文件，请手动前往：\r\n" + path, "无法打开文件", MessageBoxIcon.Warning);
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
                    AlertBox("无法自动打开文件，请到导出目录手动打开：\r\n" + path, "无法打开文件", MessageBoxIcon.Warning);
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
                    AlertBox("无法打开导出目录，请手动前往：\r\n" + (folder ?? ""), "无法打开文件夹", MessageBoxIcon.Warning);
                }
            }
        }

        private void AlertBox(string message, string title, MessageBoxIcon icon)
        {
            MessageBox.Show(this, message, title, MessageBoxButtons.OK, icon);
        }
    }
}
