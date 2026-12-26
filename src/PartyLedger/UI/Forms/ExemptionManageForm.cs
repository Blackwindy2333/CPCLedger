using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Services;
using PartyLedger.Utils;

namespace PartyLedger.UI
{
    /// <summary>
    /// 考勤豁免区间管理对话框（640×420）。
    /// 指定党员（从党员列表进入）时只读显示该党员姓名；未指定时可在顶部下拉选择党员。
    /// 上方列出该党员已有的豁免区间，下方编辑起止月与原因：可新增、修改选中区间、删除选中区间。
    /// 所有写操作调用 AttendanceAnalysisService（ValidateExemption / InsertExemption / UpdateExemption / DeleteExemption）。
    /// </summary>
    public class ExemptionManageForm : Form
    {
        private readonly Member _fixedMember;
        private List<Member> _members = new List<Member>();
        private List<AttendanceExemption> _exemptions = new List<AttendanceExemption>();
        private AttendanceExemption _selected;
        private bool _loading;
        private bool _filling;

        // ── 顶部：党员 ─────────────────────────────────────────────
        private ComboBox _cboMember;
        private Label _lblMemberName;

        // ── 列表 ──────────────────────────────────────────────────
        private DataGridView _dgv;
        private Label _lblListTitle;

        // ── 编辑区 ────────────────────────────────────────────────
        private DateTimePicker _dtpStart;
        private DateTimePicker _dtpEnd;
        private CheckBox _chkLongTerm;
        private TextBox _txtReason;

        // ── 底部按钮 ──────────────────────────────────────────────
        private Button _btnAdd;
        private Button _btnUpdate;
        private Button _btnDelete;
        private Button _btnClose;

        /// <summary>本次对话框期间是否发生过新增/修改/删除（调用方据此决定是否刷新党员页）。</summary>
        public bool Changed { get; private set; }

        /// <summary>当前正在维护豁免区间的党员 Id（无党员时为 0）。</summary>
        public long MemberId
        {
            get
            {
                Member m = CurrentMember;
                return m != null ? m.Id : 0L;
            }
        }

        public ExemptionManageForm(Member member = null)
        {
            _fixedMember = member;
            Name = "ExemptionManageForm";
            _loading = true;
            Theme.ApplyDialogForm(this, "考勤豁免管理", 640, 420);
            BuildUi();
            LoadMembers();
            _loading = false;
            LoadExemptions(null);
            ResetEditor();
            UpdateCommandStates();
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
                RowCount = 4,
                BackColor = Theme.WindowBack,
                Padding = new Padding(12, 10, 12, 8)
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            // ── 顶部：党员 ────────────────────────────────────────
            var header = new FlowLayoutPanel
            {
                Name = "headerBar",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                Margin = new Padding(0, 0, 0, 4)
            };
            header.Controls.Add(new Label
            {
                Text = "党员：",
                AutoSize = true,
                Margin = new Padding(0, 8, 2, 3),
                UseMnemonic = false
            });
            _lblMemberName = new Label
            {
                Name = "lblMemberName",
                AutoSize = true,
                Font = new Font(Theme.BaseFont, FontStyle.Bold),
                ForeColor = Theme.Primary,
                Margin = new Padding(0, 8, 12, 3),
                UseMnemonic = false
            };
            _cboMember = new ComboBox
            {
                Name = "cboMember",
                DropDownStyle = ComboBoxStyle.DropDownList,
                Width = 220,
                DisplayMember = "Name",
                Margin = new Padding(0, 4, 12, 3)
            };
            _cboMember.SelectedIndexChanged += MemberChanged;
            header.Controls.Add(_lblMemberName);
            header.Controls.Add(_cboMember);
            var lblRule = new Label
            {
                Text = "考勤豁免区间内的会议不计入应到；起始月格式 yyyy-MM，勾选「长期」表示不设截止月。",
                AutoSize = true,
                ForeColor = Theme.TextMuted,
                Margin = new Padding(0, 8, 0, 3),
                UseMnemonic = false
            };
            header.Controls.Add(lblRule);
            root.Controls.Add(header, 0, 0);

            // ── 列表 ──────────────────────────────────────────────
            var listPanel = new Panel
            {
                Name = "listPanel",
                Dock = DockStyle.Fill,
                BackColor = Theme.CardBack,
                Padding = new Padding(8, 6, 8, 6),
                Margin = new Padding(0, 2, 0, 6)
            };
            _lblListTitle = new Label
            {
                Name = "lblListTitle",
                Text = "已设置的豁免区间",
                Dock = DockStyle.Top,
                Height = 24,
                Font = new Font(Theme.BaseFont, FontStyle.Bold),
                ForeColor = Theme.TextMain,
                TextAlign = ContentAlignment.MiddleLeft
            };
            _dgv = new DataGridView
            {
                Name = "dgvExemptions",
                Dock = DockStyle.Fill,
                AutoGenerateColumns = false,
                AllowUserToResizeRows = false,
                MultiSelect = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                Margin = new Padding(0)
            };
            Theme.StyleGrid(_dgv);
            _dgv.Columns.Add(Theme.FixedTextCol("StartMonth", "起始月", 96, DataGridViewContentAlignment.MiddleCenter));
            _dgv.Columns.Add(Theme.FixedTextCol("EndMonth", "截止月", 96, DataGridViewContentAlignment.MiddleCenter));
            _dgv.Columns.Add(Theme.TextCol("Reason", "豁免原因", 100F));
            _dgv.SelectionChanged += GridSelectionChanged;
            _dgv.CellFormatting += GridCellFormatting;
            _dgv.DataError += delegate { };
            listPanel.Controls.Add(_dgv);
            listPanel.Controls.Add(_lblListTitle);
            root.Controls.Add(listPanel, 0, 1);

            // ── 编辑区 ────────────────────────────────────────────
            var editor = new TableLayoutPanel
            {
                Name = "editorPanel",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 2,
                BackColor = Theme.CardBack,
                Padding = new Padding(8, 6, 8, 6),
                Margin = new Padding(0, 0, 0, 4)
            };
            editor.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            editor.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            editor.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var monthBar = new FlowLayoutPanel
            {
                Name = "monthBar",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                Margin = new Padding(0, 0, 0, 2)
            };
            monthBar.Controls.Add(new Label
            {
                Text = "起始月：",
                AutoSize = true,
                Margin = new Padding(0, 8, 2, 3),
                UseMnemonic = false
            });
            _dtpStart = new DateTimePicker
            {
                Name = "dtpStart",
                Format = DateTimePickerFormat.Custom,
                CustomFormat = "yyyy-MM",
                ShowUpDown = true,
                Width = 104,
                Value = DateTime.Today,
                Margin = new Padding(0, 4, 14, 3)
            };
            monthBar.Controls.Add(_dtpStart);
            monthBar.Controls.Add(new Label
            {
                Text = "截止月：",
                AutoSize = true,
                Margin = new Padding(0, 8, 2, 3),
                UseMnemonic = false
            });
            _dtpEnd = new DateTimePicker
            {
                Name = "dtpEnd",
                Format = DateTimePickerFormat.Custom,
                CustomFormat = "yyyy-MM",
                ShowUpDown = true,
                Width = 104,
                Value = DateTime.Today.AddMonths(1),
                Margin = new Padding(0, 4, 6, 3)
            };
            monthBar.Controls.Add(_dtpEnd);
            _chkLongTerm = new CheckBox
            {
                Name = "chkLongTerm",
                Text = "长期（不设截止月）",
                AutoSize = true,
                Margin = new Padding(0, 7, 0, 3),
                UseMnemonic = false
            };
            _chkLongTerm.CheckedChanged += LongTermChanged;
            monthBar.Controls.Add(_chkLongTerm);
            editor.Controls.Add(monthBar, 0, 0);

            var reasonBar = new TableLayoutPanel
            {
                Name = "reasonBar",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(0, 2, 0, 0)
            };
            reasonBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            reasonBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            reasonBar.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            reasonBar.Controls.Add(new Label
            {
                Text = "豁免原因：",
                AutoSize = true,
                Margin = new Padding(0, 8, 2, 3),
                UseMnemonic = false
            }, 0, 0);
            _txtReason = new TextBox
            {
                Name = "txtReason",
                Dock = DockStyle.Fill,
                MaxLength = 200,
                Margin = new Padding(2, 5, 0, 5)
            };
            reasonBar.Controls.Add(_txtReason, 1, 0);
            editor.Controls.Add(reasonBar, 0, 1);
            root.Controls.Add(editor, 0, 2);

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
            _btnDelete = Theme.MakeButton("删除选中", DeleteClick);
            _btnDelete.Name = "btnDelete";
            _btnUpdate = Theme.MakeButton("保存修改", UpdateClick);
            _btnUpdate.Name = "btnUpdate";
            _btnAdd = Theme.MakeButton("新增豁免", AddClick, true);
            _btnAdd.Name = "btnAdd";
            footer.Controls.Add(_btnClose);
            footer.Controls.Add(_btnDelete);
            footer.Controls.Add(_btnUpdate);
            footer.Controls.Add(_btnAdd);
            root.Controls.Add(footer, 0, 3);

            Controls.Add(root);
            CancelButton = _btnClose;
        }

        // ════════════════════════════════════════════════════════════
        // 数据加载
        // ════════════════════════════════════════════════════════════

        private void LoadMembers()
        {
            List<Member> list;
            try
            {
                list = AppServices.Members.GetAll(null, "All");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载党员列表失败（考勤豁免）");
                list = new List<Member>();
                AlertBox("加载党员列表失败：" + ex.Message, "考勤豁免管理", MessageBoxIcon.Warning);
            }
            if (list == null) list = new List<Member>();
            _members = list;

            if (_fixedMember != null)
            {
                _cboMember.Visible = false;
                _lblMemberName.Visible = true;
                _lblMemberName.Text = string.IsNullOrWhiteSpace(_fixedMember.Name) ? "（未命名党员）" : _fixedMember.Name;
            }
            else
            {
                _lblMemberName.Visible = false;
                _cboMember.Visible = true;
                _cboMember.Items.Clear();
                foreach (Member m in _members) _cboMember.Items.Add(m);
                if (_cboMember.Items.Count > 0)
                {
                    _cboMember.SelectedIndex = 0;
                }
                else
                {
                    _cboMember.SelectedIndex = -1;
                    _lblMemberName.Visible = true;
                    _lblMemberName.Text = "（暂无党员档案）";
                }
            }
        }

        private Member CurrentMember
        {
            get
            {
                if (_fixedMember != null) return _fixedMember;
                return _cboMember != null ? _cboMember.SelectedItem as Member : null;
            }
        }

        private void MemberChanged(object sender, EventArgs e)
        {
            if (_loading) return;
            LoadExemptions(null);
            ResetEditor();
            UpdateCommandStates();
        }

        private void LoadExemptions(long? selectId)
        {
            Member m = CurrentMember;
            _exemptions = new List<AttendanceExemption>();
            if (m != null)
            {
                try
                {
                    List<AttendanceExemption> loaded = AppServices.Attendance.GetExemptions(m.Id);
                    if (loaded != null) _exemptions = loaded;
                }
                catch (Exception ex)
                {
                    Logger.Error(ex, "加载考勤豁免区间失败");
                    AlertBox("加载考勤豁免区间失败：" + ex.Message, "考勤豁免管理", MessageBoxIcon.Warning);
                }
            }

            _filling = true;
            try
            {
                _dgv.Rows.Clear();
                foreach (AttendanceExemption item in _exemptions)
                {
                    if (item == null) continue;
                    int idx = _dgv.Rows.Add(new object[]
                    {
                        item.StartMonth ?? "",
                        string.IsNullOrEmpty(item.EndMonth) ? "长期" : item.EndMonth,
                        item.Reason ?? ""
                    });
                    _dgv.Rows[idx].Tag = item;
                }
                _dgv.ClearSelection();
                _dgv.CurrentCell = null;
                if (selectId.HasValue)
                {
                    foreach (DataGridViewRow row in _dgv.Rows)
                    {
                        var e = row.Tag as AttendanceExemption;
                        if (e != null && e.Id == selectId.Value)
                        {
                            row.Selected = true;
                            _dgv.CurrentCell = row.Cells[0];
                            break;
                        }
                    }
                }
            }
            finally
            {
                _filling = false;
            }

            _selected = null;
            DataGridViewRow sel = _dgv.SelectedRows.Count > 0 ? _dgv.SelectedRows[0] : null;
            if (sel != null) _selected = sel.Tag as AttendanceExemption;

            _lblListTitle.Text = m != null
                ? string.Format(CultureInfo.InvariantCulture, "已设置的豁免区间（{0} 条）—— 选中一行可在下方修改或删除", _dgv.Rows.Count)
                : "已设置的豁免区间";
            UpdateCommandStates();
        }

        // ════════════════════════════════════════════════════════════
        // 表格 / 编辑区事件
        // ════════════════════════════════════════════════════════════

        private void GridSelectionChanged(object sender, EventArgs e)
        {
            if (_filling) return;
            DataGridViewRow row = _dgv.SelectedRows.Count > 0 ? _dgv.SelectedRows[0] : null;
            AttendanceExemption ex = row != null ? row.Tag as AttendanceExemption : null;
            _selected = ex;
            if (ex != null) FillEditor(ex);
            UpdateCommandStates();
        }

        private void GridCellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (_dgv == null || e.RowIndex < 0 || e.RowIndex >= _dgv.Rows.Count) return;
            Theme.ResetGridColors(e);
            AttendanceExemption ex = _dgv.Rows[e.RowIndex].Tag as AttendanceExemption;
            if (ex == null) return;
            if (e.ColumnIndex == 1)
            {
                if (string.IsNullOrEmpty(ex.EndMonth))
                {
                    e.CellStyle.ForeColor = Theme.Primary;
                    e.CellStyle.SelectionForeColor = Theme.Primary;
                }
            }
            if (e.ColumnIndex == 0 || e.ColumnIndex == 1)
            {
                e.CellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            }
        }

        private void LongTermChanged(object sender, EventArgs e)
        {
            if (_dtpEnd != null) _dtpEnd.Enabled = _chkLongTerm.Checked ? false : (_dtpStart != null && _dtpStart.Enabled);
        }

        private static DateTime ParseMonthOrDefault(string ym, DateTime fallback)
        {
            string s = AttendanceAnalysisService.NormalizeMonthText(ym);
            if (s.Length == 0) return fallback;
            DateTime d;
            if (DateTime.TryParseExact(s + "-01", "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out d))
                return d;
            return fallback;
        }

        private void FillEditor(AttendanceExemption ex)
        {
            if (ex == null) return;
            DateTime start = ParseMonthOrDefault(ex.StartMonth, DateTime.Today);
            _dtpStart.Value = start;
            _chkLongTerm.Checked = string.IsNullOrEmpty(ex.EndMonth);
            if (!string.IsNullOrEmpty(ex.EndMonth))
            {
                DateTime end = ParseMonthOrDefault(ex.EndMonth, start);
                _dtpEnd.Value = end;
            }
            _dtpEnd.Enabled = !_chkLongTerm.Checked;
            _txtReason.Text = ex.Reason ?? "";
        }

        /// <summary>清空选中并把编辑区重置为默认值（起月=当月、止月=次月、不勾选长期、原因留空）。</summary>
        private void ResetEditor()
        {
            _selected = null;
            _filling = true;
            try
            {
                _dgv.ClearSelection();
                _dgv.CurrentCell = null;
            }
            catch { /* 无行时忽略 */ }
            finally { _filling = false; }

            DateTime today = DateTime.Today;
            _dtpStart.Value = new DateTime(today.Year, today.Month, 1);
            _chkLongTerm.Checked = false;
            _dtpEnd.Value = new DateTime(today.Year, today.Month, 1).AddMonths(1);
            _dtpEnd.Enabled = true;
            _txtReason.Text = "";
            UpdateCommandStates();
        }

        private void UpdateCommandStates()
        {
            if (_btnAdd == null) return;
            Member m = CurrentMember;
            bool hasMember = m != null;
            _dtpStart.Enabled = hasMember;
            _txtReason.Enabled = hasMember;
            _dtpEnd.Enabled = hasMember && !_chkLongTerm.Checked;
            _btnAdd.Enabled = hasMember;
            bool hasSel = hasMember && _selected != null && _selected.Id > 0;
            _btnUpdate.Enabled = hasSel;
            _btnDelete.Enabled = hasSel;
        }

        // ════════════════════════════════════════════════════════════
        // 业务动作
        // ════════════════════════════════════════════════════════════

        private AttendanceExemption BuildCandidate(AttendanceExemption source)
        {
            var e = new AttendanceExemption
            {
                Id = source != null ? source.Id : 0L,
                MemberId = source != null && source.MemberId > 0 ? source.MemberId : (CurrentMember != null ? CurrentMember.Id : 0L),
                CreatedAt = source != null ? source.CreatedAt : null,
                StartMonth = DateHelper.ToMonthDb(_dtpStart.Value),
                EndMonth = _chkLongTerm.Checked ? null : DateHelper.ToMonthDb(_dtpEnd.Value),
                Reason = (_txtReason.Text ?? "").Trim()
            };
            return e;
        }

        private bool ValidateCandidate(AttendanceExemption candidate)
        {
            List<string> errors;
            try
            {
                AppServices.Attendance.ValidateExemption(candidate, out errors);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "校验考勤豁免区间失败");
                AlertBox("校验豁免区间时出错：" + ex.Message, "考勤豁免管理", MessageBoxIcon.Warning);
                return false;
            }
            if (errors != null && errors.Count > 0)
            {
                AlertBox("请修正以下问题：\r\n\r\n• " + string.Join("\r\n• ", errors.ToArray()), "无法保存", MessageBoxIcon.Warning);
                if (string.IsNullOrWhiteSpace(_txtReason.Text) && _txtReason.CanFocus) _txtReason.Focus();
                return false;
            }
            return true;
        }

        private void AddClick(object sender, EventArgs e)
        {
            Member m = CurrentMember;
            if (m == null)
            {
                AlertBox("请先选择党员。", "考勤豁免管理", MessageBoxIcon.Warning);
                return;
            }
            AttendanceExemption candidate = BuildCandidate(null);
            if (!ValidateCandidate(candidate)) return;

            Cursor = Cursors.WaitCursor;
            try
            {
                long id = AppServices.Attendance.InsertExemption(candidate);
                Changed = true;
                LoadExemptions(id);
                if (_selected == null || _selected.Id != id) LoadExemptions(id);
                ShowInfo("豁免区间已添加。");
            }
            catch (BusinessException ex)
            {
                AlertBox(ex.Message, "新增失败", MessageBoxIcon.Warning);
                LoadExemptions(null);
                ResetEditor();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "新增考勤豁免区间失败");
                AlertBox("新增豁免区间失败：" + ex.Message, "新增失败", MessageBoxIcon.Error);
            }
            finally
            {
                Cursor = Cursors.Default;
                UpdateCommandStates();
            }
        }

        private void UpdateClick(object sender, EventArgs e)
        {
            if (_selected == null || _selected.Id <= 0)
            {
                AlertBox("请先在列表中选中要修改的豁免区间。", "考勤豁免管理", MessageBoxIcon.Warning);
                return;
            }
            AttendanceExemption candidate = BuildCandidate(_selected);
            if (!ValidateCandidate(candidate)) return;

            long id = _selected.Id;
            Cursor = Cursors.WaitCursor;
            try
            {
                AppServices.Attendance.UpdateExemption(candidate);
                Changed = true;
                LoadExemptions(id);
                ShowInfo("豁免区间已保存修改。");
            }
            catch (BusinessException ex)
            {
                AlertBox(ex.Message, "保存失败", MessageBoxIcon.Warning);
                LoadExemptions(id);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "修改考勤豁免区间失败");
                AlertBox("保存修改失败：" + ex.Message, "保存失败", MessageBoxIcon.Error);
            }
            finally
            {
                Cursor = Cursors.Default;
                UpdateCommandStates();
            }
        }

        private void DeleteClick(object sender, EventArgs e)
        {
            if (_selected == null || _selected.Id <= 0)
            {
                AlertBox("请先在列表中选中要删除的豁免区间。", "考勤豁免管理", MessageBoxIcon.Warning);
                return;
            }
            AttendanceExemption target = _selected;
            string endText = string.IsNullOrEmpty(target.EndMonth) ? "长期" : target.EndMonth;
            DialogResult r = MessageBox.Show(this,
                "确定要删除选中的考勤豁免区间吗？\r\n\r\n起始月：" + (target.StartMonth ?? "") + "\r\n截止月：" + endText + "\r\n原因：" + (target.Reason ?? "") + "\r\n\r\n删除后不可恢复。",
                "确认删除", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (r != DialogResult.Yes) return;

            Cursor = Cursors.WaitCursor;
            try
            {
                AppServices.Attendance.DeleteExemption(target.Id);
                Changed = true;
                LoadExemptions(null);
                ResetEditor();
                ShowInfo("豁免区间已删除。");
            }
            catch (BusinessException ex)
            {
                AlertBox(ex.Message, "删除失败", MessageBoxIcon.Warning);
                LoadExemptions(null);
                ResetEditor();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "删除考勤豁免区间失败");
                AlertBox("删除豁免区间失败：" + ex.Message, "删除失败", MessageBoxIcon.Error);
            }
            finally
            {
                Cursor = Cursors.Default;
                UpdateCommandStates();
            }
        }

        private void CloseClick(object sender, EventArgs e)
        {
            DialogResult = DialogResult.Cancel;
            Close();
        }

        private void AlertBox(string message, string title, MessageBoxIcon icon)
        {
            MessageBox.Show(this, message, title, MessageBoxButtons.OK, icon);
        }

        private void ShowInfo(string message)
        {
            MessageBox.Show(this, message, "考勤豁免管理", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }
}
