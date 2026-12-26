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
    /// 新增 / 编辑党员档案对话框（680×520）。10 个业务字段全部可编辑：
    /// 姓名*、身份证号*、联系电话、工作单位、行政职务、单位地址、入党时间、进入本支部日期、转出本支部日期、备注。
    /// 三个日期均为「CheckBox + DateTimePicker」可空组合，未勾选表示留空（转出日期留空表示在册）。
    /// 保存前调用 MemberService.Validate：errors 阻断并提示；warnings 需 YesNo 确认；通过后调用 MemberService.Save。
    /// </summary>
    public class MemberEditForm : Form
    {
        private readonly Member _existing;
        private readonly bool _isEdit;

        private TextBox _txtName;
        private TextBox _txtIdCard;
        private TextBox _txtPhone;
        private TextBox _txtWorkUnit;
        private TextBox _txtAdminDuty;
        private TextBox _txtWorkUnitAddress;
        private TextBox _txtRemark;

        private CheckBox _chkJoinDate;
        private CheckBox _chkJoinBranchDate;
        private CheckBox _chkLeaveBranchDate;
        private DateTimePicker _dtpJoinDate;
        private DateTimePicker _dtpJoinBranchDate;
        private DateTimePicker _dtpLeaveBranchDate;

        private Button _btnSave;
        private Button _btnCancel;
        private TableLayoutPanel _body;

        /// <summary>保存成功后的党员 Id；未保存时为 0。</summary>
        public long SavedMemberId { get; private set; }

        /// <summary>保存成功后的党员档案（优先为服务层重新读取的数据）；未保存或取消时为 null。</summary>
        public Member Result { get; private set; }

        /// <summary>是否已成功保存。</summary>
        public bool Saved { get; private set; }

        /// <summary>新增或编辑党员。existing 为 null 表示新增；existing.Id &gt; 0 表示编辑。</summary>
        public MemberEditForm(Member existing = null)
        {
            _existing = existing;
            _isEdit = existing != null && existing.Id > 0;

            Name = "MemberEditForm";
            Theme.ApplyDialogForm(this, _isEdit ? "编辑党员" : "新增党员", 680, 520);
            BuildUi();
            LoadValues();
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
                RowCount = 2,
                BackColor = Theme.WindowBack,
                Padding = new Padding(14, 12, 14, 10)
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _body = new TableLayoutPanel
            {
                Name = "formLayout",
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 3,
                RowCount = 0,
                BackColor = Theme.CardBack,
                Padding = new Padding(10, 8, 10, 8),
                Margin = new Padding(0)
            };
            _body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 124F));
            _body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            _body.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            // 1. 姓名 *
            _txtName = MakeTextBox("txtName", 50);
            AddRow("姓名", true, _txtName, "必填，不超过 50 个字");

            // 2. 身份证号 *
            _txtIdCard = MakeTextBox("txtIdCard", 30);
            AddRow("身份证号", true, _txtIdCard, "必填，全库唯一（末位 x 不区分大小写）");

            // 3. 联系电话
            _txtPhone = MakeTextBox("txtPhone", 30);
            AddRow("联系电话", false, _txtPhone, "选填");

            // 4. 工作单位
            _txtWorkUnit = MakeTextBox("txtWorkUnit", 100);
            AddRow("工作单位", false, _txtWorkUnit, "");

            // 5. 行政职务
            _txtAdminDuty = MakeTextBox("txtAdminDuty", 50);
            AddRow("行政职务", false, _txtAdminDuty, "");

            // 6. 单位地址
            _txtWorkUnitAddress = MakeTextBox("txtWorkUnitAddress", 200);
            AddRow("单位地址", false, _txtWorkUnitAddress, "");

            // 7. 入党时间（可空）
            _chkJoinDate = MakeDateCheck("chkJoinDate");
            _dtpJoinDate = MakeDatePicker("dtpJoinDate");
            _chkJoinDate.CheckedChanged += DateCheckChanged;
            AddRow("入党时间", false, MakeDatePanel(_chkJoinDate, _dtpJoinDate), "选填，不勾选表示留空");

            // 8. 进入本支部日期（可空）
            _chkJoinBranchDate = MakeDateCheck("chkJoinBranchDate");
            _dtpJoinBranchDate = MakeDatePicker("dtpJoinBranchDate");
            _chkJoinBranchDate.CheckedChanged += DateCheckChanged;
            AddRow("进入本支部日期", false, MakeDatePanel(_chkJoinBranchDate, _dtpJoinBranchDate), "选填，不勾选表示留空");

            // 9. 转出本支部日期（可空；留空表示在册）
            _chkLeaveBranchDate = MakeDateCheck("chkLeaveBranchDate");
            _dtpLeaveBranchDate = MakeDatePicker("dtpLeaveBranchDate");
            _chkLeaveBranchDate.CheckedChanged += DateCheckChanged;
            AddRow("转出本支部日期", false, MakeDatePanel(_chkLeaveBranchDate, _dtpLeaveBranchDate), "留空表示在册");

            // 10. 备注（多行）
            _txtRemark = new TextBox
            {
                Name = "txtRemark",
                Multiline = true,
                AcceptsReturn = true,
                ScrollBars = ScrollBars.Vertical,
                Height = 84,
                Dock = DockStyle.Fill,
                Margin = new Padding(4, 5, 8, 5),
                MaxLength = 1000
            };
            AddRow("备注", false, _txtRemark, "");

            root.Controls.Add(_body, 0, 0);

            // 底部按钮区
            var footer = new TableLayoutPanel
            {
                Name = "footerLayout",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(0, 8, 0, 0)
            };
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var lblTip = new Label
            {
                Text = "带红色 * 的为必填项；三个日期不勾选表示留空（转出日期留空表示在册）。",
                AutoSize = true,
                ForeColor = Theme.TextMuted,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(2, 8, 8, 3)
            };
            footer.Controls.Add(lblTip, 0, 0);

            var buttons = new FlowLayoutPanel
            {
                FlowDirection = FlowDirection.RightToLeft,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = false,
                Margin = new Padding(0),
                Anchor = AnchorStyles.Right
            };
            _btnCancel = Theme.MakeButton("取消");
            _btnCancel.Name = "btnCancel";
            _btnCancel.DialogResult = DialogResult.Cancel;
            _btnSave = Theme.MakeButton("保存", SaveClick, true);
            _btnSave.Name = "btnSave";
            _btnSave.MinimumSize = new Size(92, 31);
            buttons.Controls.Add(_btnCancel);
            buttons.Controls.Add(_btnSave);
            footer.Controls.Add(buttons, 1, 0);

            root.Controls.Add(footer, 0, 1);
            Controls.Add(root);

            AcceptButton = _btnSave;
            CancelButton = _btnCancel;
        }

        private static TextBox MakeTextBox(string name, int maxLength)
        {
            return new TextBox
            {
                Name = name,
                MaxLength = maxLength,
                Dock = DockStyle.Fill,
                Margin = new Padding(4, 5, 8, 5)
            };
        }

        private static CheckBox MakeDateCheck(string name)
        {
            return new CheckBox
            {
                Name = name,
                Text = "填写",
                AutoSize = true,
                Margin = new Padding(0, 5, 4, 0),
                UseMnemonic = false
            };
        }

        private static DateTimePicker MakeDatePicker(string name)
        {
            return new DateTimePicker
            {
                Name = name,
                Format = DateTimePickerFormat.Custom,
                CustomFormat = "yyyy-MM-dd",
                Width = 140,
                Margin = new Padding(0, 2, 0, 0),
                Value = DateTime.Today
            };
        }

        private static FlowLayoutPanel MakeDatePanel(CheckBox chk, DateTimePicker dtp)
        {
            var panel = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = false,
                FlowDirection = FlowDirection.LeftToRight,
                Margin = new Padding(2, 3, 4, 2),
                Dock = DockStyle.Fill
            };
            panel.Controls.Add(chk);
            panel.Controls.Add(dtp);
            return panel;
        }

        private static FlowLayoutPanel MakeFieldLabel(string text, bool required)
        {
            var panel = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = false,
                FlowDirection = FlowDirection.LeftToRight,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(2, 8, 2, 3)
            };
            panel.Controls.Add(new Label
            {
                Text = text,
                AutoSize = true,
                ForeColor = Theme.TextMain,
                UseMnemonic = false,
                Margin = new Padding(0)
            });
            if (required)
            {
                panel.Controls.Add(new Label
                {
                    Text = " *",
                    AutoSize = true,
                    ForeColor = Theme.AlertFg,
                    Font = new Font(Theme.BaseFont, FontStyle.Bold),
                    UseMnemonic = false,
                    Margin = new Padding(0)
                });
            }
            return panel;
        }

        /// <summary>在表单中追加一行：标签 | 输入控件 | 提示文字。返回该行行号。</summary>
        private int AddRow(string labelText, bool required, Control input, string hint)
        {
            int row = _body.RowCount;
            _body.RowCount = row + 1;
            _body.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var lbl = MakeFieldLabel(labelText, required);
            _body.Controls.Add(lbl, 0, row);

            input.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            _body.Controls.Add(input, 1, row);

            var hintLabel = new Label
            {
                Text = hint ?? "",
                AutoSize = true,
                ForeColor = Theme.TextMuted,
                UseMnemonic = false,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 9, 2, 3),
                Visible = !string.IsNullOrEmpty(hint)
            };
            _body.Controls.Add(hintLabel, 2, row);
            return row;
        }

        // ════════════════════════════════════════════════════════════
        // 数据绑定
        // ════════════════════════════════════════════════════════════

        private void LoadValues()
        {
            if (_existing == null) return;
            _txtName.Text = _existing.Name ?? "";
            _txtIdCard.Text = _existing.IdCard ?? "";
            _txtPhone.Text = _existing.Phone ?? "";
            _txtWorkUnit.Text = _existing.WorkUnit ?? "";
            _txtAdminDuty.Text = _existing.AdminDuty ?? "";
            _txtWorkUnitAddress.Text = _existing.WorkUnitAddress ?? "";
            _txtRemark.Text = _existing.Remark ?? "";
            SetDateValue(_chkJoinDate, _dtpJoinDate, _existing.JoinDate);
            SetDateValue(_chkJoinBranchDate, _dtpJoinBranchDate, _existing.JoinBranchDate);
            SetDateValue(_chkLeaveBranchDate, _dtpLeaveBranchDate, _existing.LeaveBranchDate);
        }

        private static void SetDateValue(CheckBox chk, DateTimePicker dtp, DateTime? value)
        {
            if (value.HasValue)
            {
                DateTime d = value.Value.Date;
                if (d.Year >= 1753 && d.Year <= 9998) dtp.Value = d;
            }
            chk.Checked = value.HasValue;
            dtp.Enabled = value.HasValue;
        }

        private void DateCheckChanged(object sender, EventArgs e)
        {
            var chk = sender as CheckBox;
            if (chk == null) return;
            if (chk == _chkJoinDate && _dtpJoinDate != null) _dtpJoinDate.Enabled = chk.Checked;
            else if (chk == _chkJoinBranchDate && _dtpJoinBranchDate != null) _dtpJoinBranchDate.Enabled = chk.Checked;
            else if (chk == _chkLeaveBranchDate && _dtpLeaveBranchDate != null) _dtpLeaveBranchDate.Enabled = chk.Checked;
        }

        /// <summary>从界面控件组装候选党员对象（不修改 _existing）。</summary>
        private Member BuildCandidate()
        {
            var m = new Member();
            if (_existing != null)
            {
                m.Id = _existing.Id;
                m.CreatedAt = _existing.CreatedAt;
                m.UpdatedAt = _existing.UpdatedAt;
                m.CurrentMonthDuesStatus = _existing.CurrentMonthDuesStatus;
            }
            m.Name = (_txtName.Text ?? "").Trim();
            m.IdCard = (_txtIdCard.Text ?? "").Trim();
            m.Phone = (_txtPhone.Text ?? "").Trim();
            m.WorkUnit = (_txtWorkUnit.Text ?? "").Trim();
            m.AdminDuty = (_txtAdminDuty.Text ?? "").Trim();
            m.WorkUnitAddress = (_txtWorkUnitAddress.Text ?? "").Trim();
            m.Remark = (_txtRemark.Text ?? "").Trim();
            m.JoinDate = ReadDate(_chkJoinDate, _dtpJoinDate);
            m.JoinBranchDate = ReadDate(_chkJoinBranchDate, _dtpJoinBranchDate);
            m.LeaveBranchDate = ReadDate(_chkLeaveBranchDate, _dtpLeaveBranchDate);
            return m;
        }

        private static DateTime? ReadDate(CheckBox chk, DateTimePicker dtp)
        {
            if (chk == null || dtp == null || !chk.Checked) return null;
            return dtp.Value.Date;
        }

        // ════════════════════════════════════════════════════════════
        // 保存 / 校验
        // ════════════════════════════════════════════════════════════

        private void SaveClick(object sender, EventArgs e)
        {
            Member candidate = BuildCandidate();

            List<string> errors;
            List<string> warnings;
            try
            {
                AppServices.Members.Validate(candidate, out errors, out warnings);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "校验党员档案失败");
                AlertBox("校验党员信息时出错：" + ex.Message, "保存失败", MessageBoxIcon.Error);
                return;
            }
            if (errors == null) errors = new List<string>();
            if (warnings == null) warnings = new List<string>();

            if (errors.Count > 0)
            {
                AlertBox("请修正以下问题后再保存：\r\n\r\n• " + string.Join("\r\n• ", errors.ToArray()), "无法保存", MessageBoxIcon.Warning);
                FocusAfterErrors(errors);
                return;
            }

            if (warnings.Count > 0)
            {
                DialogResult confirm = MessageBox.Show(this,
                    "保存前请确认以下提示：\r\n\r\n• " + string.Join("\r\n• ", warnings.ToArray()) + "\r\n\r\n是否仍要保存？",
                    "请确认", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
                if (confirm != DialogResult.Yes) return;
            }

            if (_btnSave != null) _btnSave.Enabled = false;
            Cursor = Cursors.WaitCursor;
            try
            {
                long id = AppServices.Members.Save(candidate);
                if (id <= 0) id = candidate.Id;
                SavedMemberId = id;

                Member saved = null;
                if (id > 0)
                {
                    try { saved = AppServices.Members.GetById(id); }
                    catch (Exception ex) { Logger.Warn("保存后重新读取党员档案失败：" + ex.Message); }
                }
                if (saved == null) saved = candidate;
                if (saved.Id <= 0) saved.Id = id;
                Result = saved;
                Saved = true;
                DialogResult = DialogResult.OK;
                Close();
            }
            catch (BusinessException ex)
            {
                if (IsDisposed) return;
                AlertBox(ex.Message, "保存失败", MessageBoxIcon.Warning);
                if (!string.IsNullOrEmpty(ex.Message) && ex.Message.IndexOf("身份证", StringComparison.Ordinal) >= 0)
                {
                    FocusAndSelect(_txtIdCard);
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "保存党员档案失败");
                if (!IsDisposed) AlertBox("保存失败：" + ex.Message, "保存失败", MessageBoxIcon.Error);
            }
            finally
            {
                Cursor = Cursors.Default;
                if (_btnSave != null && !IsDisposed) _btnSave.Enabled = true;
            }
        }

        private void FocusAfterErrors(List<string> errors)
        {
            string all = string.Join("\n", errors.ToArray());
            if (all.IndexOf("姓名", StringComparison.Ordinal) >= 0)
            {
                FocusAndSelect(_txtName);
                return;
            }
            if (all.IndexOf("身份证", StringComparison.Ordinal) >= 0)
            {
                FocusAndSelect(_txtIdCard);
                return;
            }
            FocusAndSelect(_txtName);
        }

        private static void FocusAndSelect(TextBox box)
        {
            if (box == null) return;
            try
            {
                box.Focus();
                box.SelectAll();
            }
            catch { /* 焦点设置失败不影响主流程 */ }
        }

        private void AlertBox(string message, string title, MessageBoxIcon icon)
        {
            MessageBox.Show(this, message, title, MessageBoxButtons.OK, icon);
        }
    }
}
