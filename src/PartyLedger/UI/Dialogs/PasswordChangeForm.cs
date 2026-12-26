using System;
using System.Drawing;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Services;

namespace PartyLedger.UI
{
    /// <summary>设置、修改或关闭启动密码。</summary>
    public class PasswordChangeForm : Form
    {
        private readonly PasswordService _passwordService;
        private readonly Label _lblOld;
        private readonly TextBox _txtOld;
        private readonly Label _lblNew;
        private readonly TextBox _txtNew;
        private readonly Label _lblConfirm;
        private readonly TextBox _txtConfirm;
        private readonly Button _btnSave;
        private readonly Button _btnDisable;
        private readonly Label _lblStatus;

        public bool Changed { get; private set; }

        public PasswordChangeForm(PasswordService passwordService)
        {
            if (passwordService == null) throw new ArgumentNullException("passwordService");
            _passwordService = passwordService;
            Theme.ApplyDialogForm(this, "启动密码", 460, 300);
            KeyPreview = true;

            _lblOld = new Label { Text = "原密码：", AutoSize = true, Location = new Point(28, 26) };
            _txtOld = new TextBox { Location = new Point(108, 23), Width = 310, PasswordChar = '●', UseSystemPasswordChar = true };
            _lblNew = new Label { Text = "新密码：", AutoSize = true, Location = new Point(28, 64) };
            _txtNew = new TextBox { Location = new Point(108, 61), Width = 310, PasswordChar = '●', UseSystemPasswordChar = true };
            _lblConfirm = new Label { Text = "确认新密码：", AutoSize = true, Location = new Point(28, 102) };
            _txtConfirm = new TextBox { Location = new Point(108, 99), Width = 310, PasswordChar = '●', UseSystemPasswordChar = true };
            _lblStatus = new Label { Text = "", ForeColor = Theme.TextMuted, AutoSize = true, Location = new Point(108, 132) };
            _btnSave = Theme.MakeButton("保存新密码", BtnSave_Click, true);
            _btnSave.Location = new Point(180, 194);
            _btnDisable = Theme.MakeButton("关闭启动密码", BtnDisable_Click);
            _btnDisable.Location = new Point(280, 194);
            var btnClose = Theme.MakeButton("取消", delegate { DialogResult = DialogResult.Cancel; Close(); });
            btnClose.Location = new Point(376, 194);
            btnClose.Size = new Size(62, 30);
            Controls.AddRange(new Control[] { _lblOld, _txtOld, _lblNew, _txtNew, _lblConfirm, _txtConfirm, _lblStatus, _btnSave, _btnDisable, btnClose });
            AcceptButton = _btnSave;
            CancelButton = btnClose;

            bool enabled = false;
            try { enabled = _passwordService.IsEnabled; }
            catch (Exception ex) { Logger.Error(ex, "读取启动密码状态失败"); }
            _lblOld.Visible = enabled;
            _txtOld.Visible = enabled;
            _btnDisable.Visible = enabled;
            if (enabled)
            {
                Text = "修改或关闭启动密码";
                _lblStatus.Text = "当前状态：已启用启动密码（修改前须验证原密码）";
                _btnSave.Left = 76;
                _btnDisable.Left = 180;
                btnClose.Left = 290;
            }
            else
            {
                Text = "启用启动密码";
                _lblStatus.Text = "当前状态：未启用启动密码（密码长度 4～32 个字符）";
                _btnSave.Text = "启用启动密码";
                _btnSave.Left = 180;
                btnClose.Left = 280;
            }
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            if (_passwordService.IsEnabled && _txtOld.Text.Length == 0)
            {
                MessageBox.Show(this, "请输入原密码。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _txtOld.Focus();
                return;
            }
            if (_txtNew.Text.Length < 4 || _txtNew.Text.Length > 32)
            {
                MessageBox.Show(this, "新密码长度须为 4～32 个字符。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _txtNew.Focus();
                return;
            }
            if (_txtNew.Text != _txtConfirm.Text)
            {
                MessageBox.Show(this, "两次输入的新密码不一致，请重新输入。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _txtConfirm.Focus();
                _txtConfirm.SelectAll();
                return;
            }
            try
            {
                _passwordService.EnableOrChangePassword(_passwordService.IsEnabled ? _txtOld.Text : "", _txtNew.Text);
                Changed = true;
                Logger.Info(_passwordService.IsEnabled ? "启动密码已设置/修改" : "启动密码已设置");
                MessageBox.Show(this, "启动密码已保存，下次启动生效。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                DialogResult = DialogResult.OK;
                Close();
            }
            catch (BusinessException ex)
            {
                MessageBox.Show(this, ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "保存启动密码失败");
                MessageBox.Show(this, "保存启动密码失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnDisable_Click(object sender, EventArgs e)
        {
            if (!_passwordService.IsEnabled) return;
            if (_txtOld.Text.Length == 0)
            {
                MessageBox.Show(this, "关闭启动密码需要先输入原密码。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _txtOld.Focus();
                return;
            }
            if (MessageBox.Show(this, "确定要关闭启动密码吗？关闭后启动软件不再验证密码。", "确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            try
            {
                _passwordService.DisablePassword(_txtOld.Text);
                Changed = true;
                Logger.Info("启动密码已关闭");
                MessageBox.Show(this, "启动密码已关闭。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                DialogResult = DialogResult.OK;
                Close();
            }
            catch (BusinessException ex)
            {
                MessageBox.Show(this, ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "关闭启动密码失败");
                MessageBox.Show(this, "关闭启动密码失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
