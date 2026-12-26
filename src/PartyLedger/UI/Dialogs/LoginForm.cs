using System;
using System.Drawing;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Services;

namespace PartyLedger.UI
{
    /// <summary>启动密码验证窗口。验证通过后由调用方进入主界面。</summary>
    public class LoginForm : Form
    {
        private readonly PasswordService _passwordService;
        private readonly TextBox _txtPassword;
        private readonly Label _lblError;

        public LoginForm(PasswordService passwordService)
        {
            if (passwordService == null) throw new ArgumentNullException("passwordService");
            _passwordService = passwordService;
            Theme.ApplyDialogForm(this, "党员台账管理系统 - 启动验证", 400, 220);
            StartPosition = FormStartPosition.CenterScreen;
            ShowInTaskbar = true;
            KeyPreview = true;

            var title = new Label
            {
                Text = "请输入启动密码",
                Font = new Font(Theme.BaseFont.FontFamily, 12F, FontStyle.Bold),
                ForeColor = Theme.Primary,
                AutoSize = true,
                Location = new Point(24, 22)
            };
            var hint = new Label
            {
                Text = "为保护党员个人信息，本软件已启用启动密码。",
                ForeColor = Theme.TextMuted,
                AutoSize = true,
                Location = new Point(26, 56)
            };
            var lbl = new Label
            {
                Text = "密码：",
                AutoSize = true,
                Location = new Point(26, 92)
            };
            _txtPassword = new TextBox
            {
                Location = new Point(78, 89),
                Width = 286,
                UseSystemPasswordChar = true,
                PasswordChar = '●'
            };
            _lblError = new Label
            {
                Text = "",
                ForeColor = Theme.AlertFg,
                AutoSize = true,
                Location = new Point(78, 121)
            };
            var btnOk = Theme.MakeButton("确定", BtnOk_Click, true);
            btnOk.Location = new Point(198, 160);
            btnOk.Size = new Size(76, 30);
            btnOk.TabIndex = 1;
            var btnExit = Theme.MakeButton("退出", BtnExit_Click);
            btnExit.Location = new Point(288, 160);
            btnExit.Size = new Size(76, 30);
            btnExit.TabIndex = 2;
            Controls.AddRange(new Control[] { title, hint, lbl, _txtPassword, _lblError, btnOk, btnExit });
            AcceptButton = btnOk;
            CancelButton = btnExit;
            Shown += delegate { _txtPassword.Focus(); };
            FormClosing += delegate(object s, FormClosingEventArgs e)
            {
                if (DialogResult == DialogResult.OK) return;
                // 用户点右上角关闭或按 Esc 视为退出；FormClosing 不改写 DialogResult.Cancel。
            };
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            bool ok = false;
            try
            {
                ok = _passwordService.Verify(_txtPassword.Text);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "启动密码验证异常");
                _lblError.Text = "验证过程出错，请重试或联系管理员";
                ok = false;
            }
            if (!ok)
            {
                _lblError.Text = "密码错误，请重新输入";
                _txtPassword.Text = "";
                _txtPassword.Focus();
                return;
            }
            Logger.Info("启动密码验证通过");
            DialogResult = DialogResult.OK;
            Close();
        }

        private void BtnExit_Click(object sender, EventArgs e)
        {
            DialogResult = DialogResult.Cancel;
            Close();
        }
    }
}
