using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Models;

namespace PartyLedger.UI
{
    /// <summary>首次使用时的精简初始化向导。完成或跳过都会写入 OnboardingCompleted=1。</summary>
    public class OnboardingForm : Form
    {
        private readonly SettingsService _settings;
        private readonly TextBox _txtBranch;
        private readonly TextBox _txtSecretary;
        private readonly TextBox _txtCommittee;
        private readonly TextBox _txtOpeningJg;
        private readonly TextBox _txtOpeningDf;

        public bool Skipped { get; private set; }

        public OnboardingForm(SettingsService settings)
        {
            _settings = settings ?? throw new ArgumentNullException("settings");
            Theme.ApplyDialogForm(this, "党员台账管理系统 - 首次使用向导", 560, 480);
            StartPosition = FormStartPosition.CenterScreen;

            var head = new Label
            {
                Text = "欢迎使用党员台账管理系统",
                Font = new Font(Theme.BaseFont.FontFamily, 14F, FontStyle.Bold),
                ForeColor = Theme.Primary,
                AutoSize = true,
                Location = new Point(26, 20)
            };
            var sub = new Label
            {
                Text = "请填写支部基本信息。暂时不确定可点击“跳过”，以后可在“设置与备份”中补填。",
                ForeColor = Theme.TextMuted,
                AutoSize = true,
                Location = new Point(28, 58)
            };
            var lblBranch = MakeLabel("支部全称：", 28, 100);
            _txtBranch = MakeBox(122, 97, 390, false);
            var lblSecretary = MakeLabel("支部书记姓名：", 28, 140);
            _txtSecretary = MakeBox(122, 137, 240, false);
            var lblCommittee = MakeLabel("支委委员名单：", 28, 180);
            _txtCommittee = MakeBox(122, 177, 390, true);
            _txtCommittee.Height = 96;
            _txtCommittee.ScrollBars = ScrollBars.Vertical;
            var committeeHint = new Label
            {
                Text = "每行填写一个姓名（支委成员，不含支部书记、普通党员）",
                ForeColor = Theme.TextMuted,
                AutoSize = true,
                Location = new Point(122, 276)
            };
            var lblJg = MakeLabel("党建经费期初余额（元）：", 28, 316);
            _txtOpeningJg = MakeBox(190, 313, 150, false);
            _txtOpeningJg.Text = "0.00";
            var lblDf = MakeLabel("党费期初余额（元）：", 28, 356);
            _txtOpeningDf = MakeBox(190, 353, 150, false);
            _txtOpeningDf.Text = "0.00";
            var openingHint = new Label
            {
                Text = "期初余额须为非负金额，最多两位小数；不确定可先填 0，启用后可在设置中修改。",
                ForeColor = Theme.TextMuted,
                AutoSize = true,
                Location = new Point(28, 386)
            };
            var btnSave = Theme.MakeButton("保存并完成初始化", BtnSave_Click, true);
            btnSave.Location = new Point(122, 426);
            var btnSkip = Theme.MakeButton("跳过（以后可在设置页填写）", BtnSkip_Click);
            btnSkip.Location = new Point(262, 426);
            Controls.AddRange(new Control[]
            {
                head, sub, lblBranch, _txtBranch, lblSecretary, _txtSecretary, lblCommittee, _txtCommittee, committeeHint,
                lblJg, _txtOpeningJg, lblDf, _txtOpeningDf, openingHint, btnSave, btnSkip
            });
            AcceptButton = btnSave;
            CancelButton = btnSkip;

            // 仅回填真实已保存的值，不预填任何假人名。
            try
            {
                _txtBranch.Text = _settings.GetString(AppSettingKeys.BranchFullName, "");
                _txtSecretary.Text = _settings.GetString(AppSettingKeys.BranchSecretary, "");
                _txtCommittee.Text = _settings.GetString(AppSettingKeys.BranchCommitteeMembers, "");
                _txtOpeningJg.Text = NormalizeOpening(_settings.GetString(AppSettingKeys.OpeningBalanceJG, "0"));
                _txtOpeningDf.Text = NormalizeOpening(_settings.GetString(AppSettingKeys.OpeningBalanceDF, "0"));
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "初始化向导读取设置失败");
            }
        }

        private static Label MakeLabel(string text, int x, int y)
        {
            return new Label { Text = text, AutoSize = true, Location = new Point(x, y) };
        }

        private static TextBox MakeBox(int x, int y, int width, bool multiline)
        {
            return new TextBox { Location = new Point(x, y), Width = width, Multiline = multiline };
        }

        private static string NormalizeOpening(string value)
        {
            decimal d;
            if (decimal.TryParse(value ?? "", NumberStyles.Number, CultureInfo.InvariantCulture, out d) && d >= 0m)
                return d.ToString("0.00", CultureInfo.InvariantCulture);
            return "0.00";
        }

        private static bool TryParseOpening(string text, out decimal amount)
        {
            amount = 0m;
            string s = (text ?? "").Trim();
            if (s.Length == 0) return true;
            if (!decimal.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out amount)) return false;
            if (amount < 0m || amount > 999999999999m) return false;
            if (decimal.Round(amount, 2) != amount) return false;
            return true;
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            string branch = (_txtBranch.Text ?? "").Trim();
            string secretary = (_txtSecretary.Text ?? "").Trim();
            if (branch.Length == 0)
            {
                MessageBox.Show(this, "请填写支部全称。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _txtBranch.Focus();
                return;
            }
            if (secretary.Length == 0)
            {
                MessageBox.Show(this, "请填写支部书记姓名。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _txtSecretary.Focus();
                return;
            }
            decimal jg, df;
            if (!TryParseOpening(_txtOpeningJg.Text, out jg))
            {
                MessageBox.Show(this, "党建经费期初余额须为非负金额，且最多两位小数。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _txtOpeningJg.Focus();
                _txtOpeningJg.SelectAll();
                return;
            }
            if (!TryParseOpening(_txtOpeningDf.Text, out df))
            {
                MessageBox.Show(this, "党费期初余额须为非负金额，且最多两位小数。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _txtOpeningDf.Focus();
                _txtOpeningDf.SelectAll();
                return;
            }

            string committeeText = (_txtCommittee.Text ?? "").Replace("\r\n", "\n").Replace('\r', '\n');
            var names = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var raw in committeeText.Split(new[] { '\n', ',', '，', '、', ';', '；' }, StringSplitOptions.RemoveEmptyEntries))
            {
                string name = raw.Trim();
                if (name.Length == 0 || name == secretary || !seen.Add(name)) continue;
                names.Add(name);
            }
            try
            {
                var values = new List<KeyValuePair<string, string>>
                {
                    new KeyValuePair<string, string>(AppSettingKeys.BranchFullName, branch),
                    new KeyValuePair<string, string>(AppSettingKeys.BranchSecretary, secretary),
                    new KeyValuePair<string, string>(AppSettingKeys.BranchCommitteeMembers, string.Join("\n", names.ToArray())),
                    new KeyValuePair<string, string>(AppSettingKeys.OpeningBalanceJG, jg.ToString("0.00", CultureInfo.InvariantCulture)),
                    new KeyValuePair<string, string>(AppSettingKeys.OpeningBalanceDF, df.ToString("0.00", CultureInfo.InvariantCulture)),
                    new KeyValuePair<string, string>("OnboardingCompleted", "1")
                };
                _settings.SetMany(values);
                Logger.Info("首次使用向导已保存并完成");
                DialogResult = DialogResult.OK;
                Close();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "保存初始化向导失败");
                MessageBox.Show(this, "保存失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnSkip_Click(object sender, EventArgs e)
        {
            try
            {
                _settings.Set("OnboardingCompleted", "1");
                Skipped = true;
                Logger.Info("首次使用向导已跳过");
                DialogResult = DialogResult.Cancel;
                Close();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "跳过初始化向导失败");
                MessageBox.Show(this, "无法保存初始化状态：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
