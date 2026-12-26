using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Utils;

namespace PartyLedger.UI
{
    /// <summary>
    /// 期初余额设置对话框（支部费用收支页「期初余额设置」入口）。
    /// 读写 Settings 中的 OpeningBalance_JG / OpeningBalance_DF，两处共享设置值；
    /// 本对话框只保存期初金额，不改动任何流水记录，结余由 FundService 按新期初重新计算。
    /// </summary>
    public class OpeningBalanceEditForm : Form
    {
        private readonly SettingsService _settings;
        private TextBox _txtJg;
        private TextBox _txtDf;
        private Label _lblError;
        private Button _btnSave;
        private Button _btnCancel;

        /// <summary>保存成功后的党建经费期初余额。</summary>
        public decimal OpeningJG { get; private set; }

        /// <summary>保存成功后的党费期初余额。</summary>
        public decimal OpeningDF { get; private set; }

        public OpeningBalanceEditForm()
        {
            _settings = new SettingsService();
            OpeningJG = 0m;
            OpeningDF = 0m;

            Theme.ApplyDialogForm(this, "期初余额设置", 560, 336);
            Name = "OpeningBalanceEditForm";
            BuildLayout();
            LoadValues();
        }

        private void BuildLayout()
        {
            TableLayoutPanel root = new TableLayoutPanel();
            root.Name = "openingRoot";
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 2;
            root.RowCount = 5;
            root.BackColor = Theme.WindowBack;
            root.Padding = new Padding(20, 16, 20, 14);
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 204F));
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            Label info = new Label();
            info.Name = "lblOpeningInfo";
            info.AutoSize = true;
            info.MaximumSize = new Size(500, 0);
            info.Text = "期初余额是各账别建账时的起始结转金额（可为 0 或负数，最多 2 位小数）。保存后，该账别的当前账面结余及历年/当年结余将按新期初重新计算，不会改动任何流水记录。";
            info.Font = Theme.BaseFont;
            info.ForeColor = Theme.WarnFg;
            info.BackColor = Theme.WarnBg;
            info.Padding = new Padding(8, 6, 8, 6);
            info.Margin = new Padding(0, 0, 0, 12);
            root.Controls.Add(info, 0, 0);
            root.SetColumnSpan(info, 2);

            Label lblJg = MakeFieldLabel("党建经费期初余额（元）：");
            _txtJg = MakeTextBox("txtOpeningJG");
            root.Controls.Add(lblJg, 0, 1);
            root.Controls.Add(_txtJg, 1, 1);

            Label lblDf = MakeFieldLabel("党费期初余额（元）：");
            _txtDf = MakeTextBox("txtOpeningDF");
            root.Controls.Add(lblDf, 0, 2);
            root.Controls.Add(_txtDf, 1, 2);

            _lblError = new Label();
            _lblError.Name = "lblOpeningError";
            _lblError.AutoSize = true;
            _lblError.MaximumSize = new Size(500, 0);
            _lblError.ForeColor = Theme.AlertFg;
            _lblError.BackColor = Theme.WindowBack;
            _lblError.Font = Theme.BaseFont;
            _lblError.Text = "";
            _lblError.Margin = new Padding(0, 6, 0, 4);
            root.Controls.Add(_lblError, 0, 3);
            root.SetColumnSpan(_lblError, 2);

            _btnSave = Theme.MakeButton("保存", BtnSave_Click, true);
            _btnSave.Name = "btnSaveOpening";
            _btnCancel = Theme.MakeButton("取消", null, false);
            _btnCancel.Name = "btnCancelOpening";
            _btnCancel.DialogResult = DialogResult.Cancel;

            FlowLayoutPanel buttons = new FlowLayoutPanel();
            buttons.Name = "openingButtons";
            buttons.AutoSize = true;
            buttons.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            buttons.WrapContents = false;
            buttons.FlowDirection = FlowDirection.RightToLeft;
            buttons.BackColor = Theme.WindowBack;
            buttons.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            buttons.Margin = new Padding(0);
            buttons.Controls.Add(_btnCancel);
            buttons.Controls.Add(_btnSave);
            root.Controls.Add(buttons, 0, 4);
            root.SetColumnSpan(buttons, 2);

            AcceptButton = _btnSave;
            CancelButton = _btnCancel;
            Controls.Add(root);
        }

        private static Label MakeFieldLabel(string text)
        {
            Label l = new Label();
            l.AutoSize = true;
            l.Text = text;
            l.Font = Theme.BaseFont;
            l.ForeColor = Theme.TextMain;
            l.BackColor = Theme.WindowBack;
            l.Anchor = AnchorStyles.Left;
            l.Margin = new Padding(0, 8, 8, 8);
            return l;
        }

        private static TextBox MakeTextBox(string name)
        {
            TextBox tb = new TextBox();
            tb.Name = name;
            tb.Font = Theme.BaseFont;
            tb.ForeColor = Theme.TextMain;
            tb.BackColor = Color.White;
            tb.BorderStyle = BorderStyle.FixedSingle;
            tb.TextAlign = HorizontalAlignment.Right;
            tb.Dock = DockStyle.Fill;
            tb.Margin = new Padding(0, 6, 0, 6);
            return tb;
        }

        private void LoadValues()
        {
            _txtJg.Text = _settings.GetDecimal(AppSettingKeys.OpeningBalanceJG, 0m).ToString("0.00", CultureInfo.InvariantCulture);
            _txtDf.Text = _settings.GetDecimal(AppSettingKeys.OpeningBalanceDF, 0m).ToString("0.00", CultureInfo.InvariantCulture);
            OpeningJG = _settings.GetDecimal(AppSettingKeys.OpeningBalanceJG, 0m);
            OpeningDF = _settings.GetDecimal(AppSettingKeys.OpeningBalanceDF, 0m);
        }

        private void ShowError(string message)
        {
            _lblError.Text = message ?? "";
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            decimal jg;
            decimal df;
            string err;
            if (!TryParseOpening(_txtJg.Text, out jg, out err))
            {
                ShowError("党建经费期初余额：" + err);
                _txtJg.Focus();
                _txtJg.SelectAll();
                return;
            }
            if (!TryParseOpening(_txtDf.Text, out df, out err))
            {
                ShowError("党费期初余额：" + err);
                _txtDf.Focus();
                _txtDf.SelectAll();
                return;
            }

            try
            {
                _settings.SetMany(new KeyValuePair<string, string>[]
                {
                    new KeyValuePair<string, string>(AppSettingKeys.OpeningBalanceJG, jg.ToString("0.00", CultureInfo.InvariantCulture)),
                    new KeyValuePair<string, string>(AppSettingKeys.OpeningBalanceDF, df.ToString("0.00", CultureInfo.InvariantCulture))
                });
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "保存期初余额失败");
                ShowError("保存失败：" + ex.Message);
                return;
            }

            OpeningJG = jg;
            OpeningDF = df;
            DialogResult = DialogResult.OK;
            Close();
        }

        /// <summary>
        /// 校验期初金额文本：允许正负号与小数，最多 2 位小数，不接受千分位/科学计数法。
        /// </summary>
        public static bool TryParseOpening(string input, out decimal value, out string error)
        {
            value = 0m;
            error = "";
            string text = (input ?? "").Trim();
            if (text.Length == 0)
            {
                error = "请输入金额（无期初请填 0）。";
                return false;
            }
            if (text.Length > 24)
            {
                error = "金额过长，请检查输入。";
                return false;
            }
            decimal parsed;
            NumberStyles styles = NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint;
            if (!decimal.TryParse(text, styles, CultureInfo.InvariantCulture, out parsed))
            {
                error = "金额格式不正确：请输入数字，可带负号，最多 2 位小数（不要输入千分位逗号）。";
                return false;
            }
            if (parsed != decimal.Round(parsed, 2))
            {
                error = "金额最多保留 2 位小数。";
                return false;
            }
            if (parsed < -999999999999.99m || parsed > 999999999999.99m)
            {
                error = "金额超出允许范围（绝对值不能超过 999999999999.99）。";
                return false;
            }
            if (parsed == 0m) parsed = 0m; // 消除 -0.00 的负号
            value = parsed;
            return true;
        }
    }
}
