using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using PartyLedger.Models;

namespace PartyLedger.UI
{
    /// <summary>启动时的只读工作提醒汇总窗口（仅党费欠缴与未参加组织生活两类）。</summary>
    public class ReminderPopupForm : Form
    {
        private readonly ReminderBundle _bundle;
        private readonly INavigator _navigator;
        private readonly ListView _lvDues;
        private readonly ListView _lvAbsence;

        /// <summary>弹窗关闭后主窗体据此决定是否切换到提醒中心（首页）。</summary>
        public bool OpenReminderCenter { get; private set; }

        public ReminderPopupForm(ReminderBundle bundle, INavigator navigator = null)
        {
            _bundle = bundle ?? new ReminderBundle();
            _navigator = navigator;
            Theme.ApplyDialogForm(this, "工作提醒（仅供核查）", 900, 560);
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            MinimizeBox = false;

            var intro = new Label
            {
                Text = "以下提醒仅供支部核查参考，不会自动记入任何台账；点击“我知道了”或“关闭”结束查看。",
                ForeColor = Theme.TextMuted,
                AutoSize = true,
                Location = new Point(16, 14)
            };
            var tabs = new TabControl { Location = new Point(16, 44), Size = new Size(868, 452) };
            var tabDues = new TabPage("党费连续未缴提醒（" + _bundle.DuesArrears.Count + "）");
            var tabAbsence = new TabPage("未参加组织生活提醒（" + _bundle.OrgLifeAbsence.Count + "）");
            _lvDues = BuildList();
            _lvAbsence = BuildList();
            Fill(_lvDues, _bundle.DuesArrears, true);
            Fill(_lvAbsence, _bundle.OrgLifeAbsence, false);
            tabDues.Controls.Add(_lvDues);
            tabAbsence.Controls.Add(_lvAbsence);
            tabs.TabPages.Add(tabDues);
            tabs.TabPages.Add(tabAbsence);
            if (_bundle.DuesArrears.Count == 0 && _bundle.OrgLifeAbsence.Count > 0) tabs.SelectedTab = tabAbsence;
            _lvDues.DoubleClick += delegate { JumpFrom(_lvDues); };
            _lvAbsence.DoubleClick += delegate { JumpFrom(_lvAbsence); };

            var btnCenter = Theme.MakeButton("打开提醒中心查看全部", BtnCenter_Click, true);
            btnCenter.Location = new Point(566, 514);
            var btnClose = Theme.MakeButton("关闭", delegate { DialogResult = DialogResult.OK; Close(); });
            btnClose.Location = new Point(752, 514);
            Controls.AddRange(new Control[] { intro, tabs, btnCenter, btnClose });
            AcceptButton = btnClose;
            CancelButton = btnClose;
        }

        private static ListView BuildList()
        {
            var lv = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                MultiSelect = false,
                HideSelection = false,
                GridLines = true,
                Font = Theme.BaseFont
            };
            lv.Columns.Add("姓名", 100);
            lv.Columns.Add("级别", 100);
            lv.Columns.Add("摘要", 300);
            lv.Columns.Add("详细说明", 360);
            return lv;
        }

        private static void Fill(ListView lv, IList<ReminderItem> items, bool isDues)
        {
            lv.BeginUpdate();
            lv.Items.Clear();
            if (items != null)
            {
                foreach (var it in items)
                {
                    if (it == null) continue;
                    var row = new ListViewItem(it.Name ?? "");
                    row.SubItems.Add(LevelText(it.Level));
                    row.SubItems.Add(it.Summary ?? "");
                    row.SubItems.Add(it.Detail ?? "");
                    row.Tag = it;
                    Color fore = LevelColor(it.Level);
                    row.UseItemStyleForSubItems = true;
                    row.ForeColor = fore;
                    lv.Items.Add(row);
                }
            }
            lv.EndUpdate();
            if (lv.Items.Count == 0)
            {
                var empty = new ListViewItem(isDues ? "当前无党费连续未缴提醒" : "当前无长期未参加组织生活提醒");
                empty.ForeColor = Theme.TextMuted;
                lv.Items.Add(empty);
                empty.Tag = null;
            }
        }

        private static string LevelText(string level)
        {
            if (level == "Serious") return "红色（重点）";
            if (level == "Orange") return "橙色（关注）";
            if (level == "Warn") return "黄色（提醒）";
            if (level == "Info") return "提示";
            return level ?? "";
        }

        private static Color LevelColor(string level)
        {
            if (level == "Serious") return Theme.AlertFg;
            if (level == "Orange") return Color.FromArgb(194, 96, 0);
            if (level == "Warn") return Color.FromArgb(148, 102, 0);
            return Theme.TextMain;
        }

        private void BtnCenter_Click(object sender, EventArgs e)
        {
            OpenReminderCenter = true;
            DialogResult = DialogResult.Retry;
            Close();
        }

        private void JumpFrom(ListView lv)
        {
            if (lv.SelectedItems.Count == 0) return;
            var item = lv.SelectedItems[0].Tag as ReminderItem;
            if (item == null || item.MemberId == null) return;
            if (_navigator == null)
            {
                DialogResult = DialogResult.OK;
                Close();
                return;
            }
            try
            {
                if (item.ActivityId != null)
                    _navigator.GoActivity(item.ActivityId.Value);
                else if (item.Category == "DuesArrears" || item.Category == "Dues" || item.Category == "DuesArrearsReminder")
                    _navigator.GoDues(item.MemberId.Value, PickYearMonth(item));
                else
                    _navigator.GoMember(item.MemberId.Value);
                DialogResult = DialogResult.OK;
                Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "无法跳转到对应记录：" + ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private static string PickYearMonth(ReminderItem item)
        {
            foreach (var candidate in new[] { item.Extra1, item.Extra2 })
            {
                string s = (candidate ?? "").Trim();
                if (IsYearMonth(s)) return s;
            }
            return DateTime.Today.ToString("yyyy-MM");
        }

        private static bool IsYearMonth(string s)
        {
            if (s == null || s.Length != 7 || s[4] != '-') return false;
            int y, m;
            return int.TryParse(s.Substring(0, 4), out y) && int.TryParse(s.Substring(5, 2), out m) && y >= 1900 && y <= 2200 && m >= 1 && m <= 12;
        }
    }
}
