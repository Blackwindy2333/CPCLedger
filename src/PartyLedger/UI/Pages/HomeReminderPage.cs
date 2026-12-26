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
    /// 首页与提醒（§7.2 第 1 节）：
    /// 上半部 4 张摘要卡片（党员概况 / 本月党费概况 / 支部委员会会议 / 经费收支结余）；
    /// 中间 5 个快捷入口按钮；
    /// 下半部 3 个提醒 Tab（党费欠缴提醒 / 未参加组织生活提醒 / 当月入党周年），标题带实时数量，双击行跳转到对应模块。
    /// 所有统计与提醒口径均复用 DuesService / ActivityService / FundService / ReminderService，本页只负责展示与跳转。
    /// </summary>
    public class HomeReminderPage : AppPageBase
    {
        private const string EmptyDuesText = "当前无党费连续未缴提醒";
        private const string EmptyAbsenceText = "当前无长期未参加组织生活提醒";
        private const string EmptyBirthdayText = "当月无党员入党周年提醒";

        private readonly Label _lblMembersValue;
        private readonly Label _lblMembersSub;
        private readonly Label _lblDuesValue;
        private readonly Label _lblDuesSub;
        private readonly Label _lblCommitteeValue;
        private readonly Label _lblCommitteeSub;
        private readonly Label _lblFundValue;
        private readonly Label _lblFundSub;
        private readonly Label _lblRefresh;

        private readonly TabControl _tabs;
        private readonly TabPage _tabDues;
        private readonly TabPage _tabAbsence;
        private readonly TabPage _tabBirthday;
        private readonly DataGridView _gridDues;
        private readonly DataGridView _gridAbsence;
        private readonly DataGridView _gridBirthday;

        public override PageKey Key { get { return PageKey.Home; } }

        /// <summary>最近一次成功加载提醒数据的时间（供测试/诊断）。</summary>
        public DateTime LastRefreshTime { get; private set; }

        /// <summary>最近一次刷新各提醒 Tab 的条数（党费欠缴 / 未参加组织生活 / 当月入党周年）。</summary>
        public int LastDuesCount { get; private set; }
        public int LastAbsenceCount { get; private set; }
        public int LastBirthdayCount { get; private set; }

        public HomeReminderPage(INavigator navigator) : base(navigator)
        {
            _lblMembersValue = new Label();
            _lblMembersSub = new Label();
            _lblDuesValue = new Label();
            _lblDuesSub = new Label();
            _lblCommitteeValue = new Label();
            _lblCommitteeSub = new Label();
            _lblFundValue = new Label();
            _lblFundSub = new Label();
            _lblRefresh = new Label();

            _tabs = new TabControl();
            _tabDues = new TabPage();
            _tabAbsence = new TabPage();
            _tabBirthday = new TabPage();
            _gridDues = CreateGrid();
            _gridAbsence = CreateGrid();
            _gridBirthday = CreateGrid();

            BuildUi();
        }

        // ================================================================== 界面搭建

        private void BuildUi()
        {
            SuspendLayout();

            var root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                BackColor = Theme.WindowBack,
                Padding = new Padding(6, 6, 6, 4),
                Margin = Padding.Empty
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 126F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            // ---------- 4 张摘要卡片 ----------
            var cards = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 4,
                RowCount = 1,
                BackColor = Theme.WindowBack,
                Margin = Padding.Empty,
                Padding = Padding.Empty
            };
            for (int i = 0; i < 4; i++) cards.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            cards.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            cards.Controls.Add(BuildCard("党员概况", _lblMembersValue, _lblMembersSub), 0, 0);
            cards.Controls.Add(BuildCard("本月党费概况", _lblDuesValue, _lblDuesSub), 1, 0);
            cards.Controls.Add(BuildCard("支部委员会会议", _lblCommitteeValue, _lblCommitteeSub), 2, 0);
            cards.Controls.Add(BuildCard("经费收支结余", _lblFundValue, _lblFundSub), 3, 0);
            root.Controls.Add(cards, 0, 0);

            // ---------- 快捷入口按钮行 ----------
            var toolbar = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                BackColor = Theme.WindowBack,
                Padding = new Padding(2, 4, 2, 2),
                Margin = Padding.Empty
            };
            Button btnDues = Theme.MakeButton("录入本月党费", delegate { NavigateTo(PageKey.Dues); }, true);
            btnDues.Margin = new Padding(2, 3, 7, 3);
            Button btnCommittee = Theme.MakeButton("新增支部委员会会议", delegate { NavigateTo(PageKey.Committee); });
            Button btnFunds = Theme.MakeButton("记一笔经费收支", delegate { NavigateTo(PageKey.Funds); });
            Button btnMember = Theme.MakeButton("新增党员", delegate { NavigateTo(PageKey.Members); });
            Button btnSettings = Theme.MakeButton("设置与备份", delegate { NavigateTo(PageKey.Settings); });
            _lblRefresh.AutoSize = true;
            _lblRefresh.Text = "尚未加载";
            _lblRefresh.ForeColor = Theme.TextMuted;
            _lblRefresh.Margin = new Padding(12, 10, 0, 3);
            toolbar.Controls.AddRange(new Control[] { btnDues, btnCommittee, btnFunds, btnMember, btnSettings, _lblRefresh });
            root.Controls.Add(toolbar, 0, 1);

            // ---------- 3 个提醒 Tab ----------
            _tabs.Dock = DockStyle.Fill;
            _tabs.Font = Theme.BaseFont;
            _tabs.Margin = new Padding(2, 2, 2, 2);

            SetupTab(_tabDues, "党费欠缴提醒(0)", _gridDues);
            _gridDues.Columns.Add(Theme.TextCol("Name", "姓名", 20F));
            _gridDues.Columns.Add(Theme.TextCol("StreakMonths", "连续未缴月数", 16F, DataGridViewContentAlignment.MiddleCenter));
            _gridDues.Columns.Add(Theme.TextCol("Months", "涉及月份", 44F));
            _gridDues.Columns.Add(Theme.TextCol("Level", "等级", 20F, DataGridViewContentAlignment.MiddleCenter));

            SetupTab(_tabAbsence, "未参加组织生活提醒(0)", _gridAbsence);
            _gridAbsence.Columns.Add(Theme.TextCol("Name", "姓名", 12F));
            _gridAbsence.Columns.Add(Theme.TextCol("StreakMonths", "连续有会未参加月数", 14F, DataGridViewContentAlignment.MiddleCenter));
            _gridAbsence.Columns.Add(Theme.TextCol("Months", "涉及月份", 30F));
            _gridAbsence.Columns.Add(Theme.TextCol("CurrentMonth", "本月是否已参加", 13F, DataGridViewContentAlignment.MiddleCenter));
            _gridAbsence.Columns.Add(Theme.TextCol("Summary", "说明", 31F));

            SetupTab(_tabBirthday, "当月入党周年(0)", _gridBirthday);
            _gridBirthday.Columns.Add(Theme.TextCol("Name", "姓名", 20F));
            _gridBirthday.Columns.Add(Theme.TextCol("JoinDate", "入党日期", 20F, DataGridViewContentAlignment.MiddleCenter));
            _gridBirthday.Columns.Add(Theme.TextCol("Years", "今年周年数", 22F, DataGridViewContentAlignment.MiddleCenter));
            _gridBirthday.Columns.Add(Theme.TextCol("Phone", "联系电话", 38F));

            _tabs.TabPages.Add(_tabDues);
            _tabs.TabPages.Add(_tabAbsence);
            _tabs.TabPages.Add(_tabBirthday);
            root.Controls.Add(_tabs, 0, 2);

            Controls.Add(root);
            ResumeLayout(true);
        }

        private static Panel BuildCard(string title, Label valueLabel, Label subLabel)
        {
            var inner = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                BackColor = Theme.CardBack,
                Margin = Padding.Empty,
                Padding = Padding.Empty
            };
            inner.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            inner.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            inner.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            inner.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var lblTitle = new Label
            {
                Text = title,
                AutoSize = true,
                Font = new Font(Theme.BaseFont, FontStyle.Bold),
                ForeColor = Theme.TextMuted,
                Margin = new Padding(0, 0, 0, 2),
                Anchor = AnchorStyles.Left
            };

            valueLabel.AutoSize = false;
            valueLabel.Dock = DockStyle.Fill;
            valueLabel.Font = new Font(Theme.BaseFont.FontFamily, 10F, FontStyle.Bold, GraphicsUnit.Point);
            valueLabel.ForeColor = Theme.TextMain;
            valueLabel.TextAlign = ContentAlignment.MiddleLeft;
            valueLabel.Margin = new Padding(0);
            valueLabel.Text = "—";

            subLabel.AutoSize = true;
            subLabel.Font = new Font(Theme.BaseFont.FontFamily, 8.5F, FontStyle.Regular, GraphicsUnit.Point);
            subLabel.ForeColor = Theme.TextMuted;
            subLabel.MaximumSize = new Size(250, 0);
            subLabel.Margin = new Padding(0, 1, 0, 0);
            subLabel.Anchor = AnchorStyles.Left;
            subLabel.Text = "";

            inner.Controls.Add(lblTitle, 0, 0);
            inner.Controls.Add(valueLabel, 0, 1);
            inner.Controls.Add(subLabel, 0, 2);

            var card = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Theme.CardBack,
                Padding = new Padding(12, 8, 10, 7),
                Margin = new Padding(4, 4, 4, 4)
            };
            card.Controls.Add(inner);
            return card;
        }

        private void SetupTab(TabPage page, string title, DataGridView grid)
        {
            page.Text = title;
            page.BackColor = Theme.WindowBack;
            page.Padding = new Padding(2);
            page.UseVisualStyleBackColor = false;
            grid.Dock = DockStyle.Fill;
            page.Controls.Add(grid);
        }

        private DataGridView CreateGrid()
        {
            var g = new DataGridView { Dock = DockStyle.Fill };
            Theme.StyleGrid(g);
            g.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            g.CellFormatting += Grid_CellFormatting;
            g.CellDoubleClick += Grid_CellDoubleClick;
            g.AllowUserToResizeColumns = false;
            return g;
        }

        // ================================================================== 数据加载

        /// <summary>切到本页（含 F5 / RefreshAll）时重新读取所有卡片与提醒。</summary>
        public override void OnActivated()
        {
            RefreshData();
        }

        /// <summary>首页没有“新增”语义，Ctrl+N 不执行任何动作。</summary>
        public override void HandleShortcutNew()
        {
        }

        /// <summary>重新计算并刷新全部卡片与提醒 Tab（不弹窗，异常写入状态标签）。</summary>
        public void RefreshData()
        {
            DateTime today = DateTime.Today;
            string firstError = null;

            // ---------- 卡片 1：党员概况 ----------
            try
            {
                List<Member> all = AppServices.Members.GetAll(null, "All") ?? new List<Member>();
                int on = 0, off = 0;
                foreach (Member m in all)
                {
                    if (m == null) continue;
                    if (m.IsOnRoster) on++; else off++;
                }
                _lblMembersValue.Text = "在册 " + on.ToString(CultureInfo.InvariantCulture) + " 人 ｜ 已转出 " +
                                        off.ToString(CultureInfo.InvariantCulture) + " 人";
                _lblMembersSub.Text = "党员总数：" + all.Count.ToString(CultureInfo.InvariantCulture) + " 人";
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "首页加载党员概况失败");
                _lblMembersValue.Text = "—";
                _lblMembersSub.Text = "加载失败，请稍后重试";
                if (firstError == null) firstError = ex.Message;
            }

            // ---------- 卡片 2：本月党费概况 ----------
            string ym = today.ToString("yyyy-MM", CultureInfo.InvariantCulture);
            try
            {
                DuesMonthSummary s = AppServices.Dues.GetMonthSummary(ym);
                if (s == null) s = new DuesMonthSummary();
                _lblDuesValue.Text = "基数 " + s.BaseCount.ToString(CultureInfo.InvariantCulture) + " 人 ｜ 已缴 " +
                                     s.PaidCount.ToString(CultureInfo.InvariantCulture) + " 人\r\n未缴 " +
                                     s.UnpaidCount.ToString(CultureInfo.InvariantCulture) + " 人 ｜ “/” " +
                                     s.SlashCount.ToString(CultureInfo.InvariantCulture) + " 人";
                _lblDuesSub.Text = "统计月份：" + ym + "（默认口径：未转出党员，不含已转出）";
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "首页加载本月党费概况失败");
                _lblDuesValue.Text = "—";
                _lblDuesSub.Text = "加载失败，请稍后重试";
                if (firstError == null) firstError = ex.Message;
            }

            // ---------- 卡片 3：支部委员会会议 ----------
            try
            {
                ActivityOverview ov = AppServices.Activities.GetActivityOverview(today.Year);
                if (ov == null) ov = new ActivityOverview();
                _lblCommitteeValue.Text = "本年度共记录支委会 " + ov.CommitteeRecordedCount.ToString(CultureInfo.InvariantCulture) + " 次";
                string latest = string.IsNullOrEmpty(ov.LatestCommitteeDateText) ? "—" : ov.LatestCommitteeDateText;
                _lblCommitteeSub.Text = "其中已开展 " + ov.CommitteeDoneCount.ToString(CultureInfo.InvariantCulture) +
                                        " 次；最近一次会议日期：" + latest;
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "首页加载支委会概况失败");
                _lblCommitteeValue.Text = "—";
                _lblCommitteeSub.Text = "加载失败，请稍后重试";
                if (firstError == null) firstError = ex.Message;
            }

            // ---------- 卡片 4：经费收支结余 ----------
            try
            {
                FundAccountSummary jg = AppServices.Funds.GetAccountSummary(FundTypes.JG);
                FundAccountSummary df = AppServices.Funds.GetAccountSummary(FundTypes.DF);
                decimal jgBalance = jg == null ? 0m : jg.Balance;
                decimal dfBalance = df == null ? 0m : df.Balance;
                _lblFundValue.Text = FundTypes.JG + "：" + MoneyHelper.FormatMoney2(jgBalance) + " 元\r\n" +
                                     FundTypes.DF + "：" + MoneyHelper.FormatMoney2(dfBalance) + " 元";
                _lblFundSub.Text = "当前账面结余（各账别独立列示，不合并不抵扣）";
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "首页加载经费结余失败");
                _lblFundValue.Text = "—";
                _lblFundSub.Text = "加载失败，请稍后重试";
                if (firstError == null) firstError = ex.Message;
            }

            // ---------- 3 个提醒 Tab ----------
            try
            {
                ReminderBundle bundle = AppServices.Reminders.BuildBundle(today) ?? new ReminderBundle();
                FillDues(bundle.DuesArrears);
                FillAbsence(bundle.OrgLifeAbsence);
                FillBirthday(bundle.PoliticalBirthday);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "首页加载提醒失败");
                LastDuesCount = 0;
                LastAbsenceCount = 0;
                LastBirthdayCount = 0;
                _tabDues.Text = "党费欠缴提醒(0)";
                _tabAbsence.Text = "未参加组织生活提醒(0)";
                _tabBirthday.Text = "当月入党周年(0)";
                ShowMessageRow(_gridDues, "加载失败：" + ex.Message);
                ShowMessageRow(_gridAbsence, "加载失败：" + ex.Message);
                ShowMessageRow(_gridBirthday, "加载失败：" + ex.Message);
                if (firstError == null) firstError = ex.Message;
            }

            LastRefreshTime = DateTime.Now;
            if (firstError == null)
            {
                _lblRefresh.Text = "最近刷新：" + LastRefreshTime.ToString("HH:mm:ss", CultureInfo.InvariantCulture);
                _lblRefresh.ForeColor = Theme.TextMuted;
            }
            else
            {
                _lblRefresh.Text = "部分数据加载失败：" + firstError;
                _lblRefresh.ForeColor = Theme.AlertFg;
            }
        }

        private void FillDues(List<ReminderItem> items)
        {
            List<ReminderItem> list = items ?? new List<ReminderItem>();
            LastDuesCount = list.Count;
            _tabDues.Text = "党费欠缴提醒(" + list.Count.ToString(CultureInfo.InvariantCulture) + ")";
            _gridDues.Rows.Clear();
            if (list.Count == 0)
            {
                ShowMessageRow(_gridDues, EmptyDuesText);
                return;
            }
            foreach (ReminderItem it in list)
            {
                if (it == null) continue;
                var ex = it as ReminderItemEx;
                int streak = ex != null ? ex.StreakMonths : 0;
                string months = MonthsTextOf(it);
                int idx = _gridDues.Rows.Add(new object[]
                {
                    it.Name ?? "",
                    streak.ToString(CultureInfo.InvariantCulture),
                    months,
                    LevelText(it.Level)
                });
                DataGridViewRow row = _gridDues.Rows[idx];
                row.Tag = it;
                row.Cells[2].ToolTipText = months;
                if (!string.IsNullOrEmpty(it.Detail)) row.Cells[3].ToolTipText = it.Detail;
            }
        }

        private void FillAbsence(List<ReminderItem> items)
        {
            List<ReminderItem> list = items ?? new List<ReminderItem>();
            LastAbsenceCount = list.Count;
            _tabAbsence.Text = "未参加组织生活提醒(" + list.Count.ToString(CultureInfo.InvariantCulture) + ")";
            _gridAbsence.Rows.Clear();
            if (list.Count == 0)
            {
                ShowMessageRow(_gridAbsence, EmptyAbsenceText);
                return;
            }
            foreach (ReminderItem it in list)
            {
                if (it == null) continue;
                var ex = it as ReminderItemEx;
                int streak = ex != null ? ex.StreakMonths : 0;
                string months = MonthsTextOf(it);
                string attended = "";
                if (ex != null && ex.CurrentMonthAttended.HasValue)
                    attended = ex.CurrentMonthAttended.Value ? "本月已参加" : "本月未参加";
                int idx = _gridAbsence.Rows.Add(new object[]
                {
                    it.Name ?? "",
                    streak.ToString(CultureInfo.InvariantCulture),
                    months,
                    attended,
                    it.Summary ?? ""
                });
                DataGridViewRow row = _gridAbsence.Rows[idx];
                row.Tag = it;
                row.Cells[2].ToolTipText = months;
                row.Cells[4].ToolTipText = string.IsNullOrEmpty(it.Detail) ? (it.Summary ?? "") : it.Detail;
            }
        }

        private void FillBirthday(List<ReminderItem> items)
        {
            List<ReminderItem> list = items ?? new List<ReminderItem>();
            LastBirthdayCount = list.Count;
            _tabBirthday.Text = "当月入党周年(" + list.Count.ToString(CultureInfo.InvariantCulture) + ")";
            _gridBirthday.Rows.Clear();
            if (list.Count == 0)
            {
                ShowMessageRow(_gridBirthday, EmptyBirthdayText);
                return;
            }
            int thisYear = DateTime.Today.Year;
            foreach (ReminderItem it in list)
            {
                if (it == null) continue;
                var ex = it as ReminderItemEx;
                string joinDate = ex != null && !string.IsNullOrEmpty(ex.JoinDateText) ? ex.JoinDateText : (it.Extra1 ?? "");
                int years = ex != null ? ex.AnniversaryYears : 0;
                if (years <= 0)
                {
                    DateTime jd;
                    if (DateTime.TryParseExact(joinDate, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out jd))
                        years = thisYear - jd.Year;
                }
                string phone = ex != null ? (ex.Phone ?? "") : (it.Extra2 ?? "");
                int idx = _gridBirthday.Rows.Add(new object[]
                {
                    it.Name ?? "",
                    joinDate,
                    years > 0 ? years.ToString(CultureInfo.InvariantCulture) : "",
                    phone
                });
                DataGridViewRow row = _gridBirthday.Rows[idx];
                row.Tag = it;
                if (!string.IsNullOrEmpty(it.Detail)) row.Cells[0].ToolTipText = it.Detail;
            }
        }

        private static void ShowMessageRow(DataGridView grid, string text)
        {
            grid.Rows.Clear();
            var values = new object[grid.Columns.Count];
            for (int i = 0; i < values.Length; i++) values[i] = "";
            if (values.Length > 0) values[0] = text;
            int idx = grid.Rows.Add(values);
            grid.Rows[idx].Tag = null;
        }

        private static string MonthsTextOf(ReminderItem item)
        {
            var ex = item as ReminderItemEx;
            if (ex != null && ex.MonthList != null && ex.MonthList.Count > 0)
            {
                string joined = ex.MonthsText;
                if (!string.IsNullOrEmpty(joined)) return joined;
            }
            return item.Extra2 ?? "";
        }

        // ================================================================== 着色 / 等级

        private static string LevelText(string level)
        {
            if (level == "Serious") return "红色（重点）";
            if (level == "Orange") return "橙色（关注）";
            if (level == "Warn") return "黄色（提醒）";
            if (level == "Info") return "提示";
            return level ?? "";
        }

        private void Grid_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0) return;
            var grid = sender as DataGridView;
            if (grid == null || e.RowIndex >= grid.Rows.Count) return;
            var item = grid.Rows[e.RowIndex].Tag as ReminderItem;
            if (item == null)
            {
                // 空数据提示行：灰字。
                e.CellStyle.BackColor = Theme.MutedBg;
                e.CellStyle.ForeColor = Theme.MutedFg;
                e.CellStyle.SelectionBackColor = Theme.MutedBg;
                e.CellStyle.SelectionForeColor = Theme.MutedFg;
                return;
            }
            string level = item.Level ?? "";
            if (level == "Serious") Theme.GridColors(e, Theme.AlertBg, Theme.AlertFg);
            else if (level == "Orange") Theme.GridColors(e, Theme.OrangeBg, Theme.OrangeFg);
            else if (level == "Warn") Theme.GridColors(e, Theme.WarnBg, Theme.WarnFg);
            else Theme.ResetGridColors(e);
        }

        // ================================================================== 跳转

        private void NavigateTo(PageKey page)
        {
            try
            {
                if (Navigator != null) Navigator.Navigate(page);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "首页快捷入口跳转失败：" + page);
                Alert("无法打开页面：" + ex.Message);
            }
        }

        private void Grid_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;
            var grid = sender as DataGridView;
            if (grid == null || e.RowIndex >= grid.Rows.Count) return;
            var item = grid.Rows[e.RowIndex].Tag as ReminderItem;
            if (item == null || !item.MemberId.HasValue) return;
            if (Navigator == null) return;
            try
            {
                if (item.ActivityId.HasValue)
                {
                    Navigator.GoActivity(item.ActivityId.Value);
                    return;
                }
                if (item.Category == ReminderService.CategoryDuesArrears)
                {
                    Navigator.GoDues(item.MemberId.Value, PickYearMonth(item));
                    return;
                }
                // 未参加组织生活提醒（无具体活动可定位）与当月入党周年：定位到党员档案。
                Navigator.GoMember(item.MemberId.Value);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "首页提醒跳转失败");
                Alert("无法跳转到对应记录：" + ex.Message);
            }
        }

        /// <summary>取提醒项涉及的最近一个有会/未缴月份（yyyy-MM）；没有合法月份时回退到当月。</summary>
        private static string PickYearMonth(ReminderItem item)
        {
            string best = null;
            var ex = item as ReminderItemEx;
            if (ex != null && ex.MonthList != null)
            {
                foreach (string m in ex.MonthList)
                {
                    string s = (m ?? "").Trim();
                    if (IsYearMonth(s) && (best == null || string.CompareOrdinal(s, best) > 0)) best = s;
                }
            }
            if (best == null && !string.IsNullOrEmpty(item.Extra2))
            {
                string[] parts = item.Extra2.Split(new char[] { '、', ',', '，', ';', '；', ' ' }, StringSplitOptions.RemoveEmptyEntries);
                foreach (string part in parts)
                {
                    string s = part.Trim();
                    if (IsYearMonth(s) && (best == null || string.CompareOrdinal(s, best) > 0)) best = s;
                }
            }
            return best ?? DateTime.Today.ToString("yyyy-MM", CultureInfo.InvariantCulture);
        }

        private static bool IsYearMonth(string s)
        {
            if (s == null || s.Length != 7 || s[4] != '-') return false;
            int y, m;
            return int.TryParse(s.Substring(0, 4), out y) && int.TryParse(s.Substring(5, 2), out m) && y >= 2000 && y <= 2200 && m >= 1 && m <= 12;
        }
    }
}
