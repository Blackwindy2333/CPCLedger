using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Services;
using PartyLedger.Utils;

namespace PartyLedger.UI
{
    /// <summary>
    /// 主窗体：左侧固定 7 个模块导航，预创建并缓存 7 个页面；实现 INavigator 供提醒/详情跨模块跳转定位。
    /// </summary>
    public class MainForm : Form, INavigator
    {
        private const string OnboardingKey = "OnboardingCompleted";
        private const string MaskKey = "IdCardMaskInList";

        private readonly MenuStrip _menu = new MenuStrip();
        private readonly Panel _header = new Panel();
        private readonly Panel _navPanel = new Panel();
        private readonly TreeView _tree = new TreeView();
        private readonly Panel _content = new Panel();
        private readonly StatusStrip _status = new StatusStrip();
        private readonly ToolStripStatusLabel _statusMembers = new ToolStripStatusLabel();
        private readonly ToolStripStatusLabel _statusDues = new ToolStripStatusLabel();
        private readonly ToolStripStatusLabel _statusRemind = new ToolStripStatusLabel();
        private readonly ToolStripStatusLabel _statusReady = new ToolStripStatusLabel();
        private readonly Label _headerSub = new Label();
        private readonly Label _dateLabel = new Label();
        private ToolStripMenuItem _memberMaskItem;

        private readonly Dictionary<PageKey, AppPageBase> _pages = new Dictionary<PageKey, AppPageBase>();
        private readonly Dictionary<PageKey, TreeNode> _nodes = new Dictionary<PageKey, TreeNode>();
        private AppPageBase _currentPage;
        private bool _suppressTree;
        private bool _activating;
        private bool _startupChecked;
        private bool _statusBusy;

        private static readonly PageKey[] NavOrder = new PageKey[]
        {
            PageKey.Home, PageKey.Members, PageKey.Committee, PageKey.Activities,
            PageKey.Dues, PageKey.Funds, PageKey.Settings
        };

        public MainForm()
        {
            Theme.ApplyForm(this);
            Text = "党员台账管理系统";
            StartPosition = FormStartPosition.CenterScreen;
            Size = new Size(1280, 800);
            MinimumSize = new Size(1040, 680);
            WindowState = FormWindowState.Normal;
            KeyPreview = true;
            DoubleBuffered = true;

            BuildMenu();
            BuildHeader();
            BuildNav();
            BuildStatus();
            BuildContent();

            // 添加顺序与 Dock 的逆序布局配合：菜单顶部 → 状态栏底部 → 页头 → 左侧导航 → 内容填充。
            Controls.Add(_content);
            Controls.Add(_navPanel);
            Controls.Add(_header);
            Controls.Add(_status);
            Controls.Add(_menu);
            MainMenuStrip = _menu;

            CreatePages();
            SelectTreeNode(PageKey.Home, false);
            UpdateBranding();
            LayoutStatusItems();
        }

        // ------------------------------------------------------------------ 构建界面
        private void BuildMenu()
        {
            _menu.Dock = DockStyle.Top;
            _menu.BackColor = Color.White;
            _menu.RenderMode = ToolStripRenderMode.System;
            _menu.Padding = new Padding(8, 2, 0, 2);

            var fileMenu = new ToolStripMenuItem("文件(&F)");
            fileMenu.DropDownItems.Add(MakeMenuItem("导入党员 Excel...", OnImportMemberExcel));
            var exportMenu = new ToolStripMenuItem("导出中心");
            exportMenu.DropDownItems.Add(MakeMenuItem("党员名册及党费明细 Excel...", OnExportRosterExcel));
            exportMenu.DropDownItems.Add(MakeMenuItem("打开 Export 导出文件夹", OnOpenExportFolder));
            fileMenu.DropDownItems.Add(exportMenu);
            fileMenu.DropDownItems.Add(new ToolStripSeparator());
            fileMenu.DropDownItems.Add(MakeMenuItem("手动备份数据库...", OnManualBackup));
            fileMenu.DropDownItems.Add(MakeMenuItem("从备份恢复数据库...", OnRestoreDatabase));
            fileMenu.DropDownItems.Add(new ToolStripSeparator());
            fileMenu.DropDownItems.Add(MakeMenuItem("退出", delegate { Close(); }));

            var viewMenu = new ToolStripMenuItem("视图(&V)");
            var refreshItem = MakeMenuItem("刷新当前页", delegate { RefreshCurrentPage(); });
            refreshItem.ShortcutKeyDisplayString = "F5";
            viewMenu.DropDownItems.Add(refreshItem);
            _memberMaskItem = MakeMenuItem("切换身份证号脱敏显示", delegate { OnToggleMask(); });
            _memberMaskItem.CheckOnClick = false;
            _memberMaskItem.Checked = true;
            viewMenu.DropDownItems.Add(_memberMaskItem);

            var helpMenu = new ToolStripMenuItem("帮助(&H)");
            helpMenu.DropDownItems.Add(MakeMenuItem("关于与快捷键说明", OnAbout));

            _menu.Items.Add(fileMenu);
            _menu.Items.Add(viewMenu);
            _menu.Items.Add(helpMenu);
        }

        private static ToolStripMenuItem MakeMenuItem(string text, EventHandler handler)
        {
            var item = new ToolStripMenuItem(text);
            if (handler != null) item.Click += handler;
            return item;
        }

        private void BuildHeader()
        {
            _header.Dock = DockStyle.Top;
            _header.Height = 62;
            _header.BackColor = Color.White;
            _header.Paint += delegate(object s, PaintEventArgs e)
            {
                using (var pen = new Pen(Color.FromArgb(228, 230, 234)))
                    e.Graphics.DrawLine(pen, 0, _header.Height - 1, _header.Width, _header.Height - 1);
            };

            var accent = new Panel();
            accent.BackColor = Theme.Primary;
            accent.Location = new Point(0, 0);
            accent.Size = new Size(6, 62);
            accent.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Bottom;
            _header.Controls.Add(accent);

            var title = new Label();
            title.AutoSize = true;
            title.Text = "党员台账管理系统";
            title.Font = new Font(Theme.BaseFont.FontFamily, 16F, FontStyle.Bold);
            title.ForeColor = Theme.TextMain;
            title.Location = new Point(24, 9);
            _header.Controls.Add(title);

            _headerSub.AutoSize = true;
            _headerSub.Font = new Font(Theme.BaseFont.FontFamily, 9F, FontStyle.Regular);
            _headerSub.ForeColor = Theme.TextMuted;
            _headerSub.Location = new Point(26, 38);
            _headerSub.Text = "请先在【设置与备份】完成初始化向导";
            _header.Controls.Add(_headerSub);

            _dateLabel.Dock = DockStyle.Right;
            _dateLabel.Width = 300;
            _dateLabel.TextAlign = ContentAlignment.MiddleRight;
            _dateLabel.Padding = new Padding(0, 0, 20, 0);
            _dateLabel.Font = new Font(Theme.BaseFont.FontFamily, 9.5F, FontStyle.Regular);
            _dateLabel.ForeColor = Theme.TextMuted;
            _dateLabel.Text = "";
            _header.Controls.Add(_dateLabel);
            _dateLabel.BringToFront();
        }

        private void BuildNav()
        {
            _navPanel.Dock = DockStyle.Left;
            _navPanel.Width = 185;
            _navPanel.BackColor = Color.White;
            _navPanel.Paint += delegate(object s, PaintEventArgs e)
            {
                using (var pen = new Pen(Color.FromArgb(228, 230, 234)))
                    e.Graphics.DrawLine(pen, _navPanel.Width - 1, 0, _navPanel.Width - 1, _navPanel.Height);
            };

            var navTitle = new Label();
            navTitle.Dock = DockStyle.Top;
            navTitle.Height = 38;
            navTitle.BackColor = Theme.Primary;
            navTitle.ForeColor = Color.White;
            navTitle.Font = new Font(Theme.BaseFont.FontFamily, 10F, FontStyle.Bold);
            navTitle.TextAlign = ContentAlignment.MiddleLeft;
            navTitle.Padding = new Padding(16, 0, 0, 0);
            navTitle.Text = "模块导航";
            _navPanel.Controls.Add(navTitle);

            _tree.Dock = DockStyle.Fill;
            _tree.BorderStyle = BorderStyle.None;
            _tree.BackColor = Color.White;
            _tree.ForeColor = Theme.TextMain;
            _tree.Font = new Font(Theme.BaseFont.FontFamily, 10.5F, FontStyle.Regular);
            _tree.FullRowSelect = true;
            _tree.HideSelection = false;
            _tree.ShowLines = false;
            _tree.ShowPlusMinus = false;
            _tree.ShowRootLines = false;
            _tree.ShowNodeToolTips = false;
            _tree.ItemHeight = Theme.ScalePixels(_tree, 38);
            _tree.Indent = 0;
            _tree.Padding = new Padding(0, 6, 0, 0);
            _tree.AfterSelect += TreeAfterSelect;
            _navPanel.Controls.Add(_tree);
            _tree.BringToFront();

            string[] texts = new string[]
            {
                "首页与提醒", "党员信息管理", "支部委员会会议", "学习会议活动",
                "党费收缴", "支部费用收支", "设置与备份"
            };
            for (int i = 0; i < NavOrder.Length; i++)
            {
                var node = new TreeNode("  " + texts[i]);
                node.Tag = NavOrder[i];
                node.ToolTipText = texts[i];
                _nodes[NavOrder[i]] = node;
                _tree.Nodes.Add(node);
            }
        }

        private void BuildStatus()
        {
            _status.Dock = DockStyle.Bottom;
            _status.SizingGrip = false;
            _status.BackColor = Color.FromArgb(248, 249, 251);
            _status.ForeColor = Theme.TextMain;
            _status.Font = new Font(Theme.BaseFont.FontFamily, 9F, FontStyle.Regular);
            _status.Padding = new Padding(8, 0, 8, 0);
            // StatusStrip 自带的高 DPI 适配不会放大工具项的固定高度：
            // 字体已是 32px 时默认高度仍为 22px / 12px，文字会被裁成一条。
            // 关闭自动尺寸并给出 96 DPI 设计值，由 WinForms 原生自动缩放换算。
            _status.AutoSize = false;
            // 这里是 96 DPI 逻辑尺寸：WinForms 原生自动缩放会把它们换算到当前 DPI。
            _status.Height = 28;

            ToolStripStatusLabel[] labels = new ToolStripStatusLabel[] { _statusMembers, _statusDues, _statusRemind, _statusReady };
            foreach (var lab in labels)
            {
                lab.AutoSize = false;
                lab.Height = 22;
                lab.TextAlign = ContentAlignment.MiddleLeft;
                lab.ForeColor = Theme.TextMain;
                _status.Items.Add(lab);
            }
            _statusMembers.BorderSides = ToolStripStatusLabelBorderSides.Right;
            _statusDues.BorderSides = ToolStripStatusLabelBorderSides.Right;
            _statusRemind.BorderSides = ToolStripStatusLabelBorderSides.Right;
            _statusMembers.Padding = new Padding(4, 0, 8, 0);
            _statusDues.Padding = new Padding(8, 0, 8, 0);
            _statusRemind.Padding = new Padding(8, 0, 8, 0);
            _statusReady.Padding = new Padding(8, 0, 4, 0);
            _statusReady.Spring = true;
            _statusMembers.Text = "在册党员 — 人（已转出 — 人）";
            _statusDues.Text = "本月党费 —";
            _statusRemind.Text = "提醒 — 条";
            _statusReady.Text = "就绪";
            _status.Resize += delegate { LayoutStatusItems(); };
        }

        private void LayoutStatusItems()
        {
            int w = Math.Max(600, _status.ClientSize.Width - 28);
            _statusMembers.Width = (int)(w * 0.26);
            _statusDues.Width = (int)(w * 0.25);
            _statusRemind.Width = (int)(w * 0.15);
            _statusReady.Width = Math.Max(60, w - _statusMembers.Width - _statusDues.Width - _statusRemind.Width);
        }

        private void BuildContent()
        {
            _content.Dock = DockStyle.Fill;
            _content.BackColor = Theme.WindowBack;
            _content.Padding = new Padding(0);
        }

        private void CreatePages()
        {
            AddPage(new HomeReminderPage(this));
            AddPage(new MemberListPage(this));
            AddPage(new CommitteeMeetingPage(this));
            AddPage(new ActivityListPage(this));
            AddPage(new DuesManagePage(this));
            AddPage(new FundManagePage(this));
            AddPage(new SettingsBackupPage(this));
        }

        private void AddPage(AppPageBase page)
        {
            if (page == null) return;
            page.Dock = DockStyle.Fill;
            page.Visible = false;
            _pages[page.Key] = page;
            _content.Controls.Add(page);
        }

        // ------------------------------------------------------------------ 启动检查
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            Logger.Info("主窗体显示，应用启动完成");
            if (_startupChecked) return;
            _startupChecked = true;
            RunStartupChecks();
        }

        private void RunStartupChecks()
        {
            try
            {
                string completed = AppServices.Settings.GetString(OnboardingKey, "0");
                if (!string.Equals(completed, "1", StringComparison.Ordinal))
                {
                    using (var onboarding = new OnboardingForm(AppServices.Settings))
                    {
                        onboarding.ShowDialog(this);
                    }
                    UpdateBranding();
                    RefreshStatus();
                }

                ReminderBundle bundle = null;
                try { bundle = AppServices.Reminders.BuildBundle(); }
                catch (Exception ex) { Logger.Error(ex, "启动提醒检查生成数据失败"); }

                if (bundle != null && bundle.HasStartupPopup)
                {
                    using (var popup = new ReminderPopupForm(bundle, this))
                    {
                        DialogResult r = popup.ShowDialog(this);
                        if (r == DialogResult.Retry) Navigate(PageKey.Home);
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "启动检查处理失败");
                MessageBox.Show(this, "启动检查未完全完成：" + ex.Message + "\r\n\r\n程序仍可继续使用，可到【首页与提醒】查看提醒。",
                    "启动检查", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                UpdateBranding();
                RefreshStatus();
            }
        }

        // ------------------------------------------------------------------ 页面导航
        private void TreeAfterSelect(object sender, TreeViewEventArgs e)
        {
            if (_suppressTree || e.Node == null) return;
            PageKey key;
            if (e.Node.Tag is PageKey) key = (PageKey)e.Node.Tag;
            else return;
            Navigate(key);
        }

        private void SelectTreeNode(PageKey page, bool raiseEvent)
        {
            TreeNode node;
            if (!_nodes.TryGetValue(page, out node)) return;
            bool old = _suppressTree;
            if (!raiseEvent) _suppressTree = true;
            try { _tree.SelectedNode = node; }
            finally { _suppressTree = old; }
        }

        private bool CanLeaveCurrentPage()
        {
            if (_currentPage == null) return true;
            try
            {
                Type t = _currentPage.GetType();
                PropertyInfo hasProp = t.GetProperty("HasUnsavedChanges", BindingFlags.Public | BindingFlags.Instance);
                if (hasProp == null || hasProp.PropertyType != typeof(bool)) return true;
                bool has = (bool)hasProp.GetValue(_currentPage, null);
                if (!has) return true;
                MethodInfo m = t.GetMethod("SavePendingChanges", BindingFlags.Public | BindingFlags.Instance, null, Type.EmptyTypes, null);
                if (m == null || m.ReturnType != typeof(bool)) return true;
                return (bool)m.Invoke(_currentPage, null);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "检查当前页面未保存修改失败");
                return true;
            }
        }

        public void Navigate(PageKey page)
        {
            AppPageBase target;
            if (!_pages.TryGetValue(page, out target) || target == null) return;
            if (ReferenceEquals(target, _currentPage))
            {
                SelectTreeNode(page, false);
                ActivateCurrent();
                return;
            }
            if (!CanLeaveCurrentPage())
            {
                if (_currentPage != null) SelectTreeNode(_currentPage.Key, false);
                return;
            }
            if (_currentPage != null) _currentPage.Visible = false;
            _currentPage = target;
            target.Visible = true;
            target.BringToFront();
            SelectTreeNode(page, false);
            ActivateCurrent();
        }

        private void ActivateCurrent()
        {
            if (_activating) return;
            _activating = true;
            try
            {
                if (_currentPage != null)
                {
                    try { _currentPage.OnActivated(); }
                    catch (Exception ex)
                    {
                        Logger.Error(ex, "刷新页面失败：" + _currentPage.Key);
                        ShowFriendlyError("加载页面时出现问题：" + ex.Message);
                    }
                }
                UpdateBranding();
                RefreshStatus();
            }
            finally { _activating = false; }
        }

        public void RefreshAll()
        {
            ActivateCurrent();
        }

        public void RefreshCurrentPage()
        {
            ActivateCurrent();
        }

        public void GoMember(long memberId)
        {
            Navigate(PageKey.Members);
            var target = _currentPage as IMemberTarget;
            if (target == null) _currentPage = _pages[PageKey.Members] as AppPageBase;
            target = _currentPage as IMemberTarget;
            if (target != null)
            {
                try { target.FocusMember(memberId); }
                catch (Exception ex) { Logger.Error(ex, "定位党员失败：" + memberId); }
            }
        }

        public void GoDues(long memberId, string yearMonth)
        {
            Navigate(PageKey.Dues);
            var target = _currentPage as IDuesTarget;
            if (target != null)
            {
                try { target.FocusMemberMonth(memberId, yearMonth); }
                catch (Exception ex) { Logger.Error(ex, "定位党费登记格失败：" + memberId + " " + yearMonth); }
            }
        }

        public void GoActivity(long activityId)
        {
            Activity a = null;
            try { a = AppServices.Activities.GetActivity(activityId); }
            catch (Exception ex) { Logger.Warn("跳转活动前读取活动失败：" + activityId + "；" + ex.Message); }
            if (a == null)
            {
                MessageBox.Show(this, "未找到要定位的会议活动（可能已被删除）。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            bool committee = string.Equals(a.TypeCode, ActivityTypes.BranchCommittee, StringComparison.OrdinalIgnoreCase);
            Navigate(committee ? PageKey.Committee : PageKey.Activities);
            var target = _currentPage as IActivityTarget;
            if (target != null)
            {
                try { target.FocusActivity(activityId); }
                catch (Exception ex) { Logger.Error(ex, "定位会议活动失败：" + activityId); }
            }
        }

        // ------------------------------------------------------------------ 标题与状态栏
        private void UpdateBranding()
        {
            string branch = "";
            try { branch = (AppServices.Settings.GetString("BranchFullName", "") ?? "").Trim(); }
            catch (Exception ex) { Logger.Warn("读取支部全称失败：" + ex.Message); }
            Text = string.IsNullOrEmpty(branch) ? "党员台账管理系统" : "党员台账管理系统 - " + branch;
            _headerSub.Text = string.IsNullOrEmpty(branch) ? "请先在【设置与备份】完成初始化向导" : branch;
            _dateLabel.Text = DateTime.Today.ToString("yyyy年M月d日 dddd", new CultureInfo("zh-CN"));
            try
            {
                if (_memberMaskItem != null)
                    _memberMaskItem.Checked = AppServices.Settings.GetBool(MaskKey, true);
            }
            catch (Exception ex) { Logger.Warn("读取脱敏设置失败：" + ex.Message); }
        }

        private void RefreshStatus()
        {
            if (_statusBusy) return;
            _statusBusy = true;
            try
            {
                try
                {
                    List<Member> all = AppServices.Members.GetAll(null, "All") ?? new List<Member>();
                    int on = 0, off = 0;
                    foreach (Member m in all) { if (m.IsOnRoster) on++; else off++; }
                    _statusMembers.Text = "在册党员 " + on + " 人（已转出 " + off + " 人）";
                }
                catch (Exception ex)
                {
                    Logger.Warn("刷新状态栏党员统计失败：" + ex.Message);
                    _statusMembers.Text = "在册党员 — 人（已转出 — 人）";
                }

                try
                {
                    string ym = DateTime.Today.ToString("yyyy-MM");
                    DuesMonthSummary s = AppServices.Dues.GetMonthSummary(ym, false);
                    _statusDues.Text = "本月党费已缴 " + s.PaidCount + "/基数" + s.BaseCount + "（“/”" + s.SlashCount + "人）";
                }
                catch (Exception ex)
                {
                    Logger.Warn("刷新状态栏本月党费失败：" + ex.Message);
                    _statusDues.Text = "本月党费 —";
                }

                try
                {
                    ReminderBundle b = AppServices.Reminders.BuildBundle();
                    int count = b == null ? 0 : b.DuesArrears.Count + b.OrgLifeAbsence.Count + b.PoliticalBirthday.Count;
                    _statusRemind.Text = "提醒 " + count + " 条";
                }
                catch (Exception ex)
                {
                    Logger.Warn("刷新状态栏提醒条数失败：" + ex.Message);
                    _statusRemind.Text = "提醒 — 条";
                }
                _statusReady.Text = "就绪";
            }
            finally { _statusBusy = false; }
        }

        // ------------------------------------------------------------------ 菜单命令
        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.F5)
            {
                RefreshCurrentPage();
                return true;
            }
            if (keyData == (Keys.Control | Keys.N))
            {
                HandleShortcutNew();
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private void HandleShortcutNew()
        {
            if (_currentPage == null) return;
            try { _currentPage.HandleShortcutNew(); }
            catch (Exception ex)
            {
                Logger.Error(ex, "快捷键新增失败：" + _currentPage.Key);
                ShowFriendlyError("无法执行新增操作：" + ex.Message);
            }
        }

        private void OnImportMemberExcel(object sender, EventArgs e)
        {
            Navigate(PageKey.Members);
            var page = _currentPage as MemberListPage;
            if (page == null) return;
            try { page.OpenImportExcelDialog(); }
            catch (Exception ex) { LogAndShow(ex, "打开党员 Excel 导入失败"); }
        }

        private void OnExportRosterExcel(object sender, EventArgs e)
        {
            Navigate(PageKey.Members);
            var page = _currentPage as MemberListPage;
            if (page == null) return;
            try { page.ExportRosterExcel(); }
            catch (Exception ex) { LogAndShow(ex, "导出党员名册失败"); }
        }

        private void OnOpenExportFolder(object sender, EventArgs e)
        {
            OpenFolder(AppPaths.ExportDir);
        }

        private void OpenFolder(string dir)
        {
            try
            {
                Directory.CreateDirectory(dir);
                Process.Start("explorer.exe", "\"" + dir + "\"");
            }
            catch (Exception ex) { LogAndShow(ex, "打开文件夹失败"); }
        }

        private void OnManualBackup(object sender, EventArgs e)
        {
            try
            {
                Directory.CreateDirectory(AppPaths.BackupDir);
                using (var sfd = new SaveFileDialog())
                {
                    sfd.Title = "手动备份数据库";
                    sfd.Filter = "SQLite 数据库备份 (*.db)|*.db";
                    sfd.DefaultExt = "db";
                    sfd.AddExtension = true;
                    sfd.OverwritePrompt = true;
                    sfd.InitialDirectory = AppPaths.BackupDir;
                    sfd.FileName = BackupService.SuggestBackupFileName();
                    if (sfd.ShowDialog(this) != DialogResult.OK) return;
                    string dest = sfd.FileName;
                    Cursor = Cursors.WaitCursor;
                    try
                    {
                        string saved = AppServices.Backups.CreateManualBackup(dest);
                        long size = 0;
                        try { size = new FileInfo(saved).Length; } catch { }
                        Logger.Info("手动备份数据库成功：" + saved);
                        MessageBox.Show(this, "手动备份成功。\r\n\r\n文件：" + saved + "\r\n大小：" + FormatSize(size),
                            "备份数据库", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    finally { Cursor = Cursors.Default; }
                }
            }
            catch (BusinessException ex) { ShowFriendlyError(ex.Message); }
            catch (Exception ex) { LogAndShow(ex, "手动备份数据库失败"); }
        }

        private void OnRestoreDatabase(object sender, EventArgs e)
        {
            try
            {
                Directory.CreateDirectory(AppPaths.BackupDir);
                using (var ofd = new OpenFileDialog())
                {
                    ofd.Title = "选择要恢复的备份文件";
                    ofd.Filter = "SQLite 数据库备份 (*.db)|*.db|所有文件 (*.*)|*.*";
                    ofd.InitialDirectory = AppPaths.BackupDir;
                    ofd.CheckFileExists = true;
                    ofd.Multiselect = false;
                    if (ofd.ShowDialog(this) != DialogResult.OK) return;
                    string file = ofd.FileName;
                    var confirm = MessageBox.Show(this,
                        "恢复将用备份文件覆盖当前数据库（当前库会先自动备份为 safety_...）。恢复后软件将自动重启。是否继续？\r\n\r\n所选备份：" + Path.GetFileName(file),
                        "从备份恢复数据库", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
                    if (confirm != DialogResult.Yes) return;
                    Cursor = Cursors.WaitCursor;
                    try
                    {
                        Logger.Warn("用户确认从备份恢复数据库：" + file);
                        // 成功时 BackupService 默认 RestartAction 会启动新进程并正常退出当前进程。
                        BackupRestoreResult r = AppServices.Backups.RestoreFromDb(file);
                        Cursor = Cursors.Default;
                        if (r != null && !r.RestartActionInvoked)
                        {
                            MessageBox.Show(this, (r.Message ?? "数据库已恢复。") + "\r\n\r\n请手动关闭并重新打开软件。",
                                "恢复完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                    }
                    finally { Cursor = Cursors.Default; }
                }
            }
            catch (BusinessException ex) { ShowFriendlyError(ex.Message); }
            catch (Exception ex) { LogAndShow(ex, "从备份恢复数据库失败"); }
        }

        private void OnToggleMask()
        {
            try
            {
                bool old = AppServices.Settings.GetBool(MaskKey, true);
                bool now = !old;
                AppServices.Settings.Set(MaskKey, now ? "1" : "0");
                if (_memberMaskItem != null) _memberMaskItem.Checked = now;
                Logger.Info("身份证号列表脱敏显示已" + (now ? "开启" : "关闭"));
                if (_currentPage != null && _currentPage.Key == PageKey.Members)
                    _currentPage.OnActivated();
            }
            catch (Exception ex) { LogAndShow(ex, "切换身份证号脱敏显示失败"); }
        }

        private void OnAbout(object sender, EventArgs e)
        {
            string version = "1.0.0";
            try
            {
                var v = Assembly.GetExecutingAssembly().GetName().Version;
                if (v != null) version = v.Major + "." + v.Minor + "." + v.Build;
            }
            catch { }
            string text =
                "党员台账管理系统  v" + version + "\r\n" +
                "面向基层党支部的党员、会议活动、党费与经费台账工具\r\n" +
                "运行于 .NET Framework 4.8 / SQLite 本地单机\r\n\r\n" +
                "快捷键\r\n" +
                "  F5          刷新当前页面\r\n" +
                "  Ctrl + N    当前模块新增\r\n" +
                "  提醒列表双击  跳转到党员、党费登记或对应会议活动\r\n\r\n" +
                "数据文件：Data\\party.db（请定期使用【文件 → 手动备份数据库】备份）\r\n" +
                "所有提醒仅供核查，不代表纪律处理或组织认定。";
            MessageBox.Show(this, text, "关于与快捷键说明", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private static string FormatSize(long bytes)
        {
            if (bytes < 1024) return bytes + " 字节";
            if (bytes < 1024 * 1024) return (bytes / 1024d).ToString("0.0") + " KB";
            return (bytes / 1024d / 1024d).ToString("0.00") + " MB";
        }

        private void ShowFriendlyError(string message)
        {
            MessageBox.Show(this, string.IsNullOrEmpty(message) ? "操作失败，请稍后重试。" : message,
                "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        private void LogAndShow(Exception ex, string title)
        {
            Logger.Error(ex, title);
            string msg = ex is BusinessException ? ex.Message : (title + "：" + ex.Message);
            ShowFriendlyError(msg);
        }
    }
}
