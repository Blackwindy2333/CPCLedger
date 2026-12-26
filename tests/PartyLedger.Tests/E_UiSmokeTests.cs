using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Export;
using PartyLedger.Models;
using PartyLedger.Services;
using PartyLedger.UI;
using Xunit;

namespace PartyLedger.Tests
{
    /// <summary>
    /// E 组第 56 条（计划 §14.2）：STA UI 冒烟。
    /// 所有窗体均为非模态 Show() + DoEvents()，不调用 ShowDialog；结束后统一 Close()/Dispose()。
    /// 注意：MainForm 的 OnShown 会执行启动检查（未完成向导会弹模态向导、有欠缴/未参会会弹提醒框），
    /// 因此本测试先把 OnboardingCompleted 置 1 且库中不预置党员/活动，避免任何模态对话阻塞。
    /// </summary>
    public class E_UiSmokeTests
    {
        private const BindingFlags AnyInstance = BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public;

        private static readonly string[] ExpectedNavTexts = new string[]
        {
            "首页与提醒", "党员信息管理", "支部委员会会议", "学习会议活动", "党费收缴", "支部费用收支", "设置与备份"
        };

        private static readonly PageKey[] ExpectedNavKeys = new PageKey[]
        {
            PageKey.Home, PageKey.Members, PageKey.Committee, PageKey.Activities, PageKey.Dues, PageKey.Funds, PageKey.Settings
        };

        private static object GetField(object target, string name)
        {
            Assert.NotNull(target);
            Type t = target.GetType();
            while (t != null)
            {
                FieldInfo f = t.GetField(name, AnyInstance | BindingFlags.DeclaredOnly);
                if (f != null) return f.GetValue(target);
                t = t.BaseType;
            }
            return null;
        }

        private static IEnumerable<Control> AllControls(Control root)
        {
            if (root == null) yield break;
            var stack = new Stack<Control>();
            stack.Push(root);
            while (stack.Count > 0)
            {
                Control c = stack.Pop();
                yield return c;
                foreach (Control child in c.Controls) stack.Push(child);
            }
        }

        /// <summary>递归断言某控件树内所有 DataGridView 均 AutoGenerateColumns == false；返回网格数量。</summary>
        private static int AssertNoAutoGenerateColumns(Control root, string label)
        {
            int grids = 0;
            foreach (Control c in AllControls(root))
            {
                DataGridView g = c as DataGridView;
                if (g == null) continue;
                grids++;
                Assert.True(g.AutoGenerateColumns == false,
                    label + "：DataGridView(" + (string.IsNullOrEmpty(g.Name) ? "未命名" : g.Name) + ") 的 AutoGenerateColumns 应为 false，实际为 true");
            }
            return grids;
        }

        private static bool HasText(Control root, string fragment)
        {
            foreach (Control c in AllControls(root))
            {
                string text = c.Text;
                if (!string.IsNullOrEmpty(text) && text.IndexOf(fragment, StringComparison.Ordinal) >= 0) return true;
            }
            return false;
        }

        /// <summary>把页面挂到一个临时宿主窗体上显示，结束后关闭宿主。</summary>
        private static void WithHostedPage(Control page, string title, Action<Form, Control> body)
        {
            using (var host = new Form())
            {
                host.Text = title;
                host.ShowInTaskbar = false;
                host.StartPosition = FormStartPosition.Manual;
                host.Location = new Point(40, 40);
                host.Size = new Size(1280, 760);
                host.BackColor = Theme.WindowBack;
                host.Font = Theme.BaseFont;
                page.Dock = DockStyle.Fill;
                host.Controls.Add(page);
                try
                {
                    host.Show();
                    Application.DoEvents();
                    body(host, page);
                }
                finally
                {
                    try { host.Close(); } catch { }
                    Application.DoEvents();
                }
            }
        }

        [Fact]
        public void T56_StaUiSmoke_AllPagesAndForms()
        {
            TestHelpers.RunInSta(delegate
            {
                using (var env = new TestEnv())
                {
                    AppPaths.EnsureDirectories();
                    var settings = new SettingsService(env.Db);
                    settings.Set("OnboardingCompleted", "1");
                    settings.Set("BranchFullName", "界面冒烟测试支部");

                    var created = new List<Control>();

                    // ======================================================
                    // 1) MainForm：非模态显示，依次切换到 7 个一级导航页
                    // ======================================================
                    var main = new MainForm();
                    created.Add(main);
                    try
                    {
                        main.Show();
                        Application.DoEvents();
                        Assert.True(main.Visible, "MainForm 显示后应可见");
                        Assert.Contains("界面冒烟测试支部", main.Text);

                        // 菜单栏（顶部）应存在主菜单
                        MenuStrip menu = main.Controls.OfType<MenuStrip>().FirstOrDefault();
                        Assert.NotNull(menu);
                        Assert.True(menu.Items.Count >= 3, "主菜单至少应包含 文件/视图/帮助 三个顶级菜单");

                        // 左侧导航树：7 个节点，文本与顺序符合计划
                        TreeView tree = main.Controls.OfType<Panel>()
                            .SelectMany(p => p.Controls.OfType<TreeView>()).FirstOrDefault();
                        if (tree == null)
                        {
                            foreach (Control c in AllControls(main))
                            {
                                TreeView tv = c as TreeView;
                                if (tv != null) { tree = tv; break; }
                            }
                        }
                        Assert.NotNull(tree);
                        Assert.Equal(7, tree.Nodes.Count);
                        for (int i = 0; i < ExpectedNavTexts.Length; i++)
                        {
                            Assert.Equal(ExpectedNavTexts[i], (tree.Nodes[i].Text ?? "").Trim());
                            Assert.Equal(ExpectedNavKeys[i], (PageKey)tree.Nodes[i].Tag);
                        }

                        var pages = GetField(main, "_pages") as Dictionary<PageKey, AppPageBase>;
                        Assert.NotNull(pages);
                        Assert.Equal(7, pages.Count);
                        foreach (PageKey key in ExpectedNavKeys)
                        {
                            Assert.True(pages.ContainsKey(key), "MainForm 缺少一级页面：" + key);
                            Assert.NotNull(pages[key]);
                            Assert.Equal(key, pages[key].Key);
                        }
                        // 7 个页面类型齐备
                        Assert.IsType<HomeReminderPage>(pages[PageKey.Home]);
                        Assert.IsType<MemberListPage>(pages[PageKey.Members]);
                        Assert.IsType<CommitteeMeetingPage>(pages[PageKey.Committee]);
                        Assert.IsType<ActivityListPage>(pages[PageKey.Activities]);
                        Assert.IsType<DuesManagePage>(pages[PageKey.Dues]);
                        Assert.IsType<FundManagePage>(pages[PageKey.Funds]);
                        Assert.IsType<SettingsBackupPage>(pages[PageKey.Settings]);

                        // 依次用导航树选中全部 7 个节点（触发真实 AfterSelect → Navigate）
                        for (int i = 0; i < ExpectedNavKeys.Length; i++)
                        {
                            tree.SelectedNode = null;
                            Application.DoEvents();
                            tree.SelectedNode = tree.Nodes[i];
                            Application.DoEvents();

                            PageKey expected = ExpectedNavKeys[i];
                            AppPageBase current = GetField(main, "_currentPage") as AppPageBase;
                            Assert.NotNull(current);
                            Assert.Equal(expected, current.Key);
                            Assert.Same(pages[expected], current);
                            Assert.Same(tree.Nodes[i], tree.SelectedNode);

                            // 当前页可见，其余全部隐藏
                            foreach (PageKey k in ExpectedNavKeys)
                            {
                                AppPageBase p = pages[k];
                                Assert.True(p.Visible == (k == expected),
                                    "切换到 " + expected + " 后，页面 " + k + " 的 Visible 应为 " + (k == expected) + "，实际为 " + p.Visible);
                                Assert.True(p.Parent != null && p.Dock == DockStyle.Fill);
                            }
                        }

                        // 每页内容都应可见且拥有若干子控件
                        foreach (PageKey key in ExpectedNavKeys)
                        {
                            AppPageBase p = pages[key];
                            Assert.True(AllControls(p).Count() > 3, "页面 " + key + " 控件数量过少，疑似未构建界面");
                            Assert.True(AssertNoAutoGenerateColumns(p, "页面 " + key) >= 0);
                        }

                        // 首页、支委会页、党员页、经费页、活动页、党费页、设置页均应有手工列网格（至少部分页面）
                        int totalGridsInMain = AssertNoAutoGenerateColumns(main, "MainForm");
                        Assert.True(totalGridsInMain >= 5, "MainForm 内 DataGridView 数量过少：" + totalGridsInMain);
                    }
                    finally
                    {
                        try { main.Close(); } catch { }
                        Application.DoEvents();
                        try { main.Dispose(); } catch { }
                        Application.DoEvents();
                    }
                    created.Remove(main);

                    // 建一名党员供“编辑党员”表单冒烟使用（此时 MainForm 已关闭，不会触发提醒弹窗）
                    var memberService = new MemberService(env.Db);
                    long memberId = memberService.Save(new Member
                    {
                        Name = "界面冒烟党员",
                        IdCard = "330101199001010099",
                        Phone = "13800000099",
                        JoinDate = new DateTime(2019, 5, 1)
                    });
                    Assert.True(memberId > 0);
                    Member savedMember = memberService.GetById(memberId);
                    Assert.NotNull(savedMember);

                    // ======================================================
                    // 2) MemberEditForm：新建 / 编辑
                    // ======================================================
                    using (var newMemberForm = new MemberEditForm())
                    {
                        newMemberForm.Show();
                        Application.DoEvents();
                        Assert.True(newMemberForm.Visible);
                        Assert.Contains("新增党员", newMemberForm.Text);
                        Assert.Equal(0L, newMemberForm.SavedMemberId);
                        Assert.False(newMemberForm.Saved);
                        Assert.True(AssertNoAutoGenerateColumns(newMemberForm, "MemberEditForm(新建)") >= 0);
                        newMemberForm.Close();
                        Application.DoEvents();
                    }
                    using (var editMemberForm = new MemberEditForm(savedMember))
                    {
                        editMemberForm.Show();
                        Application.DoEvents();
                        Assert.True(editMemberForm.Visible);
                        Assert.Contains("编辑党员", editMemberForm.Text);
                        Assert.True(HasText(editMemberForm, "界面冒烟党员"), "编辑党员表单应回填党员姓名");
                        Assert.Equal(0L, editMemberForm.SavedMemberId);
                        editMemberForm.Close();
                        Application.DoEvents();
                    }

                    // ======================================================
                    // 3) ActivityEditForm：普通模式(false) 与支委模式(true)
                    // ======================================================
                    using (var normal = new ActivityEditForm(false))
                    {
                        normal.Show();
                        Application.DoEvents();
                        Assert.True(normal.Visible);
                        TabControl tabs = GetField(normal, "_tabMain") as TabControl;
                        Assert.NotNull(tabs);
                        string[] normalTitles = tabs.TabPages.Cast<TabPage>().Select(t => t.Text).ToArray();
                        Assert.Contains("基本信息", normalTitles);
                        Assert.Contains("出席人员", normalTitles);
                        Assert.Contains("议题正文与决议", normalTitles);
                        Assert.DoesNotContain("支委落实与分工", normalTitles);
                        Assert.DoesNotContain("民主评议明细", normalTitles); // 默认类型非民主评议，不出现该 Tab
                        Assert.False(HasText(normal, "责任分工与完成时限"), "普通模式不应出现支委专用「责任分工与完成时限」");
                        // 普通模式下只有「出席人员」一个网格（民主评议网格仅在类型为民主评议时才创建）
                        int normalGrids = AssertNoAutoGenerateColumns(normal, "ActivityEditForm(false)");
                        Assert.True(normalGrids >= 1, "ActivityEditForm(false) 应至少包含 1 个手工列网格（出席人员），实际 " + normalGrids);
                        normal.Close();
                        Application.DoEvents();
                    }
                    using (var committee = new ActivityEditForm(true))
                    {
                        committee.Show();
                        Application.DoEvents();
                        Assert.True(committee.Visible);
                        Assert.Contains("支部委员会会议", committee.Text);
                        TabControl tabs = GetField(committee, "_tabMain") as TabControl;
                        Assert.NotNull(tabs);
                        string[] titles = tabs.TabPages.Cast<TabPage>().Select(t => t.Text).ToArray();
                        Assert.Contains("支委落实与分工", titles);
                        Assert.DoesNotContain("民主评议明细", titles);
                        // 找不到民主评议 Tab 可见页
                        foreach (TabPage tp in tabs.TabPages)
                            Assert.DoesNotContain("民主评议", tp.Text);
                        // 能看到「责任分工与完成时限」相关控件
                        Assert.True(HasText(committee, "责任分工与完成时限"), "支委模式应显示「责任分工与完成时限」相关控件");
                        // 支委模式下同样只有「出席人员」一个网格（分工区为文本/控件区，不是网格）
                        int committeeGrids = AssertNoAutoGenerateColumns(committee, "ActivityEditForm(true)");
                        Assert.True(committeeGrids >= 1, "ActivityEditForm(true) 应至少包含 1 个手工列网格（出席人员），实际 " + committeeGrids);
                        committee.Close();
                        Application.DoEvents();
                    }

                    // ======================================================
                    // 4) FundTransactionEditForm
                    // ======================================================
                    using (var txForm = new FundTransactionEditForm())
                    {
                        txForm.Show();
                        Application.DoEvents();
                        Assert.True(txForm.Visible);
                        Assert.True(AssertNoAutoGenerateColumns(txForm, "FundTransactionEditForm") >= 0);
                        txForm.Close();
                        Application.DoEvents();
                    }
                    using (var txForm2 = new FundTransactionEditForm(FundTypes.DF, FundDirections.In, null))
                    {
                        txForm2.Show();
                        Application.DoEvents();
                        Assert.True(txForm2.Visible);
                        txForm2.Close();
                        Application.DoEvents();
                    }

                    // ======================================================
                    // 5) DuesManagePage：循环切换 5 个子 Tab
                    // ======================================================
                    using (var dues = new DuesManagePage(main))
                    {
                        WithHostedPage(dues, "党费收缴冒烟宿主", delegate(Form host, Control page)
                        {
                            dues.OnActivated();
                            Application.DoEvents();
                            TabControl tabs = GetField(dues, "_tabs") as TabControl;
                            Assert.NotNull(tabs);
                            Assert.Equal(5, tabs.TabPages.Count);
                            string[] expectedDuesTabs = new string[] { "按月登记", "年度矩阵", "单人汇总", "单月汇总", "支部年度汇总" };
                            for (int i = 0; i < expectedDuesTabs.Length; i++)
                                Assert.Equal(expectedDuesTabs[i], tabs.TabPages[i].Text);
                            for (int i = 0; i < tabs.TabPages.Count; i++)
                            {
                                tabs.SelectedIndex = i;
                                Application.DoEvents();
                                Assert.Equal(i, tabs.SelectedIndex);
                                Assert.Same(tabs.TabPages[i], tabs.SelectedTab);
                            }
                            Assert.True(AssertNoAutoGenerateColumns(dues, "DuesManagePage") >= 4);
                        });
                    }

                    // ======================================================
                    // 6) CommitteeMeetingPage
                    // ======================================================
                    using (var committeePage = new CommitteeMeetingPage(main))
                    {
                        WithHostedPage(committeePage, "支委会冒烟宿主", delegate(Form host, Control page)
                        {
                            committeePage.OnActivated();
                            Application.DoEvents();
                            Assert.True(committeePage.Visible);
                            Assert.True(AssertNoAutoGenerateColumns(committeePage, "CommitteeMeetingPage") >= 1);
                            // 若有 TabControl，也切换一遍
                            List<TabControl> tabsList = AllControls(committeePage).OfType<TabControl>().ToList();
                            foreach (TabControl tabs in tabsList)
                            {
                                for (int i = 0; i < tabs.TabPages.Count; i++)
                                {
                                    tabs.SelectedIndex = i;
                                    Application.DoEvents();
                                    Assert.Equal(i, tabs.SelectedIndex);
                                }
                            }
                        });
                    }

                    // ======================================================
                    // 7) ExcelImportPreviewForm：构造测试预览列表（含 1 条可导入 + 1 条错误）
                    // ======================================================
                    var previewRows = new List<MemberImportPreviewRow>
                    {
                        new MemberImportPreviewRow
                        {
                            RowNo = 2, Name = "导入预览甲", IdCard = "330101199001010077", RawIdCard = "330101199001010077",
                            Phone = "13800000077", WorkUnit = "冒烟测试单位", AdminDuty = "干事", WorkUnitAddress = "测试路 1 号",
                            JoinDateText = "2020-01-01", JoinDate = new DateTime(2020, 1, 1),
                            JoinBranchDateText = "", LeaveBranchDateText = "", Remark = "",
                            StatusKind = MemberImportStatus.New, ErrorText = "", WarningText = ""
                        },
                        new MemberImportPreviewRow
                        {
                            RowNo = 3, Name = "", IdCard = "12345", RawIdCard = "12345",
                            StatusKind = MemberImportStatus.Error, ErrorText = "姓名不能为空；身份证号长度不足", WarningText = ""
                        }
                    };
                    using (var preview = new ExcelImportPreviewForm(previewRows))
                    {
                        preview.Show();
                        Application.DoEvents();
                        Assert.True(preview.Visible);
                        Assert.Equal(2, preview.PreviewRows.Count);
                        Assert.True(preview.ErrorCount == 1, "预览统计 ErrorCount 应为 1，实际 " + preview.ErrorCount);
                        Assert.True(preview.ImportableCount == 1, "预览统计 ImportableCount 应为 1，实际 " + preview.ImportableCount);
                        Assert.True(preview.ImportSucceeded == false || preview.ImportSucceeded == true); // 仅构造展示，不触发导入
                        DataGridView grid = GetField(preview, "_dgv") as DataGridView;
                        Assert.NotNull(grid);
                        Assert.False(grid.AutoGenerateColumns);
                        Assert.Equal(2, grid.Rows.Count);
                        preview.Close();
                        Application.DoEvents();
                    }
                    using (var emptyPreview = new ExcelImportPreviewForm())
                    {
                        emptyPreview.Show();
                        Application.DoEvents();
                        Assert.True(emptyPreview.Visible);
                        Assert.Equal(0, emptyPreview.PreviewRows.Count);
                        emptyPreview.Close();
                        Application.DoEvents();
                    }

                    foreach (Control c in created)
                    {
                        try { c.Dispose(); } catch { }
                    }
                }
            });
        }
    }
}
