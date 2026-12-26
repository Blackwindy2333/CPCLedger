using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.UI;
using Xunit;

namespace PartyLedger.Tests
{
    /// <summary>
    /// 高 DPI 回归（用户反馈：高分辨率屏幕上文字边缘被裁、字体显得模糊）。
    /// 根因是窗体缩放基线应用过晚，以及 DGV 表头/行高/固定列宽、TreeView 行高、
    /// StatusStrip 高度不随 AutoScaleMode.Font 换算。测试同时覆盖 100% 与 200%。
    /// </summary>
    public class F_HighDpiUiTests
    {
        private static IEnumerable<Control> VisibleControls(Control root)
        {
            var stack = new Stack<Control>();
            stack.Push(root);
            while (stack.Count > 0)
            {
                Control c = stack.Pop();
                if (!c.Visible) continue;
                yield return c;
                foreach (Control child in c.Controls) stack.Push(child);
            }
        }

        private static object Field(object target, string name)
        {
            Type t = target.GetType();
            while (t != null)
            {
                FieldInfo f = t.GetField(name, BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public | BindingFlags.DeclaredOnly);
                if (f != null) return f.GetValue(target);
                t = t.BaseType;
            }
            return null;
        }

        private static int Scaled(int logical, double scale)
        {
            return (int)Math.Round(logical * scale, MidpointRounding.AwayFromZero);
        }

        private static void Pump()
        {
            for (int i = 0; i < 4; i++)
            {
                Application.DoEvents();
                System.Threading.Thread.Sleep(20);
            }
        }

        [Fact]
        public void T57_HighDpi_MetricsScaleOnceAndHeadersStayReadable()
        {
            TestHelpers.RunInSta(delegate
            {
                // 自建最小窗体：验证 ApplyForm 原生一次性缩放与 StyleGrid 的像素换算。
                using (var standalone = new Form())
                {
                    Theme.ApplyForm(standalone);
                    standalone.ClientSize = new Size(600, 300);
                    var grid = new DataGridView { Dock = DockStyle.Fill };
                    var fixedCol = Theme.FixedTextCol("Sample", "应到人数", 48);
                    Theme.StyleGrid(grid);
                    grid.Columns.Add(fixedCol);
                    grid.Columns.Add(Theme.TextCol("Other", "姓名", 80F));
                    standalone.Controls.Add(grid);
                    standalone.Show();
                    Pump();

                    double scale = standalone.DeviceDpi / 96.0;
                    Assert.True(standalone.ClientSize.Width >= Scaled(600, scale) - 2,
                        "窗体应按当前 DPI 只放大一次，实际 ClientWidth=" + standalone.ClientSize.Width + "，DPI=" + standalone.DeviceDpi);
                    Assert.Equal(Scaled(36, scale), grid.ColumnHeadersHeight);
                    Assert.Equal(Scaled(24, scale), grid.RowTemplate.Height);
                    Assert.True(fixedCol.Width >= fixedCol.HeaderCell.PreferredSize.Width,
                        "固定列应至少等于表头首选宽度，避免高 DPI 下逐字换行：width=" + fixedCol.Width + " pref=" + fixedCol.HeaderCell.PreferredSize.Width);
                    standalone.Close();
                }

                using (var env = new TestEnv())
                {
                    AppPaths.EnsureDirectories();
                    var settings = new SettingsService(env.Db);
                    settings.Set("OnboardingCompleted", "1");
                    var createdTextDisplay = false;
                    using (var main = new MainForm())
                    {
                        main.Show();
                        Pump();
                        double scale = main.DeviceDpi / 96.0;
                        Assert.True(scale >= 1.0);

                        var tree = (TreeView)Field(main, "_tree");
                        Assert.NotNull(tree);
                        Assert.True(tree.ItemHeight >= Scaled(38, scale),
                            "导航树行高应随 DPI 放大：itemH=" + tree.ItemHeight + " DPI=" + main.DeviceDpi);

                        var status = (ToolStrip)Field(main, "_status");
                        Assert.NotNull(status);
                        Assert.True(status.Height >= Scaled(28, scale),
                            "状态栏高度不足会裁掉文字：height=" + status.Height + " DPI=" + main.DeviceDpi);
                        foreach (ToolStripItem item in status.Items)
                        {
                            Assert.True(item.Height >= Scaled(22, scale),
                                "状态栏项高度不足：" + item.Text + " height=" + item.Height + " DPI=" + main.DeviceDpi);
                        }

                        foreach (PageKey page in (PageKey[])Enum.GetValues(typeof(PageKey)))
                        {
                            main.Navigate(page);
                            Pump();
                            foreach (Control control in VisibleControls(main).ToList())
                            {
                                var g = control as DataGridView;
                                if (g != null)
                                {
                                    Assert.True(g.ColumnHeadersHeight >= g.ColumnHeadersDefaultCellStyle.Font.Height,
                                        page + " 页表头高度小于字体高度：hdr=" + g.ColumnHeadersHeight);
                                    Assert.True(g.RowTemplate.Height >= g.DefaultCellStyle.Font.Height,
                                        page + " 页数据行高小于字体高度：row=" + g.RowTemplate.Height);
                                    foreach (DataGridViewColumn col in g.Columns)
                                    {
                                        if (!col.Visible || col.AutoSizeMode != DataGridViewAutoSizeColumnMode.None) continue;
                                        Assert.True(col.Width >= col.HeaderCell.PreferredSize.Width,
                                            page + " 页固定列“" + col.HeaderText + "”宽于不足：" + col.Width + "<" + col.HeaderCell.PreferredSize.Width);
                                    }
                                }
                                var tb = control as TextBox;
                                if (tb != null && !(tb.Parent is NumericUpDown) && !string.IsNullOrEmpty(tb.Name) && tb.Width > 0)
                                {
                                    Assert.True(tb.Width >= Scaled(100, scale),
                                        page + " 页文本框宽度异常：" + tb.Name + " width=" + tb.Width);
                                    Assert.True(tb.Height >= tb.Font.Height,
                                        page + " 页文本框高度小于字体高度：" + tb.Name);
                                }
                            }

                            if (page == PageKey.Settings)
                            {
                                // 设置页支部信息 3 个输入框（全称/书记/委员名单）在高 DPI 下曾宽度为 0。
                                int usable = VisibleControls(main).OfType<TextBox>()
                                    .Count(t => !(t.Parent is NumericUpDown) && t.Width >= Scaled(100, scale) && t.Height >= t.Font.Height);
                                createdTextDisplay = usable >= 3;
                            }
                        }
                    }
                    Assert.True(createdTextDisplay, "设置页应有至少 3 个可见且尺寸正常的输入框（含多行支委名单）。");
                }
            });
        }
    }
}
