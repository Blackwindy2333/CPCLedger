using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Text;
using System.Globalization;
using System.IO;
using System.Text;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Services;

namespace PartyLedger.UI
{
    /// <summary>
    /// 设置与备份页（计划 §7.2 第 7 节）：左侧 6 组二级导航，右侧独立面板，每组独立保存。
    /// 1 支部信息、2 提醒参数、3 导出字体、4 隐私与启动密码、5 字典维护、6 期初余额与备份恢复。
    /// 实现 public HasUnsavedChanges / SavePendingChanges() 以便主窗体切页时自动保存或阻止切页。
    /// </summary>
    public class SettingsBackupPage : AppPageBase
    {
        private const int GroupBranch = 0;
        private const int GroupReminders = 1;
        private const int GroupFonts = 2;
        private const int GroupPrivacy = 3;
        private const int GroupDict = 4;
        private const int GroupBackup = 5;
        private const int GroupCount = 6;

        private static readonly string[] GroupTitles =
        {
            "支部信息", "提醒参数", "导出字体", "隐私与启动密码", "字典维护", "期初与备份恢复"
        };

        private const string DefaultTitleFont = "黑体";
        private const string DefaultBodyFont = "仿宋";
        private const int DefaultBodyFontSizePt = 14;
        private const string OfficialPresetTitleFont = "方正小标宋简体";
        private const string OfficialPresetBodyFont = "仿宋_GB2312";
        private const string Win7PresetTitleFont = "黑体";
        private const string Win7PresetBodyFont = "仿宋";
        private const string KeyDuesWarn1 = "DuesOverdueWarn1";
        private const string KeyDuesWarn2 = "DuesOverdueWarn2";
        private const string KeyDuesSerious = "DuesOverdueSerious";
        private const string KeyOrgWarn = "OrgLifeWarnMonths";
        private const string KeyOrgSerious = "OrgLifeSeriousMonths";

        private readonly HashSet<string> _installedFonts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly bool[] _dirty = new bool[GroupCount];

        private bool _loading;
        private bool _suppressList;
        private bool _built;

        // 左侧导航
        private ListBox _listGroups;
        private Label _lblSideStatus;

        // 右侧宿主与 6 个组面板
        private Panel _host;
        private Panel[] _groupPanels;

        // 组 1 支部信息
        private TextBox _txtBranchName;
        private TextBox _txtSecretary;
        private TextBox _txtCommittee;

        // 组 2 提醒参数
        private NumericUpDown _numDuesWarn1;
        private NumericUpDown _numDuesWarn2;
        private NumericUpDown _numDuesSerious;
        private NumericUpDown _numOrgWarn;
        private NumericUpDown _numOrgSerious;

        // 组 3 导出字体
        private ComboBox _cboTitleFont;
        private ComboBox _cboBodyFont;
        private NumericUpDown _numFontSize;
        private Label _lblFontStatus;

        // 组 4 隐私与启动密码
        private CheckBox _chkMask;
        private CheckBox _chkExportConfirm;
        private Label _lblPasswordStatus;

        // 组 6 期初与备份恢复
        private TextBox _txtOpeningJG;
        private TextBox _txtOpeningDF;
        private NumericUpDown _numMaxAuto;
        private Label _lblRestoreStatus;

        // ==================================================================
        // 对外状态（测试/宿主）
        // ==================================================================

        public override PageKey Key { get { return PageKey.Settings; } }

        /// <summary>
        /// 用于执行手动备份/恢复的 BackupService。默认取 AppServices.Backups；
        /// 测试可替换本属性（含 RestartAction）以便在不真正重启进程的情况下验证恢复流程。
        /// </summary>
        public BackupService Backups { get; set; }

        /// <summary>最近一次通过本页手动备份得到的文件路径。</summary>
        public string LastBackupFilePath { get; private set; }

        /// <summary>最近一次通过本页执行恢复的结果（RestoreFromDb 的返回对象）。</summary>
        public BackupRestoreResult LastRestoreResult { get; private set; }

        /// <summary>是否有任一组的修改尚未保存。</summary>
        public bool HasUnsavedChanges
        {
            get
            {
                for (int i = 0; i < GroupCount; i++)
                {
                    if (_dirty[i]) return true;
                }
                return false;
            }
        }

        /// <summary>当前左侧选中的组序号（0–5）；可设置以切换组。</summary>
        public int SelectedGroupIndex
        {
            get { return _listGroups == null ? -1 : _listGroups.SelectedIndex; }
            set
            {
                if (_listGroups == null) return;
                if (value >= 0 && value < GroupCount) _listGroups.SelectedIndex = value;
            }
        }

        /// <summary>指定组是否有未保存修改。</summary>
        public bool IsGroupDirty(int groupIndex)
        {
            return groupIndex >= 0 && groupIndex < GroupCount && _dirty[groupIndex];
        }

        // ==================================================================
        // 构造与布局
        // ==================================================================

        public SettingsBackupPage(INavigator navigator) : base(navigator)
        {
            Backups = AppServices.Backups;
            LoadInstalledFonts();
            BuildUi();
            _built = true;
            ReloadFromSettings();
        }

        public override void OnActivated()
        {
            ReloadFromSettings();
        }

        // 首页/设置页的 Ctrl+N 无明确“新增”语义，保留为空操作。
        public override void HandleShortcutNew() { }

        private void BuildUi()
        {
            SuspendLayout();
            _groupPanels = new Panel[GroupCount];

            _host = new Panel { Dock = DockStyle.Fill, BackColor = Theme.WindowBack, Padding = new Padding(4, 4, 4, 4) };
            for (int i = 0; i < GroupCount; i++)
            {
                Panel p = CreateGroupPanel(i);
                _groupPanels[i] = p;
                p.Visible = false;
                _host.Controls.Add(p);
            }

            Panel left = CreateLeftPane();

            Controls.Add(_host);
            Controls.Add(left);
            _host.BringToFront();

            if (_listGroups.Items.Count > 0) _listGroups.SelectedIndex = 0;
            ShowGroup(0);
            ResumeLayout(false);
            PerformLayout();
        }

        private Panel CreateLeftPane()
        {
            var left = new Panel
            {
                Dock = DockStyle.Left,
                Width = 186,
                BackColor = Theme.CardBack,
                Padding = new Padding(10, 12, 10, 8)
            };
            var title = new Label
            {
                Text = "设置与备份",
                Dock = DockStyle.Top,
                Height = 36,
                Font = new Font(Theme.BaseFont.FontFamily, 11.5F, FontStyle.Bold),
                ForeColor = Theme.TextMain,
                TextAlign = ContentAlignment.MiddleLeft
            };
            _listGroups = new ListBox
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.None,
                Font = new Font(Theme.BaseFont.FontFamily, 10.5F, FontStyle.Regular),
                BackColor = Theme.CardBack,
                ForeColor = Theme.TextMain,
                IntegralHeight = false
            };
            _listGroups.Items.AddRange(GroupTitles);
            _listGroups.SelectedIndexChanged += ListGroups_SelectedIndexChanged;

            _lblSideStatus = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 44,
                ForeColor = Theme.TextMuted,
                Font = new Font(Theme.BaseFont.FontFamily, 8.5F, FontStyle.Regular),
                Text = "",
                AutoEllipsis = false
            };

            left.Controls.Add(_listGroups);
            left.Controls.Add(_lblSideStatus);
            left.Controls.Add(title);
            _listGroups.BringToFront();
            return left;
        }

        private void ListGroups_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_suppressList) return;
            int idx = _listGroups.SelectedIndex;
            if (idx < 0 || idx >= GroupCount) return;
            ShowGroup(idx);
        }

        private void ShowGroup(int index)
        {
            if (_groupPanels == null) return;
            for (int i = 0; i < _groupPanels.Length; i++)
            {
                if (_groupPanels[i] != null) _groupPanels[i].Visible = (i == index);
            }
            if (index >= 0 && index < _groupPanels.Length && _groupPanels[index] != null)
                _groupPanels[index].BringToFront();
        }

        private Panel CreateGroupPanel(int index)
        {
            var page = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                Visible = false,
                BackColor = Theme.WindowBack
            };
            TableLayoutPanel table = NewGroupTable();
            switch (index)
            {
                case GroupBranch: BuildBranchGroup(table); break;
                case GroupReminders: BuildRemindersGroup(table); break;
                case GroupFonts: BuildFontsGroup(table); break;
                case GroupPrivacy: BuildPrivacyGroup(table); break;
                case GroupDict: BuildDictGroup(table); break;
                case GroupBackup: BuildBackupGroup(table); break;
            }
            page.Controls.Add(table);
            return page;
        }

        private static TableLayoutPanel NewGroupTable()
        {
            var t = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 0,
                BackColor = Theme.WindowBack,
                Padding = new Padding(18, 14, 18, 18)
            };
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 138F));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            return t;
        }

        private static void AddRow(TableLayoutPanel table, Control col0, Control col1)
        {
            int row = table.RowCount;
            table.RowCount = row + 1;
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            if (col0 != null) table.Controls.Add(col0, 0, row);
            if (col1 != null) table.Controls.Add(col1, 1, row);
        }

        private static void AddWide(TableLayoutPanel table, Control c)
        {
            int row = table.RowCount;
            table.RowCount = row + 1;
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            if (c != null)
            {
                table.Controls.Add(c, 0, row);
                table.SetColumnSpan(c, 2);
            }
        }

        private static Label GroupHeading(string text)
        {
            Label l = Theme.SectionTitle(text);
            l.Font = new Font(Theme.BaseFont.FontFamily, 11.5F, FontStyle.Bold);
            l.ForeColor = Theme.TextMain;
            l.Margin = new Padding(0, 0, 0, 8);
            return l;
        }

        private static Label RowLabel(string text)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                ForeColor = Theme.TextMain,
                Margin = new Padding(0, 8, 8, 4)
            };
        }

        private static Label HintLabel(string text)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                MaximumSize = new Size(610, 0),
                ForeColor = Theme.TextMuted,
                Margin = new Padding(0, 6, 0, 4)
            };
        }

        private static Label UnitLabel(string text)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                ForeColor = Theme.TextMuted,
                Margin = new Padding(6, 8, 0, 3)
            };
        }

        private static TextBox MakeTextBox(int width, int maxLength = 0)
        {
            var tb = new TextBox
            {
                Width = width,
                MinimumSize = new Size(width, 0),
                // 单行 TextBox 默认 AutoSize=true：放入 AutoSize 的 TableLayoutPanel 后
                // 高 DPI 原生缩放时会被按首选宽度压成 Width=0，输入框完全不可见。
                AutoSize = false,
                Margin = new Padding(0, 6, 0, 4)
            };
            if (maxLength > 0) tb.MaxLength = maxLength;
            return tb;
        }

        private static NumericUpDown MakeNum(int min, int max, int value, int width)
        {
            if (value < min) value = min;
            if (value > max) value = max;
            return new NumericUpDown
            {
                Minimum = min,
                Maximum = max,
                Value = value,
                Width = width,
                Margin = new Padding(0, 4, 0, 4)
            };
        }

        private static FlowLayoutPanel HFlow(params Control[] children)
        {
            var f = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                BackColor = Theme.WindowBack,
                Margin = new Padding(0, 4, 0, 4),
                Padding = Padding.Empty
            };
            if (children != null) f.Controls.AddRange(children);
            return f;
        }

        // ==================================================================
        // 组 1：支部信息
        // ==================================================================

        private void BuildBranchGroup(TableLayoutPanel t)
        {
            AddWide(t, GroupHeading("支部信息"));
            AddWide(t, HintLabel("用于主窗体标题、首页/状态栏显示以及 Word 导出抬头。带 * 的为必填项。"));

            AddRow(t, RowLabel("党支部全称 *"), _txtBranchName = MakeTextBox(440, 150));
            AddRow(t, RowLabel("党支部书记 *"), _txtSecretary = MakeTextBox(220, 50));
            _txtCommittee = MakeTextBox(440, 1000);
            _txtCommittee.Multiline = true;
            _txtCommittee.Height = 110;
            _txtCommittee.ScrollBars = ScrollBars.Vertical;
            _txtCommittee.AcceptsReturn = true;
            _txtCommittee.WordWrap = true;
            AddRow(t, RowLabel("支委委员名单"), _txtCommittee);
            AddWide(t, HintLabel("每行一个委员姓名（也可用顿号分隔），用于『支部委员会会议』一键带入出席委员。"));

            Button btnSave = Theme.MakeButton("保存本组设置", BtnSaveBranch_Click, true);
            AddWide(t, HFlow(btnSave));
        }

        private void BtnSaveBranch_Click(object sender, EventArgs e)
        {
            TrySaveGroup(GroupBranch, true);
        }

        private bool SaveBranchGroup(out string message)
        {
            message = "支部信息已保存。";
            string branch = (_txtBranchName.Text ?? "").Trim();
            string secretary = (_txtSecretary.Text ?? "").Trim();
            string committee = NormalizeLines(_txtCommittee.Text);
            if (branch.Length == 0)
            {
                Alert("党支部全称不能为空。");
                _txtBranchName.Focus();
                return false;
            }
            if (secretary.Length == 0)
            {
                Alert("党支部书记不能为空。");
                _txtSecretary.Focus();
                return false;
            }
            try
            {
                AppServices.Settings.SetMany(new KeyValuePair<string, string>[]
                {
                    new KeyValuePair<string, string>(AppSettingKeys.BranchFullName, branch),
                    new KeyValuePair<string, string>(AppSettingKeys.BranchSecretary, secretary),
                    new KeyValuePair<string, string>(AppSettingKeys.BranchCommitteeMembers, committee)
                });
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "保存支部信息设置失败");
                Alert("保存失败：" + ex.Message);
                return false;
            }
            SetTextSilently(_txtBranchName, branch);
            SetTextSilently(_txtSecretary, secretary);
            SetTextSilently(_txtCommittee, committee);
            Logger.Info("支部信息设置已保存");
            return true;
        }

        private static string NormalizeLines(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return "";
            string[] lines = raw.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            var sb = new StringBuilder();
            foreach (string line in lines)
            {
                string s = (line ?? "").Trim();
                if (s.Length == 0) continue;
                if (sb.Length > 0) sb.Append("\r\n");
                sb.Append(s);
            }
            return sb.ToString();
        }

        // ==================================================================
        // 组 2：提醒参数
        // ==================================================================

        private void BuildRemindersGroup(TableLayoutPanel t)
        {
            AddWide(t, GroupHeading("提醒参数"));
            AddWide(t, HintLabel("阈值仅影响首页「提醒」页签与启动提醒的分级展示，仅供支部核查参考，不会自动记入任何台账。"));

            AddRow(t, RowLabel("党费第一级提醒"), HFlow(_numDuesWarn1 = MakeNum(1, 60, 3, 76), UnitLabel("个月未缴（黄色提醒）")));
            AddRow(t, RowLabel("党费第二级提醒"), HFlow(_numDuesWarn2 = MakeNum(1, 60, 5, 76), UnitLabel("个月未缴（橙色关注）")));
            AddRow(t, RowLabel("党费严重提醒"), HFlow(_numDuesSerious = MakeNum(1, 60, 6, 76), UnitLabel("个月未缴（红色重点）")));
            AddRow(t, RowLabel("未参会提醒"), HFlow(_numOrgWarn = MakeNum(1, 60, 5, 76), UnitLabel("个有会月份未参加（黄色提醒）")));
            AddRow(t, RowLabel("未参会严重提醒"), HFlow(_numOrgSerious = MakeNum(1, 60, 6, 76), UnitLabel("个有会月份未参加（红色重点）")));
            AddWide(t, HintLabel("党费阈值须满足：1 ≤ 第一级 ≤ 第二级 ≤ 严重提醒；未参会阈值须满足：1 ≤ 提醒月数 ≤ 严重提醒月数。保存时校验，不满足会提示调整。"));

            Button btnSave = Theme.MakeButton("保存本组设置", BtnSaveReminders_Click, true);
            AddWide(t, HFlow(btnSave));
        }

        private void BtnSaveReminders_Click(object sender, EventArgs e)
        {
            TrySaveGroup(GroupReminders, true);
        }

        private bool SaveRemindersGroup(out string message)
        {
            message = "提醒参数已保存。";
            int w1 = (int)_numDuesWarn1.Value;
            int w2 = (int)_numDuesWarn2.Value;
            int serious = (int)_numDuesSerious.Value;
            int orgWarn = (int)_numOrgWarn.Value;
            int orgSerious = (int)_numOrgSerious.Value;

            if (!(w1 >= 1 && w1 <= w2 && w2 <= serious))
            {
                Alert("党费连续未缴纳阈值须满足递增关系：1 ≤ 第一级提醒 ≤ 第二级提醒 ≤ 严重提醒。\r\n当前为 " + w1 + " / " + w2 + " / " + serious + "，请调整。");
                _numDuesWarn1.Focus();
                return false;
            }
            if (!(orgWarn >= 1 && orgWarn <= orgSerious))
            {
                Alert("未参加组织生活提醒阈值须满足递增关系：1 ≤ 提醒月数 ≤ 严重提醒月数。\r\n当前为 " + orgWarn + " / " + orgSerious + "，请调整。");
                _numOrgWarn.Focus();
                return false;
            }
            try
            {
                AppServices.Settings.SetMany(new KeyValuePair<string, string>[]
                {
                    new KeyValuePair<string, string>(KeyDuesWarn1, w1.ToString(CultureInfo.InvariantCulture)),
                    new KeyValuePair<string, string>(KeyDuesWarn2, w2.ToString(CultureInfo.InvariantCulture)),
                    new KeyValuePair<string, string>(KeyDuesSerious, serious.ToString(CultureInfo.InvariantCulture)),
                    new KeyValuePair<string, string>(KeyOrgWarn, orgWarn.ToString(CultureInfo.InvariantCulture)),
                    new KeyValuePair<string, string>(KeyOrgSerious, orgSerious.ToString(CultureInfo.InvariantCulture))
                });
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "保存提醒参数失败");
                Alert("保存失败：" + ex.Message);
                return false;
            }
            Logger.Info("提醒阈值设置已保存");
            return true;
        }

        // ==================================================================
        // 组 3：导出字体
        // ==================================================================

        private void LoadInstalledFonts()
        {
            try
            {
                using (var ifc = new InstalledFontCollection())
                {
                    foreach (FontFamily ff in ifc.Families)
                    {
                        try
                        {
                            if (!string.IsNullOrEmpty(ff.Name)) _installedFonts.Add(ff.Name.Trim());
                        }
                        catch { }
                        try
                        {
                            string zh = ff.GetName(2052);
                            if (!string.IsNullOrEmpty(zh)) _installedFonts.Add(zh.Trim());
                        }
                        catch { }
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.Warn("读取本机已安装字体失败：" + ex.Message);
            }
        }

        private List<string> BuildFontChoices()
        {
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var list = new List<string>();
            foreach (string name in _installedFonts)
            {
                if (!string.IsNullOrEmpty(name) && seen.Add(name)) list.Add(name);
            }
            string[] presets =
            {
                OfficialPresetTitleFont, OfficialPresetBodyFont, Win7PresetTitleFont, Win7PresetBodyFont,
                DefaultTitleFont, DefaultBodyFont
            };
            foreach (string name in presets)
            {
                if (seen.Add(name)) list.Add(name);
            }
            list.Sort(StringComparer.CurrentCultureIgnoreCase);
            return list;
        }

        private void BuildFontsGroup(TableLayoutPanel t)
        {
            AddWide(t, GroupHeading("导出字体设置"));
            AddWide(t, HintLabel("用于 Word 导出。字体仅在导出文件中声明名称、不嵌入文件；本机未安装的字体 Word 会用替代字体显示，仍可保存。"));

            string[] choices = BuildFontChoices().ToArray();
            _cboTitleFont = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDown,
                Width = 260,
                MaxDropDownItems = 18,
                Margin = new Padding(0, 5, 0, 4)
            };
            _cboTitleFont.Items.AddRange(choices);
            _cboBodyFont = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDown,
                Width = 260,
                MaxDropDownItems = 18,
                Margin = new Padding(0, 5, 0, 4)
            };
            _cboBodyFont.Items.AddRange(choices);

            AddRow(t, RowLabel("Word 标题字体"), _cboTitleFont);
            AddRow(t, RowLabel("Word 正文字体"), _cboBodyFont);
            AddRow(t, RowLabel("正文字号（磅）"), HFlow(_numFontSize = MakeNum(12, 18, 14, 70), UnitLabel("磅（允许 12–18，默认 14）")));
            AddRow(t, RowLabel("公文标准预设"), HFlow(Theme.MakeButton("公文标准预设（方正小标宋简体+仿宋_GB2312）", BtnPresetOfficial_Click)));
            AddRow(t, RowLabel("Win7通用预设"), HFlow(Theme.MakeButton("Win7通用预设（黑体+仿宋）", BtnPresetWin7_Click)));
            _lblFontStatus = HintLabel("");
            AddWide(t, _lblFontStatus);

            Button btnSave = Theme.MakeButton("保存本组设置", BtnSaveFonts_Click, true);
            AddWide(t, HFlow(btnSave));
        }

        private void BtnPresetOfficial_Click(object sender, EventArgs e)
        {
            ApplyFontPreset(OfficialPresetTitleFont, OfficialPresetBodyFont);
        }

        private void BtnPresetWin7_Click(object sender, EventArgs e)
        {
            ApplyFontPreset(Win7PresetTitleFont, Win7PresetBodyFont);
        }

        private void ApplyFontPreset(string title, string body)
        {
            SetComboText(_cboTitleFont, title);
            SetComboText(_cboBodyFont, body);
            MarkDirty(GroupFonts);
            UpdateFontStatus();
        }

        private static void SetComboText(ComboBox cbo, string text)
        {
            if (cbo == null) return;
            string target = text ?? "";
            for (int i = 0; i < cbo.Items.Count; i++)
            {
                if (string.Equals(Convert.ToString(cbo.Items[i]), target, StringComparison.OrdinalIgnoreCase))
                {
                    if (cbo.SelectedIndex != i) cbo.SelectedIndex = i;
                    else cbo.Text = target;
                    return;
                }
            }
            cbo.Items.Add(target);
            cbo.SelectedIndex = cbo.Items.Count - 1;
        }

        private bool IsFontInstalled(string name)
        {
            string s = (name ?? "").Trim();
            if (s.Length == 0) return true;
            return _installedFonts.Contains(s);
        }

        private void UpdateFontStatus()
        {
            if (_lblFontStatus == null) return;
            string title = (_cboTitleFont.Text ?? "").Trim();
            string body = (_cboBodyFont.Text ?? "").Trim();
            var missing = new List<string>();
            if (title.Length > 0 && !IsFontInstalled(title)) missing.Add(title);
            if (body.Length > 0 && !IsFontInstalled(body) && !string.Equals(body, title, StringComparison.OrdinalIgnoreCase)) missing.Add(body);
            if (missing.Count == 0)
            {
                _lblFontStatus.Text = "本机字体检测：所选字体均已安装。";
                _lblFontStatus.ForeColor = Theme.OkFg;
            }
            else
            {
                _lblFontStatus.Text = "本机字体检测：未安装 " + string.Join("、", missing.ToArray()) +
                                     "。仍可保存；导出的 docx 只声明字体名，未安装时 Word 会用替代字体显示。";
                _lblFontStatus.ForeColor = Theme.WarnFg;
            }
        }

        private void FontInput_Changed(object sender, EventArgs e)
        {
            MarkDirty(GroupFonts);
            UpdateFontStatus();
        }

        private void BtnSaveFonts_Click(object sender, EventArgs e)
        {
            TrySaveGroup(GroupFonts, true);
        }

        private bool SaveFontsGroup(out string message)
        {
            message = "导出字体设置已保存。";
            string title = (_cboTitleFont.Text ?? "").Trim();
            string body = (_cboBodyFont.Text ?? "").Trim();
            if (title.Length == 0)
            {
                Alert("Word 标题字体不能为空。");
                _cboTitleFont.Focus();
                return false;
            }
            if (body.Length == 0)
            {
                Alert("Word 正文字体不能为空。");
                _cboBodyFont.Focus();
                return false;
            }
            int size = (int)_numFontSize.Value;
            if (size < 12 || size > 18)
            {
                Alert("正文字号必须在 12–18 磅之间。");
                _numFontSize.Focus();
                return false;
            }
            try
            {
                AppServices.Settings.SetMany(new KeyValuePair<string, string>[]
                {
                    new KeyValuePair<string, string>(AppSettingKeys.WordTitleFont, title),
                    new KeyValuePair<string, string>(AppSettingKeys.WordBodyFont, body),
                    new KeyValuePair<string, string>(AppSettingKeys.WordBodyFontSizePt, size.ToString(CultureInfo.InvariantCulture))
                });
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "保存导出字体设置失败");
                Alert("保存失败：" + ex.Message);
                return false;
            }
            bool prev = _loading;
            _loading = true;
            try
            {
                if (!string.Equals(_cboTitleFont.Text, title, StringComparison.Ordinal)) _cboTitleFont.Text = title;
                if (!string.Equals(_cboBodyFont.Text, body, StringComparison.Ordinal)) _cboBodyFont.Text = body;
            }
            finally { _loading = prev; }
            UpdateFontStatus();
            Logger.Info("导出字体设置已保存：标题=" + title + "，正文=" + body + "，字号=" + size + "磅");
            return true;
        }

        // ==================================================================
        // 组 4：隐私与启动密码
        // ==================================================================

        private void BuildPrivacyGroup(TableLayoutPanel t)
        {
            AddWide(t, GroupHeading("隐私与启动密码"));
            AddWide(t, HintLabel("脱敏仅影响界面列表/导出显示；导出含完整身份证号的文件前可要求再次确认。"));

            _chkMask = new CheckBox
            {
                Text = "列表中的身份证号脱敏显示（隐藏中间位）",
                AutoSize = true,
                Checked = true,
                Margin = new Padding(0, 8, 0, 4)
            };
            _chkExportConfirm = new CheckBox
            {
                Text = "导出含完整身份证号的文件前，先弹出确认提示",
                AutoSize = true,
                Checked = true,
                Margin = new Padding(0, 8, 0, 4)
            };
            AddWide(t, _chkMask);
            AddWide(t, _chkExportConfirm);

            _lblPasswordStatus = new Label
            {
                Text = "启动密码状态：未启用",
                AutoSize = true,
                ForeColor = Theme.TextMuted,
                Margin = new Padding(0, 8, 8, 4)
            };
            Button btnPassword = Theme.MakeButton("设置/修改/关闭启动密码", BtnPassword_Click);
            AddRow(t, RowLabel("启动密码"), HFlow(_lblPasswordStatus, btnPassword));
            AddWide(t, HintLabel("启动密码在下次启动软件时生效；修改或关闭启动密码需要先验证原密码。"));

            Button btnSave = Theme.MakeButton("保存本组设置", BtnSavePrivacy_Click, true);
            AddWide(t, HFlow(btnSave));
        }

        private void BtnSavePrivacy_Click(object sender, EventArgs e)
        {
            TrySaveGroup(GroupPrivacy, true);
        }

        private bool SavePrivacyGroup(out string message)
        {
            message = "隐私设置已保存。";
            try
            {
                AppServices.Settings.SetMany(new KeyValuePair<string, string>[]
                {
                    new KeyValuePair<string, string>(AppSettingKeys.IdCardMaskInList, _chkMask.Checked ? "1" : "0"),
                    new KeyValuePair<string, string>(AppSettingKeys.ExportSensitiveConfirm, _chkExportConfirm.Checked ? "1" : "0")
                });
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "保存隐私设置失败");
                Alert("保存失败：" + ex.Message);
                return false;
            }
            Logger.Info("隐私设置已保存：列表身份证脱敏=" + (_chkMask.Checked ? "开" : "关") + "，敏感导出确认=" + (_chkExportConfirm.Checked ? "开" : "关"));
            return true;
        }

        private void BtnPassword_Click(object sender, EventArgs e)
        {
            try
            {
                using (var f = new PasswordChangeForm(AppServices.Passwords))
                {
                    f.ShowDialog(FindForm());
                }
                RefreshPasswordStatus();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "打开启动密码设置失败");
                Alert("打开启动密码设置失败：" + ex.Message);
            }
        }

        private void RefreshPasswordStatus()
        {
            if (_lblPasswordStatus == null) return;
            try
            {
                bool enabled = AppServices.Passwords.IsEnabled;
                _lblPasswordStatus.Text = enabled ? "启动密码状态：已启用" : "启动密码状态：未启用";
                _lblPasswordStatus.ForeColor = enabled ? Theme.OkFg : Theme.TextMuted;
            }
            catch (Exception ex)
            {
                Logger.Warn("读取启动密码状态失败：" + ex.Message);
                _lblPasswordStatus.Text = "启动密码状态：读取失败";
                _lblPasswordStatus.ForeColor = Theme.AlertFg;
            }
        }

        // ==================================================================
        // 组 5：字典维护（实时写库，无独立保存按钮）
        // ==================================================================

        private void BuildDictGroup(TableLayoutPanel t)
        {
            AddWide(t, GroupHeading("字典维护"));
            AddWide(t, HintLabel("字典改动实时写库并刷新下拉缓存，无需点保存。内置字典不可删除；未被引用的自定义项可删除，已被引用的项只能停用（停用后不再出现在新建下拉中，历史记录保留原名）。"));

            AddRow(t, RowLabel("收支分类字典"),
                HFlow(
                    Theme.MakeButton("管理收支分类字典：党建经费", delegate { OpenCategoryManager(FundTypes.JG); }, true),
                    Theme.MakeButton("管理收支分类字典：党费", delegate { OpenCategoryManager(FundTypes.DF); }, true)));
            AddRow(t, RowLabel("活动类型字典"),
                HFlow(Theme.MakeButton("管理活动类型字典", delegate { OpenCategoryManager(null, 1); }, true)));
            AddWide(t, HintLabel("收支分类按账别与收支方向维护；活动类型中「支部委员会会议」等内置类型可停用/改名但不可删除，自定义类型代码由系统生成（Custom_ + 8 位十六进制）。"));
        }

        private void OpenCategoryManager(string fundType, int initialTab = 0)
        {
            try
            {
                using (var f = new CategoryManageForm(initialTab, fundType))
                {
                    f.ShowDialog(FindForm());
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "打开字典管理失败");
                Alert("打开字典管理失败：" + ex.Message);
            }
        }

        // ==================================================================
        // 组 6：期初余额与备份恢复
        // ==================================================================

        private void BuildBackupGroup(TableLayoutPanel t)
        {
            AddWide(t, GroupHeading("期初余额与备份恢复"));
            AddWide(t, HintLabel("期初余额与收支页「期初余额设置」共享同一设置值。最大自动备份数仅作用于 auto_ 开头的自动备份（1–100）；manual_、safety_beforeRestore_ 与 PartyLedgerBackup_ 备份永不自动删除。"));

            _txtOpeningJG = MakeTextBox(150, 20);
            _txtOpeningJG.TextAlign = HorizontalAlignment.Right;
            _txtOpeningDF = MakeTextBox(150, 20);
            _txtOpeningDF.TextAlign = HorizontalAlignment.Right;
            AddRow(t, RowLabel("党建经费期初余额"), HFlow(_txtOpeningJG, UnitLabel("元（≥ 0，最多两位小数）")));
            AddRow(t, RowLabel("党费期初余额"), HFlow(_txtOpeningDF, UnitLabel("元（≥ 0，最多两位小数）")));
            AddRow(t, RowLabel("最大自动备份数"), HFlow(_numMaxAuto = MakeNum(1, 100, 10, 76), UnitLabel("份（仅保留最新的 auto_ 自动备份）")));
            AddWide(t, HFlow(Theme.MakeButton("保存本组设置", BtnSaveBackup_Click, true)));

            AddWide(t, GroupHeading("备份与恢复"));
            AddRow(t, RowLabel("手动备份"),
                HFlow(Theme.MakeButton("立即手动备份(.db)", BtnManualBackup_Click, true)));
            AddWide(t, HintLabel("手动备份仅对 party.db 做一致性快照（不含 Logs/Export 目录），默认保存到 Backup 目录，文件名为 manual_ 或自选名称。"));
            AddRow(t, RowLabel("恢复数据库"),
                HFlow(Theme.MakeButton("从备份恢复数据库(.db)...", BtnRestore_Click)));
            _lblRestoreStatus = HintLabel("");
            AddWide(t, _lblRestoreStatus);
            AddWide(t, HintLabel("恢复流程：校验所选 .db → 将当前 party.db 安全备份为 safety_beforeRestore_*.db → 原子替换当前库 → 成功后自动重启。校验或替换失败会自动回滚，当前库不受影响。"));
            AddRow(t, RowLabel("初始化向导"),
                HFlow(Theme.MakeButton("重新打开初始化向导", BtnOnboarding_Click)));
            AddRow(t, RowLabel("打开目录"),
                HFlow(Theme.MakeButton("打开 Export 导出目录", delegate { OpenFolder(AppPaths.ExportDir); }),
                      Theme.MakeButton("打开 Backup 备份目录", delegate { OpenFolder(AppPaths.BackupDir); })));
            AddRow(t, RowLabel("日志目录"),
                HFlow(Theme.MakeButton("打开 Logs 日志目录", delegate { OpenFolder(AppPaths.LogsDir); })));
        }

        private void BtnSaveBackup_Click(object sender, EventArgs e)
        {
            TrySaveGroup(GroupBackup, true);
        }

        private bool SaveBackupGroup(out string message)
        {
            message = "期初余额与备份设置已保存。";
            decimal jg;
            if (!TryParseOpeningAmount(_txtOpeningJG.Text, "党建经费期初余额", out jg))
            {
                _txtOpeningJG.Focus();
                return false;
            }
            decimal df;
            if (!TryParseOpeningAmount(_txtOpeningDF.Text, "党费期初余额", out df))
            {
                _txtOpeningDF.Focus();
                return false;
            }
            int max = (int)_numMaxAuto.Value;
            if (max < 1 || max > 100)
            {
                Alert("最大自动备份保留数必须在 1–100 之间。");
                _numMaxAuto.Focus();
                return false;
            }
            string jgText = jg.ToString("0.00", CultureInfo.InvariantCulture);
            string dfText = df.ToString("0.00", CultureInfo.InvariantCulture);
            try
            {
                AppServices.Settings.SetMany(new KeyValuePair<string, string>[]
                {
                    new KeyValuePair<string, string>(AppSettingKeys.OpeningBalanceJG, jgText),
                    new KeyValuePair<string, string>(AppSettingKeys.OpeningBalanceDF, dfText),
                    new KeyValuePair<string, string>(BackupService.MaxAutoBackupCountKey, max.ToString(CultureInfo.InvariantCulture))
                });
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "保存期初余额与备份设置失败");
                Alert("保存失败：" + ex.Message);
                return false;
            }
            SetTextSilently(_txtOpeningJG, jgText);
            SetTextSilently(_txtOpeningDF, dfText);
            Logger.Info("期初余额与自动备份设置已保存：党建经费期初=" + jgText + "，党费期初=" + dfText + "，最大自动备份数=" + max);
            return true;
        }

        private bool TryParseOpeningAmount(string raw, string fieldName, out decimal value)
        {
            value = 0m;
            string s = (raw ?? "").Trim();
            s = s.Replace(",", "").Replace("，", "").Replace("￥", "").Replace("¥", "").Replace(" ", "");
            if (s.Length == 0)
            {
                Alert(fieldName + "不能为空，请输入不小于 0 的金额（可填 0）。");
                return false;
            }
            decimal v;
            bool ok = decimal.TryParse(s, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out v);
            if (!ok) ok = decimal.TryParse(s, NumberStyles.Number, CultureInfo.CurrentCulture, out v);
            if (!ok)
            {
                Alert(fieldName + "格式不正确，请输入数字金额（例如 1000 或 1000.50）。");
                return false;
            }
            if (v < 0m)
            {
                Alert(fieldName + "不能为负数。");
                return false;
            }
            if (v > 999999999999m)
            {
                Alert(fieldName + "金额过大，请核对后重新输入。");
                return false;
            }
            if (decimal.Round(v, 2) != v)
            {
                Alert(fieldName + "最多保留两位小数。");
                return false;
            }
            value = v;
            return true;
        }

        // ------------------------------------------------------------------
        // 手动备份 / 恢复（可在测试中直接调用，不弹对话框）
        // ------------------------------------------------------------------

        /// <summary>
        /// 执行手动备份（仅 party.db），返回保存的备份文件路径。
        /// 失败时由 BackupService 抛出 BusinessException / 其它异常，UI 按钮事件负责提示。
        /// </summary>
        public string PerformManualBackup(string destPath)
        {
            BackupService svc = Backups ?? (Backups = AppServices.Backups);
            string saved = svc.CreateManualBackup(destPath);
            LastBackupFilePath = saved;
            Logger.Info("手动备份数据库成功：" + saved);
            return saved;
        }

        /// <summary>
        /// 执行恢复：调用 BackupService.RestoreFromDb（校验→安全备份当前库→原子替换→失败回滚→成功后调用 RestartAction）。
        /// 本方法不弹任何对话框；成功后若 RestartAction 未真正退出进程，由调用方提示“请手动关闭并重新打开软件”。
        /// 测试可先替换 Backups.RestartAction 以拦截重启。
        /// </summary>
        public BackupRestoreResult PerformRestore(string backupPath)
        {
            if (string.IsNullOrEmpty(backupPath)) throw new BusinessException("请选择要恢复的备份文件。");
            BackupService svc = Backups ?? (Backups = AppServices.Backups);
            Logger.Warn("用户确认从备份恢复数据库：" + backupPath);
            BackupRestoreResult r = svc.RestoreFromDb(backupPath);
            LastRestoreResult = r;
            if (r != null)
            {
                if (r.Success)
                {
                    string name = string.IsNullOrEmpty(r.BackupFileName) ? Path.GetFileName(backupPath) : r.BackupFileName;
                    string safety = string.IsNullOrEmpty(r.SafetyBackupFileName) ? "—" : r.SafetyBackupFileName;
                    _lblRestoreStatus.Text = "已从备份恢复：" + name + "；恢复前已安全备份当前库为 " + safety + "。等待重启。";
                    _lblRestoreStatus.ForeColor = Theme.OkFg;
                }
                else
                {
                    _lblRestoreStatus.Text = "恢复失败：" + (string.IsNullOrEmpty(r.ErrorMessage) ? (r.Message ?? "未知错误") : r.ErrorMessage);
                    _lblRestoreStatus.ForeColor = Theme.AlertFg;
                }
            }
            return r;
        }

        private void BtnManualBackup_Click(object sender, EventArgs e)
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
                    if (sfd.ShowDialog(FindForm()) != DialogResult.OK) return;
                    string dest = sfd.FileName;
                    bool prevWait = UseWaitCursor;
                    UseWaitCursor = true;
                    try
                    {
                        string saved = PerformManualBackup(dest);
                        long size = 0;
                        try { size = new FileInfo(saved).Length; } catch { }
                        MessageBox.Show(FindForm(),
                            "手动备份成功。\r\n\r\n文件：" + saved + "\r\n大小：" + FormatSize(size),
                            "备份数据库", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    finally { UseWaitCursor = prevWait; }
                }
            }
            catch (BusinessException ex)
            {
                Alert(ex.Message);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "手动备份数据库失败");
                Alert("手动备份数据库失败：" + ex.Message);
            }
        }

        private void BtnRestore_Click(object sender, EventArgs e)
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
                    if (ofd.ShowDialog(FindForm()) != DialogResult.OK) return;
                    string file = ofd.FileName;

                    // 先做只读校验（文件头/完整性/必需表/可读性），避免用户确认后才发现所选文件不可用。
                    try
                    {
                        BackupValidator.ValidateSqliteFile(file);
                    }
                    catch (Exception ex)
                    {
                        Alert("所选备份文件校验未通过，无法恢复：\r\n" + ex.Message);
                        return;
                    }

                    DialogResult confirm = MessageBox.Show(FindForm(),
                        "恢复将用备份文件覆盖当前数据库（当前库会先自动备份为 safety_...）。恢复后软件将自动重启。是否继续？\r\n\r\n所选备份：" + Path.GetFileName(file),
                        "从备份恢复数据库", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
                    if (confirm != DialogResult.Yes) return;

                    bool prevWait = UseWaitCursor;
                    UseWaitCursor = true;
                    BackupRestoreResult r;
                    try
                    {
                        r = PerformRestore(file);
                    }
                    finally { UseWaitCursor = prevWait; }

                    if (r == null)
                    {
                        Alert("恢复数据库失败：未返回结果。");
                        return;
                    }
                    if (!r.Success)
                    {
                        Alert("恢复数据库失败：" + (string.IsNullOrEmpty(r.ErrorMessage) ? (r.Message ?? "") : r.ErrorMessage));
                        return;
                    }
                    if (!r.RestartActionInvoked)
                    {
                        string extra = string.IsNullOrEmpty(r.RestartActionError) ? "" : "\r\n自动重启未能执行：" + r.RestartActionError;
                        MessageBox.Show(FindForm(),
                            (string.IsNullOrEmpty(r.Message) ? "数据库已恢复。" : r.Message) + extra + "\r\n\r\n请手动关闭并重新打开软件。",
                            "恢复完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            }
            catch (BusinessException ex)
            {
                Alert(ex.Message);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "从备份恢复数据库失败");
                Alert("从备份恢复数据库失败：" + ex.Message);
            }
        }

        private void BtnOnboarding_Click(object sender, EventArgs e)
        {
            try
            {
                DialogResult confirm = MessageBox.Show(FindForm(),
                    "将重新打开初始化向导，可重新填写支部信息与期初余额。是否继续？",
                    "重新打开初始化向导", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
                if (confirm != DialogResult.Yes) return;
                using (var f = new OnboardingForm(AppServices.Settings))
                {
                    f.ShowDialog(FindForm());
                }
                // 向导会改写支部信息与期初余额：丢弃这两组未保存的旧编辑并重新读取设置。
                _dirty[GroupBranch] = false;
                _dirty[GroupBackup] = false;
                UpdateListMarkers();
                ReloadFromSettings();
                try
                {
                    if (Navigator != null) Navigator.RefreshAll();
                }
                catch (Exception ex)
                {
                    Logger.Warn("重新打开初始化向导后刷新页面失败：" + ex.Message);
                }
            }
            catch (BusinessException ex)
            {
                Alert(ex.Message);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "打开初始化向导失败");
                Alert("打开初始化向导失败：" + ex.Message);
            }
        }

        private void OpenFolder(string dir)
        {
            try
            {
                Directory.CreateDirectory(dir);
                Process.Start("explorer.exe", "\"" + dir + "\"");
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "打开文件夹失败：" + dir);
                Alert("打开文件夹失败：" + ex.Message);
            }
        }

        private static string FormatSize(long bytes)
        {
            if (bytes < 1024) return bytes.ToString(CultureInfo.InvariantCulture) + " B";
            if (bytes < 1024 * 1024) return (bytes / 1024.0).ToString("0.0", CultureInfo.InvariantCulture) + " KB";
            return (bytes / 1024.0 / 1024.0).ToString("0.00", CultureInfo.InvariantCulture) + " MB";
        }

        // ==================================================================
        // 保存调度 / 脏状态 / 重新加载
        // ==================================================================

        private void TrySaveGroup(int group, bool showToast)
        {
            SaveGroupCore(group, showToast);
        }

        /// <summary>
        /// 保存指定组的当前界面值到设置表（0=支部信息，1=提醒参数，2=导出字体，3=隐私，5=期初与备份）。
        /// 校验失败弹提示并返回 false；成功后清除该组脏标记、刷新页面（showToast=false 时不刷新不弹提示）。
        /// </summary>
        public bool SaveGroup(int groupIndex, bool showToast = true)
        {
            return SaveGroupCore(groupIndex, showToast);
        }

        private bool SaveGroupCore(int group, bool showToast)
        {
            if (group < 0 || group >= GroupCount) return false;
            string message;
            bool ok;
            switch (group)
            {
                case GroupBranch: ok = SaveBranchGroup(out message); break;
                case GroupReminders: ok = SaveRemindersGroup(out message); break;
                case GroupFonts: ok = SaveFontsGroup(out message); break;
                case GroupPrivacy: ok = SavePrivacyGroup(out message); break;
                case GroupBackup: ok = SaveBackupGroup(out message); break;
                default: return true; // 组 5 字典维护实时写库，无需保存
            }
            if (!ok) return false;

            _dirty[group] = false;
            UpdateListMarkers();
            if (_lblSideStatus != null)
            {
                _lblSideStatus.ForeColor = Theme.TextMuted;
                _lblSideStatus.Text = "设置已加载。";
            }
            if (showToast)
            {
                try
                {
                    if (Navigator != null) Navigator.RefreshAll();
                }
                catch (Exception ex)
                {
                    Logger.Warn("保存设置后刷新页面失败：" + ex.Message);
                }
                Toast(message);
            }
            return true;
        }

        /// <summary>
        /// 主窗体切页前调用：依次保存所有有未保存修改的组；任一组校验/写库失败则返回 false（阻止切页）。
        /// </summary>
        public bool SavePendingChanges()
        {
            for (int i = 0; i < GroupCount; i++)
            {
                if (!_dirty[i]) continue;
                if (!SaveGroupCore(i, false)) return false;
            }
            return true;
        }

        private void MarkDirty(int group)
        {
            if (!_built || _loading) return;
            if (group < 0 || group >= GroupCount) return;
            if (_dirty[group]) return;
            _dirty[group] = true;
            UpdateListMarkers();
        }

        private void UpdateListMarkers()
        {
            if (_listGroups == null) return;
            bool prev = _suppressList;
            _suppressList = true;
            try
            {
                int sel = _listGroups.SelectedIndex;
                for (int i = 0; i < GroupCount && i < _listGroups.Items.Count; i++)
                {
                    string t = GroupTitles[i] + (_dirty[i] ? "  *" : "");
                    if (!string.Equals(Convert.ToString(_listGroups.Items[i]), t, StringComparison.Ordinal))
                        _listGroups.Items[i] = t;
                }
                if (sel >= 0 && _listGroups.SelectedIndex != sel) _listGroups.SelectedIndex = sel;
            }
            finally { _suppressList = prev; }
        }

        private void ShowSideStatus(string text, bool isError)
        {
            if (_lblSideStatus == null) return;
            _lblSideStatus.Text = text ?? "";
            _lblSideStatus.ForeColor = isError ? Theme.AlertFg : Theme.TextMuted;
        }

        private void SetTextSilently(TextBox tb, string text)
        {
            if (tb == null) return;
            bool prev = _loading;
            _loading = true;
            try
            {
                if (!string.Equals(tb.Text ?? "", text ?? "", StringComparison.Ordinal)) tb.Text = text ?? "";
            }
            finally { _loading = prev; }
        }

        private static string GetVal(Dictionary<string, string> all, string key, string defaultValue)
        {
            string v;
            if (all != null && all.TryGetValue(key, out v) && v != null) return v;
            return defaultValue;
        }

        private static int GetIntVal(Dictionary<string, string> all, string key, int defaultValue)
        {
            int v;
            return int.TryParse(GetVal(all, key, ""), NumberStyles.Integer, CultureInfo.InvariantCulture, out v) ? v : defaultValue;
        }

        private static bool GetBoolVal(Dictionary<string, string> all, string key, bool defaultValue)
        {
            string s = GetVal(all, key, "").Trim();
            if (s == "1" || string.Equals(s, "true", StringComparison.OrdinalIgnoreCase)) return true;
            if (s == "0" || string.Equals(s, "false", StringComparison.OrdinalIgnoreCase)) return false;
            return defaultValue;
        }

        private static decimal GetDecimalVal(Dictionary<string, string> all, string key, decimal defaultValue)
        {
            decimal v;
            return decimal.TryParse(GetVal(all, key, ""), NumberStyles.Number, CultureInfo.InvariantCulture, out v) ? v : defaultValue;
        }

        private static int ClampInt(int value, int min, int max)
        {
            if (value < min) return min;
            if (value > max) return max;
            return value;
        }

        private static void SetNumValue(NumericUpDown num, int value, int min, int max)
        {
            if (num == null) return;
            num.Value = ClampInt(value, min, max);
        }

        private void LoadBranch(Dictionary<string, string> all)
        {
            SetTextSilently(_txtBranchName, GetVal(all, AppSettingKeys.BranchFullName, ""));
            SetTextSilently(_txtSecretary, GetVal(all, AppSettingKeys.BranchSecretary, ""));
            SetTextSilently(_txtCommittee, GetVal(all, AppSettingKeys.BranchCommitteeMembers, ""));
        }

        private void LoadReminders(Dictionary<string, string> all)
        {
            SetNumValue(_numDuesWarn1, GetIntVal(all, KeyDuesWarn1, 3), 1, 60);
            SetNumValue(_numDuesWarn2, GetIntVal(all, KeyDuesWarn2, 5), 1, 60);
            SetNumValue(_numDuesSerious, GetIntVal(all, KeyDuesSerious, 6), 1, 60);
            SetNumValue(_numOrgWarn, GetIntVal(all, KeyOrgWarn, 5), 1, 60);
            SetNumValue(_numOrgSerious, GetIntVal(all, KeyOrgSerious, 6), 1, 60);
        }

        private void LoadFonts(Dictionary<string, string> all)
        {
            string title = (GetVal(all, AppSettingKeys.WordTitleFont, DefaultTitleFont) ?? "").Trim();
            if (title.Length == 0) title = DefaultTitleFont;
            string body = (GetVal(all, AppSettingKeys.WordBodyFont, DefaultBodyFont) ?? "").Trim();
            if (body.Length == 0) body = DefaultBodyFont;
            SetComboText(_cboTitleFont, title);
            SetComboText(_cboBodyFont, body);
            SetNumValue(_numFontSize, GetIntVal(all, AppSettingKeys.WordBodyFontSizePt, DefaultBodyFontSizePt), 12, 18);
            UpdateFontStatus();
        }

        private void LoadPrivacy(Dictionary<string, string> all)
        {
            _chkMask.Checked = GetBoolVal(all, AppSettingKeys.IdCardMaskInList, true);
            _chkExportConfirm.Checked = GetBoolVal(all, AppSettingKeys.ExportSensitiveConfirm, true);
        }

        private void LoadBackup(Dictionary<string, string> all)
        {
            decimal jg = GetDecimalVal(all, AppSettingKeys.OpeningBalanceJG, 0m);
            decimal df = GetDecimalVal(all, AppSettingKeys.OpeningBalanceDF, 0m);
            if (jg < 0m) jg = 0m;
            if (df < 0m) df = 0m;
            SetTextSilently(_txtOpeningJG, jg.ToString("0.00", CultureInfo.InvariantCulture));
            SetTextSilently(_txtOpeningDF, df.ToString("0.00", CultureInfo.InvariantCulture));
            SetNumValue(_numMaxAuto, GetIntVal(all, BackupService.MaxAutoBackupCountKey, BackupService.DefaultMaxAutoBackupCount), 1, 100);
        }

        /// <summary>
        /// 从 AppSetting 表重新读取各组设置并回填控件。有未保存修改的组不会被覆盖（保留用户编辑）。
        /// </summary>
        public void ReloadFromSettings()
        {
            bool prev = _loading;
            _loading = true;
            try
            {
                Dictionary<string, string> all = AppServices.Settings.GetAll() ?? new Dictionary<string, string>();
                if (!_dirty[GroupBranch]) LoadBranch(all);
                if (!_dirty[GroupReminders]) LoadReminders(all);
                if (!_dirty[GroupFonts]) LoadFonts(all);
                if (!_dirty[GroupPrivacy]) LoadPrivacy(all);
                if (!_dirty[GroupBackup]) LoadBackup(all);
                RefreshPasswordStatus();
                ShowSideStatus("设置已加载。", false);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载设置失败");
                ShowSideStatus("读取设置失败：" + ex.Message, true);
            }
            finally { _loading = prev; }
        }

        // ==================================================================
        // 事件绑定（控件构建完成后统一绑定，避免加载阶段误触发脏标记）
        // ==================================================================

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            if (!_eventsWired) WireEvents();
        }

        private bool _eventsWired;

        private void WireEvents()
        {
            if (_eventsWired) return;
            _eventsWired = true;

            _txtBranchName.TextChanged += delegate { MarkDirty(GroupBranch); };
            _txtSecretary.TextChanged += delegate { MarkDirty(GroupBranch); };
            _txtCommittee.TextChanged += delegate { MarkDirty(GroupBranch); };

            _numDuesWarn1.ValueChanged += delegate { MarkDirty(GroupReminders); };
            _numDuesWarn2.ValueChanged += delegate { MarkDirty(GroupReminders); };
            _numDuesSerious.ValueChanged += delegate { MarkDirty(GroupReminders); };
            _numOrgWarn.ValueChanged += delegate { MarkDirty(GroupReminders); };
            _numOrgSerious.ValueChanged += delegate { MarkDirty(GroupReminders); };

            _cboTitleFont.TextChanged += FontInput_Changed;
            _cboTitleFont.SelectedIndexChanged += FontInput_Changed;
            _cboBodyFont.TextChanged += FontInput_Changed;
            _cboBodyFont.SelectedIndexChanged += FontInput_Changed;
            _numFontSize.ValueChanged += delegate { MarkDirty(GroupFonts); };

            _chkMask.CheckedChanged += delegate { MarkDirty(GroupPrivacy); };
            _chkExportConfirm.CheckedChanged += delegate { MarkDirty(GroupPrivacy); };

            _txtOpeningJG.TextChanged += delegate { MarkDirty(GroupBackup); };
            _txtOpeningDF.TextChanged += delegate { MarkDirty(GroupBackup); };
            _numMaxAuto.ValueChanged += delegate { MarkDirty(GroupBackup); };
        }
    }
}
