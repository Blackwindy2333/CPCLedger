using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using PartyLedger.Models;

namespace PartyLedger.UI
{
    /// <summary>
    /// Word 导出选项：选择版式（通用会议记录表 / 公文叙述式；支委会会议记录表 / 支委会公文叙述式），
    /// 只读显示本次导出篇数与起止时间范围，不含照片选项。
    /// 调用方通过 ShowOptions 取得所选版式后自行执行导出。
    /// </summary>
    public class WordExportOptionsForm : Form
    {
        private readonly bool _isCommittee;
        private RadioButton _rbTable;
        private RadioButton _rbNarrative;
        private Label _lblCount;
        private Label _lblRange;
        private Button _btnOk;
        private Button _btnCancel;

        /// <summary>用户确认后的版式（默认会议记录表格式）。</summary>
        public WordExportLayout SelectedLayout { get; private set; }

        /// <summary>SelectedLayout 的别名，供不同调用方使用。</summary>
        public new WordExportLayout Layout { get { return SelectedLayout; } }

        public WordExportOptionsForm(bool isCommittee)
            : this(isCommittee, 0, null, null)
        {
        }

        public WordExportOptionsForm(bool isCommittee, int count, DateTime? firstStartTime, DateTime? lastStartTime)
        {
            _isCommittee = isCommittee;
            SelectedLayout = WordExportLayout.Table;
            Theme.ApplyDialogForm(this, isCommittee ? "导出支委会会议记录 Word" : "导出会议记录 Word", 560, 360);
            BuildUi(count, firstStartTime, lastStartTime);
        }

        private void BuildUi(int count, DateTime? first, DateTime? last)
        {
            var root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 6,
                Padding = new Padding(18, 14, 18, 14),
                BackColor = Theme.WindowBack
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 148F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 42F));

            var lblTitle = new Label
            {
                Name = "lblTitle",
                Text = "请选择导出采用的版式：",
                AutoSize = true,
                Font = new Font(Theme.BaseFont.FontFamily, 11F, FontStyle.Bold),
                ForeColor = Theme.Primary,
                Margin = new Padding(0, 0, 0, 8)
            };
            root.Controls.Add(lblTitle, 0, 0);

            // 版式单选区
            var optionCard = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Theme.CardBack,
                Padding = new Padding(14, 8, 14, 8),
                Margin = new Padding(0, 0, 0, 8)
            };
            var optionStack = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 4,
                BackColor = Theme.CardBack
            };
            optionStack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            optionStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            optionStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            optionStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            optionStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _rbTable = new RadioButton
            {
                Name = "rbTable",
                Text = _isCommittee ? "支委会会议记录表格式（默认）" : "会议记录表格式（默认）",
                AutoSize = true,
                Checked = true,
                Font = new Font(Theme.BaseFont, FontStyle.Bold),
                ForeColor = Theme.TextMain,
                Margin = new Padding(0, 4, 0, 0)
            };
            optionStack.Controls.Add(_rbTable, 0, 0);

            var hintTable = new Label
            {
                Text = _isCommittee
                    ? "以表格逐项列示会议时间、地点、主持人、记录人、扩大会议、出席委员、议题、议定事项、责任分工与落实情况等，适合归档。"
                    : "以表格逐项列示会议基本信息、参会人员、议题、主要内容与决议等，适合归档与打印。",
                AutoSize = false,
                Dock = DockStyle.Fill,
                Height = 34,
                ForeColor = Theme.TextMuted,
                Padding = new Padding(22, 0, 0, 0),
                Margin = new Padding(0, 0, 0, 4)
            };
            optionStack.Controls.Add(hintTable, 0, 1);

            _rbNarrative = new RadioButton
            {
                Name = "rbNarrative",
                Text = _isCommittee ? "支委会公文叙述式" : "公文叙述式",
                AutoSize = true,
                Font = new Font(Theme.BaseFont, FontStyle.Bold),
                ForeColor = Theme.TextMain,
                Margin = new Padding(0, 4, 0, 0)
            };
            optionStack.Controls.Add(_rbNarrative, 0, 2);

            var hintNarrative = new Label
            {
                Text = _isCommittee
                    ? "以公文段落叙述会议概况、议题讨论、议定事项、责任分工与落实情况，适合汇报与留存。"
                    : "以公文段落叙述会议概况、讨论内容与会议决议，适合向上级汇报。",
                AutoSize = false,
                Dock = DockStyle.Fill,
                Height = 34,
                ForeColor = Theme.TextMuted,
                Padding = new Padding(22, 0, 0, 0),
                Margin = new Padding(0, 0, 0, 0)
            };
            optionStack.Controls.Add(hintNarrative, 0, 3);
            optionCard.Controls.Add(optionStack);
            root.Controls.Add(optionCard, 0, 1);

            // 只读范围信息
            var scopeCard = new Panel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = Theme.CardBack,
                Padding = new Padding(14, 8, 14, 8),
                Margin = new Padding(0, 0, 0, 6)
            };
            var scopeStack = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = Theme.CardBack
            };
            _lblCount = new Label
            {
                Name = "lblCount",
                AutoSize = true,
                ForeColor = Theme.TextMain,
                Margin = new Padding(0, 2, 0, 4)
            };
            _lblRange = new Label
            {
                Name = "lblRange",
                AutoSize = true,
                ForeColor = Theme.TextMain,
                Margin = new Padding(0, 0, 0, 2)
            };
            scopeStack.Controls.Add(_lblCount);
            scopeStack.Controls.Add(_lblRange);
            scopeCard.Controls.Add(scopeStack);
            root.Controls.Add(scopeCard, 0, 2);

            var lblNote = new Label
            {
                Name = "lblNote",
                Text = "说明：导出为 Word 文档（.docx），按会议开始时间先后顺序排列；本功能不导出照片。",
                AutoSize = true,
                ForeColor = Theme.TextMuted,
                Margin = new Padding(2, 0, 0, 4)
            };
            root.Controls.Add(lblNote, 0, 3);

            var buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.RightToLeft,
                WrapContents = false,
                BackColor = Theme.WindowBack,
                Margin = new Padding(0, 6, 0, 0)
            };
            _btnCancel = Theme.MakeButton("取消");
            _btnCancel.Name = "btnCancel";
            _btnCancel.DialogResult = DialogResult.Cancel;
            _btnOk = Theme.MakeButton("确定并导出", null, true);
            _btnOk.Name = "btnOk";
            _btnOk.DialogResult = DialogResult.None;
            _btnOk.Click += OnOkClick;
            buttons.Controls.Add(_btnCancel);
            buttons.Controls.Add(_btnOk);
            root.Controls.Add(buttons, 0, 5);

            Controls.Add(root);
            AcceptButton = _btnOk;
            CancelButton = _btnCancel;
            SetScope(count, first, last);
        }

        /// <summary>调用方设置导出范围：篇数与起止时间（只读展示）。</summary>
        public void SetScope(int count, DateTime? firstStartTime, DateTime? lastStartTime)
        {
            if (count <= 0)
            {
                _lblCount.Text = "导出篇数：0 篇";
                _lblRange.Text = "起止时间：—";
                return;
            }
            _lblCount.Text = string.Format("导出篇数：{0} 篇", count);
            if (firstStartTime.HasValue && lastStartTime.HasValue)
            {
                if (firstStartTime.Value == lastStartTime.Value)
                    _lblRange.Text = string.Format("起止时间：{0:yyyy-MM-dd HH:mm}", firstStartTime.Value);
                else
                    _lblRange.Text = string.Format("起止时间：{0:yyyy-MM-dd HH:mm} 至 {1:yyyy-MM-dd HH:mm}",
                        firstStartTime.Value, lastStartTime.Value);
            }
            else if (firstStartTime.HasValue)
            {
                _lblRange.Text = string.Format("起止时间：{0:yyyy-MM-dd HH:mm} 起", firstStartTime.Value);
            }
            else if (lastStartTime.HasValue)
            {
                _lblRange.Text = string.Format("起止时间：至 {0:yyyy-MM-dd HH:mm}", lastStartTime.Value);
            }
            else
            {
                _lblRange.Text = "起止时间：—";
            }
        }

        /// <summary>按活动集合自动计算篇数与起止时间。</summary>
        public void SetScope(IList<Activity> activities)
        {
            if (activities == null || activities.Count == 0)
            {
                SetScope(0, null, null);
                return;
            }
            DateTime first = activities.Min(a => a.StartTime);
            DateTime last = activities.Max(a => a.StartTime);
            SetScope(activities.Count, first, last);
        }

        private void OnOkClick(object sender, EventArgs e)
        {
            SelectedLayout = _rbNarrative != null && _rbNarrative.Checked
                ? WordExportLayout.Narrative
                : WordExportLayout.Table;
            DialogResult = DialogResult.OK;
            Close();
        }

        /// <summary>弹出选项框；返回 null 表示用户取消。</summary>
        public static WordExportLayout? ShowOptions(IWin32Window owner, bool isCommittee, IList<Activity> activities)
        {
            using (var f = new WordExportOptionsForm(isCommittee))
            {
                f.SetScope(activities);
                if (f.ShowDialog(owner) != DialogResult.OK) return null;
                return f.SelectedLayout;
            }
        }

        /// <summary>弹出选项框；返回 null 表示用户取消。</summary>
        public static WordExportLayout? ShowOptions(IWin32Window owner, bool isCommittee, int count, DateTime? firstStartTime, DateTime? lastStartTime)
        {
            using (var f = new WordExportOptionsForm(isCommittee))
            {
                f.SetScope(count, firstStartTime, lastStartTime);
                if (f.ShowDialog(owner) != DialogResult.OK) return null;
                return f.SelectedLayout;
            }
        }
    }
}
