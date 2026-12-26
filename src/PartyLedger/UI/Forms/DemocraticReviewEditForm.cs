using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Data;
using PartyLedger.Models;
using PartyLedger.Utils;

namespace PartyLedger.UI
{
    /// <summary>
    /// 民主评议明细编辑框（仅供 TypeCode = DemocraticReview 的活动使用）：
    /// 选择在册党员（已有评议的党员排除）、选择等次（必填）、四档票数（可空非负整数）、评定意见、备注。
    /// 校验通过后 DialogResult = OK，Result 属性返回评议对象供主窗体写入 Activity.Reviews。
    /// </summary>
    public class DemocraticReviewEditForm : Form
    {
        private sealed class MemberOption
        {
            public long MemberId;
            public string Name;
            public override string ToString() { return Name ?? ""; }
        }

        private readonly Activity _activity;
        private readonly DemocraticReview _existing;
        private readonly List<DemocraticReview> _existingReviews;
        private readonly bool _isEdit;

        private ComboBox _cboMember;
        private ComboBox _cboGrade;
        private TextBox _txtExcellent;
        private TextBox _txtQualified;
        private TextBox _txtBasic;
        private TextBox _txtUnqualified;
        private TextBox _txtOpinion;
        private TextBox _txtRemark;
        private Label _lblError;
        private Button _btnOk;
        private Button _btnCancel;

        /// <summary>保存成功后的评议结果（DialogResult.OK 时非空）。</summary>
        public DemocraticReview Result { get; private set; }

        /// <summary>新增评议入口：按活动已挂载的 Reviews 排除已评议党员，在册党员取自数据库。</summary>
        public DemocraticReviewEditForm(Activity activity, DemocraticReview existing = null)
            : this(activity, activity != null ? activity.Reviews : null, existing, LoadRoster())
        {
        }

        /// <summary>新增/编辑评议入口：显式传入在册党员集合，已有评议取自 activity.Reviews。</summary>
        public DemocraticReviewEditForm(Activity activity, DemocraticReview existing, IEnumerable<Member> rosterMembers)
            : this(activity, activity != null ? activity.Reviews : null, existing, rosterMembers)
        {
        }

        /// <summary>纯内存入口：显式传入在册党员集合与该活动现存评议集合。</summary>
        public DemocraticReviewEditForm(IEnumerable<Member> rosterMembers, IEnumerable<DemocraticReview> existingReviews, DemocraticReview existing = null)
            : this(null, existingReviews, existing, rosterMembers)
        {
        }

        /// <summary>编辑已有评议入口：只需传现存评议与在册党员集合。</summary>
        public DemocraticReviewEditForm(DemocraticReview existing, IEnumerable<Member> rosterMembers)
            : this(null, null, existing, rosterMembers)
        {
        }

        private DemocraticReviewEditForm(Activity activity, IEnumerable<DemocraticReview> existingReviews, DemocraticReview existing, IEnumerable<Member> rosterMembers)
        {
            _activity = activity;
            _existing = existing;
            _existingReviews = existingReviews == null ? new List<DemocraticReview>() : existingReviews.Where(r => r != null).ToList();
            _isEdit = existing != null;

            Theme.ApplyDialogForm(this, _isEdit ? "编辑民主评议" : "新增民主评议", 520, 420);
            BuildUi();
            LoadOptions(rosterMembers);
            LoadExistingValues();
        }

        private static List<Member> LoadRoster()
        {
            try
            {
                return new MemberRepo(AppServices.Db).GetAllForPick(false);
            }
            catch (Exception)
            {
                // 没有数据库环境（如设计时/离线）时返回空名单，由窗体提示没有可选党员。
                return new List<Member>();
            }
        }

        // ------------------------------------------------------------------ UI

        private void BuildUi()
        {
            var root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 7,
                Padding = new Padding(16, 12, 16, 12),
                BackColor = Theme.WindowBack
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 92F));
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 34F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 34F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 72F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 88F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 62F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 42F));

            root.Controls.Add(MakeLabel("党员："), 0, 0);
            _cboMember = new ComboBox
            {
                Name = "cboMember",
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Margin = new Padding(0, 4, 0, 2)
            };
            root.Controls.Add(_cboMember, 1, 0);

            root.Controls.Add(MakeLabel("等次："), 0, 1);
            _cboGrade = new ComboBox
            {
                Name = "cboGrade",
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Margin = new Padding(0, 4, 0, 2)
            };
            _cboGrade.Items.Add("--请选择--");
            foreach (string g in ReviewGrades.All) _cboGrade.Items.Add(g);
            _cboGrade.SelectedIndex = 0;
            root.Controls.Add(_cboGrade, 1, 1);

            root.Controls.Add(MakeLabel("票数："), 0, 2);
            var votesPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 4,
                RowCount = 2,
                Margin = new Padding(0, 2, 0, 2),
                BackColor = Theme.WindowBack
            };
            votesPanel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            votesPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            votesPanel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            votesPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            votesPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));
            votesPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));

            votesPanel.Controls.Add(MakeVoteLabel("优秀票数："), 0, 0);
            _txtExcellent = MakeVoteBox("txtExcellentVotes");
            votesPanel.Controls.Add(_txtExcellent, 1, 0);
            votesPanel.Controls.Add(MakeVoteLabel("合格票数："), 2, 0);
            _txtQualified = MakeVoteBox("txtQualifiedVotes");
            votesPanel.Controls.Add(_txtQualified, 3, 0);
            votesPanel.Controls.Add(MakeVoteLabel("基本合格票数："), 0, 1);
            _txtBasic = MakeVoteBox("txtBasicQualifiedVotes");
            votesPanel.Controls.Add(_txtBasic, 1, 1);
            votesPanel.Controls.Add(MakeVoteLabel("不合格票数："), 2, 1);
            _txtUnqualified = MakeVoteBox("txtUnqualifiedVotes");
            votesPanel.Controls.Add(_txtUnqualified, 3, 1);
            root.Controls.Add(votesPanel, 1, 2);

            root.Controls.Add(MakeLabel("评定意见："), 0, 3);
            _txtOpinion = new TextBox
            {
                Name = "txtOpinion",
                Dock = DockStyle.Fill,
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                MaxLength = 1000,
                Margin = new Padding(0, 4, 0, 2)
            };
            root.Controls.Add(_txtOpinion, 1, 3);

            root.Controls.Add(MakeLabel("备注："), 0, 4);
            _txtRemark = new TextBox
            {
                Name = "txtRemark",
                Dock = DockStyle.Fill,
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                MaxLength = 500,
                Margin = new Padding(0, 4, 0, 2)
            };
            root.Controls.Add(_txtRemark, 1, 4);

            var hint = new Label
            {
                Name = "lblHint",
                Text = "提示：等次必选；票数可不填（表示未统计），填写时须为非负整数。",
                Dock = DockStyle.Fill,
                ForeColor = Theme.TextMuted,
                TextAlign = ContentAlignment.MiddleLeft,
                Margin = new Padding(0, 2, 0, 0)
            };
            _lblError = new Label
            {
                Name = "lblError",
                Dock = DockStyle.Fill,
                AutoEllipsis = true,
                ForeColor = Theme.AlertFg,
                TextAlign = ContentAlignment.MiddleLeft,
                Margin = new Padding(0, 2, 0, 0)
            };
            var msgStack = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                Margin = Padding.Empty,
                BackColor = Theme.WindowBack
            };
            msgStack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            msgStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            msgStack.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            msgStack.Controls.Add(hint, 0, 0);
            msgStack.Controls.Add(_lblError, 0, 1);
            root.Controls.Add(msgStack, 0, 5);
            root.SetColumnSpan(msgStack, 2);

            var buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.RightToLeft,
                WrapContents = false,
                BackColor = Theme.WindowBack,
                Margin = new Padding(0, 4, 0, 0)
            };
            _btnCancel = Theme.MakeButton("取消");
            _btnCancel.Name = "btnCancel";
            _btnCancel.DialogResult = DialogResult.Cancel;
            _btnOk = Theme.MakeButton("保存", null, true);
            _btnOk.Name = "btnOk";
            _btnOk.DialogResult = DialogResult.None;
            _btnOk.Click += OnOkClick;
            buttons.Controls.Add(_btnCancel);
            buttons.Controls.Add(_btnOk);
            root.Controls.Add(buttons, 0, 6);
            root.SetColumnSpan(buttons, 2);

            Controls.Add(root);
            AcceptButton = _btnOk;
            CancelButton = _btnCancel;
        }

        private static Label MakeLabel(string text)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                ForeColor = Theme.TextMain,
                Margin = new Padding(0, 4, 4, 0)
            };
        }

        private static Label MakeVoteLabel(string text)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                ForeColor = Theme.TextMain,
                Margin = new Padding(0, 2, 4, 2)
            };
        }

        private static TextBox MakeVoteBox(string name)
        {
            return new TextBox
            {
                Name = name,
                Dock = DockStyle.Fill,
                TextAlign = HorizontalAlignment.Left,
                Margin = new Padding(0, 3, 10, 3)
            };
        }

        // ------------------------------------------------------------------ 数据装载

        private void LoadOptions(IEnumerable<Member> rosterMembers)
        {
            var excluded = new HashSet<long>();
            foreach (var r in _existingReviews)
            {
                if (_isEdit && r.MemberId == _existing.MemberId) continue;
                excluded.Add(r.MemberId);
            }

            var options = new List<MemberOption>();
            var seen = new HashSet<long>();
            if (rosterMembers != null)
            {
                foreach (var m in rosterMembers)
                {
                    if (m == null) continue;
                    if (!_isEdit && !m.IsOnRoster) continue;   // 仅 在册（未填转出日期）党员
                    if (excluded.Contains(m.Id)) continue;
                    if (!seen.Add(m.Id)) continue;
                    options.Add(new MemberOption { MemberId = m.Id, Name = m.Name ?? "" });
                }
            }

            if (_isEdit)
            {
                // 编辑时党员不可改：若该党员不在在册名单中（例如已转出），仍保留当前评议的党员供显示。
                if (!options.Any(o => o.MemberId == _existing.MemberId))
                {
                    string name = _existing.MemberName;
                    if (string.IsNullOrWhiteSpace(name) && rosterMembers != null)
                    {
                        var found = rosterMembers.FirstOrDefault(m => m != null && m.Id == _existing.MemberId);
                        if (found != null) name = found.Name;
                    }
                    if (string.IsNullOrWhiteSpace(name)) name = "党员#" + _existing.MemberId.ToString(CultureInfo.InvariantCulture);
                    options.Insert(0, new MemberOption { MemberId = _existing.MemberId, Name = name });
                }
            }

            _cboMember.Items.Clear();
            foreach (var o in options) _cboMember.Items.Add(o);

            if (_isEdit)
            {
                int idx = -1;
                for (int i = 0; i < _cboMember.Items.Count; i++)
                {
                    var o = _cboMember.Items[i] as MemberOption;
                    if (o != null && o.MemberId == _existing.MemberId) { idx = i; break; }
                }
                if (idx >= 0) _cboMember.SelectedIndex = idx;
                _cboMember.Enabled = false;
                _cboMember.TabStop = false;
            }
            else if (options.Count > 0)
            {
                _cboMember.SelectedIndex = 0;
            }
            else
            {
                _lblError.Text = "当前没有可参加评议的在册党员（已全部评议或党员名册为空）。";
                _btnOk.Enabled = false;
            }
        }

        private void LoadExistingValues()
        {
            if (!_isEdit || _existing == null) return;

            string grade = _existing.Grade ?? "";
            int gradeIndex = 0;
            for (int i = 1; i < _cboGrade.Items.Count; i++)
            {
                if (string.Equals(Convert.ToString(_cboGrade.Items[i]), grade, StringComparison.Ordinal)) { gradeIndex = i; break; }
            }
            _cboGrade.SelectedIndex = gradeIndex;

            _txtExcellent.Text = _existing.ExcellentVotes.HasValue ? _existing.ExcellentVotes.Value.ToString(CultureInfo.InvariantCulture) : "";
            _txtQualified.Text = _existing.QualifiedVotes.HasValue ? _existing.QualifiedVotes.Value.ToString(CultureInfo.InvariantCulture) : "";
            _txtBasic.Text = _existing.BasicQualifiedVotes.HasValue ? _existing.BasicQualifiedVotes.Value.ToString(CultureInfo.InvariantCulture) : "";
            _txtUnqualified.Text = _existing.UnqualifiedVotes.HasValue ? _existing.UnqualifiedVotes.Value.ToString(CultureInfo.InvariantCulture) : "";
            _txtOpinion.Text = _existing.Opinion ?? "";
            _txtRemark.Text = _existing.Remark ?? "";
        }

        // ------------------------------------------------------------------ 校验与保存

        private void OnOkClick(object sender, EventArgs e)
        {
            _lblError.Text = "";

            var option = _cboMember.SelectedItem as MemberOption;
            if (option == null)
            {
                ShowError("请选择参加民主评议的党员。");
                _cboMember.Focus();
                return;
            }
            if (_cboGrade.SelectedIndex <= 0)
            {
                ShowError("请选择民主评议等次（优秀 / 合格 / 基本合格 / 不合格）。");
                _cboGrade.Focus();
                return;
            }
            string grade = Convert.ToString(_cboGrade.SelectedItem);

            string err;
            int? excellent, qualified, basic, unqualified;
            if (!TryParseVotes(_txtExcellent, "优秀", out excellent, out err)) { ShowError(err); _txtExcellent.Focus(); return; }
            if (!TryParseVotes(_txtQualified, "合格", out qualified, out err)) { ShowError(err); _txtQualified.Focus(); return; }
            if (!TryParseVotes(_txtBasic, "基本合格", out basic, out err)) { ShowError(err); _txtBasic.Focus(); return; }
            if (!TryParseVotes(_txtUnqualified, "不合格", out unqualified, out err)) { ShowError(err); _txtUnqualified.Focus(); return; }

            var result = new DemocraticReview();
            string now = DateHelper.NowStamp();
            if (_isEdit && _existing != null)
            {
                result.Id = _existing.Id;
                result.ActivityId = _existing.ActivityId;
                result.MemberId = _existing.MemberId;
                result.MemberName = !string.IsNullOrWhiteSpace(_existing.MemberName) ? _existing.MemberName : option.Name;
                result.CreatedAt = _existing.CreatedAt;
                result.ActivityTitle = _existing.ActivityTitle;
                result.ActivityStartTime = _existing.ActivityStartTime;
            }
            else
            {
                result.Id = 0;
                result.ActivityId = _activity != null ? _activity.Id : 0;
                result.MemberId = option.MemberId;
                result.MemberName = option.Name;
                result.CreatedAt = now;
            }
            result.Grade = grade;
            result.ExcellentVotes = excellent;
            result.QualifiedVotes = qualified;
            result.BasicQualifiedVotes = basic;
            result.UnqualifiedVotes = unqualified;
            result.Opinion = (_txtOpinion.Text ?? "").Trim();
            result.Remark = (_txtRemark.Text ?? "").Trim();
            result.UpdatedAt = now;

            Result = result;
            DialogResult = DialogResult.OK;
            Close();
        }

        private static bool TryParseVotes(TextBox box, string label, out int? value, out string error)
        {
            value = null;
            error = null;
            string s = ((box != null ? box.Text : "") ?? "").Trim();
            if (s.Length == 0) return true;
            int v;
            if (!int.TryParse(s, NumberStyles.None, CultureInfo.InvariantCulture, out v))
            {
                error = label + "票数须为非负整数（不填表示未统计）。";
                return false;
            }
            value = v;
            return true;
        }

        private void ShowError(string message)
        {
            _lblError.Text = message;
        }
    }
}
