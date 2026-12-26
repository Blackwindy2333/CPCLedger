using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Services;
using PartyLedger.Utils;

namespace PartyLedger.UI
{
    /// <summary>
    /// 新增 / 编辑经费收支流水弹窗（党建经费、党费两本账共用）。
    /// 校验规则与超结余模拟检查全部复用 FundService，本弹窗只负责录入、提示与确认。
    /// </summary>
    public class FundTransactionEditForm : Form
    {
        private const int DialogWidth = 680;
        private const int DialogHeight = 520;

        private static readonly string[] PayMethods = { "现金", "银行转账", "微信", "支付宝", "其他" };

        private sealed class CategoryOption
        {
            public long Id;
            public string Text;
            public bool IsActive;
            public override string ToString() { return Text; }
        }

        private sealed class ActivityOption
        {
            public long? ActivityId;
            public string Text;
            public override string ToString() { return Text; }
        }

        private readonly FundTransaction _existing;
        private readonly bool _isEdit;
        private readonly string _direction;
        private readonly string _originalFundType;
        private readonly long _originalCategoryId;

        private TableLayoutPanel _root;
        private TableLayoutPanel _fields;
        private RowStyle _hintRowStyle;

        private Label _lblReference;
        private ComboBox _cboFundType;
        private Label _lblDirection;
        private DateTimePicker _dtpBizDate;
        private ComboBox _cboPayMethod;
        private ComboBox _cboCategory;
        private TextBox _txtSummary;
        private TextBox _txtAmount;
        private NumericUpDown _numVoucherCount;
        private TextBox _txtVoucherNo;
        private TextBox _txtHandlerName;
        private TextBox _txtApproverName;
        private ComboBox _cboActivity;
        private TextBox _txtRemark;
        private Label _lblError;
        private Button _btnSave;
        private Button _btnCancel;

        /// <summary>无参构造：用于设计器 / UI 冒烟测试，默认按「新增党建经费支出」打开。</summary>
        public FundTransactionEditForm() : this(FundTypes.JG, FundDirections.Out, null)
        {
        }

        /// <summary>
        /// 新增 / 编辑收支流水。
        /// </summary>
        /// <param name="fundType">默认账别（FundTypes.JG / FundTypes.DF）；为 null/非法时默认党建经费。</param>
        /// <param name="direction">收支方向（FundDirections.In / FundDirections.Out）；编辑时以 existing.Direction 为准。</param>
        /// <param name="existing">为 null 表示新增；非 null 表示编辑（保留 Id、CreatedAt，不可改方向）。</param>
        public FundTransactionEditForm(string fundType, string direction, FundTransaction existing = null)
        {
            _existing = existing;
            _isEdit = existing != null && existing.Id > 0;

            string useDirection = direction;
            if (existing != null && IsValidDirection(existing.Direction)) useDirection = existing.Direction;
            _direction = IsValidDirection(useDirection) ? useDirection : FundDirections.Out;

            string useFundType = fundType;
            if (existing != null && IsValidFundType(existing.FundType)) useFundType = existing.FundType;
            _originalFundType = IsValidFundType(useFundType) ? useFundType : FundTypes.JG;
            _originalCategoryId = existing != null ? existing.CategoryId : 0L;

            Name = "FundTransactionEditForm";
            Font = Theme.BaseFont;
            BackColor = Theme.WindowBack;
            ForeColor = Theme.TextMain;
            DirectionText = EnumText.DirectionText(_direction);
            string title = (_isEdit ? "编辑" : "新增") + DirectionText;
            Theme.ApplyDialogForm(this, title, DialogWidth, DialogHeight);

            BuildLayout();
            PopulateInitialValues();
            HookEvents();
        }

        // ------------------------------------------------------------------ 公开结果

        /// <summary>保存成功后写入数据库的流水（新增时 Id 已回填）。</summary>
        public FundTransaction SavedTransaction { get; private set; }

        /// <summary>保存成功后的流水 Id；未保存时为 0。</summary>
        public long SavedTransactionId { get; private set; }

        /// <summary>SavedTransaction 的别名，便于调用方读取保存结果。</summary>
        public FundTransaction Result { get { return SavedTransaction; } }

        /// <summary>本次保存后的账别（弹窗内允许切换账别）。</summary>
        public string SavedFundType { get; private set; }

        private string DirectionText { get; set; }

        private static bool IsValidFundType(string fundType)
        {
            return fundType == FundTypes.JG || fundType == FundTypes.DF;
        }

        private static bool IsValidDirection(string direction)
        {
            return direction == FundDirections.In || direction == FundDirections.Out;
        }

        private string SelectedFundType
        {
            get
            {
                string s = _cboFundType == null ? null : (_cboFundType.SelectedItem as string);
                return IsValidFundType(s) ? s : _originalFundType;
            }
        }

        // ------------------------------------------------------------------ 布局

        private void BuildLayout()
        {
            SuspendLayout();
            try
            {
                _root = new TableLayoutPanel();
                _root.Name = "rootTable";
                _root.Dock = DockStyle.Fill;
                _root.ColumnCount = 1;
                _root.RowCount = 4;
                _root.BackColor = Theme.WindowBack;
                _root.Padding = new Padding(16, 8, 16, 8);
                _root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
                _hintRowStyle = new RowStyle(SizeType.Absolute, 0F);
                _root.RowStyles.Add(_hintRowStyle);                              // 0 党费收入参考提示
                _root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));     // 1 表单
                _root.RowStyles.Add(new RowStyle(SizeType.Absolute, 24F));      // 2 校验错误
                _root.RowStyles.Add(new RowStyle(SizeType.Absolute, 42F));      // 3 按钮
                _root.Margin = new Padding(0);

                _lblReference = new Label();
                _lblReference.Name = "lblDuesReference";
                _lblReference.Dock = DockStyle.Fill;
                _lblReference.AutoSize = false;
                _lblReference.AutoEllipsis = false;
                _lblReference.Font = new Font(Theme.BaseFont.FontFamily, 8.5F, FontStyle.Regular, GraphicsUnit.Point);
                _lblReference.ForeColor = Theme.TextMuted;
                _lblReference.BackColor = Theme.WindowBack;
                _lblReference.TextAlign = ContentAlignment.MiddleLeft;
                _lblReference.Padding = new Padding(0, 0, 0, 4);
                _lblReference.Visible = false;
                _root.Controls.Add(_lblReference, 0, 0);

                _fields = new TableLayoutPanel();
                _fields.Name = "fieldsTable";
                _fields.Dock = DockStyle.Fill;
                _fields.ColumnCount = 4;
                _fields.RowCount = 9;
                _fields.BackColor = Theme.WindowBack;
                _fields.Margin = new Padding(0);
                _fields.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 100F));
                _fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
                _fields.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 92F));
                _fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
                float[] rowHeights = { 34F, 34F, 34F, 34F, 34F, 34F, 34F, 34F, 62F };
                for (int i = 0; i < rowHeights.Length; i++) _fields.RowStyles.Add(new RowStyle(SizeType.Absolute, rowHeights[i]));

                // 账别 / 收支方向（只读）
                _cboFundType = MakeCombo("cboFundType");
                _lblDirection = new Label();
                _lblDirection.Name = "lblDirection";
                _lblDirection.AutoSize = false;
                _lblDirection.Dock = DockStyle.Fill;
                _lblDirection.TextAlign = ContentAlignment.MiddleLeft;
                _lblDirection.Font = new Font(Theme.BaseFont.FontFamily, 9.5F, FontStyle.Bold, GraphicsUnit.Point);
                _lblDirection.ForeColor = _direction == FundDirections.In ? Theme.OkFg : Theme.AlertFg;
                _lblDirection.BackColor = Color.Transparent;
                _lblDirection.Margin = new Padding(0);
                _lblDirection.Text = DirectionText + "（只读）";
                _fields.Controls.Add(MakeFieldLabel("账别："), 0, 0);
                _fields.Controls.Add(_cboFundType, 1, 0);
                _fields.Controls.Add(MakeFieldLabel("收支方向："), 2, 0);
                _fields.Controls.Add(_lblDirection, 3, 0);

                // 业务日期 / 支付方式
                _dtpBizDate = new DateTimePicker();
                _dtpBizDate.Name = "dtpBizDate";
                _dtpBizDate.Format = DateTimePickerFormat.Custom;
                _dtpBizDate.CustomFormat = "yyyy-MM-dd";
                _dtpBizDate.Font = Theme.BaseFont;
                _dtpBizDate.Anchor = AnchorStyles.Left | AnchorStyles.Right;
                _dtpBizDate.Margin = new Padding(0, 0, 12, 0);
                _cboPayMethod = MakeCombo("cboPayMethod");
                _fields.Controls.Add(MakeFieldLabel("业务日期："), 0, 1);
                _fields.Controls.Add(_dtpBizDate, 1, 1);
                _fields.Controls.Add(MakeFieldLabel("支付方式："), 2, 1);
                _fields.Controls.Add(_cboPayMethod, 3, 1);

                // 分类（整行）
                _cboCategory = MakeCombo("cboCategory");
                _fields.Controls.Add(MakeFieldLabel("分类："), 0, 2);
                _fields.Controls.Add(_cboCategory, 1, 2);
                _fields.SetColumnSpan(_cboCategory, 3);

                // 摘要（整行）
                _txtSummary = MakeTextBox("txtSummary", false);
                _txtSummary.MaxLength = 200;
                _fields.Controls.Add(MakeFieldLabel("摘要："), 0, 3);
                _fields.Controls.Add(_txtSummary, 1, 3);
                _fields.SetColumnSpan(_txtSummary, 3);

                // 金额 / 凭证张数
                _txtAmount = MakeTextBox("txtAmount", false);
                _txtAmount.TextAlign = HorizontalAlignment.Right;
                _numVoucherCount = new NumericUpDown();
                _numVoucherCount.Name = "numVoucherCount";
                _numVoucherCount.Minimum = 0;
                _numVoucherCount.Maximum = 999;
                _numVoucherCount.DecimalPlaces = 0;
                _numVoucherCount.ThousandsSeparator = false;
                _numVoucherCount.TextAlign = HorizontalAlignment.Right;
                _numVoucherCount.Font = Theme.BaseFont;
                _numVoucherCount.Anchor = AnchorStyles.Left | AnchorStyles.Right;
                _numVoucherCount.Margin = new Padding(0, 0, 12, 0);
                _numVoucherCount.BackColor = Color.White;
                _fields.Controls.Add(MakeFieldLabel("金额（元）："), 0, 4);
                _fields.Controls.Add(_txtAmount, 1, 4);
                _fields.Controls.Add(MakeFieldLabel("凭证张数："), 2, 4);
                _fields.Controls.Add(_numVoucherCount, 3, 4);

                // 凭证号 / 经办人
                _txtVoucherNo = MakeTextBox("txtVoucherNo", false);
                _txtHandlerName = MakeTextBox("txtHandlerName", false);
                _fields.Controls.Add(MakeFieldLabel("凭证/发票号："), 0, 5);
                _fields.Controls.Add(_txtVoucherNo, 1, 5);
                _fields.Controls.Add(MakeFieldLabel("经办人："), 2, 5);
                _fields.Controls.Add(_txtHandlerName, 3, 5);

                // 审批人 / 提示
                _txtApproverName = MakeTextBox("txtApproverName", false);
                Label approverHint = new Label();
                approverHint.Name = "lblApproverHint";
                approverHint.AutoSize = false;
                approverHint.Dock = DockStyle.Fill;
                approverHint.TextAlign = ContentAlignment.MiddleLeft;
                approverHint.Font = new Font(Theme.BaseFont.FontFamily, 8.5F, FontStyle.Regular, GraphicsUnit.Point);
                approverHint.ForeColor = Theme.TextMuted;
                approverHint.BackColor = Color.Transparent;
                approverHint.Margin = new Padding(0);
                approverHint.Text = "默认带出支部书记，可修改";
                _fields.Controls.Add(MakeFieldLabel("审批人："), 0, 6);
                _fields.Controls.Add(_txtApproverName, 1, 6);
                _fields.Controls.Add(approverHint, 2, 6);
                _fields.SetColumnSpan(approverHint, 2);

                // 关联会议活动（整行）
                _cboActivity = MakeCombo("cboActivity");
                _fields.Controls.Add(MakeFieldLabel("关联会议活动："), 0, 7);
                _fields.Controls.Add(_cboActivity, 1, 7);
                _fields.SetColumnSpan(_cboActivity, 3);

                // 备注（多行，整行）
                _txtRemark = MakeTextBox("txtRemark", true);
                _fields.Controls.Add(MakeFieldLabel("备注："), 0, 8);
                _fields.Controls.Add(_txtRemark, 1, 8);
                _fields.SetColumnSpan(_txtRemark, 3);

                _root.Controls.Add(_fields, 0, 1);

                _lblError = new Label();
                _lblError.Name = "lblError";
                _lblError.Dock = DockStyle.Fill;
                _lblError.AutoSize = false;
                _lblError.AutoEllipsis = true;
                _lblError.TextAlign = ContentAlignment.MiddleLeft;
                _lblError.Font = new Font(Theme.BaseFont.FontFamily, 9F, FontStyle.Bold, GraphicsUnit.Point);
                _lblError.ForeColor = Theme.AlertFg;
                _lblError.BackColor = Theme.WindowBack;
                _lblError.Padding = new Padding(0, 2, 0, 0);
                _lblError.Text = "";
                _root.Controls.Add(_lblError, 0, 2);

                FlowLayoutPanel buttons = new FlowLayoutPanel();
                buttons.Name = "buttonPanel";
                buttons.Dock = DockStyle.Fill;
                buttons.FlowDirection = FlowDirection.RightToLeft;
                buttons.WrapContents = false;
                buttons.BackColor = Theme.WindowBack;
                buttons.Margin = new Padding(0);
                buttons.Padding = new Padding(0, 7, 0, 0);

                _btnSave = Theme.MakeButton("保存", BtnSave_Click, true);
                _btnSave.Name = "btnSave";
                _btnSave.DialogResult = DialogResult.None;
                _btnCancel = Theme.MakeButton("取消", BtnCancel_Click, false);
                _btnCancel.Name = "btnCancel";
                _btnCancel.DialogResult = DialogResult.Cancel;
                buttons.Controls.Add(_btnSave);
                buttons.Controls.Add(_btnCancel);
                _root.Controls.Add(buttons, 0, 3);

                Controls.Add(_root);
                AcceptButton = _btnSave;
                CancelButton = _btnCancel;
            }
            finally
            {
                ResumeLayout(true);
            }
        }

        private static Label MakeFieldLabel(string text)
        {
            Label lbl = new Label();
            lbl.Text = text;
            lbl.AutoSize = false;
            lbl.Dock = DockStyle.Fill;
            lbl.TextAlign = ContentAlignment.MiddleLeft;
            lbl.ForeColor = Theme.TextMain;
            lbl.BackColor = Color.Transparent;
            lbl.Margin = new Padding(0, 0, 4, 0);
            return lbl;
        }

        private static ComboBox MakeCombo(string name)
        {
            ComboBox cb = new ComboBox();
            cb.Name = name;
            cb.DropDownStyle = ComboBoxStyle.DropDownList;
            cb.FlatStyle = FlatStyle.Flat;
            cb.Font = Theme.BaseFont;
            cb.BackColor = Color.White;
            cb.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            cb.Margin = new Padding(0, 0, 12, 0);
            return cb;
        }

        private static TextBox MakeTextBox(string name, bool multiline)
        {
            TextBox tb = new TextBox();
            tb.Name = name;
            tb.Font = Theme.BaseFont;
            tb.BackColor = Color.White;
            tb.ForeColor = Theme.TextMain;
            tb.BorderStyle = BorderStyle.FixedSingle;
            if (multiline)
            {
                tb.Multiline = true;
                tb.AcceptsReturn = true;
                tb.ScrollBars = ScrollBars.Vertical;
                tb.Dock = DockStyle.Fill;
                tb.Margin = new Padding(0, 4, 12, 4);
            }
            else
            {
                tb.Multiline = false;
                tb.Anchor = AnchorStyles.Left | AnchorStyles.Right;
                tb.Margin = new Padding(0, 0, 12, 0);
            }
            return tb;
        }

        // ------------------------------------------------------------------ 初始值

        private void PopulateInitialValues()
        {
            _cboFundType.Items.Clear();
            _cboFundType.Items.Add(FundTypes.JG);
            _cboFundType.Items.Add(FundTypes.DF);
            _cboFundType.SelectedItem = _originalFundType;

            // 支付方式
            _cboPayMethod.Items.Clear();
            foreach (string pm in PayMethods) _cboPayMethod.Items.Add(pm);
            string payMethod = (_existing != null && !string.IsNullOrWhiteSpace(_existing.PayMethod)) ? _existing.PayMethod.Trim() : "银行转账";
            if (!_cboPayMethod.Items.Contains(payMethod)) _cboPayMethod.Items.Add(payMethod);
            _cboPayMethod.SelectedItem = payMethod;

            // 关联会议活动：近期会议（含支委会），按开始时间倒序，取最近 200 条；编辑时保证原关联可继续保留。
            PopulateActivities();

            // 分类（按当前账别 + 方向；编辑时若原分类已停用仍保留可选）
            long? preferCategoryId = null;
            if (_isEdit && _existing != null && _existing.CategoryId > 0 && _originalFundType == SelectedFundType) preferCategoryId = _existing.CategoryId;
            ReloadCategories(preferCategoryId);

            // 日期与文本
            _dtpBizDate.Value = (_existing != null && _existing.BizDate.Year >= 1753 && _existing.BizDate.Year <= 9998) ? _existing.BizDate.Date : DateTime.Today;

            if (_existing != null)
            {
                _txtSummary.Text = _existing.Summary ?? "";
                _txtAmount.Text = _existing.Amount > 0m ? MoneyHelper.FormatMoney2(_existing.Amount) : "";
                _txtVoucherNo.Text = _existing.VoucherNo ?? "";
                _txtHandlerName.Text = _existing.HandlerName ?? "";
                _txtApproverName.Text = _existing.ApproverName ?? "";
                _txtRemark.Text = _existing.Remark ?? "";
                int count = _existing.VoucherCount;
                if (count < 0) count = 0;
                if (count > 999) count = 999;
                _numVoucherCount.Value = count;
            }
            else
            {
                _txtSummary.Text = "";
                _txtAmount.Text = "";
                _txtVoucherNo.Text = "";
                _txtHandlerName.Text = "";
                _txtApproverName.Text = ReadDefaultApprover();
                _txtRemark.Text = "";
                _numVoucherCount.Value = 0;
            }

            UpdateReferenceVisibility();
        }

        private static string ReadDefaultApprover()
        {
            try
            {
                SettingsService settings = new SettingsService();
                string name = settings.GetString(AppSettingKeys.BranchSecretary, "");
                return string.IsNullOrEmpty(name) ? "" : name.Trim();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "读取支部书记默认审批人失败");
                return "";
            }
        }

        private void PopulateActivities()
        {
            _cboActivity.Items.Clear();
            _cboActivity.Items.Add(new ActivityOption { ActivityId = null, Text = "无（不关联）" });

            List<Activity> list = new List<Activity>();
            try
            {
                ActivityService svc = new ActivityService();
                List<Activity> all = svc.GetActivities(null, null, ActivityService.AllIncludeCommittee, "", "", false);
                if (all != null)
                {
                    list = all.Where(a => a != null).OrderByDescending(a => a.StartTime).ThenByDescending(a => a.Id).Take(200).ToList();
                }
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "加载关联会议活动下拉失败");
                list = new List<Activity>();
            }

            foreach (Activity a in list) _cboActivity.Items.Add(MakeActivityOption(a));

            int selectIndex = 0;
            if (_existing != null && _existing.ActivityId.HasValue)
            {
                long want = _existing.ActivityId.Value;
                Activity wantAct = null;
                try
                {
                    ActivityService svc = new ActivityService();
                    wantAct = svc.GetActivity(want);
                }
                catch (Exception ex)
                {
                    Logger.Error(ex, "读取原关联会议活动失败");
                }

                int found = -1;
                for (int i = 0; i < _cboActivity.Items.Count; i++)
                {
                    ActivityOption op = _cboActivity.Items[i] as ActivityOption;
                    if (op != null && op.ActivityId.HasValue && op.ActivityId.Value == want) { found = i; break; }
                }
                if (found >= 0)
                {
                    selectIndex = found;
                }
                else if (wantAct != null)
                {
                    // 原关联活动不在最近 200 条内：补入下拉，保证编辑保存时不会丢失关联。
                    _cboActivity.Items.Add(MakeActivityOption(wantAct));
                    selectIndex = _cboActivity.Items.Count - 1;
                }
                else
                {
                    // 关联活动已不存在：给出明确选项，避免静默保留失效外键（保存时会被清空）。
                    _cboActivity.Items.Add(new ActivityOption { ActivityId = null, Text = "（原关联活动已不存在，保存后不关联）" });
                    selectIndex = _cboActivity.Items.Count - 1;
                }
            }
            if (_cboActivity.Items.Count > 0) _cboActivity.SelectedIndex = Math.Max(0, Math.Min(selectIndex, _cboActivity.Items.Count - 1));
        }

        private static ActivityOption MakeActivityOption(Activity a)
        {
            string dateText = a.StartTime == DateTime.MinValue ? "日期未填" : a.StartTime.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            string typeText = string.IsNullOrWhiteSpace(a.TypeName) ? "" : "[" + a.TypeName.Trim() + "] ";
            return new ActivityOption
            {
                ActivityId = a.Id,
                Text = dateText + "　" + typeText + (a.Title ?? "")
            };
        }

        /// <summary>按当前账别 + 收支方向重载分类下拉；只列启用分类，编辑旧记录时保留其已停用分类供原样保存。</summary>
        private void ReloadCategories(long? preferCategoryId)
        {
            string fundType = SelectedFundType;
            _cboCategory.BeginUpdate();
            try
            {
                _cboCategory.Items.Clear();
                List<FundCategory> list = new List<FundCategory>();
                try
                {
                    FundService svc = new FundService();
                    List<FundCategory> active = svc.GetDefaultCategories(fundType, _direction);
                    if (active != null) list = active.Where(c => c != null).ToList();
                }
                catch (Exception ex)
                {
                    Logger.Error(ex, "加载收支分类下拉失败");
                }

                foreach (FundCategory c in list)
                {
                    _cboCategory.Items.Add(new CategoryOption { Id = c.Id, Text = c.Name ?? "", IsActive = true });
                }

                // 编辑且未改账别：原分类若已停用，补入下拉末尾（带标记），由 FundService.Validate 允许「不改分类」保存。
                if (_isEdit && _existing != null && _originalCategoryId > 0 && fundType == _originalFundType)
                {
                    bool already = list.Any(c => c.Id == _originalCategoryId);
                    if (!already)
                    {
                        FundCategory old = null;
                        try { old = new FundService().GetCategory(_originalCategoryId); }
                        catch (Exception ex) { Logger.Error(ex, "读取原收支分类失败"); }
                        if (old != null && old.FundType == fundType && old.Direction == _direction)
                        {
                            _cboCategory.Items.Add(new CategoryOption
                            {
                                Id = old.Id,
                                Text = (old.Name ?? "") + (old.IsActive ? "" : "（已停用）"),
                                IsActive = old.IsActive
                            });
                        }
                    }
                }
            }
            finally
            {
                _cboCategory.EndUpdate();
            }

            int index = -1;
            if (preferCategoryId.HasValue)
            {
                for (int i = 0; i < _cboCategory.Items.Count; i++)
                {
                    CategoryOption op = _cboCategory.Items[i] as CategoryOption;
                    if (op != null && op.Id == preferCategoryId.Value) { index = i; break; }
                }
            }
            if (index < 0 && _cboCategory.Items.Count > 0) index = 0;

            if (_cboCategory.Items.Count == 0) _cboCategory.SelectedIndex = -1;
            else _cboCategory.SelectedIndex = index;
        }

        /// <summary>党费收入时在顶部显示本年度已缴党费参考（只读，不会自动带入金额）。</summary>
        private void UpdateReferenceVisibility()
        {
            bool show = _direction == FundDirections.In && SelectedFundType == FundTypes.DF;
            if (_lblReference.Visible != show) _lblReference.Visible = show;
            _hintRowStyle.Height = show ? 40F : 0F;

            if (show)
            {
                int year = DateTime.Today.Year;
                decimal sum = 0m;
                try
                {
                    DuesService dues = new DuesService(AppServices.Db);
                    sum = dues.GetYearPaidAmountSum(year);
                }
                catch (Exception ex)
                {
                    Logger.Error(ex, "读取党费年度已缴金额失败");
                }
                _lblReference.Text = string.Format(
                    CultureInfo.InvariantCulture,
                    "参考：{0} 年党费按月登记表中已标记缴纳的金额合计为 {1} 元（按全部已录入党费记录汇总；此数字仅供参考，不会自动填入本账）",
                    year, MoneyHelper.FormatMoney2(sum));
            }
            _root.PerformLayout();
        }

        private void HookEvents()
        {
            _cboFundType.SelectedIndexChanged += CboFundType_SelectedIndexChanged;
        }

        private void CboFundType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                ReloadCategories(null);
                UpdateReferenceVisibility();
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "切换账别刷新分类失败");
                _lblError.Text = "切换账别失败：" + ex.Message;
            }
        }

        // ------------------------------------------------------------------ 保存

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            DialogResult = DialogResult.Cancel;
            Close();
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            try
            {
                SaveTransaction();
            }
            catch (BusinessException ex)
            {
                ShowError(ex.Message);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "保存经费收支流水失败");
                ShowError("保存失败：" + ex.Message);
            }
        }

        private void ShowError(string message)
        {
            string text = message ?? "操作失败，请检查输入。";
            _lblError.Text = text.Replace("\r", " ").Replace("\n", " ");
            MessageBox.Show(this, text, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        private void SaveTransaction()
        {
            _lblError.Text = "";
            FundService funds = new FundService();

            decimal amount;
            string amountError;
            if (!funds.ValidateAmountText(_txtAmount.Text, out amount, out amountError))
            {
                ShowError(amountError);
                _txtAmount.Focus();
                _txtAmount.SelectAll();
                return;
            }

            string fundType = SelectedFundType;
            CategoryOption cat = _cboCategory.SelectedItem as CategoryOption;
            ActivityOption act = _cboActivity.SelectedItem as ActivityOption;

            FundTransaction tx = new FundTransaction();
            if (_existing != null)
            {
                tx.Id = _existing.Id;
                tx.CreatedAt = _existing.CreatedAt ?? "";
            }
            tx.FundType = fundType;
            tx.Direction = _direction;
            tx.BizDate = _dtpBizDate.Value.Date;
            tx.CategoryId = cat != null ? cat.Id : 0L;
            tx.Summary = _txtSummary.Text ?? "";
            tx.Amount = amount;
            tx.VoucherNo = _txtVoucherNo.Text ?? "";
            tx.HandlerName = _txtHandlerName.Text ?? "";
            tx.ApproverName = _txtApproverName.Text ?? "";
            object pm = _cboPayMethod.SelectedItem;
            tx.PayMethod = pm == null ? "" : pm.ToString();
            tx.VoucherCount = (int)_numVoucherCount.Value;
            tx.ActivityId = act != null ? act.ActivityId : null;
            tx.Remark = _txtRemark.Text ?? "";

            List<string> errors;
            if (!funds.Validate(tx, out errors))
            {
                _lblError.Text = (errors != null && errors.Count > 0) ? errors[0] : "收支信息未通过校验，请检查输入。";
                string detail = "请检查以下内容：\r\n" + string.Join("\r\n", (errors ?? new List<string>()).ToArray());
                MessageBox.Show(this, detail, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            bool confirmed = false;
            OverdraftCheck check = funds.CheckOverdraft(tx);
            if (check != null && check.NeedsWarning)
            {
                DialogResult answer = MessageBox.Show(this, check.Message, "结余不足提醒", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
                if (answer != DialogResult.Yes) return;
                confirmed = true;
            }

            long id = funds.Save(tx, confirmed);
            SavedTransactionId = id;
            SavedTransaction = tx;
            SavedFundType = fundType;
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
