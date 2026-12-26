using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Services;

namespace PartyLedger.UI
{
    /// <summary>
    /// 字典管理对话框（760×500）：
    /// Tab1 收支分类字典：按账别/方向筛选，新增、改名、停用/启用、删除；实时写库并刷新列表。
    /// Tab2 活动类型字典：新增自定义类型（代码自动生成 Custom_ + 8 位十六进制）、改名、计入组织生活默认、
    /// 停用/启用、删除（内置类型不可删除）。
    /// </summary>
    public class CategoryManageForm : Form
    {
        private const string AllFundLabel = "全部账别";
        private const string AllDirectionLabel = "全部";
        private const string DirectionInLabel = "收入";
        private const string DirectionOutLabel = "支出";

        private readonly FundService _funds;
        private readonly ActivityService _activities;

        private TabControl _tabs;
        private TabPage _tabCategory;
        private TabPage _tabType;

        private ComboBox _cboFundType;
        private ComboBox _cboDirection;
        private DataGridView _gridCategory;
        private Button _btnCatEdit;
        private Button _btnCatToggle;
        private Button _btnCatDelete;
        private Label _lblCatStatus;

        private DataGridView _gridType;
        private Button _btnTypeEdit;
        private Button _btnTypeToggle;
        private Button _btnTypeDelete;
        private Label _lblTypeStatus;

        private bool _suppressEvents;

        /// <summary>初始页签：0=收支分类字典，1=活动类型字典。</summary>
        public int InitialTab { get; private set; }

        /// <summary>初始账别筛选：党建经费 / 党费；null 或空表示全部账别。</summary>
        public string InitialFundType { get; private set; }

        /// <summary>当前选中的页签（0/1），可在创建后设置以切换。</summary>
        public int SelectedTabIndex
        {
            get { return _tabs == null ? 0 : _tabs.SelectedIndex; }
            set
            {
                if (_tabs == null) return;
                if (value == 0 || value == 1) _tabs.SelectedIndex = value;
            }
        }

        /// <summary>当前分类列表行数（供界面测试检查刷新结果）。</summary>
        public int CategoryRowCount { get { return _gridCategory == null ? 0 : _gridCategory.Rows.Count; } }

        /// <summary>当前活动类型列表行数。</summary>
        public int ActivityTypeRowCount { get { return _gridType == null ? 0 : _gridType.Rows.Count; } }

        public CategoryManageForm() : this(0, null) { }

        public CategoryManageForm(int initialTab, string fundType = null)
        {
            InitialTab = initialTab == 1 ? 1 : 0;
            InitialFundType = (fundType == FundTypes.JG || fundType == FundTypes.DF) ? fundType : null;
            _funds = AppServices.Funds;
            _activities = AppServices.Activities;

            Theme.ApplyDialogForm(this, "字典管理", 760, 500);
            BuildUi();

            // 构造后立即加载，便于宿主直接读取列表；加载失败仅显示状态文字与日志，不弹模态框。
            LoadCategories(0);
            LoadTypes(null);
        }

        /// <summary>便捷入口：模态打开字典管理并定位到指定页签/账别。</summary>
        public static void ShowFor(IWin32Window owner, int initialTab = 0, string fundType = null)
        {
            using (var f = new CategoryManageForm(initialTab, fundType))
            {
                f.ShowDialog(owner);
            }
        }

        // ==================================================================
        // 公共读取/刷新辅助（测试与宿主）
        // ==================================================================

        /// <summary>当前选中的收支分类行对应对象；无选中返回 null。</summary>
        public FundCategory GetSelectedCategory()
        {
            if (_gridCategory == null || _gridCategory.CurrentRow == null) return null;
            return _gridCategory.CurrentRow.Tag as FundCategory;
        }

        /// <summary>当前选中的活动类型行对应对象；无选中返回 null。</summary>
        public ActivityTypeDict GetSelectedActivityType()
        {
            if (_gridType == null || _gridType.CurrentRow == null) return null;
            return _gridType.CurrentRow.Tag as ActivityTypeDict;
        }

        /// <summary>按当前筛选重新加载两个列表（尽量保持选中项）。</summary>
        public void RefreshAllData()
        {
            LoadCategories(GetSelectedCategoryId());
            LoadTypes(GetSelectedActivityCode());
        }

        // ==================================================================
        // 界面构建
        // ==================================================================

        private void BuildUi()
        {
            SuspendLayout();
            BackColor = Theme.WindowBack;
            Padding = new Padding(8, 8, 8, 8);
            Font = Theme.BaseFont;

            _tabs = new TabControl { Dock = DockStyle.Fill, Font = Theme.BaseFont };

            _tabCategory = new TabPage("收支分类字典");
            _tabCategory.BackColor = Theme.WindowBack;
            _tabCategory.UseVisualStyleBackColor = false;
            _tabCategory.Padding = new Padding(2);

            _tabType = new TabPage("活动类型字典");
            _tabType.BackColor = Theme.WindowBack;
            _tabType.UseVisualStyleBackColor = false;
            _tabType.Padding = new Padding(2);

            _tabs.TabPages.Add(_tabCategory);
            _tabs.TabPages.Add(_tabType);

            BuildCategoryTab();
            BuildTypeTab();

            _tabs.SelectedIndex = InitialTab;
            Controls.Add(_tabs);
            ResumeLayout(false);
            PerformLayout();
        }

        private void BuildCategoryTab()
        {
            _gridCategory = CreateGrid();
            _gridCategory.Columns.Add(Theme.FixedTextCol("FundType", "账别", 84));
            _gridCategory.Columns.Add(Theme.TextCol("Name", "分类名称", 30F));
            _gridCategory.Columns.Add(Theme.FixedTextCol("Direction", "方向", 56, DataGridViewContentAlignment.MiddleCenter));
            _gridCategory.Columns.Add(Theme.FixedTextCol("UsedCount", "引用笔数", 76, DataGridViewContentAlignment.MiddleCenter));
            _gridCategory.Columns.Add(Theme.FixedTextCol("Status", "状态", 56, DataGridViewContentAlignment.MiddleCenter));
            _gridCategory.Columns.Add(Theme.FixedTextCol("Source", "来源", 56, DataGridViewContentAlignment.MiddleCenter));
            _gridCategory.CellFormatting += Grid_CellFormatting;
            _gridCategory.SelectionChanged += delegate { if (!_suppressEvents) UpdateCategoryButtons(); };
            _gridCategory.CurrentCellChanged += delegate { if (!_suppressEvents) UpdateCategoryButtons(); };
            _gridCategory.CellDoubleClick += delegate(object sender, DataGridViewCellEventArgs e)
            {
                if (e.RowIndex >= 0) EditCategory();
            };

            var bar = CreateToolbar();

            _cboFundType = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Width = 108,
                Margin = new Padding(0, 5, 8, 3)
            };
            _cboFundType.Items.AddRange(new object[] { AllFundLabel, FundTypes.JG, FundTypes.DF });

            _cboDirection = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Width = 72,
                Margin = new Padding(0, 5, 8, 3)
            };
            _cboDirection.Items.AddRange(new object[] { AllDirectionLabel, DirectionInLabel, DirectionOutLabel });

            _suppressEvents = true;
            try
            {
                _cboFundType.SelectedIndex = InitialFundType == FundTypes.JG ? 1 : (InitialFundType == FundTypes.DF ? 2 : 0);
                _cboDirection.SelectedIndex = 0;
            }
            finally { _suppressEvents = false; }

            bar.Controls.Add(MakeBarLabel("账别："));
            bar.Controls.Add(_cboFundType);
            bar.Controls.Add(MakeBarLabel("方向："));
            bar.Controls.Add(_cboDirection);
            bar.Controls.Add(Theme.MakeButton("新增分类", delegate { AddCategory(); }, true));
            _btnCatEdit = Theme.MakeButton("编辑", delegate { EditCategory(); });
            _btnCatToggle = Theme.MakeButton("停用", delegate { ToggleCategory(); });
            _btnCatDelete = Theme.MakeButton("删除", delegate { DeleteCategory(); });
            bar.Controls.Add(_btnCatEdit);
            bar.Controls.Add(_btnCatToggle);
            bar.Controls.Add(_btnCatDelete);
            bar.Controls.Add(Theme.MakeButton("刷新", delegate { LoadCategories(GetSelectedCategoryId()); }));
            _lblCatStatus = MakeStatusLabel();
            bar.Controls.Add(_lblCatStatus);

            _cboFundType.SelectedIndexChanged += CategoryFilter_Changed;
            _cboDirection.SelectedIndexChanged += CategoryFilter_Changed;

            _tabCategory.Controls.Add(_gridCategory);
            _tabCategory.Controls.Add(bar);
            _gridCategory.BringToFront();
        }

        private void BuildTypeTab()
        {
            _gridType = CreateGrid();
            _gridType.Columns.Add(Theme.TextCol("TypeName", "类型名称", 30F));
            _gridType.Columns.Add(Theme.FixedTextCol("TypeCode", "类型代码", 150));
            _gridType.Columns.Add(Theme.FixedTextCol("DefaultCountAsOrgLife", "计入组织生活默认", 116, DataGridViewContentAlignment.MiddleCenter));
            _gridType.Columns.Add(Theme.FixedTextCol("Status", "状态", 56, DataGridViewContentAlignment.MiddleCenter));
            _gridType.Columns.Add(Theme.FixedTextCol("Source", "来源", 56, DataGridViewContentAlignment.MiddleCenter));
            _gridType.Columns.Add(Theme.TextCol("Remark", "备注", 22F));
            _gridType.CellFormatting += Grid_CellFormatting;
            _gridType.SelectionChanged += delegate { if (!_suppressEvents) UpdateTypeButtons(); };
            _gridType.CurrentCellChanged += delegate { if (!_suppressEvents) UpdateTypeButtons(); };
            _gridType.CellDoubleClick += delegate(object sender, DataGridViewCellEventArgs e)
            {
                if (e.RowIndex >= 0) EditActivityType();
            };

            var bar = CreateToolbar();
            bar.Controls.Add(Theme.MakeButton("新增类型", delegate { AddActivityType(); }, true));
            _btnTypeEdit = Theme.MakeButton("编辑", delegate { EditActivityType(); });
            _btnTypeToggle = Theme.MakeButton("停用", delegate { ToggleActivityType(); });
            _btnTypeDelete = Theme.MakeButton("删除", delegate { DeleteActivityType(); });
            bar.Controls.Add(_btnTypeEdit);
            bar.Controls.Add(_btnTypeToggle);
            bar.Controls.Add(_btnTypeDelete);
            bar.Controls.Add(Theme.MakeButton("刷新", delegate { LoadTypes(GetSelectedActivityCode()); }));
            _lblTypeStatus = MakeStatusLabel();
            bar.Controls.Add(_lblTypeStatus);

            _tabType.Controls.Add(_gridType);
            _tabType.Controls.Add(bar);
            _gridType.BringToFront();
        }

        private static DataGridView CreateGrid()
        {
            var g = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                MultiSelect = false,
                AutoGenerateColumns = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                RowHeadersVisible = false
            };
            Theme.StyleGrid(g);
            return g;
        }

        private static FlowLayoutPanel CreateToolbar()
        {
            return new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                BackColor = Theme.WindowBack,
                Padding = new Padding(2, 2, 2, 4),
                Margin = Padding.Empty
            };
        }

        private static Label MakeBarLabel(string text)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                ForeColor = Theme.TextMain,
                Margin = new Padding(2, 9, 0, 3)
            };
        }

        private static Label MakeStatusLabel()
        {
            return new Label
            {
                Text = "",
                AutoSize = true,
                ForeColor = Theme.TextMuted,
                Margin = new Padding(10, 9, 0, 3),
                MaximumSize = new Size(520, 0)
            };
        }

        private static void SelectGridRow(DataGridView grid, int index)
        {
            if (grid == null) return;
            if (index < 0 || index >= grid.Rows.Count)
            {
                grid.ClearSelection();
                return;
            }
            grid.ClearSelection();
            grid.CurrentCell = grid.Rows[index].Cells[0];
            grid.Rows[index].Selected = true;
        }

        // ==================================================================
        // 状态着色与按钮状态
        // ==================================================================

        private void Grid_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= ((DataGridView)sender).Rows.Count) return;
            DataGridViewRow row = ((DataGridView)sender).Rows[e.RowIndex];
            bool inactive = false;
            var c = row.Tag as FundCategory;
            if (c != null) inactive = !c.IsActive;
            var t = row.Tag as ActivityTypeDict;
            if (t != null) inactive = !t.IsActive;
            if (inactive) Theme.GridColors(e, Theme.MutedBg, Theme.MutedFg);
            else Theme.ResetGridColors(e);
        }

        private void UpdateCategoryButtons()
        {
            if (_btnCatEdit == null) return;
            FundCategory c = GetSelectedCategory();
            bool has = c != null;
            _btnCatEdit.Enabled = has;
            _btnCatToggle.Enabled = has;
            _btnCatDelete.Enabled = has;
            _btnCatToggle.Text = (has && c.IsActive) ? "停用" : "启用";
        }

        private void UpdateTypeButtons()
        {
            if (_btnTypeEdit == null) return;
            ActivityTypeDict t = GetSelectedActivityType();
            bool has = t != null;
            _btnTypeEdit.Enabled = has;
            _btnTypeToggle.Enabled = has;
            _btnTypeDelete.Enabled = has;
            _btnTypeToggle.Text = (has && t.IsActive) ? "停用" : "启用";
        }

        private void ShowCategoryStatus(string text, bool isError)
        {
            if (_lblCatStatus == null) return;
            _lblCatStatus.Text = text ?? "";
            _lblCatStatus.ForeColor = isError ? Theme.AlertFg : Theme.TextMuted;
        }

        private void ShowTypeStatus(string text, bool isError)
        {
            if (_lblTypeStatus == null) return;
            _lblTypeStatus.Text = text ?? "";
            _lblTypeStatus.ForeColor = isError ? Theme.AlertFg : Theme.TextMuted;
        }

        private void Alert(string message)
        {
            MessageBox.Show(this, message ?? "", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        // ==================================================================
        // 收支分类：加载、增改、启停、删除
        // ==================================================================

        private string GetSelectedFilterFundType()
        {
            if (_cboFundType == null) return null;
            if (_cboFundType.SelectedIndex == 1) return FundTypes.JG;
            if (_cboFundType.SelectedIndex == 2) return FundTypes.DF;
            return null;
        }

        private string GetSelectedFilterDirection()
        {
            if (_cboDirection == null) return null;
            if (_cboDirection.SelectedIndex == 1) return FundDirections.In;
            if (_cboDirection.SelectedIndex == 2) return FundDirections.Out;
            return null;
        }

        private long GetSelectedCategoryId()
        {
            FundCategory c = GetSelectedCategory();
            return c == null ? 0L : c.Id;
        }

        private void CategoryFilter_Changed(object sender, EventArgs e)
        {
            if (_suppressEvents) return;
            LoadCategories(0);
        }

        private void LoadCategories(long preferId)
        {
            if (_gridCategory == null) return;
            try
            {
                List<FundCategory> list = _funds.GetCategories(GetSelectedFilterFundType(), GetSelectedFilterDirection(), false)
                                        ?? new List<FundCategory>();
                _suppressEvents = true;
                _gridCategory.SuspendLayout();
                try
                {
                    _gridCategory.Rows.Clear();
                    int target = -1;
                    foreach (FundCategory c in list)
                    {
                        if (c == null) continue;
                        int idx = _gridCategory.Rows.Add(new object[]
                        {
                            c.FundType ?? "",
                            c.Name ?? "",
                            EnumText.DirectionText(c.Direction),
                            c.UsedCount,
                            c.IsActive ? "启用" : "停用",
                            c.IsBuiltin ? "内置" : "自定义"
                        });
                        _gridCategory.Rows[idx].Tag = c;
                        if (preferId > 0 && c.Id == preferId) target = idx;
                    }
                    if (target < 0 && _gridCategory.Rows.Count > 0) target = 0;
                    SelectGridRow(_gridCategory, target);
                }
                finally
                {
                    _gridCategory.ResumeLayout();
                    _suppressEvents = false;
                }
                UpdateCategoryButtons();
                ShowCategoryStatus("共 " + _gridCategory.Rows.Count + " 条分类", false);
            }
            catch (Exception ex)
            {
                _suppressEvents = false;
                Logger.Error(ex, "加载收支分类字典失败");
                UpdateCategoryButtons();
                ShowCategoryStatus("加载收支分类失败：" + ex.Message, true);
            }
        }

        private void AddCategory()
        {
            string defFund = GetSelectedFilterFundType();
            if (defFund == null)
            {
                FundCategory cur = GetSelectedCategory();
                defFund = cur != null ? cur.FundType : FundTypes.JG;
            }
            string defDir = GetSelectedFilterDirection() ?? FundDirections.In;
            var seed = new FundCategory { FundType = defFund, Direction = defDir };
            using (var dlg = new CategoryEditDialog(_funds, seed, true, defFund, defDir))
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                FundCategory saved = dlg.Result;
                if (saved == null) return;
                EnsureCategoryVisible(saved);
                LoadCategories(saved.Id);
                ShowCategoryStatus("已新增分类「" + saved.Name + "」。", false);
            }
        }

        /// <summary>新增后若当前筛选恰好排除了新分类，则切到能看见它的筛选值。</summary>
        private void EnsureCategoryVisible(FundCategory saved)
        {
            bool prev = _suppressEvents;
            _suppressEvents = true;
            try
            {
                string ft = GetSelectedFilterFundType();
                if (ft != null && ft != saved.FundType)
                    _cboFundType.SelectedIndex = saved.FundType == FundTypes.DF ? 2 : 1;
                string dir = GetSelectedFilterDirection();
                if (dir != null && dir != saved.Direction)
                    _cboDirection.SelectedIndex = saved.Direction == FundDirections.Out ? 2 : 1;
            }
            finally { _suppressEvents = prev; }
        }

        private void EditCategory()
        {
            FundCategory c = GetSelectedCategory();
            if (c == null)
            {
                ShowCategoryStatus("请先选择一个收支分类。", true);
                return;
            }
            using (var dlg = new CategoryEditDialog(_funds, c, false, c.FundType, c.Direction))
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                FundCategory saved = dlg.Result ?? c;
                LoadCategories(saved.Id);
                ShowCategoryStatus("已保存分类「" + saved.Name + "」。", false);
            }
        }

        private void ToggleCategory()
        {
            FundCategory c = GetSelectedCategory();
            if (c == null)
            {
                ShowCategoryStatus("请先选择一个收支分类。", true);
                return;
            }
            bool target = !c.IsActive;
            try
            {
                _funds.SetCategoryActive(c.Id, target);
                LoadCategories(c.Id);
                ShowCategoryStatus((target ? "已启用" : "已停用") + "分类「" + c.Name + "」。", false);
            }
            catch (BusinessException ex)
            {
                ShowCategoryStatus(ex.Message, true);
                Alert(ex.Message);
                LoadCategories(c.Id);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "切换收支分类启用状态失败");
                Alert("操作失败：" + ex.Message);
            }
        }

        private void DeleteCategory()
        {
            FundCategory c = GetSelectedCategory();
            if (c == null)
            {
                ShowCategoryStatus("请先选择一个收支分类。", true);
                return;
            }
            // 内置或被流水引用的分类直接调用服务取得权威提示（不可删除，请改为停用），不弹无意义的删除确认。
            if (c.IsBuiltin || c.UsedCount > 0)
            {
                try
                {
                    _funds.DeleteCategory(c.Id);
                }
                catch (BusinessException ex)
                {
                    ShowCategoryStatus(ex.Message, true);
                    Alert(ex.Message);
                    LoadCategories(c.Id);
                    return;
                }
                catch (Exception ex)
                {
                    Logger.Error(ex, "删除收支分类失败");
                    Alert("删除失败：" + ex.Message);
                    return;
                }
                LoadCategories(0);
                ShowCategoryStatus("已删除分类「" + c.Name + "」。", false);
                return;
            }

            DialogResult confirm = MessageBox.Show(this,
                "确定删除分类「" + c.Name + "」吗？\r\n删除后不可恢复；若已有收支流水引用该分类，将无法删除，只能停用。",
                "删除收支分类", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (confirm != DialogResult.Yes) return;
            try
            {
                _funds.DeleteCategory(c.Id);
                LoadCategories(0);
                ShowCategoryStatus("已删除分类「" + c.Name + "」。", false);
            }
            catch (BusinessException ex)
            {
                ShowCategoryStatus(ex.Message, true);
                Alert(ex.Message);
                LoadCategories(c.Id);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "删除收支分类失败");
                Alert("删除失败：" + ex.Message);
            }
        }

        // ==================================================================
        // 活动类型：加载、增改、启停、删除
        // ==================================================================

        private string GetSelectedActivityCode()
        {
            ActivityTypeDict t = GetSelectedActivityType();
            return t == null ? null : t.TypeCode;
        }

        private void LoadTypes(string preferCode)
        {
            if (_gridType == null) return;
            try
            {
                List<ActivityTypeDict> list = _activities.GetActivityTypes(false) ?? new List<ActivityTypeDict>();
                _suppressEvents = true;
                _gridType.SuspendLayout();
                try
                {
                    _gridType.Rows.Clear();
                    int target = -1;
                    foreach (ActivityTypeDict t in list)
                    {
                        if (t == null) continue;
                        int idx = _gridType.Rows.Add(new object[]
                        {
                            t.TypeName ?? "",
                            t.TypeCode ?? "",
                            t.DefaultCountAsOrgLife ? "是" : "否",
                            t.IsActive ? "启用" : "停用",
                            t.IsBuiltin ? "内置" : "自定义",
                            t.Remark ?? ""
                        });
                        _gridType.Rows[idx].Tag = t;
                        if (!string.IsNullOrEmpty(preferCode) && string.Equals(t.TypeCode, preferCode, StringComparison.Ordinal)) target = idx;
                    }
                    if (target < 0 && _gridType.Rows.Count > 0) target = 0;
                    SelectGridRow(_gridType, target);
                }
                finally
                {
                    _gridType.ResumeLayout();
                    _suppressEvents = false;
                }
                UpdateTypeButtons();
                ShowTypeStatus("共 " + _gridType.Rows.Count + " 个类型", false);
            }
            catch (Exception ex)
            {
                _suppressEvents = false;
                Logger.Error(ex, "加载活动类型字典失败");
                UpdateTypeButtons();
                ShowTypeStatus("加载活动类型失败：" + ex.Message, true);
            }
        }

        private void AddActivityType()
        {
            var seed = new ActivityTypeDict { TypeCode = "", TypeName = "", DefaultCountAsOrgLife = false, SortOrder = 0, Remark = "" };
            using (var dlg = new ActivityTypeEditDialog(_activities, seed, true))
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                ActivityTypeDict saved = dlg.Result;
                if (saved == null) return;
                LoadTypes(saved.TypeCode);
                ShowTypeStatus("已新增自定义类型「" + saved.TypeName + "」（" + saved.TypeCode + "）。", false);
            }
        }

        private void EditActivityType()
        {
            ActivityTypeDict t = GetSelectedActivityType();
            if (t == null)
            {
                ShowTypeStatus("请先选择一个活动类型。", true);
                return;
            }
            using (var dlg = new ActivityTypeEditDialog(_activities, t, false))
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                ActivityTypeDict saved = dlg.Result ?? t;
                LoadTypes(saved.TypeCode);
                ShowTypeStatus("已保存类型「" + saved.TypeName + "」。", false);
            }
        }

        private void ToggleActivityType()
        {
            ActivityTypeDict t = GetSelectedActivityType();
            if (t == null)
            {
                ShowTypeStatus("请先选择一个活动类型。", true);
                return;
            }
            bool target = !t.IsActive;
            try
            {
                _activities.SetActivityTypeActive(t.TypeCode, target);
                LoadTypes(t.TypeCode);
                ShowTypeStatus((target ? "已启用" : "已停用") + "类型「" + t.TypeName + "」。", false);
            }
            catch (BusinessException ex)
            {
                ShowTypeStatus(ex.Message, true);
                Alert(ex.Message);
                LoadTypes(t.TypeCode);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "切换活动类型启用状态失败");
                Alert("操作失败：" + ex.Message);
            }
        }

        private void DeleteActivityType()
        {
            ActivityTypeDict t = GetSelectedActivityType();
            if (t == null)
            {
                ShowTypeStatus("请先选择一个活动类型。", true);
                return;
            }
            // 内置类型直接调用服务取得权威提示（不可删除）。
            if (t.IsBuiltin)
            {
                try
                {
                    _activities.DeleteActivityType(t.TypeCode);
                }
                catch (BusinessException ex)
                {
                    ShowTypeStatus(ex.Message, true);
                    Alert(ex.Message);
                    LoadTypes(t.TypeCode);
                    return;
                }
                catch (Exception ex)
                {
                    Logger.Error(ex, "删除活动类型失败");
                    Alert("删除失败：" + ex.Message);
                    return;
                }
                LoadTypes(null);
                ShowTypeStatus("已删除类型「" + t.TypeName + "」。", false);
                return;
            }

            DialogResult confirm = MessageBox.Show(this,
                "确定删除自定义类型「" + t.TypeName + "」吗？\r\n删除后不可恢复；若已有活动记录引用该类型，将无法删除，只能停用。",
                "删除活动类型", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (confirm != DialogResult.Yes) return;
            try
            {
                _activities.DeleteActivityType(t.TypeCode);
                LoadTypes(null);
                ShowTypeStatus("已删除类型「" + t.TypeName + "」。", false);
            }
            catch (BusinessException ex)
            {
                ShowTypeStatus(ex.Message, true);
                Alert(ex.Message);
                LoadTypes(t.TypeCode);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "删除活动类型失败");
                Alert("删除失败：" + ex.Message);
            }
        }

        // ==================================================================
        // 私有编辑对话框：收支分类
        // ==================================================================

        private sealed class CategoryEditDialog : Form
        {
            private readonly FundService _service;
            private readonly FundCategory _source;
            private readonly bool _isNew;
            private readonly ComboBox _cboFundType;
            private readonly ComboBox _cboDirection;
            private readonly TextBox _txtName;
            private readonly TextBox _txtRemark;
            private readonly NumericUpDown _numSort;

            public FundCategory Result { get; private set; }

            public CategoryEditDialog(FundService service, FundCategory source, bool isNew, string defaultFundType, string defaultDirection)
            {
                _service = service;
                _source = source ?? new FundCategory();
                _isNew = isNew;
                Theme.ApplyDialogForm(this, isNew ? "新增收支分类" : "编辑收支分类", 460, 364);

                int y = 16;
                AddFieldLabel("账别：", y);
                _cboFundType = new ComboBox
                {
                    DropDownStyle = ComboBoxStyle.DropDownList,
                    Location = new Point(110, y - 2),
                    Width = 300
                };
                _cboFundType.Items.AddRange(new object[] { FundTypes.JG, FundTypes.DF });
                _cboFundType.Enabled = isNew;
                _cboFundType.SelectedIndex = ((isNew ? defaultFundType : _source.FundType) == FundTypes.DF) ? 1 : 0;
                Controls.Add(_cboFundType);
                y += 36;

                AddFieldLabel("收支方向：", y);
                _cboDirection = new ComboBox
                {
                    DropDownStyle = ComboBoxStyle.DropDownList,
                    Location = new Point(110, y - 2),
                    Width = 300
                };
                _cboDirection.Items.AddRange(new object[] { DirectionInLabel, DirectionOutLabel });
                _cboDirection.Enabled = isNew;
                _cboDirection.SelectedIndex = ((isNew ? defaultDirection : _source.Direction) == FundDirections.Out) ? 1 : 0;
                Controls.Add(_cboDirection);
                y += 36;

                AddFieldLabel("分类名称*：", y);
                _txtName = new TextBox
                {
                    Location = new Point(110, y - 2),
                    Width = 300,
                    MaxLength = 50,
                    Text = isNew ? "" : (_source.Name ?? "")
                };
                Controls.Add(_txtName);
                y += 36;

                AddFieldLabel("排序号：", y);
                _numSort = new NumericUpDown
                {
                    Location = new Point(110, y - 2),
                    Width = 90,
                    Minimum = 0,
                    Maximum = 9999,
                    Value = ClampSort(_source.SortOrder)
                };
                Controls.Add(_numSort);
                Controls.Add(new Label
                {
                    Text = "（0 表示自动排到最后）",
                    AutoSize = true,
                    Location = new Point(210, y + 2),
                    ForeColor = Theme.TextMuted
                });
                y += 38;

                AddFieldLabel("备注：", y);
                _txtRemark = new TextBox
                {
                    Location = new Point(110, y - 2),
                    Width = 300,
                    Height = 52,
                    Multiline = true,
                    MaxLength = 200,
                    ScrollBars = ScrollBars.Vertical,
                    Text = isNew ? "" : (_source.Remark ?? "")
                };
                Controls.Add(_txtRemark);
                y += 62;

                Controls.Add(new Label
                {
                    Text = "同一账别、同一方向下分类名称不可重名；内置分类可停用但不可删除。",
                    AutoSize = true,
                    Location = new Point(18, y),
                    ForeColor = Theme.TextMuted
                });

                var btnSave = Theme.MakeButton("保存", BtnSave_Click, true);
                btnSave.Location = new Point(244, 310);
                var btnCancel = Theme.MakeButton("取消");
                btnCancel.Location = new Point(330, 310);
                btnCancel.DialogResult = DialogResult.Cancel;
                Controls.Add(btnSave);
                Controls.Add(btnCancel);
                AcceptButton = btnSave;
                CancelButton = btnCancel;
            }

            private static decimal ClampSort(int value)
            {
                if (value < 0) return 0;
                if (value > 9999) return 9999;
                return value;
            }

            private void AddFieldLabel(string text, int y)
            {
                Controls.Add(new Label
                {
                    Text = text,
                    AutoSize = true,
                    Location = new Point(18, y),
                    ForeColor = Theme.TextMain
                });
            }

            private void BtnSave_Click(object sender, EventArgs e)
            {
                string name = (_txtName.Text ?? "").Trim();
                if (name.Length == 0)
                {
                    MessageBox.Show(this, "分类名称不能为空。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    _txtName.Focus();
                    return;
                }
                if (name.Length > 50)
                {
                    MessageBox.Show(this, "分类名称不能超过 50 个字。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    _txtName.Focus();
                    return;
                }

                var c = new FundCategory
                {
                    Id = _isNew ? 0L : _source.Id,
                    FundType = _isNew ? Convert.ToString(_cboFundType.SelectedItem) : _source.FundType,
                    Direction = _isNew ? (_cboDirection.SelectedIndex == 1 ? FundDirections.Out : FundDirections.In) : _source.Direction,
                    Name = name,
                    Remark = (_txtRemark.Text ?? "").Trim(),
                    SortOrder = (int)_numSort.Value,
                    IsActive = _isNew ? true : _source.IsActive,
                    IsBuiltin = _isNew ? false : _source.IsBuiltin
                };
                try
                {
                    _service.SaveCategory(c);
                    Result = c;
                    DialogResult = DialogResult.OK;
                    Close();
                }
                catch (BusinessException ex)
                {
                    MessageBox.Show(this, ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    _txtName.Focus();
                    _txtName.SelectAll();
                }
                catch (Exception ex)
                {
                    Logger.Error(ex, "保存收支分类失败");
                    MessageBox.Show(this, "保存失败：" + ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // ==================================================================
        // 私有编辑对话框：活动类型
        // ==================================================================

        private sealed class ActivityTypeEditDialog : Form
        {
            private readonly ActivityService _service;
            private readonly ActivityTypeDict _source;
            private readonly bool _isNew;
            private readonly TextBox _txtName;
            private readonly TextBox _txtCode;
            private readonly CheckBox _chkDefault;
            private readonly TextBox _txtRemark;
            private readonly NumericUpDown _numSort;

            public ActivityTypeDict Result { get; private set; }

            public ActivityTypeEditDialog(ActivityService service, ActivityTypeDict source, bool isNew)
            {
                _service = service;
                _source = source ?? new ActivityTypeDict();
                _isNew = isNew;
                Theme.ApplyDialogForm(this, isNew ? "新增活动类型" : "编辑活动类型", 460, 368);

                int y = 16;
                AddFieldLabel("类型名称*：", y);
                _txtName = new TextBox
                {
                    Location = new Point(110, y - 2),
                    Width = 300,
                    MaxLength = 50,
                    Text = isNew ? "" : (_source.TypeName ?? "")
                };
                Controls.Add(_txtName);
                y += 36;

                AddFieldLabel("类型代码：", y);
                _txtCode = new TextBox
                {
                    Location = new Point(110, y - 2),
                    Width = 300,
                    ReadOnly = true,
                    BackColor = Theme.WindowBack,
                    Text = isNew ? "保存时自动生成（Custom_ + 8 位十六进制）" : (_source.TypeCode ?? "")
                };
                Controls.Add(_txtCode);
                y += 36;

                _chkDefault = new CheckBox
                {
                    Text = "计入组织生活默认：新建该类型活动时默认计入考勤",
                    AutoSize = true,
                    Location = new Point(110, y),
                    Checked = !isNew && _source.DefaultCountAsOrgLife
                };
                Controls.Add(_chkDefault);
                y += 34;

                AddFieldLabel("排序号：", y);
                _numSort = new NumericUpDown
                {
                    Location = new Point(110, y - 2),
                    Width = 90,
                    Minimum = 0,
                    Maximum = 9999,
                    Value = ClampSort(_source.SortOrder)
                };
                Controls.Add(_numSort);
                Controls.Add(new Label
                {
                    Text = "（0 表示自动排到最后）",
                    AutoSize = true,
                    Location = new Point(210, y + 2),
                    ForeColor = Theme.TextMuted
                });
                y += 38;

                AddFieldLabel("备注：", y);
                _txtRemark = new TextBox
                {
                    Location = new Point(110, y - 2),
                    Width = 300,
                    Height = 48,
                    Multiline = true,
                    MaxLength = 200,
                    ScrollBars = ScrollBars.Vertical,
                    Text = isNew ? "" : (_source.Remark ?? "")
                };
                Controls.Add(_txtRemark);
                y += 58;

                Controls.Add(new Label
                {
                    Text = "类型名称不可重名；内置类型可停用、可改名，但不可删除；改名后历史活动保留原类型名称快照。",
                    AutoSize = true,
                    MaximumSize = new Size(424, 0),
                    Location = new Point(18, y),
                    ForeColor = Theme.TextMuted
                });

                var btnSave = Theme.MakeButton("保存", BtnSave_Click, true);
                btnSave.Location = new Point(244, 314);
                var btnCancel = Theme.MakeButton("取消");
                btnCancel.Location = new Point(330, 314);
                btnCancel.DialogResult = DialogResult.Cancel;
                Controls.Add(btnSave);
                Controls.Add(btnCancel);
                AcceptButton = btnSave;
                CancelButton = btnCancel;
            }

            private static decimal ClampSort(int value)
            {
                if (value < 0) return 0;
                if (value > 9999) return 9999;
                return value;
            }

            private void AddFieldLabel(string text, int y)
            {
                Controls.Add(new Label
                {
                    Text = text,
                    AutoSize = true,
                    Location = new Point(18, y),
                    ForeColor = Theme.TextMain
                });
            }

            private void BtnSave_Click(object sender, EventArgs e)
            {
                string name = (_txtName.Text ?? "").Trim();
                if (name.Length == 0)
                {
                    MessageBox.Show(this, "类型名称不能为空。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    _txtName.Focus();
                    return;
                }
                if (name.Length > 50)
                {
                    MessageBox.Show(this, "类型名称不能超过 50 个字。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    _txtName.Focus();
                    return;
                }

                var d = new ActivityTypeDict
                {
                    TypeCode = _isNew ? "" : (_source.TypeCode ?? ""),
                    TypeName = name,
                    DefaultCountAsOrgLife = _chkDefault.Checked,
                    IsBuiltin = _isNew ? false : _source.IsBuiltin,
                    IsActive = _isNew ? true : _source.IsActive,
                    SortOrder = (int)_numSort.Value,
                    Remark = (_txtRemark.Text ?? "").Trim()
                };
                try
                {
                    string code = _service.SaveActivityType(d);
                    if (string.IsNullOrEmpty(d.TypeCode)) d.TypeCode = code;
                    Result = d;
                    DialogResult = DialogResult.OK;
                    Close();
                }
                catch (BusinessException ex)
                {
                    MessageBox.Show(this, ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    _txtName.Focus();
                    _txtName.SelectAll();
                }
                catch (Exception ex)
                {
                    Logger.Error(ex, "保存活动类型失败");
                    MessageBox.Show(this, "保存失败：" + ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }
    }
}
