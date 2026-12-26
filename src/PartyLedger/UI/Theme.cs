using System;
using System.Drawing;
using System.Windows.Forms;

namespace PartyLedger.UI
{
    public static class Theme
    {
        public static readonly Font BaseFont = new Font("Microsoft YaHei", 9F, FontStyle.Regular, GraphicsUnit.Point);

        public static readonly Color WindowBack = Color.FromArgb(245, 247, 250);
        public static readonly Color CardBack   = Color.White;
        public static readonly Color TextMain   = Color.FromArgb(33, 37, 41);
        public static readonly Color TextMuted  = Color.FromArgb(108, 117, 125);
        public static readonly Color Primary    = Color.FromArgb(168, 28, 32);

        public static readonly Color AlertBg  = Color.FromArgb(255, 235, 235);
        public static readonly Color AlertFg  = Color.FromArgb(180, 0, 0);
        public static readonly Color WarnBg   = Color.FromArgb(255, 246, 214);
        public static readonly Color WarnFg   = Color.FromArgb(140, 90, 0);
        public static readonly Color OrangeBg = Color.FromArgb(255, 232, 205);
        public static readonly Color OrangeFg = Color.FromArgb(160, 70, 0);
        public static readonly Color OkBg     = Color.FromArgb(232, 245, 233);
        public static readonly Color OkFg     = Color.FromArgb(35, 110, 45);
        public static readonly Color MutedBg  = Color.FromArgb(240, 240, 240);
        public static readonly Color MutedFg  = Color.FromArgb(110, 110, 110);

        public static void ApplyForm(Form form)
        {
            form.AutoScaleMode = AutoScaleMode.Font; // 严禁 AutoScaleMode.Dpi
            form.Font = BaseFont;
            form.BackColor = WindowBack;
            form.ForeColor = TextMain;
            // 创建句柄时把自动缩放基线固定到 96 DPI。此时窗体的子控件已经由
            // 构造函数全部建立，随后 WinForms 会在首次布局中按基线对比当前
            // DPI 并原生完成一次性缩放；不要在 Load 里再用当前 DPI 回写基线，
            // 否则 AutoSize / TableLayoutPanel 会二次重排，出现说明标签高度为 0。
            form.HandleCreated += OnFormHandleCreated;
        }

        private static void OnFormHandleCreated(object sender, EventArgs e)
        {
            var form = sender as Form;
            if (form == null) return;
            form.HandleCreated -= OnFormHandleCreated;
            ScaleFormForDpi(form);
        }

        public static void ScaleFormForDpi(Form form)
        {
            if (form == null) return;
            int dpi = form.DeviceDpi;
            if (dpi <= 96) return;
            // Microsoft YaHei 9pt 在 96 DPI 下的 WinForms 字体缩放基线。
            // 使用固定基线，保证控件创建前就能确定缩放比例，由 WinForms
            // 原生 AutoScaleMode.Font 完成一次性缩放。
            form.AutoScaleDimensions = new SizeF(7f, 15.5f);
        }

        /// <summary>把按 96 DPI 设计的像素度量换算到控件当前显示器的 DPI。</summary>
        public static int ScalePixels(Control control, int pixelsAt96)
        {
            if (control == null) return pixelsAt96;
            int dpi = control.DeviceDpi;
            if (dpi <= 96) return pixelsAt96;
            return (int)Math.Round(pixelsAt96 * (dpi / 96f), MidpointRounding.AwayFromZero);
        }

        /// <summary>无父控件的列/工具项（如 DataGridViewColumn）按当前 WinForms DPI 换算。</summary>
        public static int ScalePixels(int pixelsAt96)
        {
            using (var probe = new Control())
                return ScalePixels(probe, pixelsAt96);
        }

        public static void ApplyDialogForm(Form form, string title, int width, int height)
        {
            ApplyForm(form);
            form.Text = title;
            form.StartPosition = FormStartPosition.CenterParent;
            form.FormBorderStyle = FormBorderStyle.FixedDialog;
            form.MaximizeBox = false;
            form.MinimizeBox = false;
            form.ShowInTaskbar = false;
            form.ClientSize = new Size(width, height);
            form.Load += delegate
            {
                var wa = Screen.FromControl(form).WorkingArea;
                if (form.Height > wa.Height - 20)
                {
                    form.AutoScroll = true;
                    form.Height = wa.Height - 20;
                }
            };
        }

        public static void StyleGrid(DataGridView g)
        {
            g.AutoGenerateColumns = false;
            g.BorderStyle = BorderStyle.FixedSingle;
            g.BackgroundColor = Color.White;
            g.GridColor = Color.FromArgb(220, 223, 226);
            g.ReadOnly = true;
            g.AllowUserToAddRows = false;
            g.AllowUserToDeleteRows = false;
            g.AllowUserToResizeRows = false;
            g.RowHeadersVisible = false;
            g.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            g.MultiSelect = false;
            g.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            // 这两项是 WinForms AutoScaleMode.Font 不会自动换算的像素属性；
            // 不换算会导致表头和大字号单元格文字被裁掉、只剩字形上半部。
            // 36 逻辑像素可容纳 9pt 粗体表头在 200% 下的两行文字（如较长列名），
            // 又不至于让高 DPI 表头过于空旷。
            g.ColumnHeadersHeight = ScalePixels(g, 36);
            g.RowTemplate.Height = ScalePixels(g, 24);
            g.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None;
            g.EnableHeadersVisualStyles = false;
            g.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(168, 28, 32);
            g.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            g.ColumnHeadersDefaultCellStyle.Font = new Font(BaseFont, FontStyle.Bold);
            g.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            g.DefaultCellStyle.Font = BaseFont;
            g.DefaultCellStyle.ForeColor = TextMain;
            g.DefaultCellStyle.SelectionBackColor = Color.FromArgb(255, 228, 230);
            g.DefaultCellStyle.SelectionForeColor = Color.FromArgb(120, 10, 16);
            g.ShowCellToolTips = true;
            // 固定列宽在构造时按 96 DPI 的逻辑宽度换算；表头字体、字距和内边距在
            // 高 DPI 下更宽，个别短列（如“主持人”“应到人数”）仍可能差几个像素而被迫
            // 竖排。首次创建句柄时以 WinForms 实际测量出的表头首选宽度兜底，只放大
            // 窄于首选宽度的固定列，不干预 Fill 列的数据分配（列加入和首次可见
            // 都发生在构造/显示阶段，构造时字体测量尚未稳定，因此在首次显示后校正）。
            g.VisibleChanged += delegate
            {
                if (!g.Visible || g.IsDisposed) return;
                // 首次显示后在消息循环中按真实首选宽度校正一次；构造期（句柄创建前）
                // 表头字体的实际测量尚不可用。
                if (g.IsHandleCreated)
                    g.BeginInvoke((MethodInvoker)delegate
                    {
                        if (g.IsDisposed) return;
                        foreach (DataGridViewColumn column in g.Columns)
                        {
                            if (!column.Visible || column.AutoSizeMode != DataGridViewAutoSizeColumnMode.None)
                                continue;
                            int preferredWidth = column.HeaderCell.PreferredSize.Width;
                            if (column.Width < preferredWidth)
                                column.Width = preferredWidth;
                        }
                    });
            };
        }

        public static DataGridViewTextBoxColumn TextCol(string prop, string header, float fillWeight,
            DataGridViewContentAlignment align = DataGridViewContentAlignment.MiddleLeft, string format = null)
        {
            var c = new DataGridViewTextBoxColumn
            {
                Name = "col_" + prop,
                DataPropertyName = prop,
                HeaderText = header,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                FillWeight = fillWeight,
                MinimumWidth = ScalePixels(56)
            };
            c.DefaultCellStyle.Alignment = align;
            if (!string.IsNullOrEmpty(format)) c.DefaultCellStyle.Format = format;
            return c;
        }

        public static DataGridViewTextBoxColumn FixedTextCol(string prop, string header, int width,
            DataGridViewContentAlignment align = DataGridViewContentAlignment.MiddleLeft)
        {
            var c = new DataGridViewTextBoxColumn
            {
                Name = "col_" + prop,
                DataPropertyName = prop,
                HeaderText = header,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.None,
                // DataGridViewColumn.Width 属于 AutoScaleMode.Font 不会自动换算的
                // 像素属性；固定列若不换算，200% 下仅相当于原来一半宽度，表头逐字换行。
                Width = ScalePixels(width)
            };
            c.DefaultCellStyle.Alignment = align;
            return c;
        }

        public static DataGridViewCheckBoxColumn CheckCol(string prop, string header, float fillWeight)
        {
            return new DataGridViewCheckBoxColumn
            {
                Name = "col_" + prop,
                DataPropertyName = prop,
                HeaderText = header,
                AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                FillWeight = fillWeight,
                MinimumWidth = ScalePixels(56)
            };
        }

        public static Button MakeButton(string text, EventHandler click = null, bool primary = false)
        {
            var b = new Button
            {
                Text = text,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                MinimumSize = new Size(76, 29),
                Padding = new Padding(8, 2, 8, 2),
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand,
                Margin = new Padding(0, 3, 7, 3),
                UseVisualStyleBackColor = !primary
            };
            if (primary)
            {
                b.BackColor = Primary;
                b.ForeColor = Color.White;
                b.FlatAppearance.BorderColor = Color.FromArgb(130, 18, 22);
                b.FlatAppearance.MouseOverBackColor = Color.FromArgb(190, 38, 42);
            }
            else
            {
                b.BackColor = Color.White;
                b.ForeColor = TextMain;
                b.FlatAppearance.BorderColor = Color.FromArgb(200, 205, 210);
            }
            if (click != null) b.Click += click;
            return b;
        }

        public static Label SectionTitle(string text)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                Font = new Font(BaseFont, FontStyle.Bold),
                ForeColor = TextMain,
                Margin = new Padding(0, 3, 0, 3)
            };
        }

        public static Panel Card(Control content, int padding = 10)
        {
            var p = new Panel
            {
                BackColor = CardBack,
                Padding = new Padding(padding),
                Margin = new Padding(6),
                Dock = DockStyle.Fill
            };
            p.Controls.Add(content);
            return p;
        }

        public static FlowLayoutPanel Toolbar()
        {
            return new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                BackColor = WindowBack,
                Padding = new Padding(6, 4, 6, 4),
                Margin = Padding.Empty
            };
        }

        public static void GridColors(DataGridViewCellFormattingEventArgs e, Color back, Color fore)
        {
            e.CellStyle.BackColor = back;
            e.CellStyle.ForeColor = fore;
            e.CellStyle.SelectionBackColor = back;
            e.CellStyle.SelectionForeColor = fore;
        }

        public static void ResetGridColors(DataGridViewCellFormattingEventArgs e)
        {
            e.CellStyle.BackColor = Color.White;
            e.CellStyle.ForeColor = TextMain;
            e.CellStyle.SelectionBackColor = Color.FromArgb(255, 228, 230);
            e.CellStyle.SelectionForeColor = Color.FromArgb(120, 10, 16);
        }

        public static string AskText(IWin32Window owner, string prompt, string title, string initial = "")
        {
            using (var f = new Form())
            {
                ApplyDialogForm(f, title, 360, 145);
                var lbl = new Label { Text = prompt, AutoSize = true, Location = new Point(16, 18) };
                var tb = new TextBox { Text = initial ?? "", Location = new Point(16, 46), Width = 320 };
                var ok = MakeButton("确定", null, true); ok.Location = new Point(170, 88); ok.DialogResult = DialogResult.OK;
                var cancel = MakeButton("取消"); cancel.Location = new Point(255, 88); cancel.DialogResult = DialogResult.Cancel;
                f.Controls.AddRange(new Control[] { lbl, tb, ok, cancel });
                f.AcceptButton = ok; f.CancelButton = cancel;
                return f.ShowDialog(owner) == DialogResult.OK ? tb.Text : null;
            }
        }
    }
}
