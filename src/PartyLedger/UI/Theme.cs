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
            form.Load += OnFormLoadScale;
        }

        private static void OnFormLoadScale(object sender, EventArgs e)
        {
            var form = sender as Form;
            if (form == null) return;
            form.Load -= OnFormLoadScale;
            ScaleFormForDpi(form);
        }

        public static void ScaleFormForDpi(Form form)
        {
            int dpi = form.DeviceDpi;
            if (dpi <= 96) return;
            SizeF current = form.CurrentAutoScaleDimensions;
            if (current.Width <= 0f || current.Height <= 0f) return;
            form.AutoScaleDimensions = new SizeF(current.Width * 96f / dpi, current.Height * 96f / dpi);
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
            g.ColumnHeadersHeight = 28;
            g.RowTemplate.Height = 24;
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
                MinimumWidth = 50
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
                Width = width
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
                MinimumWidth = 50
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
