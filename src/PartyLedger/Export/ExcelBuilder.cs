using System;
using ClosedXML.Excel;
using PartyLedger.Utils;

namespace PartyLedger.Utils
{
    /// <summary>
    /// Excel 长文本行高估算（计划 §8.5 原文实现）：对开启 WrapText 的行按各列文本与列宽估算所需行高（不调用 AdjustToContents）。
    /// </summary>
    public static class ExcelRowHeightHelper
    {
        /// <summary>对开启 WrapText 的行按各列文本与列宽估算所需行高（不调用 AdjustToContents）。</summary>
        public static void ApplyWrapAndHeight(IXLRow row, string[] texts, double[] colWidths, double linePt = 17.0)
        {
            if (row == null) return;
            int maxLines = 1;
            for (int i = 0; i < texts.Length && i < colWidths.Length; i++)
            {
                string t = texts[i] ?? "";
                if (t.Length == 0) continue;
                double charsPerLine = Math.Max(2.0, colWidths[i] * 0.55); // 中文按列宽折算每行字数
                double cellLines = 0;
                foreach (string ln in t.Replace("\r\n", "\n").Replace("\r", "\n").Split('\n'))
                    cellLines += Math.Max(1.0, Math.Ceiling(ln.Length / charsPerLine));
                int linesInt = (int)Math.Ceiling(cellLines);
                if (linesInt > maxLines) maxLines = linesInt;
            }
            row.Style.Alignment.WrapText = true;
            row.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            row.Height = Math.Min(405.0, Math.Max(24.0, maxLines * linePt + 6));
        }
    }

    /// <summary>
    /// Excel 单元格写入助手（计划 §7.1 技术约定：所有写入走此助手，禁止直接 cell.Value = "..."）。
    /// 文本一律以 "'" + 文本 写入并配 "@" 文本格式：18 位身份证号不会被转成数字/科学计数、前导零不丢。
    /// </summary>
    public static class ExcelCellHelper
    {
        /// <summary>文本单元格：值写 "'" + 文本，数字格式 "@"（长数字编号不丢位）。</summary>
        public static void SetText(IXLWorksheet ws, int row, int col, string text)
        {
            IXLCell c = ws.Cell(row, col);
            c.Value = "'" + (text ?? "");
            c.Style.NumberFormat.Format = "@";
        }

        /// <summary>党费金额：写 decimal 数字（不取整不舍入），显示保留全部有效小数位（如 12.345 / 12.3450）。</summary>
        public static void SetDuesNum(IXLWorksheet ws, int row, int col, decimal val)
        {
            IXLCell c = ws.Cell(row, col);
            c.Value = (double)val;
            // 绝不使用 0.##：两位小数格式会把 12.345 显示为 12.35，违背党费金额原始精度要求。
            // 与 MoneyHelper.FormatDues 一致，允许最多 28 位小数，不丢有效位。
            // 整数金额单独用 "0"：若仍用 "0.########..."，部分 Excel/WPS 会把整数显示成带尾随小数点的 "10."。
            c.Style.NumberFormat.Format = val == decimal.Truncate(val)
                ? "0"
                : "0.############################";
        }

        /// <summary>经费金额：写 decimal 数字，格式 0.00。</summary>
        public static void SetMoneyNum(IXLWorksheet ws, int row, int col, decimal val)
        {
            IXLCell c = ws.Cell(row, col);
            c.Value = (double)val;
            c.Style.NumberFormat.Format = "0.00";
        }

        /// <summary>日期：写 DateTime 值（date.Date），格式 yyyy-MM-dd。</summary>
        public static void SetDate(IXLWorksheet ws, int row, int col, DateTime date)
        {
            IXLCell c = ws.Cell(row, col);
            c.Value = date.Date;
            c.Style.NumberFormat.Format = "yyyy-MM-dd";
        }

        // ── 以下为计划外补充的便利重载（不改变上面四个计划内签名）────────────────────

        /// <summary>文本单元格（IXLCell 重载）。</summary>
        public static void SetText(IXLCell c, string text)
        {
            if (c == null) return;
            c.Value = "'" + (text ?? "");
            c.Style.NumberFormat.Format = "@";
        }

        /// <summary>日期时间（会议时间）：写 DateTime 值，格式 yyyy-mm-dd hh:mm（分钟原样保留，不四舍五入）。</summary>
        public static void SetDateTime(IXLWorksheet ws, int row, int col, DateTime value)
        {
            IXLCell c = ws.Cell(row, col);
            c.Value = value;
            c.Style.NumberFormat.Format = "yyyy-mm-dd hh:mm";
        }

        /// <summary>整数（序号、人数、月份、年份等）。</summary>
        public static void SetInt(IXLWorksheet ws, int row, int col, int value)
        {
            IXLCell c = ws.Cell(row, col);
            c.Value = (double)value;
            c.Style.NumberFormat.Format = "0";
        }

        /// <summary>比例（0.0% 格式，值写 0..1 的 decimal）。</summary>
        public static void SetPercent(IXLWorksheet ws, int row, int col, decimal ratio)
        {
            IXLCell c = ws.Cell(row, col);
            c.Value = (double)ratio;
            c.Style.NumberFormat.Format = "0.0%";
        }
    }
}

namespace PartyLedger.Export
{
    /// <summary>
    /// Excel 公共样式构建器（计划 §8.5）。
    /// 约定：ClosedXML 0.105.1；不使用 AdjustToContents（列宽全部显式指定，长文本行高由 ExcelRowHeightHelper 估算）。
    /// 所有单元格写入一律经过 ExcelCellHelper（文本一律 SetText：值写 "'" + 文本 + "@" 数字格式，保证 18 位身份证等长数字不丢精度、不被转成科学计数）。
    /// 表头深红底白字加粗居中，行高 26；数据区斑马纹 #F7F8FA；外框 Thin、内框 Hair 浅灰；横向 A4、FitToPages(1, 0)、
    /// 表头行重复、边距 0.3；空数据仍写表头并在下一行第 1 格写「（暂无记录）」。
    /// </summary>
    public static class ExcelBuilder
    {
        // ── 配色（与计划 §8.5 / §8.6 一致）────────────────────────────────────────────
        /// <summary>表头深红底：#A81C20。</summary>
        public static readonly XLColor HeaderFill = XLColor.FromArgb(168, 28, 32);
        /// <summary>数据区斑马纹浅灰：#F7F8FA。</summary>
        public static readonly XLColor StripeFill = XLColor.FromArgb(247, 248, 250);
        /// <summary>合计行/总计行浅灰底。</summary>
        public static readonly XLColor TotalFill = XLColor.FromArgb(240, 242, 245);
        /// <summary>期初行加粗浅蓝底。</summary>
        public static readonly XLColor OpeningFill = XLColor.FromArgb(221, 235, 247);
        /// <summary>年末累计结余行加粗浅绿底。</summary>
        public static readonly XLColor GreenFill = XLColor.FromArgb(226, 239, 218);
        /// <summary>已缴绿字。</summary>
        public static readonly XLColor PaidFontColor = XLColor.FromArgb(0, 112, 60);
        /// <summary>未缴浅黄底。</summary>
        public static readonly XLColor UnpaidFill = XLColor.FromArgb(255, 246, 214);
        /// <summary>空缺“/”灰底。</summary>
        public static readonly XLColor SlashFill = XLColor.FromArgb(224, 224, 224);
        /// <summary>网格线浅灰。</summary>
        public static readonly XLColor GridLineColor = XLColor.FromArgb(191, 191, 191);
        /// <summary>提示/注释文字灰。</summary>
        public static readonly XLColor NoteFontColor = XLColor.FromArgb(89, 89, 89);
        /// <summary>警示红。</summary>
        public static readonly XLColor WarnRed = XLColor.FromArgb(192, 0, 0);

        public const string DefaultFontName = "宋体";
        public const double DataFontSize = 10.0;
        public const double HeaderFontSize = 11.0;
        public const double TitleFontSize = 14.0;
        public const double HeaderRowHeight = 26.0;
        public const double TitleRowHeight = 28.0;
        public const double SubTitleRowHeight = 22.0;
        public const string EmptyRowText = "（暂无记录）";

        /// <summary>新建工作簿：立即设置 CellSetValueBehavior = Simple（计划 §8.5 第一条）。</summary>
        public static XLWorkbook CreateWorkbook()
        {
            var wb = new XLWorkbook();
            XLWorkbook.CellSetValueBehavior = XLCellSetValueBehavior.Simple;
            return wb;
        }

        /// <summary>断言表头列数 == 列宽数（计划 §8.5：在代码中断言）。</summary>
        public static void AssertColumns(string[] headers, double[] widths)
        {
            if (headers == null) throw new ArgumentNullException("headers");
            if (widths == null) throw new ArgumentNullException("widths");
            if (headers.Length != widths.Length)
                throw new InvalidOperationException(string.Format(
                    "Excel 列定义错误：表头 {0} 列，列宽 {1} 项，二者必须相等。", headers.Length, widths.Length));
        }

        /// <summary>显式赋全部列宽（ws.Column(i).Width = widths[i - 1]）。</summary>
        public static void SetColumnWidths(IXLWorksheet ws, double[] widths)
        {
            if (ws == null) throw new ArgumentNullException("ws");
            if (widths == null) throw new ArgumentNullException("widths");
            for (int i = 0; i < widths.Length; i++)
            {
                if (widths[i] <= 0) throw new InvalidOperationException("Excel 列宽必须为正数（第 " + (i + 1) + " 列）。");
                ws.Column(i + 1).Width = widths[i];
            }
        }

        /// <summary>
        /// 写表头行：校验列数、显式列宽、深红底白字加粗居中、行高 26。
        /// </summary>
        public static void WriteHeader(IXLWorksheet ws, int headerRow, string[] headers, double[] widths)
        {
            if (ws == null) throw new ArgumentNullException("ws");
            AssertColumns(headers, widths);
            SetColumnWidths(ws, widths);
            for (int i = 0; i < headers.Length; i++)
                ExcelCellHelper.SetText(ws, headerRow, i + 1, headers[i]);
            StyleHeaderRange(ws.Range(headerRow, 1, headerRow, headers.Length));
        }

        /// <summary>把指定区域套上表头样式（深红底白字加粗居中）。</summary>
        public static void StyleHeaderRange(IXLRange range)
        {
            if (range == null) return;
            range.Style.Fill.BackgroundColor = HeaderFill;
            range.Style.Fill.PatternType = XLFillPatternValues.Solid;
            range.Style.Font.Bold = true;
            range.Style.Font.FontColor = XLColor.White;
            range.Style.Font.FontName = DefaultFontName;
            range.Style.Font.FontSize = HeaderFontSize;
            range.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            range.Style.Alignment.WrapText = true;
        }

        /// <summary>单块表头（用于同 Sheet 内多张表的表头行）：写值 + 套表头样式 + 行高 26。</summary>
        public static void WriteBlockHeader(IXLWorksheet ws, int headerRow, int firstCol, string[] headers)
        {
            if (ws == null) throw new ArgumentNullException("ws");
            if (headers == null) throw new ArgumentNullException("headers");
            for (int i = 0; i < headers.Length; i++)
                ExcelCellHelper.SetText(ws, headerRow, firstCol + i, headers[i]);
            StyleHeaderRange(ws.Range(headerRow, firstCol, headerRow, firstCol + headers.Length - 1));
            ws.Row(headerRow).Height = HeaderRowHeight;
        }

        /// <summary>数据行基础样式：宋体 10 号、垂直居中；可按斑马纹或显式底色填充，可加粗。</summary>
        public static void StyleDataRow(IXLWorksheet ws, int row, int firstCol, int colCount, bool stripe = false, bool bold = false, XLColor fill = null)
        {
            if (ws == null || colCount <= 0) return;
            var range = ws.Range(row, firstCol, row, firstCol + colCount - 1);
            range.Style.Font.FontName = DefaultFontName;
            range.Style.Font.FontSize = DataFontSize;
            range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            if (fill != null)
            {
                range.Style.Fill.BackgroundColor = fill;
                range.Style.Fill.PatternType = XLFillPatternValues.Solid;
            }
            else if (stripe)
            {
                range.Style.Fill.BackgroundColor = StripeFill;
                range.Style.Fill.PatternType = XLFillPatternValues.Solid;
            }
            if (bold) range.Style.Font.Bold = true;
        }

        /// <summary>合并标题行（14pt 加粗居中，行高 28）。返回合并后的首格。</summary>
        public static IXLCell WriteMergedTitle(IXLWorksheet ws, int row, int firstCol, int lastCol, string title)
        {
            if (ws == null) throw new ArgumentNullException("ws");
            if (lastCol > firstCol) ws.Range(row, firstCol, row, lastCol).Merge();
            IXLCell cell = ws.Cell(row, firstCol);
            ExcelCellHelper.SetText(cell, title ?? "");
            var range = ws.Range(row, firstCol, row, lastCol);
            range.Style.Font.FontName = DefaultFontName;
            range.Style.Font.FontSize = TitleFontSize;
            range.Style.Font.Bold = true;
            range.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            range.Style.Alignment.WrapText = false;
            ws.Row(row).Height = TitleRowHeight;
            return cell;
        }

        /// <summary>合并说明行（10pt，自动换行并显式估算行高）。</summary>
        public static IXLCell WriteMergedNote(IXLWorksheet ws, int row, int firstCol, int lastCol, string text, double totalWidth, bool wrap = true, bool bold = false, XLColor fontColor = null)
        {
            if (ws == null) throw new ArgumentNullException("ws");
            if (lastCol > firstCol) ws.Range(row, firstCol, row, lastCol).Merge();
            IXLCell cell = ws.Cell(row, firstCol);
            ExcelCellHelper.SetText(cell, text ?? "");
            var range = ws.Range(row, firstCol, row, lastCol);
            range.Style.Font.FontName = DefaultFontName;
            range.Style.Font.FontSize = DataFontSize;
            if (bold) range.Style.Font.Bold = true;
            if (fontColor != null) range.Style.Font.FontColor = fontColor;
            range.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
            range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            range.Style.Alignment.WrapText = wrap;
            if (wrap)
            {
                // 合并区域按总宽折算每行字数（与 ExcelRowHeightHelper 同一折算系数）
                string t = text ?? "";
                double charsPerLine = Math.Max(2.0, (totalWidth > 0 ? totalWidth : 60.0) * 0.55);
                double lines = 0;
                foreach (string ln in t.Replace("\r\n", "\n").Replace("\r", "\n").Split('\n'))
                    lines += Math.Max(1.0, Math.Ceiling(ln.Length / charsPerLine));
                int linesInt = (int)Math.Ceiling(Math.Max(1.0, lines));
                ws.Row(row).Height = Math.Min(405.0, Math.Max(20.0, linesInt * 15.0 + 6.0));
            }
            else
            {
                ws.Row(row).Height = SubTitleRowHeight;
            }
            return cell;
        }

        /// <summary>全表外框 Thin、内框 Hair（浅灰）。用一条连续区域一次画完（跨合并单元格也适用）。</summary>
        public static void ApplyTableBorder(IXLWorksheet ws, int firstRow, int lastRow, int colCount, bool outerThin = true)
        {
            if (ws == null || colCount <= 0 || lastRow < firstRow) return;
            var range = ws.Range(firstRow, 1, lastRow, colCount);
            range.Style.Border.InsideBorder = XLBorderStyleValues.Hair;
            range.Style.Border.InsideBorderColor = GridLineColor;
            if (outerThin)
            {
                range.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                range.Style.Border.OutsideBorderColor = GridLineColor;
            }
        }

        /// <summary>冻结窗口（先冻结表头行、再冻结前 n 列；一次调用设置两者）。</summary>
        public static void Freeze(IXLWorksheet ws, int rows, int cols)
        {
            if (ws == null) return;
            if (rows <= 0 && cols <= 0) return;
            ws.SheetView.Freeze(Math.Max(0, rows), Math.Max(0, cols));
        }

        /// <summary>给明细表加自动筛选（范围：表头行 .. 最后一条数据行，合计行排除在筛选范围之外）。</summary>
        public static void ApplyAutoFilter(IXLWorksheet ws, int headerRow, int lastDataRow, int colCount)
        {
            if (ws == null || colCount <= 0 || lastDataRow <= headerRow) return;
            ws.Range(headerRow, 1, lastDataRow, colCount).SetAutoFilter();
        }

        /// <summary>打印设置：横向 A4、FitToPages(1, 0)、表头行重复、四边距 0.3、打印区域。</summary>
        public static void ApplyPrintSetup(IXLWorksheet ws, int headerRow, int lastRow, int colCount, int repeatHeaderRow = -1)
        {
            if (ws == null || colCount <= 0) return;
            var ps = ws.PageSetup;
            ps.PageOrientation = XLPageOrientation.Landscape;
            ps.PaperSize = XLPaperSize.A4Paper;
            ps.FitToPages(1, 0);
            ps.Margins.Left = 0.3;
            ps.Margins.Right = 0.3;
            ps.Margins.Top = 0.3;
            ps.Margins.Bottom = 0.3;
            ps.Margins.Header = 0.2;
            ps.Margins.Footer = 0.2;
            if (repeatHeaderRow > 0) ps.SetRowsToRepeatAtTop(repeatHeaderRow, repeatHeaderRow);
            ps.PrintAreas.Clear();
            ps.PrintAreas.Add(1, 1, Math.Max(lastRow, headerRow), colCount);
        }

        /// <summary>空数据占位行：在第 1 格写「（暂无记录）」，按数据行样式处理。调用方应返回该行行号。</summary>
        public static int WriteEmptyPlaceholder(IXLWorksheet ws, int row, int colCount, bool stripe = false)
        {
            ExcelCellHelper.SetText(ws, row, 1, EmptyRowText);
            StyleDataRow(ws, row, 1, Math.Max(colCount, 1), stripe);
            ws.Cell(row, 1).Style.Font.FontColor = NoteFontColor;
            return row;
        }

        /// <summary>
        /// 对一行数据做基础样式（斑马纹）+ 长文本换行行高估算（计划 §8.5：长文本列必须显式设行高）。
        /// texts / colWidths 为整行（从第 1 列起）各列文本与列宽，短文本列传 "" 即可。
        /// </summary>
        public static void StyleWrappedRow(IXLWorksheet ws, int row, string[] texts, double[] colWidths, bool stripe = false, bool bold = false, XLColor fill = null, int colCount = -1)
        {
            if (ws == null) return;
            int n = colCount > 0 ? colCount : (texts != null ? texts.Length : (colWidths != null ? colWidths.Length : 0));
            StyleDataRow(ws, row, 1, n, stripe, bold, fill);
            ExcelRowHeightHelper.ApplyWrapAndHeight(ws.Row(row), texts ?? new string[0], colWidths ?? new double[0]);
        }

        /// <summary>把某行某区域设为加粗/底色（在 StyleDataRow 之后调用以覆盖）。</summary>
        public static void SetRowFill(IXLWorksheet ws, int row, int firstCol, int colCount, XLColor fill)
        {
            if (ws == null || fill == null) return;
            var range = ws.Range(row, firstCol, row, firstCol + colCount - 1);
            range.Style.Fill.BackgroundColor = fill;
            range.Style.Fill.PatternType = XLFillPatternValues.Solid;
        }

        /// <summary>字体颜色（单元格级）。</summary>
        public static void SetFontColor(IXLWorksheet ws, int row, int col, XLColor color)
        {
            if (ws == null || color == null) return;
            ws.Cell(row, col).Style.Font.FontColor = color;
        }
    }
}
