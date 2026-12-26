using System;
using System.Collections.Generic;
using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace PartyLedger.Services
{
    /// <summary>Word 段落/文字样式（字号单位 pt，右对齐、首行缩进、固定行距可配）。</summary>
    public class WordParaStyle
    {
        public string FontName { get; set; }
        public double FontSizePt { get; set; }
        public bool Bold { get; set; }
        public bool Center { get; set; }
        public bool Right { get; set; }
        public double LinePt { get; set; }
        public bool FirstLine2Chars { get; set; }

        public static WordParaStyle Make(string font, double sizePt, bool bold = false, bool center = false)
        {
            return new WordParaStyle { FontName = font, FontSizePt = sizePt, Bold = bold, Center = center, LinePt = sizePt + 10 };
        }
    }

    /// <summary>
    /// 纯 OpenXML 文本表格构造器（无图片/Drawing 依赖）。
    /// 铁律：SetPageSetup 将 SectionProperties 放到 Body 末尾后，所有内容只经 InsertBeforeSect 插入其前。
    /// </summary>
    public class WordBuilder
    {
        private readonly MainDocumentPart _mainPart;
        private readonly Body _body;

        public WordBuilder(WordprocessingDocument doc)
        {
            if (doc == null) throw new ArgumentNullException("doc");
            _mainPart = doc.MainDocumentPart != null ? doc.MainDocumentPart : doc.AddMainDocumentPart();
            _mainPart.Document = new Document();
            _body = new Body();
            _mainPart.Document.Append(_body);
        }

        public Body Body { get { return _body; } }

        public void Save() { _mainPart.Document.Save(); }

        /// <summary>设置页面（必须在添加任何内容之前调用一次）。A4纵向=11906×16838 twips。</summary>
        public void SetPageSetup(bool landscape, int marginTop = 1440, int marginBottom = 1440, int marginLeft = 1474, int marginRight = 1474)
        {
            uint w = landscape ? 16838U : 11906U;
            uint h = landscape ? 11906U : 16838U;
            var ps = new PageSize { Width = w, Height = h };
            if (landscape) ps.Orient = PageOrientationValues.Landscape;

            var pm = new PageMargin
            {
                Top = marginTop,
                Bottom = marginBottom,
                Left = (uint)marginLeft,
                Right = (uint)marginRight,
                Header = 720,
                Footer = 720
            };
            _body.Append(new SectionProperties(ps, pm)); // SectionProperties 永远最后
        }

        private void InsertBeforeSect(OpenXmlElement element)
        {
            var sect = _body.GetFirstChild<SectionProperties>();
            if (sect != null) _body.InsertBefore(element, sect);
            else _body.Append(element);
        }

        public Paragraph AddParagraph(string text, WordParaStyle style)
        {
            var p = new Paragraph(BuildParagraphProperties(style));
            AppendTextRuns(p, text ?? "", style);
            InsertBeforeSect(p);
            return p;
        }

        /// <summary>多行文本拆成多个独立段落，绝不把 \n 直接塞进 Text。</summary>
        public void AddMultiline(string text, WordParaStyle style)
        {
            if (string.IsNullOrEmpty(text))
            {
                AddParagraph("", style);
                return;
            }
            string normalized = text.Replace("\r\n", "\n").Replace("\r", "\n");
            foreach (var line in normalized.Split('\n'))
                AddParagraph(line, style);
        }

        public void AddPageBreak()
        {
            var p = new Paragraph(new Run(new Break { Type = BreakValues.Page }));
            InsertBeforeSect(p);
        }

        public void AddPageBreakIfNotFirst(bool isFirstBlock)
        {
            if (!isFirstBlock) AddPageBreak();
        }

        private ParagraphProperties BuildParagraphProperties(WordParaStyle style)
        {
            if (style == null) style = new WordParaStyle();
            var pp = new ParagraphProperties();
            if (style.LinePt > 0)
            {
                pp.Append(new SpacingBetweenLines
                {
                    Line = ((int)Math.Round(style.LinePt * 20)).ToString(CultureInfo.InvariantCulture),
                    LineRule = LineSpacingRuleValues.Exact,
                    Before = "0",
                    After = "0"
                });
            }
            if (style.FirstLine2Chars) pp.Append(new Indentation { FirstLineChars = 200 }); // 200=2字符
            if (style.Center) pp.Append(new Justification { Val = JustificationValues.Center });
            else if (style.Right) pp.Append(new Justification { Val = JustificationValues.Right });
            return pp;
        }

        private void AppendTextRuns(Paragraph p, string text, WordParaStyle style)
        {
            var r = new Run(BuildRunProperties(style));
            r.Append(new Text(text ?? "") { Space = SpaceProcessingModeValues.Preserve });
            p.Append(r);
        }

        private RunProperties BuildRunProperties(WordParaStyle style)
        {
            if (style == null) style = new WordParaStyle();
            string font = string.IsNullOrWhiteSpace(style.FontName) ? "宋体" : style.FontName;
            int halfPoints = (int)Math.Round(style.FontSizePt * 2); // 16pt -> "32"，22pt -> "44"
            var rp = new RunProperties(
                new RunFonts { Ascii = font, HighAnsi = font, EastAsia = font },
                new FontSize { Val = halfPoints.ToString(CultureInfo.InvariantCulture) },
                new FontSizeComplexScript { Val = halfPoints.ToString(CultureInfo.InvariantCulture) }
            );
            if (style.Bold) rp.Append(new Bold(), new BoldComplexScript());
            return rp;
        }

        public Table CreateTable(int[] columnWidthsTwips)
        {
            if (columnWidthsTwips == null) throw new ArgumentNullException("columnWidthsTwips");
            var tbl = new Table();
            tbl.Append(new TableProperties(
                new TableWidth { Width = "5000", Type = TableWidthUnitValues.Pct }, // 5000 = 100%
                new TableBorders(
                    new TopBorder { Val = BorderValues.Single, Size = 6U, Color = "000000" },
                    new BottomBorder { Val = BorderValues.Single, Size = 6U, Color = "000000" },
                    new LeftBorder { Val = BorderValues.Single, Size = 6U, Color = "000000" },
                    new RightBorder { Val = BorderValues.Single, Size = 6U, Color = "000000" },
                    new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4U, Color = "666666" },
                    new InsideVerticalBorder { Val = BorderValues.Single, Size = 4U, Color = "666666" }
                ),
                new TableLayout { Type = TableLayoutValues.Fixed }
            ));

            var grid = new TableGrid();
            foreach (int w in columnWidthsTwips)
                grid.Append(new GridColumn { Width = w.ToString(CultureInfo.InvariantCulture) });
            tbl.Append(grid);

            InsertBeforeSect(tbl);
            return tbl;
        }

        /// <summary>追加一行：cells 每项为 Tuple(起始列0基, 跨列数, 文本, 是否表头加粗浅灰底)。</summary>
        public TableRow AddTableRow(Table tbl, int[] columnWidthsTwips,
            List<Tuple<int, int, string, bool>> cells, WordParaStyle baseStyle, bool repeatAsHeaderRow = false)
        {
            if (tbl == null) throw new ArgumentNullException("tbl");
            if (columnWidthsTwips == null) throw new ArgumentNullException("columnWidthsTwips");
            if (cells == null) throw new ArgumentNullException("cells");
            if (baseStyle == null) baseStyle = new WordParaStyle();

            var tr = new TableRow();
            if (repeatAsHeaderRow) tr.Append(new TableRowProperties(new TableHeader()));

            foreach (var c in cells)
            {
                int startCol = c.Item1, span = c.Item2;
                string text = c.Item3;
                bool isHdr = c.Item4;

                int width = 0;
                for (int k = 0; k < span; k++) width += columnWidthsTwips[startCol + k];

                var tcPr = new TableCellProperties(
                    new TableCellWidth { Width = width.ToString(CultureInfo.InvariantCulture), Type = TableWidthUnitValues.Dxa },
                    new TableCellVerticalAlignment { Val = TableVerticalAlignmentValues.Center }
                );
                if (span > 1) tcPr.Append(new GridSpan { Val = span });
                if (isHdr) tcPr.Append(new Shading { Val = ShadingPatternValues.Clear, Color = "auto", Fill = "F2F2F2" });

                var tc = new TableCell();
                tc.Append(tcPr);

                var st = new WordParaStyle
                {
                    FontName = baseStyle.FontName,
                    FontSizePt = baseStyle.FontSizePt,
                    Bold = baseStyle.Bold || isHdr,
                    Center = isHdr,
                    LinePt = baseStyle.LinePt
                };

                string[] lines = string.IsNullOrEmpty(text)
                    ? new string[] { "" }
                    : text.Replace("\r\n", "\n").Replace("\r", "\n").Split('\n');
                foreach (var ln in lines)
                {
                    var p = new Paragraph(BuildParagraphProperties(st));
                    AppendTextRuns(p, ln, st);
                    tc.Append(p);
                }
                tr.Append(tc);
            }

            tbl.Append(tr);
            return tr;
        }
    }
}
