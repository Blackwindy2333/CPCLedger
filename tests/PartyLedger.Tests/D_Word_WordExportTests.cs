using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Services;
using PartyLedger.UI;
using Xunit;

namespace PartyLedger.Tests
{
    /// <summary>
    /// D 组第 49 项（计划 §14.2）：真实 .docx 生成后用 OpenXML 重新打开解析。
    /// 覆盖通用会议表格式/叙述式、通用汇编、支委会专属及拒绝非支委、党费月/年、经费明细/结余，
    /// 以及页面宽度、SectionProperties 末尾、显式字体字号、多行拆段、合并导出末尾无孤立分页段落。
    /// </summary>
    public class D_Word_WordExportTests
    {
        private const string Branch = "测试支部委员会";
        private const string TitleFont = "黑体";
        private const string BodyFont = "仿宋";
        private static int _idSeq;

        // ================================================================== 测试数据/环境

        private static string NextIdCard()
        {
            int n = Interlocked.Increment(ref _idSeq);
            return "33010119900101" + n.ToString("D4", CultureInfo.InvariantCulture);
        }

        private static void InitEnv()
        {
            AppServices.Settings.Set(AppSettingKeys.BranchFullName, Branch);
        }

        private static Member AddMember(string name, DateTime? leaveBranchDate = null)
        {
            var m = new Member
            {
                Name = name,
                IdCard = NextIdCard(),
                JoinDate = new DateTime(2020, 7, 1),
                JoinBranchDate = new DateTime(2021, 6, 1),
                LeaveBranchDate = leaveBranchDate
            };
            long id = AppServices.Members.Save(m);
            Assert.True(id > 0, "保存党员失败：" + name);
            return AppServices.Members.GetById(id);
        }

        private static ActivityAttendee Present(Member m)
        {
            return new ActivityAttendee { MemberId = m.Id, MemberName = m.Name, ShouldAttend = true, IsPresent = true };
        }

        private static ActivityAttendee Absent(Member m, string reason)
        {
            return new ActivityAttendee
            {
                MemberId = m.Id, MemberName = m.Name, ShouldAttend = true, IsPresent = false, AbsenceReason = reason
            };
        }

        private static Activity SaveActivity(Activity a, params ActivityAttendee[] attendees)
        {
            a.Status = ActivityStatus.Done;
            a.Attendees = (attendees ?? new ActivityAttendee[0]).ToList();
            long id = AppServices.Activities.SaveActivity(a);
            Assert.True(id > 0, "保存活动失败：" + a.Title);
            return AppServices.Activities.GetActivity(id);
        }

        private static DuesEditRow DuesRow(Member m, string amountText, bool isPaid)
        {
            return new DuesEditRow { MemberId = m.Id, MemberName = m.Name, AmountText = amountText, IsPaid = isPaid };
        }

        private static void SaveDues(string ym, params DuesEditRow[] rows)
        {
            string message;
            bool ok = AppServices.Dues.SaveMonthBatch(ym, rows.ToList(), out message);
            Assert.True(ok, "保存党费失败（" + ym + "）：" + message);
        }

        /// <summary>固定党费数据：1 月张三 100.12、李四 50.26 已缴；2 月张三 33.33 已缴、李四 20.01 未缴；赵六 2025-12-31 已转出。</summary>
        private static void SeedDues(out Member zhang, out Member li, out Member zhao)
        {
            InitEnv();
            zhang = AddMember("张三");
            li = AddMember("李四");
            zhao = AddMember("赵六", new DateTime(2025, 12, 31));
            SaveDues("2026-01", DuesRow(zhang, "100.12", true), DuesRow(li, "50.26", true), DuesRow(zhao, "/", false));
            SaveDues("2026-02", DuesRow(zhang, "33.33", true), DuesRow(li, "20.01", false));
        }

        private static void SaveFund(FundCategory category, string direction, DateTime date, string summary,
            decimal amount, string voucherNo, string handlerName)
        {
            var tx = new FundTransaction
            {
                FundType = category.FundType,
                Direction = direction,
                CategoryId = category.Id,
                BizDate = date,
                Summary = summary,
                Amount = amount,
                VoucherNo = voucherNo,
                HandlerName = handlerName,
                ApproverName = "王书记",
                VoucherCount = 1
            };
            long id = AppServices.Funds.Save(tx);
            Assert.True(id > 0, "保存经费流水失败：" + summary);
        }

        /// <summary>党建经费期初 1000：收入 300（03-01）、支出 120.50（04-15）；党费期初 200：收入 80、支出 30。返回当年年份。</summary>
        private static int SeedFunds()
        {
            InitEnv();
            int year = DateTime.Today.Year;
            AppServices.Settings.Set(AppSettingKeys.OpeningBalanceJG, "1000.00");
            AppServices.Settings.Set(AppSettingKeys.OpeningBalanceDF, "200.00");
            List<FundCategory> jgIn = AppServices.Funds.GetCategories(FundTypes.JG, FundDirections.In, true);
            List<FundCategory> jgOut = AppServices.Funds.GetCategories(FundTypes.JG, FundDirections.Out, true);
            List<FundCategory> dfIn = AppServices.Funds.GetCategories(FundTypes.DF, FundDirections.In, true);
            List<FundCategory> dfOut = AppServices.Funds.GetCategories(FundTypes.DF, FundDirections.Out, true);
            Assert.NotEmpty(jgIn);
            Assert.NotEmpty(jgOut);
            Assert.NotEmpty(dfIn);
            Assert.NotEmpty(dfOut);

            SaveFund(jgIn.First(), FundDirections.In, new DateTime(year, 3, 1), "上级党建经费拨款", 300.00m, "JG-001", "张书记");
            SaveFund(jgOut.First(), FundDirections.Out, new DateTime(year, 4, 15), "党员教育培训支出", 120.50m, "JG-002", "李委员");
            SaveFund(dfIn.First(), FundDirections.In, new DateTime(year, 5, 20), "党员党费收入", 80.00m, "DF-001", "组织委员");
            SaveFund(dfOut.First(), FundDirections.Out, new DateTime(year, 6, 10), "党员活动阵地支出", 30.00m, "DF-002", "宣传委员");
            return year;
        }

        // ================================================================== OpenXML 断言工具

        private static string ParaText(OpenXmlElement element)
        {
            return string.Concat(element.Descendants<Text>().Select(t => t.Text));
        }

        private static List<TableRow> Rows(Table table)
        {
            return table.Elements<TableRow>().ToList();
        }

        private static List<string> Cells(TableRow row)
        {
            return row.Elements<TableCell>().Select(ParaText).ToList();
        }

        private static List<string> DirectTexts(Body body)
        {
            return body.Elements<Paragraph>().Select(ParaText).ToList();
        }

        private static List<List<string>> FindRows(List<TableRow> rows, int cellIndex, string value)
        {
            return rows.Where(r =>
            {
                List<string> cells = Cells(r);
                return cells.Count > cellIndex && cells[cellIndex] == value;
            }).Select(Cells).ToList();
        }

        private static List<string> OneRow(List<TableRow> rows, int cellIndex, string value)
        {
            List<List<string>> found = FindRows(rows, cellIndex, value);
            Assert.True(found.Count == 1, "应恰好找到一行（列 " + cellIndex + " = " + value + "），实际 " + found.Count + " 行。");
            return found[0];
        }

        private static void AssertCells(TableRow row, params string[] expected)
        {
            Assert.Equal(expected.ToList(), Cells(row));
        }

        private static bool IsPageBreakOnly(Paragraph p)
        {
            bool hasExplicitPageBreak = p.Descendants<Break>().Any(b => b.Type != null && b.Type.Value == BreakValues.Page);
            return hasExplicitPageBreak && string.IsNullOrWhiteSpace(ParaText(p));
        }

        private static int CountPageBreakOnly(Body body)
        {
            return body.Elements<Paragraph>().Count(IsPageBreakOnly);
        }

        private static void AssertNoTrailingPageBreakOnly(Body body)
        {
            List<OpenXmlElement> content = body.ChildElements.Where(c => !(c is SectionProperties)).ToList();
            Assert.NotEmpty(content);
            OpenXmlElement last = content[content.Count - 1];
            Paragraph lastParagraph = last as Paragraph;
            if (lastParagraph != null) Assert.False(IsPageBreakOnly(lastParagraph), "合并导出末尾出现仅含分页 Break 的段落。");
        }

        private static void AssertNoRawNewlines(Body body)
        {
            foreach (Text t in body.Descendants<Text>())
            {
                string value = t.Text ?? "";
                Assert.False(value.IndexOf('\n') >= 0 || value.IndexOf('\r') >= 0,
                    "WordprocessingML 的 w:t 内不得直接出现换行符：" + value);
            }
        }

        private static void AssertGridWidths(Body body, int usableWidth)
        {
            foreach (Table table in body.Elements<Table>())
            {
                TableGrid grid = table.GetFirstChild<TableGrid>();
                Assert.NotNull(grid);
                List<GridColumn> cols = grid.Elements<GridColumn>().ToList();
                Assert.NotEmpty(cols);
                int sum = cols.Sum(c => int.Parse(c.Width.Value, CultureInfo.InvariantCulture));
                Assert.Equal(usableWidth, sum);
            }
        }

        private static void AssertSection(Body body, uint widthTwips, uint heightTwips, int top, int bottom,
            int left, int right, bool landscape)
        {
            Assert.IsType<SectionProperties>(body.LastChild);
            SectionProperties sect = body.Elements<SectionProperties>().Single();
            PageSize size = sect.GetFirstChild<PageSize>();
            PageMargin margin = sect.GetFirstChild<PageMargin>();
            Assert.NotNull(size);
            Assert.NotNull(margin);
            Assert.Equal(widthTwips, size.Width.Value);
            Assert.Equal(heightTwips, size.Height.Value);
            if (landscape) Assert.Equal(PageOrientationValues.Landscape, size.Orient.Value);
            else Assert.Null(size.Orient);
            Assert.Equal(top, Convert.ToInt32(margin.Top.Value));
            Assert.Equal(bottom, Convert.ToInt32(margin.Bottom.Value));
            Assert.Equal(left, Convert.ToInt32(margin.Left.Value));
            Assert.Equal(right, Convert.ToInt32(margin.Right.Value));
        }

        /// <summary>计划 §14.2 第 49 项：SectionProperties 在 Body 末尾、无原始换行、所有表格网格宽度合计等于版心宽。</summary>
        private static void AssertD49Rules(Body body, int usableWidth)
        {
            Assert.IsType<SectionProperties>(body.LastChild);
            Assert.Equal(1, body.Elements<SectionProperties>().Count());
            AssertNoRawNewlines(body);
            AssertGridWidths(body, usableWidth);
        }

        private static void AssertRunStyle(Run run, string font, int halfPoints, bool bold)
        {
            RunProperties rp = run.RunProperties;
            Assert.NotNull(rp);
            RunFonts fonts = rp.GetFirstChild<RunFonts>();
            FontSize size = rp.GetFirstChild<FontSize>();
            Assert.NotNull(fonts);
            Assert.NotNull(size);
            Assert.Equal(font, fonts.EastAsia.Value);
            Assert.Equal(font, fonts.Ascii.Value);
            Assert.Equal(font, fonts.HighAnsi.Value);
            Assert.Equal(halfPoints.ToString(CultureInfo.InvariantCulture), size.Val.Value);
            Assert.Equal(bold, rp.GetFirstChild<Bold>() != null);
        }

        private static void AssertCentered(Paragraph p)
        {
            Assert.NotNull(p.ParagraphProperties);
            Assert.NotNull(p.ParagraphProperties.Justification);
            Assert.Equal(JustificationValues.Center, p.ParagraphProperties.Justification.Val.Value);
        }

        // ================================================================== D49：通用会议表格式

        [Fact]
        public void T49_GeneralMeeting_Table_ContentFontsAndWidths()
        {
            using (var env = new TestEnv())
            {
                InitEnv();
                Member zhang = AddMember("张三");
                Member li = AddMember("李四");
                Activity a = SaveActivity(new Activity
                {
                    TypeCode = ActivityTypes.BranchAssembly,
                    Title = "2026年第四季度党员大会",
                    StartTime = new DateTime(2026, 11, 20, 9, 0, 0),
                    EndTime = new DateTime(2026, 11, 20, 11, 30, 0),
                    Location = "党员活动室",
                    HostName = "张三",
                    RecorderName = "王五",
                    GuestsText = "上级党组织代表 周主任",
                    Topics = "议题一：学习全会精神\n议题二：研究发展党员",
                    Content = "第一段：集中学习全会报告。\n第二段：党员交流研讨。\n第三段：书记总结讲话。",
                    Decision = "决议一：持续深化理论学习。\n决议二：按程序做好发展党员工作。",
                    DutyAndDeadline = "张三：负责资料归档，2026年12月31日前完成。\n李四：负责宣传报道，2027年1月15日前完成。",
                    ImplementationNote = "相关资料已归档。\n宣传稿件待发布。"
                }, Present(zhang), Absent(li, "赴外地培训"));

                string path = Path.Combine(env.TempDir, "general_table.docx");
                string actual = AppServices.WordExport.ExportMeetingWord(a.Id, WordExportLayout.Table, path);
                Assert.Equal(Path.GetFullPath(path), Path.GetFullPath(actual));
                Assert.True(File.Exists(path));
                Assert.True(new FileInfo(path).Length > 1000);

                using (WordprocessingDocument doc = WordprocessingDocument.Open(path, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 8958);
                    AssertSection(body, 11906, 16838, 1440, 1440, 1474, 1474, false);

                    List<Paragraph> direct = body.Elements<Paragraph>().ToList();
                    Paragraph titleP = direct[0];
                    Assert.Equal("支部党员大会会议记录", ParaText(titleP));
                    AssertCentered(titleP);
                    AssertRunStyle(titleP.Elements<Run>().First(), TitleFont, 36, true);
                    Assert.Equal("（" + Branch + "）", ParaText(direct[1]));

                    Table table = body.Elements<Table>().Single();
                    List<TableRow> rows = Rows(table);
                    string tableText = ParaText(table);
                    Assert.Contains("张三", tableText);
                    Assert.Contains("李四", tableText);
                    Assert.Contains("赴外地培训", tableText);
                    Assert.Contains("上级党组织代表 周主任", tableText);
                    Assert.Contains("支部党员大会", tableText);

                    List<string> tableParagraphs = table.Descendants<Paragraph>().Select(ParaText).ToList();
                    foreach (string label in new[]
                    {
                        "会议议题", "会议（活动）主要内容", "会议决议（议定事项）", "责任分工与完成时限", "落实情况备注"
                    })
                        Assert.Contains(label, tableParagraphs);

                    // 多行内容被拆成独立段落：每一行单独成段，不能粘在同一 Text/Paragraph 中。
                    string[] lines =
                    {
                        "议题一：学习全会精神", "议题二：研究发展党员", "第一段：集中学习全会报告。", "第二段：党员交流研讨。",
                        "第三段：书记总结讲话。", "决议一：持续深化理论学习。", "决议二：按程序做好发展党员工作。",
                        "张三：负责资料归档，2026年12月31日前完成。", "李四：负责宣传报道，2027年1月15日前完成。",
                        "相关资料已归档。", "宣传稿件待发布。"
                    };
                    foreach (string line in lines) Assert.Contains(line, tableParagraphs);
                    Assert.DoesNotContain(tableParagraphs, t => t.Contains("第一段：集中学习全会报告。") && t.Contains("第二段：党员交流研讨。"));

                    // 表内正文默认仿宋 14pt（28 半磅）、不加粗；表头加粗。
                    TableCell timeCell = table.Descendants<TableCell>().First(c => ParaText(c) == "时间");
                    Paragraph timeP = timeCell.Descendants<Paragraph>().First();
                    AssertRunStyle(timeP.Elements<Run>().First(), BodyFont, 28, false);
                    Paragraph headP = rows[0].Descendants<Paragraph>().First();
                    AssertRunStyle(headP.Elements<Run>().First(), BodyFont, 28, true);

                    string directTail = string.Join("\n", direct.Select(ParaText).ToArray());
                    Assert.Contains("主持人签字：", directTail);
                    Assert.Contains("记录人签字：", directTail);
                    Assert.Contains("党支部书记审核签字：", directTail);
                }
            }
        }

        // ================================================================== D49：通用会议叙述式

        [Fact]
        public void T49_GeneralMeeting_Narrative_NoTableMarginsAndParagraphStyle()
        {
            using (var env = new TestEnv())
            {
                InitEnv();
                Member zhang = AddMember("张三");
                Member li = AddMember("李四");
                Activity a = SaveActivity(new Activity
                {
                    TypeCode = ActivityTypes.PartyLecture,
                    Title = "专题党课：学习党的二十大精神",
                    StartTime = new DateTime(2026, 11, 20, 14, 0, 0),
                    EndTime = new DateTime(2026, 11, 20, 16, 0, 0),
                    Location = "党员活动室",
                    HostName = "张三",
                    RecorderName = "王五",
                    TeacherName = "区委党校 刘老师",
                    LectureForm = "集中授课",
                    Topics = "学习贯彻党的二十大精神\n结合岗位开展研讨",
                    Content = "第一段：系统解读报告。\n第二段：交流心得体会。",
                    Decision = "决议一：制定学习计划。\n决议二：按月报送心得。",
                    DutyAndDeadline = "张三：负责组织学习，2026年12月31日前完成。\n李四：负责收集心得，2027年1月10日前完成。",
                    ImplementationNote = "学习计划已印发。\n心得收集工作已启动。"
                }, Present(zhang), Absent(li, "事假"));

                string path = Path.Combine(env.TempDir, "general_narrative.docx");
                string actual = AppServices.WordExport.ExportMeetingWord(a.Id, WordExportLayout.Narrative, path);
                Assert.Equal(Path.GetFullPath(path), Path.GetFullPath(actual));

                using (WordprocessingDocument doc = WordprocessingDocument.Open(path, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 8844);
                    Assert.Empty(body.Elements<Table>());
                    AssertSection(body, 11906, 16838, 1701, 1418, 1588, 1474, false);

                    List<Paragraph> paragraphs = body.Elements<Paragraph>().ToList();
                    List<string> texts = paragraphs.Select(ParaText).ToList();
                    Paragraph titleP = paragraphs[0];
                    Assert.Equal("专题党课：学习党的二十大精神记录", ParaText(titleP));
                    AssertCentered(titleP);
                    AssertRunStyle(titleP.Elements<Run>().First(), TitleFont, 44, true);
                    Assert.Equal("680", titleP.ParagraphProperties.SpacingBetweenLines.Line.Value);
                    Assert.Equal(LineSpacingRuleValues.Exact, titleP.ParagraphProperties.SpacingBetweenLines.LineRule.Value);

                    // 首段正文：仿宋 14pt（最低 14），固定行距 28pt=560，首行缩进 2 字符=200。
                    Paragraph firstBody = paragraphs[1];
                    Assert.StartsWith("时间：", ParaText(firstBody));
                    AssertRunStyle(firstBody.Elements<Run>().First(), BodyFont, 28, false);
                    Assert.Equal("560", firstBody.ParagraphProperties.SpacingBetweenLines.Line.Value);
                    Assert.Equal(LineSpacingRuleValues.Exact, firstBody.ParagraphProperties.SpacingBetweenLines.LineRule.Value);
                    Assert.Equal("200", firstBody.ParagraphProperties.Indentation.FirstLineChars.ToString());

                    Assert.Contains("本次党课授课人：区委党校 刘老师，授课形式：集中授课。", texts);
                    Assert.Contains("会议议题：", texts);
                    Assert.Contains("会议内容：", texts);
                    Assert.Contains("会议决议（议定事项）：", texts);
                    Assert.Contains("散会。", texts);
                    foreach (string line in new[]
                    {
                        "学习贯彻党的二十大精神", "结合岗位开展研讨", "第一段：系统解读报告。", "第二段：交流心得体会。",
                        "决议一：制定学习计划。", "决议二：按月报送心得。"
                    }) Assert.Contains(line, texts);

                    string signText = "主持人签字：张三　　记录人签字：王五";
                    Assert.Contains(signText, texts);
                    Paragraph signP = paragraphs.First(p => ParaText(p) == signText);
                    Assert.NotNull(signP.ParagraphProperties.Justification);
                    Assert.Equal(JustificationValues.Right, signP.ParagraphProperties.Justification.Val.Value);
                    Assert.Contains("2026 年 11 月 20 日", texts);
                }
            }
        }

        // ================================================================== D49：通用汇编

        [Fact]
        public void T49_GeneralBatch_BothLayouts_SortsByTimeAndNoTrailingBreak()
        {
            using (var env = new TestEnv())
            {
                InitEnv();
                Member zhang = AddMember("张三");
                Activity march = SaveActivity(new Activity
                {
                    TypeCode = ActivityTypes.BranchAssembly, Title = "三月党员大会",
                    StartTime = new DateTime(2026, 3, 8, 9, 0, 0), Location = "党员活动室",
                    Content = "三月份大会议程一\n三月份大会议程二"
                }, Present(zhang));
                Activity jan = SaveActivity(new Activity
                {
                    TypeCode = ActivityTypes.PartyLecture, Title = "一月专题党课",
                    StartTime = new DateTime(2026, 1, 15, 14, 0, 0), Location = "党员活动室", TeacherName = "刘老师",
                    Content = "一月份学习内容一\n一月份学习内容二"
                }, Present(zhang));
                Activity feb = SaveActivity(new Activity
                {
                    TypeCode = ActivityTypes.ThemePartyDay, Title = "二月主题党日活动",
                    StartTime = new DateTime(2026, 2, 20, 9, 30, 0), Location = "党员活动室",
                    Content = "二月份活动内容一\n二月份活动内容二"
                }, Present(zhang));

                List<long> reversedIds = new List<long> { march.Id, feb.Id, jan.Id };
                string tablePath = Path.Combine(env.TempDir, "general_batch_table.docx");
                AppServices.WordExport.ExportMeetingsWord(reversedIds, WordExportLayout.Table, tablePath);
                using (WordprocessingDocument doc = WordprocessingDocument.Open(tablePath, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 8958);
                    Assert.Equal(3, body.Elements<Table>().Count());
                    Assert.Equal(2, CountPageBreakOnly(body));
                    AssertNoTrailingPageBreakOnly(body);

                    string allText = ParaText(body);
                    int janPos = allText.IndexOf("一月份学习内容一", StringComparison.Ordinal);
                    int febPos = allText.IndexOf("二月份活动内容一", StringComparison.Ordinal);
                    int marPos = allText.IndexOf("三月份大会议程一", StringComparison.Ordinal);
                    Assert.True(janPos >= 0 && febPos > janPos && marPos > febPos,
                        "通用汇编应按 StartTime 升序：1 月 → 2 月 → 3 月，实际位置 " + janPos + "/" + febPos + "/" + marPos);
                }

                string narrativePath = Path.Combine(env.TempDir, "general_batch_narrative.docx");
                AppServices.WordExport.ExportMeetingsWord(new List<Activity> { feb, march, jan }, WordExportLayout.Narrative, narrativePath);
                using (WordprocessingDocument doc = WordprocessingDocument.Open(narrativePath, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 8844);
                    Assert.Empty(body.Elements<Table>());
                    Assert.Equal(2, CountPageBreakOnly(body));
                    AssertNoTrailingPageBreakOnly(body);
                    List<string> titles = DirectTexts(body).Where(t => t.EndsWith("记录", StringComparison.Ordinal)).ToList();
                    Assert.Equal(new List<string> { "一月专题党课记录", "二月主题党日活动记录", "三月党员大会记录" }, titles);
                }
            }
        }

        // ================================================================== D49：支委会专属与拒绝非支委

        [Fact]
        public void T49_CommitteeExclusive_TemplatesValidationAndGenericCompatibility()
        {
            using (var env = new TestEnv())
            {
                InitEnv();
                Member zhang = AddMember("张三");
                Member li = AddMember("李四");
                Activity committee = SaveActivity(new Activity
                {
                    TypeCode = ActivityTypes.BranchCommittee,
                    IsExpanded = true,
                    Title = "研究党员发展工作",
                    StartTime = new DateTime(2026, 12, 5, 9, 30, 0),
                    EndTime = new DateTime(2026, 12, 5, 11, 0, 0),
                    Location = "支委会会议室",
                    HostName = "张三",
                    RecorderName = "李四",
                    GuestsText = "入党积极分子代表",
                    Topics = "议题一：研究发展党员工作\n议题二：部署年底组织生活会",
                    Content = "第一段：听取培养联系人汇报。\n第二段：讨论发展对象人选。",
                    Decision = "同意将张三列为发展对象。\n报上级党委备案。",
                    DutyAndDeadline = "组织委员：整理考察材料，2026年12月20日前完成。\n宣传委员：做好会议记录，会后3日内归档。",
                    ImplementationNote = "考察材料已整理完毕。\n会议纪要待归档。"
                }, Present(zhang), Present(li));
                Activity general = SaveActivity(new Activity
                {
                    TypeCode = ActivityTypes.BranchAssembly, Title = "非支委党员大会",
                    StartTime = new DateTime(2026, 12, 6, 9, 0, 0), Location = "党员活动室",
                    Content = "非支委会议内容"
                }, Present(zhang));

                string tablePath = Path.Combine(env.TempDir, "committee_table.docx");
                AppServices.WordExport.ExportCommitteeMeetingWord(committee.Id, WordExportLayout.Table, tablePath);
                using (WordprocessingDocument doc = WordprocessingDocument.Open(tablePath, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 8958);
                    AssertSection(body, 11906, 16838, 1440, 1440, 1474, 1474, false);
                    Assert.Equal("支部委员会扩大会议记录", ParaText(body.Elements<Paragraph>().First()));
                    List<Paragraph> direct = body.Elements<Paragraph>().ToList();
                    Assert.Contains("主持人签字：", string.Concat(direct.Select(ParaText)));
                    Assert.Contains("党支部书记审核：", string.Concat(direct.Select(ParaText)));

                    Table table = body.Elements<Table>().Single();
                    List<string> paragraphs = table.Descendants<Paragraph>().Select(ParaText).ToList();
                    foreach (string label in new[]
                    {
                        "会议议题", "讨论发言与会议主要内容", "会议议定事项（决议）", "责任分工与完成时限", "落实情况备注"
                    }) Assert.Contains(label, paragraphs);
                    string tableText = ParaText(table);
                    Assert.Contains("支部委员会（扩大）会议", tableText);
                    Assert.Contains("应到委员", tableText);
                    Assert.Contains("实到委员", tableText);
                    Assert.Contains("同意将张三列为发展对象。", tableText);
                    Assert.Contains("报上级党委备案。", tableText);
                    Assert.Contains("落实情况备注", tableText);
                }

                string narrativePath = Path.Combine(env.TempDir, "committee_narrative.docx");
                AppServices.WordExport.ExportCommitteeMeetingWord(committee.Id, WordExportLayout.Narrative, narrativePath);
                using (WordprocessingDocument doc = WordprocessingDocument.Open(narrativePath, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 8844);
                    Assert.Empty(body.Elements<Table>());
                    AssertSection(body, 11906, 16838, 1701, 1418, 1588, 1474, false);
                    List<string> texts = DirectTexts(body);
                    Assert.Equal("研究党员发展工作记录", texts[0]);
                    Assert.Contains("主持人：张三。记录人：李四。本次会议应到委员 2 人，实到委员 2 人，缺席委员 0 人。", texts);
                    Assert.Contains("会议议题：", texts);
                    Assert.Contains("讨论发言与会议主要内容：", texts);
                    Assert.Contains("会议议定事项（决议）：", texts);
                    Assert.Contains("责任分工与完成时限：", texts);
                    Assert.Contains("落实情况：", texts);
                    Assert.Contains("第一段：听取培养联系人汇报。", texts);
                    Assert.Contains("第二段：讨论发展对象人选。", texts);
                    Assert.Contains("同意将张三列为发展对象。", texts);
                    Assert.Contains("报上级党委备案。", texts);
                    Assert.Contains("考察材料已整理完毕。", texts);
                    Assert.Contains("散会。", texts);
                    Assert.False(texts.Any(t => t == "会议内容："), "支委会叙述式不得套用通用会议叙述式标签。");
                }

                // lead 决定：通用入口支持 BranchCommittee（不拒绝），仍按 §8.3 通用模板渲染。
                string genericPath = Path.Combine(env.TempDir, "generic_committee.docx");
                AppServices.WordExport.ExportMeetingWord(committee.Id, WordExportLayout.Table, genericPath);
                using (WordprocessingDocument doc = WordprocessingDocument.Open(genericPath, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 8958);
                    Assert.Equal("支部委员会会议记录", ParaText(body.Elements<Paragraph>().First()));
                    string genericText = ParaText(body);
                    Assert.Contains("支部委员会会议（扩大）", genericText);
                    Assert.Contains("会议（活动）主要内容", genericText);
                    Assert.Contains("会议决议（议定事项）", genericText);
                    Assert.DoesNotContain("讨论发言与会议主要内容", genericText);
                }

                // 支委会专属入口（单篇 + 两种汇编重载）必须拒绝非支委，且不产生输出文件。
                string rejectSingle = Path.Combine(env.TempDir, "reject_single.docx");
                Assert.Throws<ArgumentException>(() =>
                {
                    AppServices.WordExport.ExportCommitteeMeetingWord(general.Id, WordExportLayout.Table, rejectSingle);
                });
                Assert.False(File.Exists(rejectSingle));

                string rejectIds = Path.Combine(env.TempDir, "reject_ids.docx");
                Assert.Throws<ArgumentException>(() =>
                {
                    AppServices.WordExport.ExportCommitteeMeetingsWord(new List<long> { committee.Id, general.Id }, WordExportLayout.Table, rejectIds);
                });
                Assert.False(File.Exists(rejectIds));

                string rejectActivities = Path.Combine(env.TempDir, "reject_activities.docx");
                Assert.Throws<ArgumentException>(() =>
                {
                    AppServices.WordExport.ExportCommitteeMeetingsWord(new List<Activity> { committee, general }, WordExportLayout.Narrative, rejectActivities);
                });
                Assert.False(File.Exists(rejectActivities));

                string invalidLayout = Path.Combine(env.TempDir, "invalid_layout.docx");
                Assert.Throws<ArgumentOutOfRangeException>(() =>
                {
                    AppServices.WordExport.ExportMeetingWord(general.Id, (WordExportLayout)999, invalidLayout);
                });
                Assert.False(File.Exists(invalidLayout));

                // 支委会未填写决议/分工/落实时，表格式使用计划规定的兜底文字。
                Activity minimal = SaveActivity(new Activity
                {
                    TypeCode = ActivityTypes.BranchCommittee, Title = "研究其他事项",
                    StartTime = new DateTime(2026, 12, 7, 9, 0, 0), Location = "支委会会议室",
                    HostName = "张三", RecorderName = "李四", Content = "讨论其他事项。"
                }, Present(zhang));
                string defaultsPath = Path.Combine(env.TempDir, "committee_defaults.docx");
                AppServices.WordExport.ExportCommitteeMeetingWord(minimal.Id, WordExportLayout.Table, defaultsPath);
                using (WordprocessingDocument doc = WordprocessingDocument.Open(defaultsPath, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 8958);
                    string allText = ParaText(body);
                    Assert.Equal("支部委员会会议记录", ParaText(body.Elements<Paragraph>().First()));
                    Assert.Contains("（无）", allText);
                    Assert.Contains("（待明确）", allText);
                    Assert.Contains("（待补充）", allText);
                }
            }
        }

        // ================================================================== D49：支委会汇编

        [Fact]
        public void T49_CommitteeBatch_BothOverloads_SortsByTimeAndNoTrailingBreak()
        {
            using (var env = new TestEnv())
            {
                InitEnv();
                Member zhang = AddMember("张三");
                Activity first = SaveActivity(new Activity
                {
                    TypeCode = ActivityTypes.BranchCommittee, IsExpanded = false, Title = "研究年初党建工作",
                    StartTime = new DateTime(2026, 1, 10, 9, 0, 0), Location = "支委会会议室",
                    HostName = "张三", RecorderName = "李四", Content = "委员会一月份讨论内容\n一月份第二项内容",
                    Decision = "一月份决议", DutyAndDeadline = "张三：一月份分工", ImplementationNote = "一月份落实"
                }, Present(zhang));
                Activity second = SaveActivity(new Activity
                {
                    TypeCode = ActivityTypes.BranchCommittee, IsExpanded = true, Title = "研究发展党员工作",
                    StartTime = new DateTime(2026, 2, 20, 14, 30, 0), Location = "支委会会议室",
                    HostName = "张三", RecorderName = "李四", Content = "委员会二月份讨论内容\n二月份第二项内容",
                    Decision = "二月份决议", DutyAndDeadline = "李四：二月份分工", ImplementationNote = "二月份落实"
                }, Present(zhang));

                string tablePath = Path.Combine(env.TempDir, "committee_batch_table.docx");
                AppServices.WordExport.ExportCommitteeMeetingsWord(new List<long> { second.Id, first.Id }, WordExportLayout.Table, tablePath);
                using (WordprocessingDocument doc = WordprocessingDocument.Open(tablePath, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 8958);
                    Assert.Equal(2, body.Elements<Table>().Count());
                    Assert.Equal(1, CountPageBreakOnly(body));
                    AssertNoTrailingPageBreakOnly(body);
                    List<string> titles = DirectTexts(body).Where(t => t == "支部委员会会议记录" || t == "支部委员会扩大会议记录").ToList();
                    Assert.Equal(new List<string> { "支部委员会会议记录", "支部委员会扩大会议记录" }, titles);
                    string allText = ParaText(body);
                    int firstPos = allText.IndexOf("委员会一月份讨论内容", StringComparison.Ordinal);
                    int secondPos = allText.IndexOf("委员会二月份讨论内容", StringComparison.Ordinal);
                    Assert.True(firstPos >= 0 && secondPos > firstPos, "支委会汇编应按 StartTime 升序。");
                }

                string narrativePath = Path.Combine(env.TempDir, "committee_batch_narrative.docx");
                AppServices.WordExport.ExportCommitteeMeetingsWord(new List<Activity> { second, first }, WordExportLayout.Narrative, narrativePath);
                using (WordprocessingDocument doc = WordprocessingDocument.Open(narrativePath, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 8844);
                    Assert.Empty(body.Elements<Table>());
                    Assert.Equal(1, CountPageBreakOnly(body));
                    AssertNoTrailingPageBreakOnly(body);
                    List<string> titles = DirectTexts(body).Where(t => t.EndsWith("记录", StringComparison.Ordinal)).ToList();
                    Assert.Equal(new List<string> { "研究年初党建工作记录", "研究发展党员工作记录" }, titles);
                    string allText = ParaText(body);
                    Assert.True(allText.IndexOf("委员会一月份讨论内容", StringComparison.Ordinal) <
                                allText.IndexOf("委员会二月份讨论内容", StringComparison.Ordinal));
                }
            }
        }

        // ================================================================== D49：党费月度 Word

        [Fact]
        public void T49_DuesMonthWord_LandscapeTableTotalsAndIncludeTransferred()
        {
            using (var env = new TestEnv())
            {
                Member zhang, li, zhao;
                SeedDues(out zhang, out li, out zhao);

                // 不传路径：落到默认导出目录 + 规定文件名。
                string janPath = AppServices.WordExport.ExportDuesMonthWord("2026-01", false);
                Assert.Equal(Path.GetFullPath(Path.Combine(AppPaths.ExportDir, "党费按月明细_2026-01.docx")), Path.GetFullPath(janPath));
                Assert.True(File.Exists(janPath));
                using (WordprocessingDocument doc = WordprocessingDocument.Open(janPath, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 14570);
                    AssertSection(body, 16838, 11906, 1134, 1134, 1134, 1134, true);
                    Assert.Equal(Branch + "2026-01党费收缴明细表", ParaText(body.Elements<Paragraph>().First()));

                    Table table = body.Elements<Table>().Single();
                    List<TableRow> rows = Rows(table);
                    AssertCells(rows[0], "序号", "姓名", "所属月份", "缴费金额(元)", "是否缴纳", "状态");
                    Assert.Equal(4, rows.Count);
                    List<string> zhangRow = OneRow(rows, 1, "张三");
                    Assert.Equal("2026-01", zhangRow[2]);
                    Assert.Equal("100.12", zhangRow[3]);
                    Assert.Equal("是", zhangRow[4]);
                    Assert.Equal("已缴", zhangRow[5]);
                    List<string> liRow = OneRow(rows, 1, "李四");
                    Assert.Equal("50.26", liRow[3]);
                    Assert.Equal("是", liRow[4]);
                    Assert.Equal("已缴", liRow[5]);
                    AssertCells(rows[3], "合计", "150.38", "基数 2 人，已缴 2 人，未缴 0 人，“/” 0 人");
                    Assert.DoesNotContain("赵六", ParaText(body));
                    Assert.Contains("制表人：", ParaText(body));
                }

                string febPath = Path.Combine(env.TempDir, "dues_month_feb.docx");
                AppServices.WordExport.ExportDuesMonthWord("2026-02", false, febPath);
                using (WordprocessingDocument doc = WordprocessingDocument.Open(febPath, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 14570);
                    List<TableRow> rows = Rows(body.Elements<Table>().Single());
                    Assert.Equal(4, rows.Count);
                    List<string> zhangRow = OneRow(rows, 1, "张三");
                    Assert.Equal("33.33", zhangRow[3]);
                    Assert.Equal("是", zhangRow[4]);
                    Assert.Equal("已缴", zhangRow[5]);
                    List<string> liRow = OneRow(rows, 1, "李四");
                    Assert.Equal("20.01", liRow[3]);
                    Assert.Equal("否", liRow[4]);
                    Assert.Equal("未缴", liRow[5]);
                    AssertCells(rows[3], "合计", "33.33", "基数 2 人，已缴 1 人，未缴 1 人，“/” 0 人");
                }

                string includePath = Path.Combine(env.TempDir, "dues_month_include.docx");
                AppServices.WordExport.ExportDuesMonthWord("2026-01", true, includePath);
                using (WordprocessingDocument doc = WordprocessingDocument.Open(includePath, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 14570);
                    List<TableRow> rows = Rows(body.Elements<Table>().Single());
                    Assert.Equal(5, rows.Count);
                    List<string> zhaoRow = OneRow(rows, 1, "赵六");
                    Assert.Equal("/", zhaoRow[3]);
                    Assert.Equal("—", zhaoRow[4]);
                    Assert.Equal("/", zhaoRow[5]);
                    AssertCells(rows[4], "合计", "150.38", "基数 2 人，已缴 2 人，未缴 0 人，“/” 1 人");
                }
            }
        }

        // ================================================================== D49：党费年度 Word

        [Fact]
        public void T49_DuesYearWord_TwoTablesDualTotalsAndAlias()
        {
            using (var env = new TestEnv())
            {
                Member zhang, li, zhao;
                SeedDues(out zhang, out li, out zhao);

                string path = Path.Combine(env.TempDir, "dues_year.docx");
                string actual = AppServices.WordExport.ExportBranchDuesYearWord(2026, false, path);
                Assert.Equal(Path.GetFullPath(path), Path.GetFullPath(actual));
                using (WordprocessingDocument doc = WordprocessingDocument.Open(path, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 8958);
                    AssertSection(body, 11906, 16838, 1440, 1440, 1474, 1474, false);
                    List<Table> tables = body.Elements<Table>().ToList();
                    Assert.Equal(2, tables.Count);
                    Assert.Equal(7, tables[0].GetFirstChild<TableGrid>().Elements<GridColumn>().Count());
                    Assert.Equal(5, tables[1].GetFirstChild<TableGrid>().Elements<GridColumn>().Count());
                    Assert.Equal(Branch + "2026年度党费收缴汇总表", ParaText(body.Elements<Paragraph>().First()));
                    List<string> direct = DirectTexts(body);
                    Assert.Contains("各月党费收缴汇总", direct);
                    Assert.Contains("各党员年度党费汇总", direct);
                    Assert.True(direct.Any(t => t.StartsWith("注：本表按党费按月登记", StringComparison.Ordinal)));
                    Assert.True(direct.Any(t => t.StartsWith("制表人：", StringComparison.Ordinal)));

                    List<TableRow> monthly = Rows(tables[0]);
                    AssertCells(monthly[0], "月份", "基数人数", "已缴人数", "未缴人数", "“/”人数", "缴纳率", "已缴金额合计(元)");
                    Assert.Equal(14, monthly.Count); // 表头 + 12 个月 + 全年合计
                    Assert.Equal(new List<string> { "1月", "2", "2", "0", "0", "100.0%", "150.38" }, OneRow(monthly, 0, "1月"));
                    Assert.Equal(new List<string> { "2月", "2", "1", "1", "0", "50.0%", "33.33" }, OneRow(monthly, 0, "2月"));
                    Assert.Equal(new List<string> { "全年合计/人次", "24", "3", "21", "0", "12.5%", "183.71" },
                        OneRow(monthly, 0, "全年合计/人次"));

                    List<TableRow> members = Rows(tables[1]);
                    AssertCells(members[0], "姓名", "已缴月数", "未缴月数", "“/”月数", "已缴金额合计(元)");
                    Assert.Equal(4, members.Count); // 表头 + 2 人 + 合计
                    Assert.Equal(new List<string> { "张三", "2", "10", "0", "133.45" }, OneRow(members, 0, "张三"));
                    Assert.Equal(new List<string> { "李四", "1", "11", "0", "50.26" }, OneRow(members, 0, "李四"));
                    Assert.Equal(new List<string> { "合计", "3", "21", "0", "183.71" }, OneRow(members, 0, "合计"));
                    Assert.DoesNotContain("赵六", ParaText(body));
                }

                string aliasPath = Path.Combine(env.TempDir, "dues_year_alias.docx");
                string aliasActual = AppServices.WordExport.ExportDuesYearWord(2026, true, aliasPath);
                Assert.Equal(Path.GetFullPath(aliasPath), Path.GetFullPath(aliasActual));
                using (WordprocessingDocument doc = WordprocessingDocument.Open(aliasPath, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 8958);
                    List<Table> tables = body.Elements<Table>().ToList();
                    Assert.Equal(2, tables.Count);
                    List<TableRow> members = Rows(tables[1]);
                    Assert.Equal(5, members.Count); // 表头 + 在册2人 + 转出1人 + 合计
                    List<string> zhaoYear = OneRow(members, 0, "赵六");
                    Assert.Equal("赵六", zhaoYear[0]);
                    Assert.Equal("0", zhaoYear[1]);
                    Assert.Equal("11", zhaoYear[2]);
                    Assert.Equal("1", zhaoYear[3]);
                    Assert.Equal("合计", Cells(members[4])[0]);
                }
            }
        }

        // ================================================================== D49：经费收支明细 Word

        [Fact]
        public void T49_FundDetailWord_LandscapeRowsOpeningRunningTotalsAndFilters()
        {
            using (var env = new TestEnv())
            {
                int year = SeedFunds();
                List<FundCategory> jgIn = AppServices.Funds.GetCategories(FundTypes.JG, FundDirections.In, true);
                List<FundCategory> jgOut = AppServices.Funds.GetCategories(FundTypes.JG, FundDirections.Out, true);
                DateTime from = new DateTime(year, 3, 1);
                DateTime to = new DateTime(year, 4, 30);
                string d1 = from.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                string d2 = new DateTime(year, 4, 15).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

                string path = Path.Combine(env.TempDir, "fund_jg_detail.docx");
                AppServices.WordExport.ExportFundDetailWord(FundTypes.JG, from, to, null, null, null, path);
                using (WordprocessingDocument doc = WordprocessingDocument.Open(path, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 14570);
                    AssertSection(body, 16838, 11906, 1134, 1134, 1134, 1134, true);
                    Assert.Equal(Branch + "党建经费收支明细表", ParaText(body.Elements<Paragraph>().First()));
                    Table table = body.Elements<Table>().Single();
                    List<TableRow> rows = Rows(table);
                    Assert.Equal(5, rows.Count); // 表头 + 期初 + 2 笔 + 合计
                    AssertCells(rows[0], "序号", "日期", "账别", "收支", "分类", "摘要", "收入(元)", "支出(元)", "余额(元)", "凭证号", "经办人");
                    Assert.Equal(new List<string>
                    {
                        "—", "期初", "党建经费", "—", "期初结转", "期初滚存余额", "", "", "1000.00", "", ""
                    }, OneRow(rows, 1, "期初"));
                    Assert.Equal(new List<string>
                    {
                        "1", d1, "党建经费", "收入", jgIn.First().Name, "上级党建经费拨款",
                        "300.00", "", "1300.00", "JG-001", "张书记"
                    }, OneRow(rows, 9, "JG-001"));
                    Assert.Equal(new List<string>
                    {
                        "2", d2, "党建经费", "支出", jgOut.First().Name, "党员教育培训支出",
                        "", "120.50", "1179.50", "JG-002", "李委员"
                    }, OneRow(rows, 9, "JG-002"));
                    AssertCells(rows[4], "合计", "300.00", "120.50", "1179.50", "");
                    Assert.DoesNotContain("DF-001", ParaText(body));
                    Assert.Contains("经办人：", ParaText(body));
                }

                // 期间筛选 + 方向/分类/关键字：期初应包含起始日前已发生的收入，单行序号重新从 1 开始。
                string filterPath = Path.Combine(env.TempDir, "fund_jg_filtered.docx");
                DateTime onlyDay = new DateTime(year, 4, 15);
                AppServices.WordExport.ExportFundDetailWord(FundTypes.JG, onlyDay, onlyDay, "支出", jgOut.First().Id, "培训", filterPath);
                using (WordprocessingDocument doc = WordprocessingDocument.Open(filterPath, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 14570);
                    List<TableRow> rows = Rows(body.Elements<Table>().Single());
                    Assert.Equal(4, rows.Count); // 表头 + 期初 + 1 笔过滤结果 + 合计
                    Assert.Equal("1300.00", OneRow(rows, 1, "期初")[8]);
                    List<string> only = OneRow(rows, 9, "JG-002");
                    Assert.Equal("1", only[0]);
                    Assert.Equal("党员教育培训支出", only[5]);
                    Assert.Equal("120.50", only[7]);
                    Assert.Equal("1179.50", only[8]);
                    Assert.DoesNotContain("JG-001", ParaText(body));
                    AssertCells(rows[3], "合计", "0.00", "120.50", "1179.50", "");
                }

                // 全部账别：同一文档两账各自独立的明细表，中间显式分页；末尾不能是孤立分页段落。
                string bothPath = Path.Combine(env.TempDir, "fund_all_detail.docx");
                AppServices.WordExport.ExportFundDetailWord(null, null, null, null, null, null, bothPath);
                using (WordprocessingDocument doc = WordprocessingDocument.Open(bothPath, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 14570);
                    Assert.Equal(2, body.Elements<Table>().Count());
                    Assert.Equal(1, CountPageBreakOnly(body));
                    AssertNoTrailingPageBreakOnly(body);
                    string allText = ParaText(body);
                    Assert.Contains(Branch + "党建经费收支明细表", allText);
                    Assert.Contains(Branch + "党费收支明细表", allText);
                    Assert.Contains("JG-001", allText);
                    Assert.Contains("DF-001", allText);
                    Assert.Contains("DF-002", allText);
                }
            }
        }

        // ================================================================== D49：历年结余/当年结余 Word

        [Fact]
        public void T49_FundBalanceWord_TwoTablesMergedIndicatorsAndYearlyGroups()
        {
            using (var env = new TestEnv())
            {
                int year = SeedFunds();
                string yearLabel = year.ToString(CultureInfo.InvariantCulture);
                string path = AppServices.WordExport.ExportFundBalanceWord(year);
                Assert.Equal(Path.GetFullPath(Path.Combine(AppPaths.ExportDir, "历年结余与当年结余_" + yearLabel + ".docx")), Path.GetFullPath(path));
                Assert.True(File.Exists(path));

                using (WordprocessingDocument doc = WordprocessingDocument.Open(path, false))
                {
                    Body body = doc.MainDocumentPart.Document.Body;
                    AssertD49Rules(body, 14570);
                    AssertSection(body, 16838, 11906, 1134, 1134, 1134, 1134, true);
                    List<Table> tables = body.Elements<Table>().ToList();
                    Assert.Equal(2, tables.Count);
                    List<string> direct = DirectTexts(body);
                    Paragraph titleP = body.Elements<Paragraph>().First();
                    Assert.Equal(Branch + "历年结余与当年结余汇总表", ParaText(titleP));
                    AssertCentered(titleP);
                    AssertRunStyle(titleP.Elements<Run>().First(), TitleFont, 32, true);
                    Assert.Contains(yearLabel + "年　　单位：元", direct);
                    Assert.Contains("逐年结余一览", direct);
                    Assert.True(direct.Any(t => t.StartsWith("口径说明：", StringComparison.Ordinal)));
                    Assert.True(direct.Any(t => t.StartsWith("制表人：", StringComparison.Ordinal)));

                    string[] header = { "年份/范围", "账别", "历年结余(年初)", "当年收入", "当年支出", "当年净结余", "年末累计结余" };
                    AssertCells(Rows(tables[0])[0], header);
                    AssertCells(Rows(tables[1])[0], header);
                    List<TableRow> current = Rows(tables[0]);
                    Assert.Equal(4, current.Count); // 表头 + 三行
                    Assert.Equal(new List<string>
                    {
                        yearLabel + "年度", "党建经费", "1000.00", "300.00", "120.50", "179.50", "1179.50"
                    }, OneRow(current, 1, "党建经费"));
                    Assert.Equal(new List<string>
                    {
                        yearLabel + "年度", "党费", "200.00", "80.00", "30.00", "50.00", "250.00"
                    }, OneRow(current, 1, "党费"));
                    Assert.Equal(new List<string>
                    {
                        yearLabel + "年度", "两账合并", "1200.00", "380.00", "150.50", "229.50", "1429.50"
                    }, OneRow(current, 1, "两账合并"));

                    List<TableRow> yearly = Rows(tables[1]);
                    Assert.Equal(4, yearly.Count); // 表头 + 两账合并/党建经费/党费 各一年（当年）
                    Assert.Equal(new List<string>
                    {
                        yearLabel, "两账合并", "1200.00", "380.00", "150.50", "229.50", "1429.50"
                    }, Cells(yearly[1]));
                    Assert.Equal(new List<string>
                    {
                        yearLabel, "党建经费", "1000.00", "300.00", "120.50", "179.50", "1179.50"
                    }, Cells(yearly[2]));
                    Assert.Equal(new List<string>
                    {
                        yearLabel, "党费", "200.00", "80.00", "30.00", "50.00", "250.00"
                    }, Cells(yearly[3]));
                }
            }
        }

        // ================================================================== 默认文件名公共规则

        [Fact]
        public void T49_DefaultFileNames_FollowPublicRules()
        {
            var a = new Activity { Title = "一月专题党课", StartTime = new DateTime(2026, 1, 15, 14, 0, 0) };
            var c = new Activity { Title = "研究党员发展工作", StartTime = new DateTime(2026, 12, 5, 9, 30, 0) };
            Assert.Equal("会议记录_20260115_一月专题党课.docx", WordExportService.SuggestMeetingFileName(a));
            Assert.Equal("支委会会议记录_20261205_研究党员发展工作.docx", WordExportService.SuggestCommitteeMeetingFileName(c));

            var now = new DateTime(2026, 12, 26, 20, 0, 0);
            Assert.Equal("会议记录汇编_2026年_20261226_200000.docx", WordExportService.SuggestMeetingBatchFileName(now));
            Assert.Equal("支部委员会会议记录汇编_2026年_20261226_200000.docx", WordExportService.SuggestCommitteeMeetingBatchFileName(now));
            Assert.Equal("党费按月明细_2026-01.docx", WordExportService.SuggestDuesMonthFileName("2026-01"));
            Assert.Equal("支部党费年度汇总_2026.docx", WordExportService.SuggestDuesYearFileName(2026));
            Assert.Equal("收支明细表.docx", WordExportService.SuggestFundDetailFileName());
            Assert.Equal("历年结余与当年结余_2026.docx", WordExportService.SuggestFundBalanceFileName(2026));
        }
    }
}
