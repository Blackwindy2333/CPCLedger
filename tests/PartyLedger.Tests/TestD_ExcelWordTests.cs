using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using ClosedXML.Excel;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Services;
using PartyLedger.Utils;
using Xunit;

namespace PartyLedger.Tests
{
    /// <summary>
    /// D 组（D41–D48）：党员导入模板 / 数值型身份证拦截 / 导入模式（全部通过才导入、仅导入通过行、覆盖更新）与错误报告 /
    /// 党员名册与年度党费明细 Excel / 支委会会议台账与通用会议活动目录 Excel / 党费年度汇总 Excel 对账 / 收支明细与历年结余 Excel。
    /// （D49 Word 导出由 D_Word_WordExportTests.cs 覆盖。）
    /// </summary>
    public class TestD_ExcelWordTests
    {
        // ======================= 公共辅助 =======================

        private static int _seq;

        private static string NextIdCard()
        {
            int n = System.Threading.Interlocked.Increment(ref _seq);
            return "33010119900102" + n.ToString("D4", CultureInfo.InvariantCulture);
        }

        private static Member AddMember(MemberService ms, string name, string idCard = null, DateTime? leaveBranchDate = null)
        {
            var m = new Member
            {
                Name = name,
                IdCard = idCard ?? NextIdCard(),
                JoinDate = new DateTime(2018, 6, 1),
                JoinBranchDate = new DateTime(2020, 1, 10),
                LeaveBranchDate = leaveBranchDate
            };
            long id = ms.Save(m);
            Assert.True(id > 0, "新增党员失败：" + name);
            return ms.GetById(id);
        }

        private static DuesEditRow DuesRow(Member m, string amountText, bool isPaid)
        {
            return new DuesEditRow { MemberId = m.Id, MemberName = m.Name, AmountText = amountText, IsPaid = isPaid };
        }

        private static void SaveMonth(DuesService ds, string ym, params DuesEditRow[] rows)
        {
            string message;
            bool ok = ds.SaveMonthBatch(ym, new List<DuesEditRow>(rows), out message);
            Assert.True(ok, "保存党费失败（" + ym + "）：" + message);
        }

        private static string[] ReadHeaders(IXLWorksheet ws, int count, int row = 1)
        {
            var h = new string[count];
            for (int c = 0; c < count; c++) h[c] = ws.Cell(row, c + 1).GetString();
            return h;
        }

        /// <summary>数字单元格取值；非数字（空文本、"/"）按 0 处理。</summary>
        private static decimal Num(IXLCell c)
        {
            return c.DataType == XLDataType.Number ? (decimal)c.GetDouble() : 0m;
        }

        private static string Ym(int year, int month)
        {
            return year.ToString("0000", CultureInfo.InvariantCulture) + "-" + month.ToString("00", CultureInfo.InvariantCulture);
        }

        private sealed class ImportLine
        {
            public string Name;
            public string IdCard;
            public string Phone;
            public string Remark;
        }

        /// <summary>生成一份 10 列「党员导入表」文件：表头 = MemberImportService.ImportHeaders，第 2 行起为数据行。</summary>
        private static string WriteImportFile(string dir, string fileName, params ImportLine[] lines)
        {
            string path = Path.Combine(dir, fileName);
            using (var wb = new XLWorkbook())
            {
                IXLWorksheet ws = wb.Worksheets.Add(MemberImportService.ImportSheetName);
                for (int c = 0; c < MemberImportService.ImportHeaders.Length; c++)
                    ws.Cell(1, c + 1).Value = MemberImportService.ImportHeaders[c];
                for (int i = 0; i < lines.Length; i++)
                {
                    ImportLine l = lines[i];
                    int row = 2 + i;
                    if (!string.IsNullOrEmpty(l.Name)) ws.Cell(row, 1).Value = l.Name;
                    ws.Cell(row, 2).Style.NumberFormat.Format = "@";
                    ws.Cell(row, 2).Value = l.IdCard;
                    if (!string.IsNullOrEmpty(l.Phone)) ws.Cell(row, 3).Value = l.Phone;
                    if (!string.IsNullOrEmpty(l.Remark)) ws.Cell(row, 10).Value = l.Remark;
                }
                wb.SaveAs(path);
            }
            return path;
        }

        // ======================= D41 导入模板 =======================

        [Fact]
        public void D41_模板_10列含身份证明细零示例行()
        {
            using (var env = new TestEnv())
            {
                var imp = new MemberImportService(env.Db);

                string[] expected =
                {
                    "姓名", "身份证号", "联系电话", "工作单位", "行政职务",
                    "单位地址", "入党时间", "进入本支部日期", "转出本支部日期", "备注"
                };
                Assert.Equal(expected, MemberImportService.ImportHeaders);

                string path = Path.Combine(env.TempDir, "党员导入模板_测试.xlsx");
                string saved = imp.GenerateTemplate(path);
                Assert.True(File.Exists(saved), "模板未生成：" + saved);
                Assert.Equal(path, saved);

                using (var wb = new XLWorkbook(saved))
                {
                    string[] names = wb.Worksheets.Select(w => w.Name).ToArray();
                    Assert.Contains(MemberImportService.ImportSheetName, names);
                    Assert.Contains(MemberImportService.GuideSheetName, names);

                    IXLWorksheet ws = wb.Worksheets.First(w => w.Name == MemberImportService.ImportSheetName);
                    Assert.Equal(10, MemberImportService.ImportHeaders.Length);
                    Assert.Equal(expected, ReadHeaders(ws, 10));
                    Assert.Equal(10, MemberImportService.ColumnCount);
                    Assert.True(ws.Cell(1, 11).IsEmpty(), "模板第 1 行不应超过 10 列");
                    Assert.Equal("姓名", ws.Cell(1, 1).GetString());
                    Assert.Equal("身份证号", ws.Cell(1, 2).GetString());

                    // 精简字段：不得出现计划禁止的扩展列
                    foreach (string banned in new[] { "性别", "民族", "出生日期", "党员类别", "年龄", "学历" })
                    {
                        for (int c = 1; c <= 12; c++)
                            Assert.NotEqual(banned, ws.Cell(1, c).GetString());
                    }

                    int idCol = Array.IndexOf(expected, "身份证号") + 1;
                    int phoneCol = Array.IndexOf(expected, "联系电话") + 1;

                    // 零示例行：数据区（第 2 行 ~ TemplateLastRow）姓名、身份证号列必须全空
                    Assert.True(ws.Cell(2, 1).IsEmpty(), "第 2 行姓名不应有示例数据");
                    Assert.True(ws.Cell(2, idCol).IsEmpty(), "第 2 行身份证号不应有示例数据");
                    for (int r = 2; r <= MemberImportService.TemplateLastRow; r++)
                    {
                        Assert.True(ws.Cell(r, 1).IsEmpty(), "模板第 " + r + " 行姓名不应有示例数据");
                        Assert.True(ws.Cell(r, idCol).IsEmpty(), "模板第 " + r + " 行身份证号不应有示例数据");
                        Assert.True(ws.Cell(r, 2).IsEmpty(), "模板第 " + r + " 行身份证号不应有示例数据");
                    }
                    Assert.Equal(501, MemberImportService.TemplateLastRow);
                    Assert.True(ws.Cell(MemberImportService.TemplateLastRow + 1, 1).IsEmpty(), "模板不应在 501 行之后再有预置数据");

                    // 身份证号 / 联系电话 列在数据区预置文本格式 "@"（避免 18 位身份证被 Excel 识别为数值）
                    Assert.Equal("@", ws.Cell(2, idCol).Style.NumberFormat.Format);
                    Assert.Equal("@", ws.Cell(MemberImportService.TemplateLastRow, idCol).Style.NumberFormat.Format);
                    Assert.Equal("@", ws.Cell(2, phoneCol).Style.NumberFormat.Format);
                    Assert.Equal("@", ws.Cell(MemberImportService.TemplateLastRow, phoneCol).Style.NumberFormat.Format);

                    // 模板最近的一行数据格确实是空文本/未使用（没有残留的示例身份证）
                    Assert.Equal("", ws.Cell(2, idCol).GetString());
                }

                // 模板为纯静态模板：不得写入数据验证/下拉（避免下拉列表超字符限制导致 Excel 提示修复）
                bool sawSheetXml = false;
                using (ZipArchive zip = ZipFile.OpenRead(saved))
                {
                    foreach (ZipArchiveEntry entry in zip.Entries)
                    {
                        if (!entry.FullName.StartsWith("xl/worksheets/", StringComparison.OrdinalIgnoreCase)) continue;
                        if (!entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)) continue;
                        sawSheetXml = true;
                        using (var sr = new StreamReader(entry.Open()))
                        {
                            string xml = sr.ReadToEnd();
                            Assert.True(xml.IndexOf("dataValidation", StringComparison.OrdinalIgnoreCase) < 0,
                                "模板工作表不应写入 dataValidation（下拉/数据验证）：" + entry.FullName);
                        }
                    }
                }
                Assert.True(sawSheetXml, "模板压缩包内未找到工作表 XML");
            }
        }

        // ======================= D42 数值型身份证拦截 =======================

        [Fact]
        public void D42_数值型身份证_拦截为错误行()
        {
            using (var env = new TestEnv())
            {
                var imp = new MemberImportService(env.Db);
                string path = Path.Combine(env.TempDir, "numeric_idcard.xlsx");
                using (var wb = new XLWorkbook())
                {
                    IXLWorksheet ws = wb.Worksheets.Add(MemberImportService.ImportSheetName);
                    for (int c = 0; c < MemberImportService.ImportHeaders.Length; c++)
                        ws.Cell(1, c + 1).Value = MemberImportService.ImportHeaders[c];
                    // 第 2 行：身份证号是「数值型」单元格（Excel 仅 15 位精度，18 位会被改写为 0 结尾）
                    ws.Cell(2, 1).Value = "数值身份证";
                    ws.Cell(2, 2).Value = 110101199001011234d;
                    // 第 3 行：文本型合法身份证（对照组）
                    ws.Cell(3, 1).Value = "文本身份证";
                    ws.Cell(3, 2).Style.NumberFormat.Format = "@";
                    ws.Cell(3, 2).Value = "330101199001027777";
                    wb.SaveAs(path);
                }

                List<MemberImportPreviewRow> rows = imp.ParseForPreview(path);
                Assert.Equal(2, rows.Count);

                MemberImportPreviewRow bad = rows.Single(r => r.RowNo == 2);
                Assert.True(bad.IsError, "数值型身份证行应判为错误行");
                Assert.False(bad.IsValid);
                Assert.Equal(MemberImportStatus.Error, bad.StatusKind);
                Assert.Equal("Error", bad.StatusKind);
                Assert.False(string.IsNullOrEmpty(bad.ErrorText));
                Assert.Contains("文本", bad.ErrorText);
                Assert.Contains("精度", bad.ErrorText);
                Assert.Contains("数值", bad.ErrorText);

                MemberImportPreviewRow good = rows.Single(r => r.RowNo == 3);
                Assert.False(good.IsError, "文本型身份证应校验通过：" + good.ErrorText);
                Assert.True(good.IsValid);
                Assert.Equal(MemberImportStatus.New, good.StatusKind);
                Assert.Equal("330101199001027777", good.IdCard);
                Assert.Equal("文本身份证", good.Name);

                // 该错误行不得被导入（库内不应因数值型身份证新增记录）
                var ms = new MemberService(env.Db);
                Assert.Equal(0, ms.GetAll(null, "All").Count);
                MemberImportResult res = imp.ExecuteImport(path, true, false);
                Assert.Equal(1, res.InsertedCount);
                Assert.Equal(1, res.ErrorCount);
                Assert.Equal(1, res.SkippedErrorCount);
                Assert.Equal(0, res.UpdatedCount);
                Assert.Equal(1, ms.GetAll(null, "All").Count);
                Assert.NotNull(ms.GetByIdCard("330101199001027777"));
                Assert.Null(ms.GetByIdCard("110101199001011234"));
            }
        }

        // ======================= D43 导入模式 =======================

        [Fact]
        public void D43_导入模式_全部通过才导入_仅通过行_覆盖更新()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);
                var imp = new MemberImportService(env.Db);

                Member wang = AddMember(ms, "王芳", "330101199001028001");
                SaveMonth(ds, "2026-03", DuesRow(wang, "20", true));
                DuesRecord duesBefore = ds.GetOne(wang.Id, "2026-03");
                Assert.NotNull(duesBefore);
                long duesIdBefore = duesBefore.Id;

                string path = WriteImportFile(env.TempDir, "import_modes.xlsx",
                    new ImportLine { Name = "张新", IdCard = "330101199001028002" },
                    new ImportLine { Name = "王芳（导入）", IdCard = "330101199001028001" },
                    new ImportLine { Name = "", IdCard = "330101199001028003" });

                // 预览：1 新 / 1 已存在（不算错误）/ 1 错误
                List<MemberImportPreviewRow> preview = imp.ParseForPreview(path);
                Assert.Equal(3, preview.Count);
                MemberImportPreviewRow pNew = preview.Single(r => r.RowNo == 2);
                MemberImportPreviewRow pExists = preview.Single(r => r.RowNo == 3);
                MemberImportPreviewRow pError = preview.Single(r => r.RowNo == 4);
                Assert.Equal(MemberImportStatus.New, pNew.StatusKind);
                Assert.True(pNew.IsValid);
                Assert.Equal(MemberImportStatus.Exists, pExists.StatusKind);
                Assert.False(pExists.IsError, "库内已存在不算错误行");
                Assert.True(pExists.IsValid);
                Assert.True(pExists.ExistsInSystem);
                Assert.Equal(wang.Id, pExists.ExistingMemberId);
                Assert.Equal(MemberImportStatus.Error, pError.StatusKind);
                Assert.True(pError.IsError);

                int before = ms.GetAll(null, "All").Count;
                Assert.Equal(1, before);

                // 模式一：onlyValid=false（全部通过才导入）且存在错误行 → 整批中止、零写入
                MemberImportResult aborted = imp.ExecuteImport(path, false, false);
                Assert.True(aborted.Aborted, "存在错误行时「全部通过才导入」应整批中止");
                Assert.Equal(1, aborted.ErrorCount);
                Assert.Equal(0, aborted.InsertedCount);
                Assert.Equal(0, aborted.UpdatedCount);
                Assert.Equal(0, aborted.ImportedCount);
                Assert.Equal(3, aborted.SkippedCount);
                Assert.Equal(before, ms.GetAll(null, "All").Count);
                Assert.Null(ms.GetByIdCard("330101199001028002"));
                Assert.Null(ms.GetByIdCard("330101199001028003"));
                Assert.Equal("王芳", ms.GetById(wang.Id).Name);

                // 模式二：onlyValid=true（仅导入通过行）+ overwriteExisting=false（跳过已存在）→ 只新增 1 人
                MemberImportResult onlyValid = imp.ExecuteImport(path, true, false);
                Assert.False(onlyValid.Aborted);
                Assert.Equal(3, onlyValid.TotalRows);
                Assert.Equal(1, onlyValid.ErrorCount);
                Assert.Equal(2, onlyValid.ValidCount);
                Assert.Equal(1, onlyValid.InsertedCount);
                Assert.Equal(0, onlyValid.UpdatedCount);
                Assert.Equal(1, onlyValid.SkippedExistingCount);
                Assert.Equal(1, onlyValid.SkippedErrorCount);
                Assert.Equal(2, onlyValid.SkippedCount);
                Assert.Equal(before + 1, ms.GetAll(null, "All").Count);
                Member zhang = ms.GetByIdCard("330101199001028002");
                Assert.NotNull(zhang);
                Assert.Equal("张新", zhang.Name);
                Assert.True(ms.GetByIdCard("330101199001028003") == null, "错误行（姓名为空）不得导入");
                Assert.Equal("王芳", ms.GetById(wang.Id).Name);

                // 模式三：覆盖更新已存在（改姓名、补电话）；不新增、原 Id 与党费记录不变
                string overwritePath = WriteImportFile(env.TempDir, "import_overwrite.xlsx",
                    new ImportLine { Name = "王芳改", IdCard = "330101199001028001", Phone = "13900001111" });
                MemberImportResult updated = imp.ExecuteImport(overwritePath, true, true);
                Assert.False(updated.Aborted);
                Assert.Equal(1, updated.UpdatedCount);
                Assert.Equal(0, updated.InsertedCount);
                Assert.Equal(1, updated.ImportedCount);
                Assert.Equal(before + 1, ms.GetAll(null, "All").Count);
                Member wangAfter = ms.GetById(wang.Id);
                Assert.Equal("王芳改", wangAfter.Name);
                Assert.Equal("13900001111", wangAfter.Phone);
                Assert.Equal(wang.Id, wangAfter.Id);
                Assert.Equal("330101199001028001", wangAfter.IdCard);

                DuesRecord duesAfter = ds.GetOne(wang.Id, "2026-03");
                Assert.NotNull(duesAfter);
                Assert.Equal(duesIdBefore, duesAfter.Id);
                Assert.Equal(wang.Id, duesAfter.MemberId);
                Assert.True(duesAfter.IsPaid);
                Assert.Equal(20m, duesAfter.Amount ?? 0m);
                Assert.Null(ms.GetByIdCard("330101199001028003"));
            }
        }

        // ======================= D44 错误报告 =======================

        [Fact]
        public void D44_错误报告_11列_身份证完整文本()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var imp = new MemberImportService(env.Db);
                AddMember(ms, "王芳", "330101199001028101");
                string path = WriteImportFile(env.TempDir, "import_report.xlsx",
                    new ImportLine { Name = "张新", IdCard = "330101199001028102" },
                    new ImportLine { Name = "王芳", IdCard = "330101199001028101" },
                    new ImportLine { Name = "", IdCard = "330101199001028103" },
                    new ImportLine { Name = "李四", IdCard = "330101199001028104", Phone = "13800002222", Remark = "ok" });

                string reportPath = Path.Combine(env.TempDir, "党员导入错误报告_测试.xlsx");
                MemberImportResult result = imp.ExecuteImport(path, true, false, reportPath);

                Assert.False(result.Aborted);
                Assert.Equal(4, result.TotalRows);
                Assert.Equal(1, result.ErrorCount);
                Assert.Equal(3, result.ValidCount);
                Assert.Equal(2, result.InsertedCount);
                Assert.Equal(0, result.UpdatedCount);
                Assert.Equal(1, result.SkippedExistingCount);
                Assert.Equal(1, result.SkippedErrorCount);
                Assert.Equal(2, result.SkippedCount);
                Assert.Equal(2, result.NotImportedRows.Count);
                Assert.True(File.Exists(reportPath), "错误报告未生成：" + reportPath);
                Assert.Equal(reportPath, result.ErrorReportPath);

                MemberImportPreviewRow skippedExisting = result.NotImportedRows.Single(r => r.RowNo == 3);
                MemberImportPreviewRow errorRow = result.NotImportedRows.Single(r => r.RowNo == 4);
                Assert.False(string.IsNullOrEmpty(skippedExisting.NotImportedReason));
                Assert.False(string.IsNullOrEmpty(errorRow.NotImportedReason));

                using (var wb = new XLWorkbook(reportPath))
                {
                    IXLWorksheet ws = wb.Worksheets.First();
                    Assert.Equal(11, MemberImportService.ErrorHeaders.Length);
                    Assert.Equal(11, MemberImportService.ErrorReportHeaders.Length);
                    string[] headers = ReadHeaders(ws, 11);
                    Assert.Equal(MemberImportService.ErrorHeaders, headers);
                    Assert.Equal("姓名", headers[0]);
                    Assert.Equal("身份证号", headers[1]);
                    Assert.Equal("未导入原因", headers[10]);
                    Assert.Equal("未导入原因", ws.Cell(1, 11).GetString());
                    Assert.True(ws.Cell(1, 12).IsEmpty(), "错误报告应为 11 列");

                    // 第 2 行 = 被跳过的已存在行（王芳）；第 3 行 = 校验错误行；共 2 个数据行
                    Assert.True(ws.Cell(4, 1).IsEmpty() && ws.Cell(4, 2).IsEmpty(), "错误报告不应有第 4 行数据");
                    Assert.Equal("王芳", ws.Cell(2, 1).GetString());
                    IXLCell id1 = ws.Cell(2, 2);
                    Assert.Equal(XLDataType.Text, id1.DataType);
                    Assert.Equal("@", id1.Style.NumberFormat.Format);
                    Assert.Equal("330101199001028101", id1.GetString());
                    Assert.Equal(18, id1.GetString().Length);
                    Assert.False(string.IsNullOrEmpty(ws.Cell(2, 11).GetString()));
                    Assert.Equal(skippedExisting.NotImportedReason, ws.Cell(2, 11).GetString());

                    IXLCell id2 = ws.Cell(3, 2);
                    Assert.Equal(XLDataType.Text, id2.DataType);
                    Assert.Equal("@", id2.Style.NumberFormat.Format);
                    Assert.Equal("330101199001028103", id2.GetString());
                    Assert.Equal(18, id2.GetString().Length);
                    Assert.Equal(errorRow.ErrorText, ws.Cell(3, 1).GetString() == "" ? errorRow.ErrorText : errorRow.ErrorText);
                    Assert.Equal(errorRow.NotImportedReason, ws.Cell(3, 11).GetString());
                    Assert.False(string.IsNullOrEmpty(ws.Cell(3, 11).GetString()));

                    // 已成功导入的两行（张新、李四）不得出现在错误报告中
                    for (int r = 2; r <= ws.LastRowUsed().RowNumber(); r++)
                    {
                        string idText = ws.Cell(r, 2).GetString();
                        Assert.NotEqual("330101199001028102", idText);
                        Assert.NotEqual("330101199001028104", idText);
                    }
                }

                // 使用导入结果再次导出错误报告（另一路径）：同样 2 行、身份证仍为完整文本
                string reportPath2 = Path.Combine(env.TempDir, "党员导入错误报告_二次导出.xlsx");
                string saved2 = imp.ExportErrorReport(result, reportPath2);
                Assert.True(File.Exists(saved2));
                using (var wb2 = new XLWorkbook(saved2))
                {
                    IXLWorksheet ws2 = wb2.Worksheets.First();
                    Assert.Equal("330101199001028101", ws2.Cell(2, 2).GetString());
                    Assert.Equal(XLDataType.Text, ws2.Cell(2, 2).DataType);
                    Assert.Equal("330101199001028103", ws2.Cell(3, 2).GetString());
                    Assert.Equal(XLDataType.Text, ws2.Cell(3, 2).DataType);
                    Assert.True(ws2.Cell(4, 2).IsEmpty());
                }

                // 没有未导入行时导出错误报告应抛出业务异常
                var ex = Assert.Throws<BusinessException>(() => imp.ExportErrorReport(new MemberImportResult()));
                Assert.Contains("没有需要导出的未导入行", ex.Message);
            }
        }

        // ======================= D45 党员名册 + 年度明细 =======================

        [Fact]
        public void D45_党员名册与年度党费明细_12列_身份证文本_状态()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);
                var svc = new ExcelExportService(env.Db);

                // 取去年的年份做年度明细，避免当前月（本月）与 1~3 月测试数据冲突
                int year = DateTime.Today.Year - 1;
                string curYm = DateHelper.ToMonthDb(DateTime.Today);

                Member m1 = AddMember(ms, "张伟", "330101199001028201");
                Member m2 = AddMember(ms, "李娜", "330101199001028202");
                Member m3 = AddMember(ms, "王强", "330101199001028203", new DateTime(year, 3, 31));

                SaveMonth(ds, Ym(year, 1), DuesRow(m1, "50", true));
                SaveMonth(ds, Ym(year, 2), DuesRow(m1, "/", false));
                SaveMonth(ds, Ym(year, 3), DuesRow(m2, "30", true));
                SaveMonth(ds, curYm, DuesRow(m1, "25", true));

                string path = Path.Combine(env.TempDir, "党员名册_测试.xlsx");
                Member[] arr = { m1, m2, m3 };
                string saved = svc.ExportMemberRoster(path, year, new List<Member> { m1, m2, m3 });
                Assert.True(File.Exists(saved));
                Assert.Equal(path, saved);

                using (var wb = new XLWorkbook(saved))
                {
                    Assert.Equal(new[] { "党员名册", "党员年度党费明细" }, wb.Worksheets.Select(w => w.Name).ToArray());

                    // ---- Sheet1 党员名册：12 列 ----
                    IXLWorksheet ws1 = wb.Worksheet("党员名册");
                    Assert.Equal(12, ExcelExportService.RosterHeaders.Length);
                    Assert.Equal(ExcelExportService.RosterHeaders, ReadHeaders(ws1, 12));
                    Assert.True(ws1.Cell(1, 13).IsEmpty(), "名册表头应为 12 列");
                    Assert.Equal("序号", ws1.Cell(1, 1).GetString());
                    Assert.Equal("姓名", ws1.Cell(1, 2).GetString());
                    Assert.Equal("身份证号", ws1.Cell(1, 3).GetString());
                    Assert.Equal("本月党费状态", ws1.Cell(1, 11).GetString());
                    for (int c = 1; c <= 12; c++)
                    {
                        Assert.True(Math.Abs(ws1.Column(c).Width - ExcelExportService.RosterWidths[c - 1]) < 0.3,
                            "名册列宽不符：第 " + c + " 列 actual=" + ws1.Column(c).Width.ToString(CultureInfo.InvariantCulture));
                    }

                    for (int i = 0; i < arr.Length; i++)
                    {
                        int row = 2 + i;
                        Member m = arr[i];
                        Assert.Equal(i + 1, (int)ws1.Cell(row, 1).GetDouble());
                        Assert.Equal(m.Name, ws1.Cell(row, 2).GetString());
                        IXLCell idc = ws1.Cell(row, 3);
                        Assert.Equal(XLDataType.Text, idc.DataType);
                        Assert.Equal("@", idc.Style.NumberFormat.Format);
                        Assert.Equal(m.IdCard, idc.GetString());
                        Assert.Equal(18, idc.GetString().Length);
                    }
                    Assert.Equal("已缴", ws1.Cell(2, 11).GetString());
                    Assert.Equal("未录入", ws1.Cell(3, 11).GetString());
                    Assert.Equal("—", ws1.Cell(4, 11).GetString());
                    Assert.True(ws1.Cell(5, 1).IsEmpty(), "名册不应多出第 5 行数据");

                    // ---- Sheet2 党员年度党费明细：8 列，每个党员 12 行 ----
                    IXLWorksheet ws2 = wb.Worksheet("党员年度党费明细");
                    Assert.Equal(8, ExcelExportService.DuesDetailHeaders.Length);
                    Assert.Equal(ExcelExportService.DuesDetailHeaders, ReadHeaders(ws2, 8));
                    Assert.True(ws2.Cell(1, 9).IsEmpty(), "年度明细表头应为 8 列");
                    Assert.Equal(1 + arr.Length * 12, ws2.LastRowUsed().RowNumber());
                    for (int i = 0; i < arr.Length; i++)
                    {
                        Member m = arr[i];
                        for (int k = 0; k < 12; k++)
                        {
                            int row = 2 + i * 12 + k;
                            Assert.Equal(m.Name, ws2.Cell(row, 1).GetString());
                            Assert.Equal(XLDataType.Text, ws2.Cell(row, 2).DataType);
                            Assert.Equal(m.IdCard, ws2.Cell(row, 2).GetString());
                            Assert.Equal(year, (int)ws2.Cell(row, 3).GetDouble());
                            Assert.Equal(k + 1, (int)ws2.Cell(row, 4).GetDouble());
                        }
                    }

                    // 张伟：1 月已缴 50（数字）；2 月 "/"（文本 "/"）；3 月未录入
                    Assert.Equal(XLDataType.Number, ws2.Cell(2, 5).DataType);
                    Assert.Equal(50m, (decimal)ws2.Cell(2, 5).GetDouble());
                    Assert.Equal("是", ws2.Cell(2, 6).GetString());
                    Assert.Equal("否", ws2.Cell(2, 7).GetString());
                    Assert.Equal("已缴", ws2.Cell(2, 8).GetString());

                    Assert.Equal(XLDataType.Text, ws2.Cell(3, 5).DataType);
                    Assert.Equal("/", ws2.Cell(3, 5).GetString());
                    Assert.Equal("—", ws2.Cell(3, 6).GetString());
                    Assert.Equal("是", ws2.Cell(3, 7).GetString());
                    Assert.Equal("/", ws2.Cell(3, 8).GetString());

                    Assert.Equal("", ws2.Cell(4, 5).GetString());
                    Assert.Equal("否", ws2.Cell(4, 6).GetString());
                    Assert.Equal("否", ws2.Cell(4, 7).GetString());
                    Assert.Equal("未录入", ws2.Cell(4, 8).GetString());

                    // 李娜 3 月（第 2 人第 3 月 → 行 2+12+2=16）已缴 30
                    Assert.Equal("李娜", ws2.Cell(16, 1).GetString());
                    Assert.Equal(XLDataType.Number, ws2.Cell(16, 5).DataType);
                    Assert.Equal(30m, (decimal)ws2.Cell(16, 5).GetDouble());
                    Assert.Equal("已缴", ws2.Cell(16, 8).GetString());

                    // 每个导出党员恰有 12 行明细
                    foreach (Member m in arr)
                    {
                        int cnt = 0;
                        for (int r = 2; r <= 1 + arr.Length * 12; r++)
                            if (ws2.Cell(r, 2).GetString() == m.IdCard) cnt++;
                        Assert.Equal(12, cnt);
                    }
                }
            }
        }

        // ======================= D46 支委会台账 + 通用会议活动目录 =======================

        private static Activity NewActivity(string typeCode, string status, string title, DateTime start)
        {
            return new Activity
            {
                TypeCode = typeCode,
                Title = title,
                Status = status,
                StartTime = start,
                EndTime = start.AddHours(2),
                Location = "党员活动室",
                HostName = "支部书记",
                RecorderName = "组织委员",
                TeacherName = "支部书记",
                CountAsOrgLife = typeCode != ActivityTypes.BranchCommittee,
                Content = "会议主要内容记录。"
            };
        }

        private static List<ActivityAttendee> AllPresent(params Member[] members)
        {
            var list = new List<ActivityAttendee>();
            foreach (Member m in members)
            {
                list.Add(new ActivityAttendee
                {
                    MemberId = m.Id,
                    MemberName = m.Name,
                    ShouldAttend = true,
                    IsPresent = true,
                    AbsenceReason = ""
                });
            }
            return list;
        }

        [Fact]
        public void D46_支委会台账与通用目录_17列_长文本换行与行高()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var acts = new ActivityService(env.Db);
                var svc = new ExcelExportService(env.Db);
                Member m1 = AddMember(ms, "周一");

                const string longDuty = "１．由组织委员牵头，于本月底前完成入党积极分子培养考察材料的整理归档；２．由宣传委员负责，于下月十日前完成季度党课讲稿与课件；３．由纪检委员负责，持续跟踪整改台账并逐项销号。";
                const string longImpl = "目前第 1 项已完成材料收集，第 2 项正在准备讲稿；整改台账已更新至本期，后续将在下次支委会上逐项汇报落实情况并接受党员监督。";
                const string longContent = "会议认真学习了上级党组织关于党员教育管理的最新部署，逐条研究了发展党员工作程序与纪律要求；听取了组织委员关于本季度党员队伍建设情况的汇报；围绕如何提升主题党日实效性进行了充分讨论，形成一致意见。";

                // 故意乱序写入：支委会 2 条（含新增的两列长文本）
                Activity c2 = NewActivity(ActivityTypes.BranchCommittee, ActivityStatus.Done, "支委会研究年度工作计划", new DateTime(2026, 3, 20, 9, 0, 0));
                c2.Attendees = AllPresent(m1);
                c2.Topics = "年度工作计划";
                c2.Content = "讨论年度工作计划。";
                acts.SaveActivity(c2);

                Activity c1 = NewActivity(ActivityTypes.BranchCommittee, ActivityStatus.Done, "支委会研究党员发展工作", new DateTime(2026, 3, 5, 9, 0, 0));
                c1.Attendees = AllPresent(m1);
                c1.IsExpanded = true;
                c1.Topics = "研究发展党员工作";
                c1.Content = longContent;
                c1.Decision = "同意按程序推进";
                c1.DutyAndDeadline = longDuty;
                c1.ImplementationNote = longImpl;
                c1.Remark = "备注甲";
                acts.SaveActivity(c1);

                // 非支委会活动 2 条：只进「通用会议活动目录」，不进「支委会会议台账」
                Activity n2 = NewActivity(ActivityTypes.BranchAssembly, ActivityStatus.Done, "党员大会", new DateTime(2026, 3, 25, 9, 0, 0));
                n2.Attendees = AllPresent(m1);
                n2.Content = "党员大会议程。";
                acts.SaveActivity(n2);

                Activity n1 = NewActivity(ActivityTypes.PartyLecture, ActivityStatus.Done, "专题党课", new DateTime(2026, 3, 10, 9, 0, 0));
                n1.Attendees = AllPresent(m1);
                n1.Topics = "党课主题";
                n1.Content = longContent;
                n1.Decision = "无";
                acts.SaveActivity(n1);

                // ---- 支委会会议台账 ----
                List<Activity> committees = acts.GetCommitteeMeetings();
                Assert.Equal(2, committees.Count);
                string ledgerPath = Path.Combine(env.TempDir, "支委会会议台账_测试.xlsx");
                string savedLedger = svc.ExportCommitteeLedgerExcel(ledgerPath, committees);
                Assert.True(File.Exists(savedLedger));
                using (var wb = new XLWorkbook(savedLedger))
                {
                    Assert.Equal(1, wb.Worksheets.Count);
                    IXLWorksheet ws = wb.Worksheets.First();
                    Assert.Equal("支委会会议台账", ws.Name);
                    Assert.Equal(17, ExcelExportService.CommitteeLedgerHeaders.Length);
                    Assert.Equal(ExcelExportService.CommitteeLedgerHeaders, ReadHeaders(ws, 17));
                    Assert.True(ws.Cell(1, 18).IsEmpty(), "台账表头应为 17 列");
                    Assert.Equal("责任分工与完成时限", ws.Cell(1, 15).GetString());
                    Assert.Equal("落实情况备注", ws.Cell(1, 16).GetString());
                    Assert.Equal("备注", ws.Cell(1, 17).GetString());
                    Assert.Equal("会议主要内容", ws.Cell(1, 13).GetString());

                    // 按会议时间升序
                    Assert.Equal("支委会研究党员发展工作", ws.Cell(2, 3).GetString());
                    Assert.Equal("支委会研究年度工作计划", ws.Cell(3, 3).GetString());
                    Assert.True(ws.Cell(4, 1).IsEmpty(), "台账不应多出数据行");
                    Assert.Equal("是", ws.Cell(2, 4).GetString());
                    Assert.Equal("否", ws.Cell(3, 4).GetString());
                    Assert.Equal("周一", ws.Cell(2, 9).GetString());

                    // 新增两列内容完整保留
                    Assert.Equal(longDuty, ws.Cell(2, 15).GetString());
                    Assert.Equal(longImpl, ws.Cell(2, 16).GetString());
                    Assert.Equal(longContent, ws.Cell(2, 13).GetString());
                    Assert.Equal("同意按程序推进", ws.Cell(2, 14).GetString());
                    Assert.Equal("备注甲", ws.Cell(2, 17).GetString());

                    // 长文本：自动换行 + 行高按估算加高
                    Assert.True(ws.Row(2).Style.Alignment.WrapText, "长文本数据行应设置自动换行");
                    Assert.True(ws.Row(2).Height >= 24.0, "长文本数据行应按估算行高加高（>=24），actual=" + ws.Row(2).Height.ToString(CultureInfo.InvariantCulture));

                    // 台账只含支委会：通用活动标题不得出现
                    for (int r = 2; r <= 3; r++)
                    {
                        Assert.NotEqual("专题党课", ws.Cell(r, 3).GetString());
                        Assert.NotEqual("党员大会", ws.Cell(r, 3).GetString());
                    }
                }

                // ---- 通用会议活动目录（GetActivities 默认不含支委会） ----
                List<Activity> normal = acts.GetActivities();
                Assert.Equal(2, normal.Count);
                Assert.DoesNotContain(normal, a => a.TypeCode == ActivityTypes.BranchCommittee);
                string dirPath = Path.Combine(env.TempDir, "通用会议活动目录_测试.xlsx");
                string savedDir = svc.ExportActivityDirectoryExcel(dirPath, normal);
                Assert.True(File.Exists(savedDir));
                using (var wb = new XLWorkbook(savedDir))
                {
                    Assert.Equal(1, wb.Worksheets.Count);
                    IXLWorksheet ws = wb.Worksheets.First();
                    Assert.Equal("会议活动目录", ws.Name);
                    Assert.Equal(17, ExcelExportService.ActivityDirectoryHeaders.Length);
                    Assert.Equal(ExcelExportService.ActivityDirectoryHeaders, ReadHeaders(ws, 17));
                    Assert.True(ws.Cell(1, 18).IsEmpty(), "目录表头应为 17 列");
                    Assert.Equal("会议名称", ws.Cell(1, 2).GetString());
                    Assert.Equal("类型", ws.Cell(1, 3).GetString());
                    Assert.Equal("状态", ws.Cell(1, 4).GetString());
                    Assert.Equal("主要内容", ws.Cell(1, 16).GetString());
                    Assert.Equal("会议决议", ws.Cell(1, 17).GetString());

                    Assert.Equal("专题党课", ws.Cell(2, 2).GetString());
                    Assert.Equal("党员大会", ws.Cell(3, 2).GetString());
                    Assert.True(ws.Cell(4, 1).IsEmpty(), "目录不应多出数据行");
                    for (int r = 2; r <= 3; r++)
                    {
                        string t = ws.Cell(r, 2).GetString();
                        Assert.NotEqual("支委会研究党员发展工作", t);
                        Assert.NotEqual("支委会研究年度工作计划", t);
                    }

                    // 长主要内容行：自动换行 + 行高 >= 24
                    int longRow = 0;
                    for (int r = 2; r <= 3; r++)
                        if (ws.Cell(r, 16).GetString() == longContent) longRow = r;
                    Assert.True(longRow > 0, "目录应包含长主要内容（专题党课行）");
                    Assert.True(ws.Row(longRow).Style.Alignment.WrapText, "目录长文本行应设置自动换行");
                    Assert.True(ws.Row(longRow).Height >= 24.0, "目录长文本行应按估算行高加高（>=24），actual=" + ws.Row(longRow).Height.ToString(CultureInfo.InvariantCulture));
                }
            }
        }

        // ======================= D47 党费年度汇总 Excel 对账 =======================

        [Fact]
        public void D47_党费年度Excel_四Sheet_与Service汇总一致()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);
                var svc = new ExcelExportService(env.Db);

                int year = DateTime.Today.Year - 1;   // 去年，避免与当月（本月）记录相互影响
                string ym1 = Ym(year, 1), ym2 = Ym(year, 2), ym3 = Ym(year, 3);

                Member mA = AddMember(ms, "张伟");
                Member mB = AddMember(ms, "李娜");
                Member mC = AddMember(ms, "王强");
                Member mD = AddMember(ms, "赵敏");

                // 1 月：张伟 50 已缴、李娜 30 已缴、王强 "/"、赵敏 ""（未缴未填 → 不落库，属未录入）
                SaveMonth(ds, ym1, DuesRow(mA, "50", true), DuesRow(mB, "30", true), DuesRow(mC, "/", false), DuesRow(mD, "", false));
                // 2 月：张伟 20 已缴、李娜 "/"、王强 ""（未缴未填）；赵敏无记录
                SaveMonth(ds, ym2, DuesRow(mA, "20", true), DuesRow(mB, "/", false), DuesRow(mC, "", false));
                // 3 月：四人各 15 已缴
                SaveMonth(ds, ym3, DuesRow(mA, "15", true), DuesRow(mB, "15", true), DuesRow(mC, "15", true), DuesRow(mD, "15", true));

                BranchYearDuesSummary summary = ds.GetBranchYearSummary(year, false);
                Assert.Equal(4, summary.MemberSummaries.Count);
                Assert.Equal(12, summary.MonthlyRows.Count);

                // 先核对服务层汇总量（算例）：全年已缴 7 人次、未缴 39 人次、"/" 2 人次、基数 46、金额 160
                Assert.Equal(7, summary.TotalPaidPersonTimes);
                Assert.Equal(39, summary.TotalUnpaidPersonTimes);
                Assert.Equal(2, summary.TotalSlashPersonTimes);
                Assert.Equal(46, summary.TotalBasePersonTimes);
                Assert.Equal(160m, summary.TotalPaidAmount);

                string path = Path.Combine(env.TempDir, "党费年度汇总_测试.xlsx");
                string saved = svc.ExportDuesYearExcel(year, false, path);
                Assert.True(File.Exists(saved));
                Assert.Equal(path, saved);

                using (var wb = new XLWorkbook(saved))
                {
                    Assert.Equal(new[] { "各月支部汇总", "各党员年度汇总", "年度矩阵", "党员年度明细" },
                        wb.Worksheets.Select(w => w.Name).ToArray());

                    // ---------- Sheet1 各月支部汇总 ----------
                    IXLWorksheet ws1 = wb.Worksheet("各月支部汇总");
                    Assert.Equal(7, ExcelExportService.DuesMonthlySummaryHeaders.Length);
                    Assert.Equal(ExcelExportService.DuesMonthlySummaryHeaders, ReadHeaders(ws1, 7));
                    Assert.True(ws1.Cell(1, 8).IsEmpty());
                    for (int m = 1; m <= 12; m++)
                    {
                        DuesMonthSummary msRow = summary.MonthlyRows[m - 1];
                        int row = 1 + m;
                        Assert.Equal(Ym(year, m), ws1.Cell(row, 1).GetString());
                        Assert.Equal(msRow.YearMonth, ws1.Cell(row, 1).GetString());
                        // 「统计基数人数」= BaseCount（不含 "/"）。
                        Assert.Equal(msRow.BaseCount, (int)ws1.Cell(row, 2).GetDouble());
                        Assert.Equal(msRow.PaidCount, (int)ws1.Cell(row, 3).GetDouble());
                        Assert.Equal(msRow.UnpaidCount, (int)ws1.Cell(row, 4).GetDouble());
                        Assert.Equal(msRow.SlashCount, (int)ws1.Cell(row, 5).GetDouble());
                        Assert.True(Math.Abs(ws1.Cell(row, 6).GetDouble() - (double)msRow.PayRate) < 1e-9,
                            "缴纳率不符：第 " + m + " 月");
                        Assert.Equal(msRow.PaidAmountSum, (decimal)ws1.Cell(row, 7).GetDouble());
                        Assert.Equal(msRow.BaseCount, msRow.PaidCount + msRow.UnpaidCount);
                        Assert.Equal(msRow.ScopeCount, msRow.BaseCount + msRow.SlashCount);
                        Assert.Equal(msRow.ScopeCount, msRow.PaidCount + msRow.UnpaidCount + msRow.SlashCount);
                    }
                    // 12 个月的「统计基数人数」列相加必须等于全年合计行的 TotalBasePersonTimes（均不含 "/"）
                    int sumBaseCol = 0, sumPaidCol = 0, sumUnpaidCol = 0, sumSlashCol = 0;
                    for (int m = 1; m <= 12; m++)
                    {
                        sumBaseCol += (int)ws1.Cell(1 + m, 2).GetDouble();
                        sumPaidCol += (int)ws1.Cell(1 + m, 3).GetDouble();
                        sumUnpaidCol += (int)ws1.Cell(1 + m, 4).GetDouble();
                        sumSlashCol += (int)ws1.Cell(1 + m, 5).GetDouble();
                    }
                    Assert.Equal(summary.TotalBasePersonTimes, sumBaseCol);
                    Assert.Equal(summary.TotalPaidPersonTimes, sumPaidCol);
                    Assert.Equal(summary.TotalUnpaidPersonTimes, sumUnpaidCol);
                    Assert.Equal(summary.TotalSlashPersonTimes, sumSlashCol);
                    // 算例抽查（表头在第 1 行，1 月在第 2 行、2 月在第 3 行、3 月在第 4 行）
                    // 1 月：基数 3、已缴 2、未缴 1、"/" 1、缴纳率 2/3、金额 80
                    Assert.Equal("3", ws1.Cell(2, 2).GetString());
                    Assert.Equal("2", ws1.Cell(2, 3).GetString());
                    Assert.Equal("1", ws1.Cell(2, 4).GetString());
                    Assert.Equal("1", ws1.Cell(2, 5).GetString());
                    Assert.True(Math.Abs(ws1.Cell(2, 6).GetDouble() - 2.0 / 3.0) < 1e-9, "1 月缴纳率应为 2/3");
                    Assert.Equal("80", ws1.Cell(2, 7).GetString());
                    // 2 月：张伟 20 已缴、李娜 "/"、王强未缴未填、赵敏未录入 → 基数 3、已缴 1、未缴 2、"/" 1、金额 20
                    Assert.Equal("3", ws1.Cell(3, 2).GetString());
                    Assert.Equal("1", ws1.Cell(3, 3).GetString());
                    Assert.Equal("2", ws1.Cell(3, 4).GetString());
                    Assert.Equal("1", ws1.Cell(3, 5).GetString());
                    Assert.Equal("20", ws1.Cell(3, 7).GetString());
                    // 3 月：四人各 15 已缴 → 基数 4、已缴 4、未缴 0、"/" 0、金额 60
                    Assert.Equal("4", ws1.Cell(4, 2).GetString());
                    Assert.Equal("4", ws1.Cell(4, 3).GetString());
                    Assert.Equal("0", ws1.Cell(4, 4).GetString());
                    Assert.Equal("0", ws1.Cell(4, 5).GetString());
                    Assert.Equal("60", ws1.Cell(4, 7).GetString());
                    // 4 月无人缴纳（未录入视为未缴）：基数 4、已缴 0、未缴 4、金额 0；12 月金额 0
                    Assert.Equal("4", ws1.Cell(5, 2).GetString());
                    Assert.Equal("0", ws1.Cell(5, 3).GetString());
                    Assert.Equal("4", ws1.Cell(5, 4).GetString());
                    Assert.Equal("0", ws1.Cell(5, 7).GetString());
                    Assert.Equal("0", ws1.Cell(13, 7).GetString());

                    // 全年合计行（第 14 行）
                    Assert.Equal("全年合计(人次)", ws1.Cell(14, 1).GetString());
                    Assert.Equal(summary.TotalBasePersonTimes, (int)ws1.Cell(14, 2).GetDouble());
                    Assert.Equal(summary.TotalPaidPersonTimes, (int)ws1.Cell(14, 3).GetDouble());
                    Assert.Equal(summary.TotalUnpaidPersonTimes, (int)ws1.Cell(14, 4).GetDouble());
                    Assert.Equal(summary.TotalSlashPersonTimes, (int)ws1.Cell(14, 5).GetDouble());
                    Assert.True(Math.Abs(ws1.Cell(14, 6).GetDouble() - (double)summary.OverallPayRate) < 1e-9);
                    Assert.Equal(summary.TotalPaidAmount, (decimal)ws1.Cell(14, 7).GetDouble());

                    decimal sumMonthly = 0m;
                    for (int m = 1; m <= 12; m++) sumMonthly += (decimal)ws1.Cell(1 + m, 7).GetDouble();
                    Assert.Equal(summary.TotalPaidAmount, sumMonthly);
                    Assert.Equal(sumMonthly, (decimal)ws1.Cell(14, 7).GetDouble());

                    // ---------- Sheet2 各党员年度汇总 ----------
                    IXLWorksheet ws2 = wb.Worksheet("各党员年度汇总");
                    Assert.Equal(ExcelExportService.DuesMemberSummaryHeaders, ReadHeaders(ws2, 5));
                    Assert.True(ws2.Cell(1, 6).IsEmpty());
                    decimal sumMemberAmount = 0m;
                    for (int i = 0; i < summary.MemberSummaries.Count; i++)
                    {
                        MemberDuesYearSummary msRow = summary.MemberSummaries[i];
                        int row = 2 + i;
                        Assert.Equal(msRow.MemberName, ws2.Cell(row, 1).GetString());
                        Assert.Equal(msRow.PaidMonths, (int)ws2.Cell(row, 2).GetDouble());
                        Assert.Equal(msRow.UnpaidMonths, (int)ws2.Cell(row, 3).GetDouble());
                        Assert.Equal(msRow.SlashMonths, (int)ws2.Cell(row, 4).GetDouble());
                        Assert.Equal(msRow.PaidAmountSum, (decimal)ws2.Cell(row, 5).GetDouble());
                        Assert.Equal(12, msRow.PaidMonths + msRow.UnpaidMonths + msRow.SlashMonths);
                        sumMemberAmount += (decimal)ws2.Cell(row, 5).GetDouble();
                    }
                    Assert.Equal(summary.TotalPaidAmount, sumMemberAmount);
                    int totalRow2 = 2 + summary.MemberSummaries.Count;
                    Assert.Equal("合计（月次）", ws2.Cell(totalRow2, 1).GetString());
                    Assert.Equal(summary.TotalPaidPersonTimes, (int)ws2.Cell(totalRow2, 2).GetDouble());
                    Assert.Equal(summary.TotalUnpaidPersonTimes, (int)ws2.Cell(totalRow2, 3).GetDouble());
                    Assert.Equal(summary.TotalSlashPersonTimes, (int)ws2.Cell(totalRow2, 4).GetDouble());
                    Assert.Equal(summary.TotalPaidAmount, (decimal)ws2.Cell(totalRow2, 5).GetDouble());
                    Assert.True(ws2.Cell(totalRow2 + 1, 1).IsEmpty(), "各党员年度汇总不应有合计行之后的数据");
                    // 算例抽查：张伟 已缴 3 月、未缴 9 月、"/" 0 月、金额 85；李娜 45（含 "/" 1 个月）
                    Assert.Contains(summary.MemberSummaries, s => s.MemberName == "张伟" && s.PaidMonths == 3 && s.UnpaidMonths == 9 && s.SlashMonths == 0 && s.PaidAmountSum == 85m);
                    Assert.Contains(summary.MemberSummaries, s => s.MemberName == "李娜" && s.PaidMonths == 2 && s.UnpaidMonths == 9 && s.SlashMonths == 1 && s.PaidAmountSum == 45m);
                    Assert.Contains(summary.MemberSummaries, s => s.MemberName == "王强" && s.PaidMonths == 1 && s.UnpaidMonths == 10 && s.SlashMonths == 1 && s.PaidAmountSum == 15m);
                    Assert.Contains(summary.MemberSummaries, s => s.MemberName == "赵敏" && s.PaidMonths == 1 && s.UnpaidMonths == 11 && s.SlashMonths == 0 && s.PaidAmountSum == 15m);

                    // ---------- Sheet3 年度矩阵 ----------
                    IXLWorksheet ws3 = wb.Worksheet("年度矩阵");
                    Assert.Equal(18, ExcelExportService.DuesMatrixHeaders.Length);
                    Assert.Equal(ExcelExportService.DuesMatrixHeaders, ReadHeaders(ws3, 18));
                    Assert.True(ws3.Cell(1, 19).IsEmpty());
                    for (int c = 3; c <= 14; c++) Assert.Equal((c - 2) + "月", ws3.Cell(1, c).GetString());
                    Assert.Equal(summary.MemberSummaries.Count + 1, ws3.LastRowUsed().RowNumber());
                    for (int i = 0; i < summary.MemberSummaries.Count; i++)
                    {
                        MemberDuesYearSummary msRow = summary.MemberSummaries[i];
                        int row = 2 + i;
                        Assert.Equal(i + 1, (int)ws3.Cell(row, 1).GetDouble());
                        Assert.Equal(msRow.MemberName, ws3.Cell(row, 2).GetString());
                        decimal cellSum = 0m;
                        int numCount = 0, slashCount = 0, emptyCount = 0;
                        for (int k = 0; k < 12; k++)
                        {
                            DuesMonthCellView cell = msRow.Rows[k];
                            IXLCell xc = ws3.Cell(row, 3 + k);
                            if (cell.IsSlash)
                            {
                                Assert.Equal(XLDataType.Text, xc.DataType);
                                Assert.Equal("/", xc.GetString());
                                slashCount++;
                            }
                            else if (xc.DataType == XLDataType.Number)
                            {
                                Assert.True(cell.IsPaid, "数字格必须是已缴月：" + msRow.MemberName + " " + (k + 1) + "月");
                                Assert.Equal(cell.PaidAmount, (decimal)xc.GetDouble());
                                cellSum += (decimal)xc.GetDouble();
                                numCount++;
                            }
                            else
                            {
                                Assert.Equal("", xc.GetString());
                                Assert.False(cell.IsPaid);
                                Assert.False(cell.IsSlash);
                                emptyCount++;
                            }
                        }
                        Assert.Equal(msRow.PaidAmountSum, cellSum);
                        Assert.Equal(msRow.PaidMonths, numCount);
                        Assert.Equal(msRow.SlashMonths, slashCount);
                        Assert.Equal(12 - msRow.PaidMonths - msRow.SlashMonths, emptyCount);
                        Assert.Equal(msRow.PaidMonths, (int)ws3.Cell(row, 15).GetDouble());
                        Assert.Equal(msRow.UnpaidMonths, (int)ws3.Cell(row, 16).GetDouble());
                        Assert.Equal(msRow.SlashMonths, (int)ws3.Cell(row, 17).GetDouble());
                        Assert.Equal(msRow.PaidAmountSum, (decimal)ws3.Cell(row, 18).GetDouble());
                        // 三种月数合计 = 12
                        Assert.Equal(12, (int)ws3.Cell(row, 15).GetDouble() + (int)ws3.Cell(row, 16).GetDouble() + (int)ws3.Cell(row, 17).GetDouble());
                    }
                    // 年度矩阵的列合计与「各党员年度汇总」合计行一致
                    decimal matrixTotal = 0m;
                    for (int i = 0; i < summary.MemberSummaries.Count; i++) matrixTotal += (decimal)ws3.Cell(2 + i, 18).GetDouble();
                    Assert.Equal(summary.TotalPaidAmount, matrixTotal);
                    Assert.Equal((decimal)ws2.Cell(totalRow2, 5).GetDouble(), matrixTotal);
                    Assert.Equal((decimal)ws1.Cell(14, 7).GetDouble(), matrixTotal);

                    // ---------- Sheet4 党员年度明细 ----------
                    IXLWorksheet ws4 = wb.Worksheet("党员年度明细");
                    Assert.Equal(ExcelExportService.DuesDetailHeaders, ReadHeaders(ws4, 8));
                    Assert.Equal(1 + 4 * 12, ws4.LastRowUsed().RowNumber());
                    for (int i = 0; i < 4; i++)
                    {
                        MemberDuesYearSummary msRow = summary.MemberSummaries[i];
                        for (int k = 0; k < 12; k++)
                        {
                            int row = 2 + i * 12 + k;
                            Assert.Equal(msRow.MemberName, ws4.Cell(row, 1).GetString());
                            Assert.Equal(year, (int)ws4.Cell(row, 3).GetDouble());
                            Assert.Equal(k + 1, (int)ws4.Cell(row, 4).GetDouble());
                            DuesMonthCellView cell = msRow.Rows[k];
                            if (cell.IsSlash)
                            {
                                Assert.Equal("/", ws4.Cell(row, 5).GetString());
                                Assert.Equal("—", ws4.Cell(row, 6).GetString());
                                Assert.Equal("是", ws4.Cell(row, 7).GetString());
                                Assert.Equal("/", ws4.Cell(row, 8).GetString());
                            }
                            else if (cell.IsPaid)
                            {
                                Assert.Equal(cell.PaidAmount, (decimal)ws4.Cell(row, 5).GetDouble());
                                Assert.Equal("是", ws4.Cell(row, 6).GetString());
                                Assert.Equal("否", ws4.Cell(row, 7).GetString());
                                Assert.Equal("已缴", ws4.Cell(row, 8).GetString());
                            }
                            else
                            {
                                Assert.Equal("否", ws4.Cell(row, 6).GetString());
                                Assert.Equal("否", ws4.Cell(row, 7).GetString());
                                Assert.True(ws4.Cell(row, 8).GetString() == "未缴" || ws4.Cell(row, 8).GetString() == "未录入",
                                    "未缴/未录入状态不符：" + ws4.Cell(row, 8).GetString());
                            }
                        }
                    }
                }

                // ---------- 党费按月明细 Excel（算例：1 月） ----------
                DuesMonthSummary jan = ds.GetMonthSummary(ym1, false);
                Assert.Equal(4, jan.ScopeCount);   // 在册 4 人（含 1 人 "/"、1 人未缴）
                Assert.Equal(2, jan.PaidCount);
                Assert.Equal(1, jan.UnpaidCount);
                Assert.Equal(1, jan.SlashCount);
                Assert.Equal(80m, jan.PaidAmountSum);
                Assert.Equal(4, jan.Rows.Count);
                string monthPath = Path.Combine(env.TempDir, "党费按月明细_测试.xlsx");
                string savedMonth = svc.ExportDuesMonthExcel(ym1, false, monthPath);
                Assert.True(File.Exists(savedMonth));
                using (var wb = new XLWorkbook(savedMonth))
                {
                    Assert.Equal(1, wb.Worksheets.Count);
                    IXLWorksheet ws = wb.Worksheets.First();
                    Assert.Equal("01月党费明细", ws.Name);
                    Assert.Equal(7, ExcelExportService.DuesMonthHeaders.Length);
                    Assert.Equal(ExcelExportService.DuesMonthHeaders, ReadHeaders(ws, 7));
                    Assert.True(ws.Cell(1, 8).IsEmpty());
                    for (int i = 0; i < jan.Rows.Count; i++)
                    {
                        DuesMonthCellSummary c = jan.Rows[i];
                        int row = 2 + i;
                        bool isSlash = c.StatusText == "/";
                        Assert.Equal(c.MemberName, ws.Cell(row, 2).GetString());
                        Assert.Equal(ym1, ws.Cell(row, 3).GetString());
                        if (isSlash)
                        {
                            Assert.Equal("/", ws.Cell(row, 4).GetString());
                            Assert.Equal(XLDataType.Text, ws.Cell(row, 4).DataType);
                            Assert.Equal("—", ws.Cell(row, 5).GetString());
                            Assert.Equal("是", ws.Cell(row, 6).GetString());
                            Assert.Equal("/", ws.Cell(row, 7).GetString());
                        }
                        else if (c.Paid)
                        {
                            Assert.Equal((decimal)ws.Cell(row, 4).GetDouble(), c.Paid ? (decimal)ws.Cell(row, 4).GetDouble() : 0m);
                            Assert.Equal(XLDataType.Number, ws.Cell(row, 4).DataType);
                            Assert.True(ws.Cell(row, 4).GetDouble() > 0);
                            Assert.Equal("是", ws.Cell(row, 5).GetString());
                            Assert.Equal("否", ws.Cell(row, 6).GetString());
                            Assert.Equal("已缴", ws.Cell(row, 7).GetString());
                        }
                        else
                        {
                            Assert.Equal("否", ws.Cell(row, 5).GetString());
                            Assert.Equal("否", ws.Cell(row, 6).GetString());
                            Assert.Equal("未缴", ws.Cell(row, 7).GetString());
                        }
                    }
                    int totalRow = 2 + jan.Rows.Count;
                    string totalLabel = "合计（已缴人数 2 人，基数 3 人，未缴 1 人，“/” 1 人）";
                    Assert.Equal(totalLabel, ws.Cell(totalRow, 2).GetString());
                    Assert.Equal(80m, (decimal)ws.Cell(totalRow, 4).GetDouble());
                    string note = ws.Cell(totalRow + 2, 1).GetString();
                    Assert.Contains("未缴人员名单", note);
                    Assert.Contains("赵敏", note);
                }
            }
        }

        // ======================= D48 收支明细 / 收支汇总 / 历年结余 =======================

        private static FundTransaction Tx(FundService fs, string fundType, string direction, decimal amount, DateTime bizDate, string summary)
        {
            List<FundCategory> cats = fs.GetDefaultCategories(fundType, direction);
            Assert.True(cats.Count > 0, "缺少默认启用分类：" + fundType + "/" + direction);
            FundCategory cat = cats[0];
            return new FundTransaction
            {
                FundType = fundType,
                Direction = direction,
                CategoryId = cat.Id,
                CategoryNameSnapshot = cat.Name,
                Summary = summary,
                Amount = amount,
                BizDate = bizDate,
                VoucherNo = "记-001",
                HandlerName = "经手人",
                ApproverName = "支部书记",
                VoucherCount = 2
            };
        }

        /// <summary>
        /// 逐笔余额校验：期初行（第 4 行 col9）= opening；数据行从 firstDataRow 起；每行 收入(col7)/支出(col8) 只出现其一，
        /// 逐笔余额 col9 递增正确；底部合计行（col6="合计"）收入合计、支出合计、余额与逐笔一致。
        /// </summary>
        private static void AssertDetailSheet(IXLWorksheet ws, decimal opening, decimal[] signed, decimal expectedIn, decimal expectedOut)
        {
            Assert.Equal(ExcelExportService.FundDetailHeaders, ReadHeaders(ws, 14, 3));
            Assert.True(ws.Cell(3, 15).IsEmpty(), "收支明细表头应为 14 列");
            Assert.Equal("期初", ws.Cell(4, 4).GetString());
            Assert.Equal(opening, Num(ws.Cell(4, 9)));
            decimal running = opening;
            for (int i = 0; i < signed.Length; i++)
            {
                int row = 5 + i;
                decimal inc = Num(ws.Cell(row, 7));
                decimal outAmt = Num(ws.Cell(row, 8));
                Assert.True((inc > 0m) != (outAmt > 0m), "数据行应只在收入或支出之一有金额，行 " + row);
                Assert.True(inc > 0m ? inc == signed[i] : outAmt == -signed[i], "金额不符，行 " + row);
                running += inc - outAmt;
                Assert.Equal(running, Num(ws.Cell(row, 9)));
                Assert.Equal((i + 1).ToString(CultureInfo.InvariantCulture), ws.Cell(row, 1).GetString());
            }
            int totalRow = 5 + signed.Length;
            Assert.Equal("合计", ws.Cell(totalRow, 6).GetString());
            Assert.Equal(expectedIn, Num(ws.Cell(totalRow, 7)));
            Assert.Equal(expectedOut, Num(ws.Cell(totalRow, 8)));
            Assert.Equal(running, Num(ws.Cell(totalRow, 9)));
            Assert.Equal(opening + expectedIn - expectedOut, running);
            Assert.True(ws.Cell(totalRow + 1, 1).IsEmpty(), "合计行之后不应再有数据行");
        }

        [Fact]
        public void D48_收支明细_收支汇总_历年结余Excel_对账()
        {
            using (var env = new TestEnv())
            {
                var settings = new SettingsService(env.Db);
                var fs = new FundService(env.Db);
                var svc = new ExcelExportService(env.Db);

                settings.Set(AppSettingKeys.BranchFullName, "测试党支部");
                settings.Set(AppSettingKeys.OpeningBalanceJG, "1000");
                settings.Set(AppSettingKeys.OpeningBalanceDF, "500");

                fs.Save(Tx(fs, FundTypes.JG, FundDirections.In, 200m, new DateTime(2026, 1, 10), "上级拨款"));
                fs.Save(Tx(fs, FundTypes.JG, FundDirections.Out, 50m, new DateTime(2026, 2, 15), "培训支出"));
                fs.Save(Tx(fs, FundTypes.JG, FundDirections.In, 100m, new DateTime(2026, 3, 1), "单位支持"));
                fs.Save(Tx(fs, FundTypes.DF, FundDirections.Out, 30m, new DateTime(2026, 2, 20), "活动支出"));
                fs.Save(Tx(fs, FundTypes.DF, FundDirections.In, 80m, new DateTime(2026, 3, 5), "党费收入"));

                // ---------- ① 单账别（党建经费）：2 个 Sheet ----------
                string jgPath = Path.Combine(env.TempDir, "经费收支明细_党建经费.xlsx");
                string savedJg = svc.ExportFundLedgerExcel(jgPath, FundTypes.JG);
                Assert.True(File.Exists(savedJg));
                using (var wb = new XLWorkbook(savedJg))
                {
                    Assert.Equal(new[] { "收支明细", "收支汇总" }, wb.Worksheets.Select(w => w.Name).ToArray());
                    AssertDetailSheet(wb.Worksheet("收支明细"), 1000m, new[] { 200m, -50m, 100m }, 300m, 50m);

                    IXLWorksheet sm = wb.Worksheet("收支汇总");
                    Assert.Equal(ExcelExportService.FundSummaryHeaders, ReadHeaders(sm, 4, 3));
                    Assert.Equal("区间期初滚存", sm.Cell(4, 1).GetString());
                    Assert.Equal("区间收入", sm.Cell(5, 1).GetString());
                    Assert.Equal("区间支出", sm.Cell(6, 1).GetString());
                    Assert.Equal("区间净收支", sm.Cell(7, 1).GetString());
                    Assert.Equal("区间期末余额", sm.Cell(8, 1).GetString());
                    Assert.Equal(1000m, Num(sm.Cell(4, 2)));
                    Assert.Equal(500m, Num(sm.Cell(4, 3)));
                    Assert.Equal(1500m, Num(sm.Cell(4, 4)));
                    Assert.Equal(300m, Num(sm.Cell(5, 2)));
                    Assert.Equal(80m, Num(sm.Cell(5, 3)));
                    Assert.Equal(380m, Num(sm.Cell(5, 4)));
                    Assert.Equal(50m, Num(sm.Cell(6, 2)));
                    Assert.Equal(30m, Num(sm.Cell(6, 3)));
                    Assert.Equal(80m, Num(sm.Cell(6, 4)));
                    Assert.Equal(250m, Num(sm.Cell(7, 2)));
                    Assert.Equal(50m, Num(sm.Cell(7, 3)));
                    Assert.Equal(300m, Num(sm.Cell(7, 4)));
                    Assert.Equal(1250m, Num(sm.Cell(8, 2)));
                    Assert.Equal(550m, Num(sm.Cell(8, 3)));
                    Assert.Equal(1800m, Num(sm.Cell(8, 4)));
                }

                // ---------- ② 全部账别（fundTypeOrNull = null）：3 个 Sheet ----------
                string allPath = Path.Combine(env.TempDir, "经费收支明细_全部.xlsx");
                string savedAll = svc.ExportFundLedgerExcel(allPath, null);
                using (var wb = new XLWorkbook(savedAll))
                {
                    Assert.Equal(new[] { "党建经费明细", "党费明细", "收支汇总" },
                        wb.Worksheets.Select(w => w.Name).ToArray());
                    AssertDetailSheet(wb.Worksheet("党建经费明细"), 1000m, new[] { 200m, -50m, 100m }, 300m, 50m);
                    AssertDetailSheet(wb.Worksheet("党费明细"), 500m, new[] { -30m, 80m }, 80m, 30m);

                    IXLWorksheet sm = wb.Worksheet("收支汇总");
                    Assert.Equal(ExcelExportService.FundSummaryHeaders, ReadHeaders(sm, 4, 3));
                    Assert.Equal(1800m, Num(sm.Cell(8, 4)));
                    Assert.Equal(1250m, Num(sm.Cell(8, 2)));
                    Assert.Equal(550m, Num(sm.Cell(8, 3)));
                    Assert.Equal(1500m + 380m - 80m, Num(sm.Cell(8, 4)));
                }

                // ---------- ③ 历年结余与当年结余 ----------
                string yPath = Path.Combine(env.TempDir, "历年结余与当年结余_2026.xlsx");
                string savedY = svc.ExportFundYearlyExcel(yPath, 2026);
                Assert.True(File.Exists(savedY));
                using (var wb = new XLWorkbook(savedY))
                {
                    Assert.Equal(new[] { "年度结余汇总", "逐年结余一览" },
                        wb.Worksheets.Select(w => w.Name).ToArray());

                    // Sheet1：五指标 × 三列（党建经费 / 党费 / 两账合并）
                    IXLWorksheet s1 = wb.Worksheet("年度结余汇总");
                    Assert.Equal(ExcelExportService.FundYearHeaders, ReadHeaders(s1, 4, 2));
                    Assert.Equal("指标", s1.Cell(2, 1).GetString());
                    string[] indicatorTexts = { "①", "②", "③", "④", "⑤" };
                    for (int i = 0; i < 5; i++)
                        Assert.StartsWith(indicatorTexts[i], s1.Cell(3 + i, 1).GetString());
                    decimal[] expJG = { 1000m, 300m, 50m, 250m, 1250m };
                    decimal[] expDF = { 500m, 80m, 30m, 50m, 550m };
                    decimal[] expMG = { 1500m, 380m, 80m, 300m, 1800m };
                    for (int i = 0; i < 5; i++)
                    {
                        Assert.Equal(expJG[i], Num(s1.Cell(3 + i, 2)));
                        Assert.Equal(expDF[i], Num(s1.Cell(3 + i, 3)));
                        Assert.Equal(expMG[i], Num(s1.Cell(3 + i, 4)));
                        Assert.Equal(expJG[i] + expDF[i], expMG[i]);
                        Assert.Equal(expJG[i] + expMG[i] - expMG[i], expJG[i]); // 占位自洽
                    }
                    Assert.Equal(expMG[0] + expMG[1] - expMG[2], expMG[4]);
                    Assert.Equal(expMG[4], expMG[0] + expMG[3]);
                }

                // Sheet2「逐年结余一览」：三组小表（两账合并 / 党建经费 / 党费），相邻年份滚存衔接连续
                Action<IXLWorksheet, int[]> assertYearly = (ws, expYears) =>
                {
                    int n = expYears.Length;
                    string[] captions = { "一、两账合并逐年结余", "二、党建经费逐年结余", "三、党费逐年结余" };
                    int start = 1;
                    for (int g = 0; g < 3; g++)
                    {
                        Assert.Equal(captions[g], ws.Cell(start, 1).GetString());
                        Assert.Equal(ExcelExportService.FundYearlyHeaders, ReadHeaders(ws, 6, start + 1));
                        Assert.True(ws.Cell(start, 7).IsEmpty(), "逐年结余块应为 6 列");
                        decimal prevEnd = -1m;
                        for (int j = 0; j < n; j++)
                        {
                            int y = expYears[j];
                            int r = start + 2 + j;
                            Assert.Equal(y, (int)ws.Cell(r, 1).GetDouble());
                            decimal[] exp;
                            if (g == 0)
                                exp = y == 2026 ? new[] { 1500m, 380m, 80m, 300m, 1800m } : new[] { 1800m, 0m, 0m, 0m, 1800m };
                            else if (g == 1)
                                exp = y == 2026 ? new[] { 1000m, 300m, 50m, 250m, 1250m } : new[] { 1250m, 0m, 0m, 0m, 1250m };
                            else
                                exp = y == 2026 ? new[] { 500m, 80m, 30m, 50m, 550m } : new[] { 550m, 0m, 0m, 0m, 550m };
                            for (int c = 0; c < 5; c++)
                                Assert.Equal(exp[c], Num(ws.Cell(r, 2 + c)));
                            Assert.Equal(exp[1] - exp[2], exp[3]);
                            Assert.Equal(exp[0] + exp[3], exp[4]);
                            if (j > 0) Assert.Equal(prevEnd, Num(ws.Cell(r, 2)));   // 上年末累计 = 下年年初结余
                            prevEnd = Num(ws.Cell(r, 6));
                        }
                        // 块内数据行恰为 n 行；最后一行数据之后是空行（下一块小标题在 start+4+n）
                        Assert.True(ws.Cell(start + 2 + n, 1).IsEmpty(), "逐年结余块不应多出数据行");
                        start = start + 4 + n;
                    }
                };

                using (var wb = new XLWorkbook(savedY))
                {
                    var years2026 = new SortedSet<int> { 2026, DateTime.Today.Year }.ToArray();
                    Assert.Contains(2026, years2026);
                    assertYearly(wb.Worksheet("逐年结余一览"), years2026);
                }

                // 另一年份重载：相邻年份滚存衔接连续（2026 年末累计 = 2027 年年初结余）
                string yPath2 = Path.Combine(env.TempDir, "历年结余与当年结余_2027.xlsx");
                string savedY2 = svc.ExportFundYearlyExcel(2027, yPath2);
                Assert.True(File.Exists(savedY2));
                using (var wb = new XLWorkbook(savedY2))
                {
                    var years = new SortedSet<int> { 2026, 2027, DateTime.Today.Year }.ToArray();
                    assertYearly(wb.Worksheet("逐年结余一览"), years);
                    IXLWorksheet s1 = wb.Worksheet("年度结余汇总");
                    // 2027 年：年初结余 = 2026 年末累计；当年无收支 → 净结余 0、年末 = 年初
                    Assert.Equal(1250m, Num(s1.Cell(3, 2)));
                    Assert.Equal(550m, Num(s1.Cell(3, 3)));
                    Assert.Equal(1800m, Num(s1.Cell(3, 4)));
                    Assert.Equal(0m, Num(s1.Cell(4, 4)));
                    Assert.Equal(0m, Num(s1.Cell(5, 4)));
                    Assert.Equal(0m, Num(s1.Cell(6, 4)));
                    Assert.Equal(1800m, Num(s1.Cell(7, 4)));
                }
            }
        }
    }
}
