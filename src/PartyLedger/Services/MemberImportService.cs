using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using PartyLedger.Core;
using PartyLedger.Data;
using PartyLedger.Export;
using PartyLedger.Models;
using PartyLedger.Utils;

namespace PartyLedger.Services
{
    /// <summary>
    /// 党员 10 列精简模板 Excel 批量导入（计划 §8.8）：
    /// 模板生成（GenerateTemplate）、读取校验与预览（ParseForPreview）、事务导入（ExecuteImport）、错误报告导出（ExportErrorReport）。
    /// 本服务不弹任何对话框、不接触 UI；保存位置由调用方传入（传空则落到 AppPaths.ExportDir 下的默认文件名）。
    /// 所有 Excel 写入均经 ExcelCellHelper（文本一律 "'" + 文本 且格式为 "@"），18 位身份证号不丢位。
    /// </summary>
    public class MemberImportService
    {
        // ── 固定表头 / 列宽（计划 §8.8）───────────────────────────────────────────────
        /// <summary>导入模板固定 10 列表头（不带 *）。</summary>
        public static readonly string[] ImportHeaders =
        {
            "姓名", "身份证号", "联系电话", "工作单位", "行政职务", "单位地址", "入党时间", "进入本支部日期", "转出本支部日期", "备注"
        };

        /// <summary>导入模板列宽（与 10 列表头一一对应）。</summary>
        public static readonly double[] ImportWidths = { 12, 24, 15, 24, 14, 28, 12, 14, 14, 24 };

        /// <summary>错误报告 11 列表头：原 10 列 + 「未导入原因」。</summary>
        public static readonly string[] ErrorHeaders = BuildErrorHeaders();

        /// <summary>错误报告列宽（11 列）。</summary>
        public static readonly double[] ErrorWidths = { 12, 24, 15, 24, 14, 28, 12, 14, 14, 24, 52 };

        /// <summary>「填写说明」Sheet 的 4 列表头。</summary>
        public static readonly string[] GuideHeaders = { "字段名", "是否必填", "格式与规则", "示例" };

        /// <summary>「填写说明」Sheet 的 4 列列宽。</summary>
        public static readonly double[] GuideWidths = { 16, 12, 70, 26 };

        public const string ImportSheetName = "党员导入表";
        public const string GuideSheetName = "填写说明";
        public const string ErrorReportSheetName = "未导入数据";
        public const string TemplateFileName = "党员导入模板.xlsx";
        /// <summary>模板预置的数据行数（第 2~501 行，共 500 行）。</summary>
        public const int TemplateDataRowCount = 500;
        /// <summary>模板最后一个预置行号（1 行表头 + 500 行数据区）。</summary>
        public const int TemplateLastRow = 1 + TemplateDataRowCount;
        public const int ColumnCount = 10;

        // 旧命名别名（保持向后兼容）
        public static readonly string[] TemplateHeaders = ImportHeaders;
        public static readonly double[] TemplateWidths = ImportWidths;
        public static readonly string[] ErrorReportHeaders = ErrorHeaders;
        public const string TemplateSheetName = ImportSheetName;
        public const int TemplateRowCount = TemplateDataRowCount;

        /// <summary>填写说明页的红色加粗提示行（计划 §8.8 原文）。</summary>
        public const string GuideHint = "请勿修改 Sheet“党员导入表”第1行表头文字（可调整列顺序）；身份证号请用文本格式录入；Sheet1 第2行起直接填写党员，系统会自动跳过完全空白行。";

        /// <summary>身份证列被识别为数值格式时的行错误（计划 §8.8 原文）。</summary>
        public const string NumericIdCardError = "身份证号被识别为数值格式（Excel 仅 15 位精度会导致后几位变成 0），请将单元格格式设为『文本』后重新输入";

        private const string MissingHeaderMessage = "缺少必需表头列（姓名/身份证号），请使用系统生成的导入模板。";

        private readonly DbContext _db;
        private readonly MemberRepo _repo;
        private readonly MemberService _members;

        public MemberImportService(DbContext db = null)
        {
            _db = db ?? new DbContext();
            _repo = new MemberRepo(_db);
            _members = new MemberService(_db, _repo);
        }

        private static string[] BuildErrorHeaders()
        {
            string[] arr = new string[ImportHeaders.Length + 1];
            Array.Copy(ImportHeaders, arr, ImportHeaders.Length);
            arr[ImportHeaders.Length] = "未导入原因";
            return arr;
        }

        // ══════════════════════════════════════════════════════════════════════════
        // 一、模板生成
        // ══════════════════════════════════════════════════════════════════════════

        /// <summary>建议的模板文件名：「党员导入模板.xlsx」。</summary>
        public static string SuggestTemplateFileName()
        {
            return TemplateFileName;
        }

        /// <summary>建议的错误报告文件名：「党员导入错误报告_yyyyMMdd_HHmmss.xlsx」。</summary>
        public static string SuggestErrorReportFileName()
        {
            return "党员导入错误报告_" + DateTime.Now.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture) + ".xlsx";
        }

        /// <summary>下载/生成党员 10 列批量导入模板（GenerateTemplate 的别名，供 UI「下载模板」按钮调用）。返回实际保存的完整路径。</summary>
        public string DownloadTemplate(string savePath = null)
        {
            return GenerateTemplate(savePath);
        }

        /// <summary>
        /// 生成党员 10 列批量导入模板（计划 §8.8）：
        /// Sheet1「党员导入表」：第 1 行 10 个表头（不带 *，深红底白字加粗居中，行高 26），冻结首行；
        /// 第 2~501 行预置格式——身份证号列（按表头数组下标计算）与联系电话列为文本格式 "@"，三个日期列也为 "@"，数据区不写任何值；
        /// 不放数据验证、不用命名区域。Sheet2「填写说明」：4 列说明表 + 红色加粗提示行。
        /// savePath 为空时保存到 AppPaths.ExportDir\党员导入模板.xlsx；不弹保存对话框；返回实际保存的完整路径。
        /// </summary>
        public string GenerateTemplate(string savePath = null)
        {
            string target = ResolveExportPath(savePath, TemplateFileName);
            XLWorkbook wb = ExcelBuilder.CreateWorkbook();
            using (wb)
            {
                IXLWorksheet ws = wb.Worksheets.Add(ImportSheetName);
                // 第 1 行表头：深红底白字加粗居中，行高 26
                ExcelBuilder.WriteHeader(ws, 1, ImportHeaders, ImportWidths);
                ws.Row(1).Height = ExcelBuilder.HeaderRowHeight;

                // 按表头数组下标定位关键列，不手写死列号
                int idCol = Array.IndexOf(ImportHeaders, "身份证号") + 1;
                int phoneCol = Array.IndexOf(ImportHeaders, "联系电话") + 1;
                int[] dateCols =
                {
                    Array.IndexOf(ImportHeaders, "入党时间") + 1,
                    Array.IndexOf(ImportHeaders, "进入本支部日期") + 1,
                    Array.IndexOf(ImportHeaders, "转出本支部日期") + 1
                };

                // 第 2~501 行预置格式：只设数字格式 "@"，不写任何值（数据区严禁示例行）
                for (int r = 2; r <= TemplateLastRow; r++)
                {
                    if (idCol > 0) ws.Cell(r, idCol).Style.NumberFormat.Format = "@";
                    if (phoneCol > 0) ws.Cell(r, phoneCol).Style.NumberFormat.Format = "@";
                    for (int i = 0; i < dateCols.Length; i++)
                    {
                        if (dateCols[i] > 0) ws.Cell(r, dateCols[i]).Style.NumberFormat.Format = "@";
                    }
                    ws.Row(r).Height = 18.0;
                }

                // 冻结首行（只冻结第 1 行，不冻结列）
                ExcelBuilder.Freeze(ws, 1, 0);

                BuildGuideSheet(wb.Worksheets.Add(GuideSheetName));
                SaveWorkbook(wb, target);
            }
            Logger.Info("已生成党员批量导入模板：" + target);
            return target;
        }

        /// <summary>Sheet2「填写说明」：4 列说明表（字段名 | 是否必填 | 格式与规则 | 示例）+ 红色加粗提示行 + 补充说明。</summary>
        private static void BuildGuideSheet(IXLWorksheet ws)
        {
            ExcelBuilder.SetColumnWidths(ws, GuideWidths);
            double totalWidth = 0;
            for (int i = 0; i < GuideWidths.Length; i++) totalWidth += GuideWidths[i];

            int row = 1;
            ExcelBuilder.WriteMergedTitle(ws, row, 1, 4, "党员批量导入填写说明");
            row++;
            // 红色加粗提示行
            ExcelBuilder.WriteMergedNote(ws, row, 1, 4, GuideHint, totalWidth, true, true, ExcelBuilder.WarnRed);
            row += 2;

            // 10 个字段的 4 列说明表
            ExcelBuilder.WriteBlockHeader(ws, row, 1, GuideHeaders);
            int guideHeaderRow = row;
            row++;
            string[][] fields =
            {
                new[] { "姓名", "必填", "真实姓名，不能为空，不超过 50 个字符。", "张三" },
                new[] { "身份证号", "必填", "全库唯一，请保持单元格为文本格式，不要改成数值格式（Excel 数值只有 15 位精度，会丢失后 3 位）；同一文件内同一身份证号只能出现一次。", "110101199001011234" },
                new[] { "联系电话", "选填", "手机号码或固定电话，建议保持文本格式填写；纯数字且少于 7 位时仅提示核对。", "13800138000" },
                new[] { "工作单位", "选填", "文本，不超过 100 个字符。", "中共某某区委组织部" },
                new[] { "行政职务", "选填", "文本，如支部书记、组织委员等。", "支部书记" },
                new[] { "单位地址", "选填", "文本，不超过 200 个字符。", "某某市某某区某某路 1 号" },
                new[] { "入党时间", "选填", "日期，格式 2020-06-15；请保持文本格式填写。", "2015-06-01" },
                new[] { "进入本支部日期", "选填", "日期，格式 2020-06-15；请保持文本格式填写。", "2024-01-01" },
                new[] { "转出本支部日期", "选填", "日期，格式 2020-06-15；请保持文本格式填写。留空表示在册，填写了表示已转出本支部。", "" },
                new[] { "备注", "选填", "文本，不超过 500 个字符。", "" }
            };
            for (int i = 0; i < fields.Length; i++)
            {
                string[] f = fields[i];
                ExcelCellHelper.SetText(ws, row, 1, f[0]);
                ExcelCellHelper.SetText(ws, row, 2, f[1]);
                ExcelCellHelper.SetText(ws, row, 3, f[2]);
                ExcelCellHelper.SetText(ws, row, 4, f[3]);
                ExcelBuilder.StyleDataRow(ws, row, 1, 4, (i % 2) == 1, false, null);
                ExcelRowHeightHelper.ApplyWrapAndHeight(ws.Row(row), f, GuideWidths);
                row++;
            }
            ExcelBuilder.ApplyTableBorder(ws, guideHeaderRow, row - 1, 4);
            row++;

            // 补充说明
            string[] notes =
            {
                "1. 请在 Sheet「党员导入表」第 2 行起逐行填写，每行一名党员；第 2~501 行已预置文本格式，可继续向下追加。整行 10 列全部为空的行会被自动跳过，不是错误行。",
                "2. 表头可按需调整列顺序或删除不用的列，系统按表头名称识别列，但必须保留「姓名」「身份证号」两列，且表头文字不要改动（不要加 * 号或其它字符）。",
                "3. 身份证号请用文本格式录入完整的 18 位号码（末位可为 X）。若单元格被识别为数值格式，Excel 只有 15 位精度，后几位会变成 0，该行会被判为错误行，请将单元格格式设为『文本』后重新输入。",
                "4. 入党时间、进入本支部日期、转出本支部日期请按 yyyy-MM-dd 填写；系统也兼容 yyyy/M/d、yyyy.M.d、yyyy年M月d日、yyyyMMdd 及 Excel 日期格式；留空表示未填写。转出本支部日期留空表示在册，填写了表示已转出本支部。",
                "5. 校验规则：姓名、身份证号为必填项；身份证号为数值格式、日期无法识别的行判为错误行。身份证号长度异常、联系电话位数异常、转出日期早于进入日期只给出警告提示，不影响导入。",
                "6. 同一文件内同一身份证号只能出现一次，后出现的行会提示「与第 N 行身份证号重复」并判为错误行。库内已存在的身份证号不算错误：导入时可按预览窗所选模式选择跳过或覆盖更新。",
                "7. 覆盖更新只覆盖本表 10 个业务字段（留空即覆盖为空），不改变党员编号、创建时间，党费、参会等关联记录不受影响。",
                "8. 存在错误行时，可选择仅导入校验通过的行；若选择「全部通过才导入」，则只要有错误行整批不导入任何数据。错误报告为 11 列（原 10 列 + 未导入原因），所有单元格均为文本格式，18 位身份证号完整保留。"
            };
            ExcelBuilder.WriteMergedNote(ws, row, 1, 4, "其它填写说明", totalWidth, false, true, null);
            row++;
            for (int i = 0; i < notes.Length; i++)
            {
                ExcelBuilder.WriteMergedNote(ws, row, 1, 4, notes[i], totalWidth, true, false, null);
                row++;
            }
            ExcelBuilder.Freeze(ws, 0, 0);
        }

        // ══════════════════════════════════════════════════════════════════════════
        // 二、读取 + 逐行校验（预览）
        // ══════════════════════════════════════════════════════════════════════════

        /// <summary>
        /// 解析并校验党员导入 Excel（计划 §8.8 ParseForPreview，不写数据库）：
        /// 找 Sheet「党员导入表」，找不到取第一个 Sheet；第 1 行按表头名称建列映射（去空格、去尾部 *，兼容「身份证号码」「身份证」）；
        /// 缺「姓名」或「身份证号」表头抛 BusinessException。第 2 行至最后一行：10 列全空白的行跳过；
        /// 身份证列为数值格式 → 该行 Error；日期列无法识别 → 该行 Error；其余字段按 MemberService.Validate 口径校验。
        /// 文件内前面行已出现相同身份证 → Error（「与第 N 行身份证号重复」）；库内已存在该身份证 → Exists（非错误）；其余 → New。
        /// 警告拼入 WarningText。返回非空数据行的预览结果（按 Excel 行号升序）。
        /// </summary>
        public List<MemberImportPreviewRow> ParseForPreview(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                throw new ArgumentException("请指定要导入的 Excel 文件路径。", "filePath");
            if (!File.Exists(filePath))
                throw new BusinessException("找不到要导入的 Excel 文件：" + filePath);

            List<MemberImportPreviewRow> rows = new List<MemberImportPreviewRow>();
            XLWorkbook wb;
            try
            {
                wb = new XLWorkbook(filePath);
            }
            catch (Exception ex)
            {
                throw new BusinessException("无法打开 Excel 文件（请确认文件为 .xlsx 且未被占用）：" + ex.Message, ex);
            }

            using (wb)
            {
                IXLWorksheet ws;
                if (!wb.Worksheets.TryGetWorksheet(ImportSheetName, out ws))
                    ws = wb.Worksheets.FirstOrDefault();
                if (ws == null)
                    throw new BusinessException("导入文件中没有工作表，请使用系统生成的导入模板。");

                // 第 1 行表头 → 列映射
                Dictionary<string, int> colMap = new Dictionary<string, int>(StringComparer.Ordinal);
                foreach (IXLCell c in ws.Row(1).CellsUsed())
                {
                    string key = NormalizeHeader(SafeCellText(c));
                    if (key.Length == 0) continue;
                    if (!colMap.ContainsKey(key) && ImportHeaders.Contains(key))
                        colMap[key] = c.Address.ColumnNumber;
                }
                if (!colMap.ContainsKey("姓名") || !colMap.ContainsKey("身份证号"))
                    throw new BusinessException(MissingHeaderMessage);

                int lastCol = ws.LastColumnUsed() == null ? 0 : ws.LastColumnUsed().ColumnNumber();
                IXLRow lastRowUsed = ws.LastRowUsed();
                int lastRow = lastRowUsed == null ? 1 : lastRowUsed.RowNumber();
                if (lastRow < 2) return rows;

                Dictionary<string, int> firstRowByIdCard = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

                for (int r = 2; r <= lastRow; r++)
                {
                    // 读取 10 个映射列的原始文本（去首尾空白）
                    string[] raw = new string[ImportHeaders.Length];
                    for (int i = 0; i < ImportHeaders.Length; i++)
                    {
                        int col;
                        raw[i] = colMap.TryGetValue(ImportHeaders[i], out col) ? (SafeCellText(ws.Cell(r, col)) ?? "").Trim() : "";
                    }

                    // 10 列全部为空/空白 → 跳过（预格式空行不是错误行）
                    bool allBlank = true;
                    for (int i = 0; i < raw.Length; i++)
                    {
                        if (raw[i].Length > 0) { allBlank = false; break; }
                    }
                    if (allBlank) continue;

                    MemberImportPreviewRow row = new MemberImportPreviewRow();
                    List<string> errors = new List<string>();
                    List<string> warnings = new List<string>();
                    row.RowNo = r;
                    row.Name = raw[0];
                    row.Phone = raw[2];
                    row.WorkUnit = raw[3];
                    row.AdminDuty = raw[4];
                    row.WorkUnitAddress = raw[5];
                    row.Remark = raw[9];

                    // ① 身份证号列：数值型直接记错误；否则取文本去空白、x 转大写
                    int idCol;
                    colMap.TryGetValue("身份证号", out idCol);
                    IXLCell idCell = ws.Cell(r, idCol);
                    XLDataType idType = idCell.DataType;
                    bool idFormatError = false;
                    row.RawIdCard = raw[1];
                    if (idType == XLDataType.Number)
                    {
                        idFormatError = true;
                        errors.Add(NumericIdCardError);
                        row.IdCard = "";
                    }
                    else if (idType == XLDataType.DateTime || idType == XLDataType.Boolean || idType == XLDataType.TimeSpan)
                    {
                        idFormatError = true;
                        errors.Add("身份证号单元格不是文本格式，请将单元格格式设为『文本』后重新输入完整号码");
                        row.IdCard = "";
                    }
                    else
                    {
                        row.IdCard = IdCardHelper.Normalize(raw[1]);
                    }

                    // ② 三个日期列
                    DateTime? dJoin = ReadDateCell(DateCell(ws, r, colMap, "入党时间"), "入党时间", raw[6], errors);
                    DateTime? dJoinBranch = ReadDateCell(DateCell(ws, r, colMap, "进入本支部日期"), "进入本支部日期", raw[7], errors);
                    DateTime? dLeave = ReadDateCell(DateCell(ws, r, colMap, "转出本支部日期"), "转出本支部日期", raw[8], errors);
                    row.JoinDate = dJoin;
                    row.JoinBranchDate = dJoinBranch;
                    row.LeaveBranchDate = dLeave;
                    row.JoinDateText = dJoin.HasValue ? DateText(dJoin.Value) : raw[6];
                    row.JoinBranchDateText = dJoinBranch.HasValue ? DateText(dJoinBranch.Value) : raw[7];
                    row.LeaveBranchDateText = dLeave.HasValue ? DateText(dLeave.Value) : raw[8];

                    // ③ 候选对象 → MemberService 校验（允许库内已存在身份证，不当错误）
                    Member candidate = BuildMemberFromRow(row);
                    string existingName;
                    List<string> validateWarnings;
                    List<string> validateErrors = _members.ValidateForImport(candidate, true, out existingName, out validateWarnings);
                    foreach (string e in validateErrors)
                    {
                        if (idFormatError && e == "身份证号不能为空。") continue; // 已有更精确的格式错误
                        if (!errors.Contains(e)) errors.Add(e);
                    }
                    if (validateWarnings != null)
                    {
                        foreach (string w in validateWarnings)
                        {
                            if (idFormatError && w != null && w.StartsWith("身份证号长度异常", StringComparison.Ordinal)) continue;
                            if (!warnings.Contains(w)) warnings.Add(w);
                        }
                    }

                    // ④ 文件内重复身份证：与前面行重复 → Error
                    if (!idFormatError && row.IdCard.Length > 0)
                    {
                        int firstRow;
                        if (firstRowByIdCard.TryGetValue(row.IdCard, out firstRow))
                        {
                            errors.Add("与第 " + firstRow.ToString(CultureInfo.InvariantCulture) + " 行身份证号重复");
                        }
                        else
                        {
                            firstRowByIdCard[row.IdCard] = r;
                        }
                    }

                    // ⑤ 状态：Error / Exists / New
                    if (errors.Count > 0)
                    {
                        row.StatusKind = MemberImportStatus.Error;
                        row.ErrorText = string.Join("；", errors.ToArray());
                        row.ExistsInSystem = existingName != null;
                        row.ExistingName = existingName;
                    }
                    else if (existingName != null)
                    {
                        row.StatusKind = MemberImportStatus.Exists;
                        row.ExistsInSystem = true;
                        row.ExistingName = existingName;
                        Member existing = _members.GetByIdCard(row.IdCard);
                        row.ExistingMemberId = existing != null ? existing.Id : 0;
                    }
                    else
                    {
                        row.StatusKind = MemberImportStatus.New;
                    }
                    row.WarningText = warnings.Count == 0 ? "" : string.Join("；", warnings.ToArray());
                    rows.Add(row);
                }
            }
            return rows;
        }

        /// <summary>ParseForPreview 的旧名别名（overwriteExisting 仅为兼容旧调用，不改变解析结果）。</summary>
        public List<MemberImportPreviewRow> ReadAndValidate(string filePath, bool overwriteExisting = false)
        {
            return ParseForPreview(filePath);
        }

        // ══════════════════════════════════════════════════════════════════════════
        // 三、事务导入
        // ══════════════════════════════════════════════════════════════════════════

        /// <summary>
        /// 执行导入（计划 §8.8 ExecuteImport）：先按当前文件内容重新解析校验，再在单个数据库事务内写入。
        /// onlyValid=true（默认，「仅导入校验通过的行」）：错误行跳过，其余有效行照常导入；
        /// onlyValid=false（「全部通过才导入」）：只要存在任一错误行，整批不导入任何数据（Aborted=true，InsertedCount=0）。
        /// overwriteExisting=false：库内已存在身份证号的有效行跳过（SkippedExistingCount）；true：覆盖更新该党员（保留 Id/CreatedAt，仅覆盖 10 个业务字段）。
        /// errorReportPath 非空且存在未导入行时，自动写出 11 列错误报告并把实际路径放到 ErrorReportPath；为空则不写文件。
        /// 返回导入结果（含逐行回填的 NotImportedReason 与未导入行列表）。不弹任何对话框。
        /// </summary>
        public MemberImportResult ExecuteImport(string filePath, bool onlyValid = true, bool overwriteExisting = false, string errorReportPath = null)
        {
            List<MemberImportPreviewRow> rows = ParseForPreview(filePath);
            return ExecuteImport(rows, onlyValid, overwriteExisting, errorReportPath);
        }

        /// <summary>
        /// 执行导入（预览行重载）：对已解析的预览行在单个数据库事务内写入，规则同 filePath 重载。
        /// 是否已存在以执行时刻的数据库为准重新核对（预览后库内新增的同身份证党员也能被正确识别为 Exists）。
        /// </summary>
        public MemberImportResult ExecuteImport(IList<MemberImportPreviewRow> rows, bool onlyValid = true, bool overwriteExisting = false, string errorReportPath = null)
        {
            List<MemberImportPreviewRow> list = new List<MemberImportPreviewRow>();
            if (rows != null)
            {
                foreach (MemberImportPreviewRow r in rows)
                {
                    if (r != null) list.Add(r);
                }
            }

            MemberImportResult result = new MemberImportResult();
            result.Rows = list;
            result.TotalRows = list.Count;
            foreach (MemberImportPreviewRow r in list)
            {
                if (r.NotImportedReason == null) r.NotImportedReason = "";
            }

            // 以 ErrorText 判定错误行，并补齐 StatusKind
            int errorCount = 0;
            foreach (MemberImportPreviewRow r in list)
            {
                if (r.IsError)
                {
                    errorCount++;
                    r.StatusKind = MemberImportStatus.Error;
                }
            }
            result.ErrorCount = errorCount;
            result.ValidCount = list.Count - errorCount;

            // 「全部通过才导入」且存在错误行 → 整批中止，不入库任何行
            if (!onlyValid && errorCount > 0)
            {
                result.Aborted = true;
                result.SkippedErrorCount = errorCount;
                result.SkippedExistingCount = 0;
                result.SkippedCount = list.Count;
                foreach (MemberImportPreviewRow r in list)
                {
                    if (r.IsError)
                        r.NotImportedReason = r.ErrorText ?? "";
                    else
                        r.NotImportedReason = "存在校验错误行，已选择「全部通过才导入」，本次整批未导入任何数据。";
                    result.NotImportedRows.Add(r);
                }
                result.Message = "存在 " + errorCount.ToString(CultureInfo.InvariantCulture) +
                                 " 行校验错误，已按「全部通过才导入」取消本次导入，未写入任何数据。";
                Logger.Info("党员批量导入未执行（全部通过才导入模式，存在 " + errorCount.ToString(CultureInfo.InvariantCulture) + " 行错误）：读取 " +
                            result.TotalRows.ToString(CultureInfo.InvariantCulture) + " 行，新增 0 人，更新 0 人，跳过 0 人，整批未写入。");
                if (!string.IsNullOrWhiteSpace(errorReportPath))
                    result.ErrorReportPath = ExportErrorReport(errorReportPath, result);
                return result;
            }

            // 逐行判定：错误行 / 已存在（跳过或覆盖）/ 新增
            List<MemberImportPreviewRow> toInsert = new List<MemberImportPreviewRow>();
            List<KeyValuePair<MemberImportPreviewRow, Member>> toUpdate = new List<KeyValuePair<MemberImportPreviewRow, Member>>();
            List<MemberImportPreviewRow> skippedExisting = new List<MemberImportPreviewRow>();

            foreach (MemberImportPreviewRow r in list)
            {
                if (r.IsError) continue;
                Member existing = r.IdCard != null && r.IdCard.Length > 0 ? _members.GetByIdCard(r.IdCard) : null;
                if (existing != null)
                {
                    r.ExistsInSystem = true;
                    r.ExistingName = existing.Name;
                    r.ExistingMemberId = existing.Id;
                    if (overwriteExisting)
                    {
                        r.StatusKind = MemberImportStatus.Exists;
                        toUpdate.Add(new KeyValuePair<MemberImportPreviewRow, Member>(r, existing));
                    }
                    else
                    {
                        r.StatusKind = MemberImportStatus.Exists;
                        skippedExisting.Add(r);
                    }
                }
                else
                {
                    r.ExistsInSystem = false;
                    r.ExistingName = null;
                    r.ExistingMemberId = 0;
                    r.StatusKind = MemberImportStatus.New;
                    toInsert.Add(r);
                }
            }
            result.ExistsCount = toUpdate.Count + skippedExisting.Count;

            // 单事务写入：任何一行失败整体回滚
            try
            {
                _db.ExecuteInTransaction(delegate(System.Data.SQLite.SQLiteConnection conn, System.Data.SQLite.SQLiteTransaction tx)
                {
                    foreach (MemberImportPreviewRow r in toInsert)
                    {
                        Member m = BuildMemberFromRow(r);
                        m.CreatedAt = DateHelper.NowStamp();
                        m.UpdatedAt = m.CreatedAt;
                        _repo.Insert(conn, tx, m);
                        r.ExistingMemberId = m.Id;
                        result.InsertedIds.Add(m.Id);
                    }
                    foreach (KeyValuePair<MemberImportPreviewRow, Member> pair in toUpdate)
                    {
                        MemberImportPreviewRow r = pair.Key;
                        Member src = pair.Value;
                        // 仅把候选对象的 10 个业务字段拷贝到库内原档案：保留 Id、CreatedAt（UpdatedAt 由仓储写新）
                        Member m = new Member();
                        m.Id = src.Id;
                        m.CreatedAt = src.CreatedAt;
                        m.UpdatedAt = src.UpdatedAt;
                        m.Name = r.Name;
                        m.IdCard = r.IdCard;
                        m.Phone = r.Phone;
                        m.WorkUnit = r.WorkUnit;
                        m.AdminDuty = r.AdminDuty;
                        m.WorkUnitAddress = r.WorkUnitAddress;
                        m.JoinDate = r.JoinDate;
                        m.JoinBranchDate = r.JoinBranchDate;
                        m.LeaveBranchDate = r.LeaveBranchDate;
                        m.Remark = r.Remark;
                        _repo.Update(conn, tx, m);
                    }
                });
            }
            catch (BusinessException)
            {
                throw;
            }
            catch (Exception ex)
            {
                throw new BusinessException("导入失败，本次未写入任何数据（事务已回滚）：" + ex.Message, ex);
            }

            // 汇总结果
            result.InsertedCount = toInsert.Count;
            result.UpdatedCount = toUpdate.Count;
            result.SkippedExistingCount = skippedExisting.Count;
            result.SkippedErrorCount = errorCount;
            result.SkippedCount = result.SkippedExistingCount + result.SkippedErrorCount;
            foreach (KeyValuePair<MemberImportPreviewRow, Member> pair in toUpdate)
                result.UpdatedNames.Add(pair.Key.Name ?? "");

            foreach (MemberImportPreviewRow r in list)
            {
                if (r.IsError)
                {
                    r.NotImportedReason = r.ErrorText ?? "";
                }
                else if (skippedExisting.Contains(r))
                {
                    r.NotImportedReason = "身份证号已存在于党员档案（" + (r.ExistingName ?? "") + "），按「跳过库内已存在身份证号」未导入。";
                }
                else
                {
                    r.NotImportedReason = "";
                }
                if (!string.IsNullOrEmpty(r.NotImportedReason)) result.NotImportedRows.Add(r);
            }

            result.Message = string.Format(CultureInfo.InvariantCulture,
                "导入完成：共读取 {0} 行，新增 {1} 人，覆盖更新 {2} 人，跳过已存在 {3} 人，跳过错误 {4} 行。",
                result.TotalRows, result.InsertedCount, result.UpdatedCount, result.SkippedExistingCount, result.SkippedErrorCount);
            Logger.Info("党员 Excel 批量导入：读取 " + result.TotalRows.ToString(CultureInfo.InvariantCulture) +
                        " 行，新增 " + result.InsertedCount.ToString(CultureInfo.InvariantCulture) +
                        " 人，覆盖更新 " + result.UpdatedCount.ToString(CultureInfo.InvariantCulture) +
                        " 人，跳过已存在 " + result.SkippedExistingCount.ToString(CultureInfo.InvariantCulture) +
                        " 人，跳过错误 " + result.SkippedErrorCount.ToString(CultureInfo.InvariantCulture) + " 行。");

            if (!string.IsNullOrWhiteSpace(errorReportPath) && result.NotImportedRows.Count > 0)
                result.ErrorReportPath = ExportErrorReport(errorReportPath, result);
            return result;
        }

        /// <summary>旧名别名：等价于 ExecuteImport(filePath, onlyValid: true, overwriteExisting, errorReportPath)。</summary>
        public MemberImportResult Import(string filePath, bool overwriteExisting = false, string errorReportPath = null)
        {
            return ExecuteImport(filePath, true, overwriteExisting, errorReportPath);
        }

        /// <summary>旧名别名：等价于 ExecuteImport(rows, onlyValid: true, overwriteExisting, errorReportPath)。</summary>
        public MemberImportResult ImportValidatedRows(IList<MemberImportPreviewRow> rows, bool overwriteExisting = false, string errorReportPath = null)
        {
            return ExecuteImport(rows, true, overwriteExisting, errorReportPath);
        }

        // ══════════════════════════════════════════════════════════════════════════
        // 四、错误报告导出（11 列：原 10 列 + 未导入原因；全部文本）
        // ══════════════════════════════════════════════════════════════════════════

        /// <summary>
        /// 导出错误报告 Excel（计划 §8.8）：11 列 = 原 10 列 + 「未导入原因」，所有单元格均以文本格式写入
        /// （ExcelCellHelper.SetText：值 "'" + 文本、格式 "@"），18 位身份证号完整保留、不丢位。
        /// rows 可传 MemberImportResult.NotImportedRows（推荐）或预览列表；只写出「有错误或带 NotImportedReason」的行。
        /// filePath 为空时保存到 AppPaths.ExportDir\党员导入错误报告_yyyyMMdd_HHmmss.xlsx；返回实际保存的完整路径。
        /// </summary>
        public string ExportErrorReport(IList<MemberImportPreviewRow> rows, string filePath = null)
        {
            if (rows == null) throw new ArgumentNullException("rows");
            List<MemberImportPreviewRow> report = new List<MemberImportPreviewRow>();
            foreach (MemberImportPreviewRow r in rows)
            {
                if (r == null) continue;
                if (!r.IsValid || !string.IsNullOrEmpty(r.NotImportedReason)) report.Add(r);
            }
            if (report.Count == 0)
                throw new BusinessException("没有需要导出的未导入行。");
            return WriteErrorReportFile(report, filePath);
        }

        /// <summary>导出错误报告（参数顺序：文件路径在前，计划文字 ExportErrorReport(filePath, rows) 的调用方式）。</summary>
        public string ExportErrorReport(string filePath, IList<MemberImportPreviewRow> rows)
        {
            return ExportErrorReport(rows, filePath);
        }

        /// <summary>导出错误报告（传导入结果：写出 NotImportedRows，即错误行 + 被跳过的已存在行）。</summary>
        public string ExportErrorReport(string filePath, MemberImportResult result)
        {
            if (result == null) throw new ArgumentNullException("result");
            List<MemberImportPreviewRow> report = new List<MemberImportPreviewRow>();
            if (result.NotImportedRows != null && result.NotImportedRows.Count > 0)
            {
                foreach (MemberImportPreviewRow r in result.NotImportedRows)
                {
                    if (r != null) report.Add(r);
                }
            }
            else if (result.Rows != null)
            {
                foreach (MemberImportPreviewRow r in result.Rows)
                {
                    if (r != null && (!r.IsValid || !string.IsNullOrEmpty(r.NotImportedReason))) report.Add(r);
                }
            }
            if (report.Count == 0)
                throw new BusinessException("没有需要导出的未导入行。");
            return WriteErrorReportFile(report, filePath);
        }

        /// <summary>导出错误报告（传导入结果，参数顺序：结果在前、路径可空）。</summary>
        public string ExportErrorReport(MemberImportResult result, string filePath = null)
        {
            return ExportErrorReport(filePath, result);
        }

        private string WriteErrorReportFile(IList<MemberImportPreviewRow> report, string filePath)
        {
            string target = ResolveExportPath(filePath, SuggestErrorReportFileName());
            XLWorkbook wb = ExcelBuilder.CreateWorkbook();
            using (wb)
            {
                IXLWorksheet ws = wb.Worksheets.Add(ErrorReportSheetName);
                ExcelBuilder.WriteHeader(ws, 1, ErrorHeaders, ErrorWidths);
                ws.Row(1).Height = ExcelBuilder.HeaderRowHeight;

                int row = 2;
                for (int i = 0; i < report.Count; i++)
                {
                    MemberImportPreviewRow r = report[i];
                    string reason = !string.IsNullOrEmpty(r.NotImportedReason) ? r.NotImportedReason : (r.ErrorText ?? "");
                    // 身份证号取单元格原显示文本（RawIdCard）优先，保留原样；缺失时回退规范值
                    string idText = !string.IsNullOrEmpty(r.RawIdCard) ? r.RawIdCard : (r.IdCard ?? "");
                    string[] cells =
                    {
                        r.Name ?? "", idText, r.Phone ?? "", r.WorkUnit ?? "", r.AdminDuty ?? "", r.WorkUnitAddress ?? "",
                        r.JoinDateText ?? "", r.JoinBranchDateText ?? "", r.LeaveBranchDateText ?? "", r.Remark ?? "", reason
                    };
                    for (int c = 0; c < cells.Length; c++)
                        ExcelCellHelper.SetText(ws, row, c + 1, cells[c]);
                    ExcelRowHeightHelper.ApplyWrapAndHeight(ws.Row(row), cells, ErrorWidths);
                    row++;
                }
                ExcelBuilder.ApplyTableBorder(ws, 1, row - 1, ErrorHeaders.Length);
                ExcelBuilder.Freeze(ws, 1, 0);
                ExcelBuilder.ApplyPrintSetup(ws, 1, row - 1, ErrorHeaders.Length, 1);
                SaveWorkbook(wb, target);
                Logger.Info("已导出党员导入错误报告：" + target + "（" + report.Count.ToString(CultureInfo.InvariantCulture) + " 行）");
            }
            return target;
        }

        // ══════════════════════════════════════════════════════════════════════════
        // 五、内部辅助
        // ══════════════════════════════════════════════════════════════════════════

        /// <summary>表头规范化：去首尾空白、去全部空格、去尾部 *；别名「身份证号码」「身份证」→「身份证号」。</summary>
        private static string NormalizeHeader(string raw)
        {
            string s = (raw ?? "").Trim();
            s = s.Replace(" ", "").Replace("　", "").Replace("\t", "");
            while (s.EndsWith("*", StringComparison.Ordinal)) s = s.Substring(0, s.Length - 1);
            if (s == "身份证号码" || s == "身份证") s = "身份证号";
            return s;
        }

        /// <summary>安全读取单元格的显示文本：不抛异常（公式错误/非文本类型均有兜底），空单元格返回 ""。</summary>
        private static string SafeCellText(IXLCell cell)
        {
            if (cell == null) return "";
            try
            {
                if (cell.IsEmpty()) return "";
            }
            catch
            {
                // 忽略：继续尝试按文本读取
            }
            try
            {
                string s = cell.GetString();
                return s ?? "";
            }
            catch
            {
                try
                {
                    object v = cell.Value;
                    if (v == null) return "";
                    return v.ToString();
                }
                catch
                {
                    return "";
                }
            }
        }

        private static IXLCell DateCell(IXLWorksheet ws, int row, Dictionary<string, int> colMap, string header)
        {
            int col;
            if (!colMap.TryGetValue(header, out col)) return null;
            return ws.Cell(row, col);
        }

        /// <summary>
        /// 日期单元格 → DateTime?（计划 §8.8 ReadDateText）：
        /// DateTime 型 → GetDateTime()；Number 型且 10000~80000 → FromOADate；其余用 DateHelper.TryParseFlexible；
        /// 失败记错误「{列名}格式无法识别：「{原文}」，请按 yyyy-MM-dd 填写」；空白返回 null。
        /// </summary>
        private static DateTime? ReadDateCell(IXLCell cell, string columnName, string rawText, List<string> errors)
        {
            string raw = (rawText ?? "").Trim();
            bool empty = false;
            try { empty = cell == null || cell.IsEmpty(); }
            catch { empty = cell == null; }
            if (empty) return null;

            DateTime? parsed = null;
            try
            {
                XLDataType dt = cell.DataType;
                if (dt == XLDataType.DateTime)
                {
                    try { parsed = cell.GetDateTime(); }
                    catch { parsed = null; }
                }
                else if (dt == XLDataType.Number)
                {
                    double num;
                    bool hasNum = false;
                    try { num = cell.GetDouble(); hasNum = true; }
                    catch { num = 0; }
                    if (hasNum && num >= 10000.0 && num <= 80000.0)
                    {
                        try { parsed = DateTime.FromOADate(num); }
                        catch { parsed = null; }
                    }
                }
            }
            catch
            {
                parsed = null;
            }

            if (!parsed.HasValue)
            {
                if (raw.Length == 0) return null;
                DateTime d;
                if (DateHelper.TryParseFlexible(raw, out d))
                {
                    parsed = d;
                }
                else
                {
                    errors.Add(columnName + "格式无法识别：「" + raw + "」，请按 yyyy-MM-dd 填写");
                    return null;
                }
            }
            return parsed.Value.Date;
        }

        private static string DateText(DateTime d)
        {
            return d.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        }

        /// <summary>预览行 → 待写入的党员对象（10 个业务字段；Id=0、CreatedAt/UpdatedAt 留空由仓储填充）。</summary>
        private static Member BuildMemberFromRow(MemberImportPreviewRow row)
        {
            Member m = new Member();
            m.Name = row.Name ?? "";
            m.IdCard = row.IdCard ?? "";
            m.Phone = row.Phone ?? "";
            m.WorkUnit = row.WorkUnit ?? "";
            m.AdminDuty = row.AdminDuty ?? "";
            m.WorkUnitAddress = row.WorkUnitAddress ?? "";
            m.JoinDate = row.JoinDate;
            m.JoinBranchDate = row.JoinBranchDate;
            m.LeaveBranchDate = row.LeaveBranchDate;
            m.Remark = row.Remark ?? "";
            return m;
        }

        private static string ResolveExportPath(string filePath, string defaultFileName)
        {
            string path;
            if (string.IsNullOrWhiteSpace(filePath))
            {
                string dir = AppPaths.ExportDir;
                if (string.IsNullOrWhiteSpace(dir)) dir = Environment.CurrentDirectory;
                path = Path.Combine(dir, defaultFileName);
            }
            else
            {
                string raw = filePath.Trim();
                if (Directory.Exists(raw) || raw.EndsWith("\\", StringComparison.Ordinal) || raw.EndsWith("/", StringComparison.Ordinal))
                    path = Path.Combine(raw, defaultFileName);
                else
                    path = raw;
                path = Path.GetFullPath(path);
            }
            string parent = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(parent) && !Directory.Exists(parent)) Directory.CreateDirectory(parent);
            return path;
        }

        private static void SaveWorkbook(XLWorkbook wb, string path)
        {
            try
            {
                wb.SaveAs(path);
            }
            catch (Exception ex)
            {
                if (ex is BusinessException) throw;
                throw new BusinessException("无法保存 Excel 文件（请确认文件未被 Excel/WPS 打开占用、路径可写）：" + path + "；" + ex.Message, ex);
            }
        }
    }
}
