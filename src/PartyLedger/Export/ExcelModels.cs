using System;
using System.Collections.Generic;

namespace PartyLedger.Models
{
    /// <summary>党员批量导入预览行的状态取值（计划 §8.8：StatusKind = New / Exists / Error）。</summary>
    public static class MemberImportStatus
    {
        /// <summary>校验通过且库内不存在该身份证号，可新增。</summary>
        public const string New = "New";
        /// <summary>校验通过但库内已存在该身份证号（非错误，可由用户选择跳过或覆盖更新）。</summary>
        public const string Exists = "Exists";
        /// <summary>存在硬错误，不导入。</summary>
        public const string Error = "Error";
    }

    /// <summary>
    /// 党员 10 列批量导入：单行预览 / 校验结果（计划 §8.8）。
    /// 由 MemberImportService.ParseForPreview 逐行生成；UI 用 DataGridView 绑定显示。
    /// IsValid=false 的行以 ErrorText 标红显示；StatusKind 区分 New / Exists / Error。
    /// </summary>
    public class MemberImportPreviewRow
    {
        /// <summary>Excel 文件中的物理行号（表头为第 1 行，数据从第 2 行起）。</summary>
        public int RowNo { get; set; }

        /// <summary>姓名（已去首尾空白）。</summary>
        public string Name { get; set; }
        /// <summary>身份证号（已去空白、x 转大写；若原单元格为数值型则该行判为错误，此处为空串）。</summary>
        public string IdCard { get; set; }
        /// <summary>身份证号单元格的原始显示文本（已去首尾空白；用于错误报告保留现场）。</summary>
        public string RawIdCard { get; set; }
        public string Phone { get; set; }
        public string WorkUnit { get; set; }
        public string AdminDuty { get; set; }
        public string WorkUnitAddress { get; set; }
        /// <summary>入党时间（显示文本，yyyy-MM-dd；无法识别时保留原文）。</summary>
        public string JoinDateText { get; set; }
        /// <summary>进入本支部日期（显示文本）。</summary>
        public string JoinBranchDateText { get; set; }
        /// <summary>转出本支部日期（显示文本；空表示在册）。</summary>
        public string LeaveBranchDateText { get; set; }
        public string Remark { get; set; }

        /// <summary>校验通过后的入党时间（可空）。</summary>
        public DateTime? JoinDate { get; set; }
        /// <summary>校验通过后的进入本支部日期（可空）。</summary>
        public DateTime? JoinBranchDate { get; set; }
        /// <summary>校验通过后的转出本支部日期（可空）。</summary>
        public DateTime? LeaveBranchDate { get; set; }

        /// <summary>行状态：New / Exists / Error（取值见 MemberImportStatus）。</summary>
        public string StatusKind { get; set; }

        /// <summary>该行是否可导入（无任何错误）。</summary>
        public bool IsValid { get { return string.IsNullOrEmpty(ErrorText); } }
        /// <summary>是否有错误（= !IsValid）。</summary>
        public bool IsError { get { return !IsValid; } }

        /// <summary>该身份证号是否已存在于党员档案中（重复行）。仅对无错误行为 true。</summary>
        public bool ExistsInSystem { get; set; }
        /// <summary>若已存在，库中该党员的 Id（用于覆盖更新）。</summary>
        public long ExistingMemberId { get; set; }
        /// <summary>若已存在，库中该党员的姓名。</summary>
        public string ExistingName { get; set; }

        /// <summary>错误说明（多条用「；」连接；为空表示通过）。</summary>
        public string ErrorText { get; set; }
        /// <summary>错误说明别名（计划文字 ErrorMessage）。</summary>
        public string ErrorMessage { get { return ErrorText; } }
        /// <summary>警告说明（不影响导入；多条用「；」连接）。</summary>
        public string WarningText { get; set; }
        /// <summary>警告说明别名（计划文字 WarningMessage）。</summary>
        public string WarningMessage { get { return WarningText; } }

        /// <summary>未导入原因（ExecuteImport 对未导入的行回填；已导入的行为空）。</summary>
        public string NotImportedReason { get; set; }

        /// <summary>是否为整行为空的占位行（已跳过，不计入统计数据行）。</summary>
        public bool IsBlank { get; set; }

        /// <summary>校验结论文字：新增 / 已存在（可覆盖更新）/ 错误。供 UI 直接显示。</summary>
        public string StatusText
        {
            get
            {
                if (StatusKind == MemberImportStatus.Error || IsError) return "错误";
                if (StatusKind == MemberImportStatus.Exists || ExistsInSystem) return "已存在（可跳过或覆盖更新）";
                return "新增";
            }
        }
    }

    /// <summary>
    /// 党员 10 列批量导入：导入执行结果（计划 §8.8）。由 MemberImportService.ExecuteImport 返回。
    /// </summary>
    public class MemberImportResult
    {
        public MemberImportResult()
        {
            ErrorReportPath = "";
            Message = "";
            UpdatedNames = new List<string>();
            Rows = new List<MemberImportPreviewRow>();
            NotImportedRows = new List<MemberImportPreviewRow>();
            InsertedIds = new List<long>();
        }

        /// <summary>读取到的非空数据行数（不含表头与整行空行）。</summary>
        public int TotalRows { get; set; }
        /// <summary>校验通过（无错误）的行数。</summary>
        public int ValidCount { get; set; }
        /// <summary>校验有错误（不能导入）的行数。</summary>
        public int ErrorCount { get; set; }
        /// <summary>校验通过的行中，库内已存在相同身份证号的行数。</summary>
        public int ExistsCount { get; set; }
        /// <summary>本次新插入的党员数。</summary>
        public int InsertedCount { get; set; }
        /// <summary>本次按重复身份证覆盖更新的党员数。</summary>
        public int UpdatedCount { get; set; }
        /// <summary>因库内已存在且选择「跳过」而未导入的行数。</summary>
        public int SkippedExistingCount { get; set; }
        /// <summary>因校验错误而未导入的行数。</summary>
        public int SkippedErrorCount { get; set; }
        /// <summary>未导入行合计（= SkippedExistingCount + SkippedErrorCount；「全部通过才导入」中止时 = TotalRows）。</summary>
        public int SkippedCount { get; set; }
        /// <summary>是否因「全部通过才导入」模式下存在错误行而整批中止（未写入任何数据）。</summary>
        public bool Aborted { get; set; }
        /// <summary>是否有错误行。</summary>
        public bool HasErrors { get { return ErrorCount > 0; } }
        /// <summary>本次实际导入（新增 + 更新）的行数。</summary>
        public int ImportedCount { get { return InsertedCount + UpdatedCount; } }
        /// <summary>错误报告 Excel 的实际保存路径；未导出或无需导出时为空串。</summary>
        public string ErrorReportPath { get; set; }
        /// <summary>结果说明（可直接显示在提示框）。</summary>
        public string Message { get; set; }
        /// <summary>被覆盖更新的党员姓名列表（用于结果提示/核对）。</summary>
        public List<string> UpdatedNames { get; set; }
        /// <summary>全部非空数据行（含错误行、跳过行，回填 NotImportedReason 与状态）。</summary>
        public List<MemberImportPreviewRow> Rows { get; set; }
        /// <summary>未导入的行（错误行 + 被跳过的已存在行；「全部通过才导入」中止时为全部行），供错误报告导出。</summary>
        public List<MemberImportPreviewRow> NotImportedRows { get; set; }
        /// <summary>被插入党员的新 Id 列表（按行顺序）。</summary>
        public List<long> InsertedIds { get; set; }
    }
}
