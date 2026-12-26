using System;
using System.Diagnostics;
using System.IO;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Services;
using PartyLedger.Utils;

namespace PartyLedger.UI
{
    public partial class DuesManagePage
    {
        // ------------------------------------------------------------------ 导出：公共流程

        private const string ExcelFilter = "Excel 工作簿 (*.xlsx)|*.xlsx";
        private const string WordFilter = "Word 文档 (*.docx)|*.docx";

        private bool _exporting;

        /// <summary>弹出保存对话框（默认目录 AppPaths.ExportDir）并执行导出；用户取消返回 null。</summary>
        private string ChooseExportPath(string title, string suggestedFileName, string filter, string defaultExt)
        {
            string dir = AppPaths.ExportDir;
            try
            {
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
            }
            catch (Exception ex)
            {
                Logger.Warn("创建导出目录失败，改用“我的文档”：" + ex.Message);
                dir = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            }

            string fileName = suggestedFileName ?? "";
            try { fileName = Path.GetFileName(fileName); }
            catch (Exception) { }
            if (string.IsNullOrEmpty(fileName))
                fileName = "党费导出_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + defaultExt;

            using (SaveFileDialog dlg = new SaveFileDialog())
            {
                dlg.Title = title;
                dlg.Filter = filter;
                dlg.FilterIndex = 1;
                dlg.DefaultExt = defaultExt;
                dlg.AddExtension = true;
                dlg.OverwritePrompt = true;
                dlg.CheckPathExists = true;
                dlg.FileName = fileName;
                dlg.InitialDirectory = dir;
                dlg.RestoreDirectory = false;

                DialogResult r;
                Form owner = FindForm();
                if (owner != null) r = dlg.ShowDialog(owner);
                else r = dlg.ShowDialog();
                if (r != DialogResult.OK) return null;

                string p = (dlg.FileName ?? "").Trim();
                if (p.Length == 0) return null;
                if (string.IsNullOrEmpty(Path.GetExtension(p))) p = p + defaultExt;
                try
                {
                    string parent = Path.GetDirectoryName(p);
                    if (!string.IsNullOrEmpty(parent) && !Directory.Exists(parent)) Directory.CreateDirectory(parent);
                }
                catch (Exception ex)
                {
                    Logger.Warn("检查导出目标目录失败：" + ex.Message);
                }
                return p;
            }
        }

        /// <summary>
        /// 导出统一入口：选择路径 → 调用导出服务 → 成功询问是否打开 → 失败弹错误提示（不抛出到 UI 线程）。
        /// exportAction 返回实际写入的文件路径（可为 null，此时以用户选择路径为准）。
        /// </summary>
        private void RunExport(string title, string suggestedFileName, string filter, string defaultExt, Func<string, string> exportAction)
        {
            if (_exporting) return;
            if (exportAction == null) return;

            string path = null;
            try
            {
                path = ChooseExportPath(title, suggestedFileName, filter, defaultExt);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, title + "：选择保存路径失败");
                ShowExportError(title + "：选择保存路径失败。\r\n" + ex.Message);
                return;
            }
            if (string.IsNullOrEmpty(path)) return;

            _exporting = true;
            string saved = path;
            bool ok = false;
            string errorText = null;
            try
            {
                UseWaitCursor = true;
                try { Cursor.Current = Cursors.WaitCursor; } catch (Exception) { }
                string ret = exportAction(path);
                if (!string.IsNullOrEmpty(ret)) saved = ret;
                ok = true;
            }
            catch (Exception ex)
            {
                Logger.Error(ex, title + "失败，目标：" + path);
                errorText = title + "失败：\r\n" + ex.Message + "\r\n\r\n目标文件：" + path;
            }
            finally
            {
                try
                {
                    UseWaitCursor = false;
                    Cursor.Current = Cursors.Default;
                }
                catch (Exception) { }
                _exporting = false;
            }

            if (!ok)
            {
                ShowExportError(errorText ?? (title + "失败。"));
                return;
            }

            string full = saved;
            try { full = Path.GetFullPath(saved); }
            catch (Exception) { full = saved; }

            string ask = "导出成功！\r\n\r\n文件位置：" + full + "\r\n\r\n是否立即打开该文件？";
            DialogResult r = DialogResult.No;
            try
            {
                Form owner = FindForm();
                if (owner != null) r = MessageBox.Show(owner, ask, title, MessageBoxButtons.YesNo, MessageBoxIcon.Information, MessageBoxDefaultButton.Button1);
                else r = MessageBox.Show(ask, title, MessageBoxButtons.YesNo, MessageBoxIcon.Information, MessageBoxDefaultButton.Button1);
            }
            catch (Exception ex)
            {
                Logger.Warn("显示导出成功提示失败：" + ex.Message);
            }
            if (r == DialogResult.Yes) OpenExportedFile(full);
        }

        private void ShowExportError(string text)
        {
            try
            {
                Form owner = FindForm();
                if (owner != null) MessageBox.Show(owner, text, "党费导出", MessageBoxButtons.OK, MessageBoxIcon.Error);
                else MessageBox.Show(text, "党费导出", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (Exception ex)
            {
                Logger.Warn("显示导出错误提示失败：" + ex.Message);
            }
        }

        private void OpenExportedFile(string fullPath)
        {
            try
            {
                if (string.IsNullOrEmpty(fullPath) || !File.Exists(fullPath))
                {
                    ShowExportError("未找到刚导出的文件：\r\n" + fullPath);
                    return;
                }
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = fullPath;
                psi.UseShellExecute = true;
                Process.Start(psi);
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "打开导出文件失败：" + fullPath);
                ShowExportError("文件已导出，但自动打开失败：\r\n" + ex.Message + "\r\n\r\n请手动打开：\r\n" + fullPath);
            }
        }

        // ------------------------------------------------------------------ 导出：按月明细（Excel + Word）

        private void RunMonthExcelExport(string ym)
        {
            string y = (ym ?? "").Trim();
            if (!DateHelper.IsValidMonth(y) || y.Length != 7)
            {
                ShowExportError("导出失败：月份“" + ym + "”无效，应为 yyyy-MM。");
                return;
            }
            bool include = _includeTransferred;
            RunExport("导出党费按月明细Excel", "党费按月明细_" + y + ".xlsx", ExcelFilter, ".xlsx",
                delegate(string path)
                {
                    ExcelExportService svc = AppServices.ExcelExport;
                    if (svc == null) throw new InvalidOperationException("Excel 导出服务不可用（AppServices.ExcelExport 为 null）。");
                    return svc.ExportDuesMonthExcel(y, include, path);
                });
        }

        private void RunMonthWordExport(string ym)
        {
            string y = (ym ?? "").Trim();
            if (!DateHelper.IsValidMonth(y) || y.Length != 7)
            {
                ShowExportError("导出失败：月份“" + ym + "”无效，应为 yyyy-MM。");
                return;
            }
            bool include = _includeTransferred;
            string suggested;
            try { suggested = WordExportService.SuggestDuesMonthFileName(y); }
            catch (Exception) { suggested = "党费按月明细_" + y + ".docx"; }
            RunExport("导出党费按月明细Word", suggested, WordFilter, ".docx",
                delegate(string path)
                {
                    WordExportService svc = AppServices.WordExport;
                    if (svc == null) throw new InvalidOperationException("Word 导出服务不可用（AppServices.WordExport 为 null）。");
                    return svc.ExportDuesMonthWord(y, include, path);
                });
        }

        /// <summary>按月登记 Tab：[导出本月Excel]（单月明细 7 列）。</summary>
        private void ExportRegisterMonthExcelClicked(object sender, EventArgs e)
        {
            if (_exporting) return;
            RunMonthExcelExport(_ym);
        }

        /// <summary>按月登记 Tab：[导出本月党费明细Word]。</summary>
        private void ExportRegisterMonthWordClicked(object sender, EventArgs e)
        {
            if (_exporting) return;
            RunMonthWordExport(_ym);
        }

        // ------------------------------------------------------------------ 导出：年度 Excel + Word

        /// <summary>年度总表 Excel（4 个 Sheet：各月支部汇总 / 各党员年度汇总 / 年度矩阵 / 党员年度明细）。</summary>
        private void RunYearExcelExport()
        {
            int year = _year;
            bool include = _includeTransferred;
            RunExport("导出党费年度汇总Excel", "党费年度汇总_" + year.ToString() + ".xlsx", ExcelFilter, ".xlsx",
                delegate(string path)
                {
                    ExcelExportService svc = AppServices.ExcelExport;
                    if (svc == null) throw new InvalidOperationException("Excel 导出服务不可用（AppServices.ExcelExport 为 null）。");
                    return svc.ExportDuesYearExcel(year, include, path);
                });
        }

        /// <summary>支部党费年度汇总 Word（A4 纵向：各月汇总 + 各党员年度汇总 + 合计行）。</summary>
        private void RunBranchYearWordExport()
        {
            int year = _year;
            bool include = _includeTransferred;
            string suggested;
            try { suggested = WordExportService.SuggestDuesYearFileName(year); }
            catch (Exception) { suggested = "支部党费年度汇总_" + year.ToString() + ".docx"; }
            RunExport("导出支部党费年度汇总Word", suggested, WordFilter, ".docx",
                delegate(string path)
                {
                    WordExportService svc = AppServices.WordExport;
                    if (svc == null) throw new InvalidOperationException("Word 导出服务不可用（AppServices.WordExport 为 null）。");
                    return svc.ExportBranchDuesYearWord(year, include, path);
                });
        }

        /// <summary>年度矩阵 Tab：[导出党费全年Excel]。</summary>
        private void ExportMatrixYearExcelClicked(object sender, EventArgs e)
        {
            if (_exporting) return;
            RunYearExcelExport();
        }

        /// <summary>年度矩阵 Tab：[导出党费年度Word]（服务层 ExportDuesYearWord 与 ExportBranchDuesYearWord 为同一份支部年度汇总文档）。</summary>
        private void ExportMatrixYearWordClicked(object sender, EventArgs e)
        {
            if (_exporting) return;
            int year = _year;
            bool include = _includeTransferred;
            string suggested;
            try { suggested = WordExportService.SuggestDuesYearFileName(year); }
            catch (Exception) { suggested = "支部党费年度汇总_" + year.ToString() + ".docx"; }
            RunExport("导出党费年度汇总Word", suggested, WordFilter, ".docx",
                delegate(string path)
                {
                    WordExportService svc = AppServices.WordExport;
                    if (svc == null) throw new InvalidOperationException("Word 导出服务不可用（AppServices.WordExport 为 null）。");
                    return svc.ExportDuesYearWord(year, include, path);
                });
        }

        // ------------------------------------------------------------------ 导出：单人年度明细 Excel

        /// <summary>单人汇总 Tab：[导出该党员年度党费明细Excel]。</summary>
        private void ExportMemberExcelClicked(object sender, EventArgs e)
        {
            if (_exporting) return;
            MemberOption sel = _cboMember != null ? _cboMember.SelectedItem as MemberOption : null;
            if (sel == null)
            {
                try
                {
                    Form owner = FindForm();
                    string tip = "请先在“选择党员”下拉框中选择一名党员，再导出其年度党费明细。";
                    if (owner != null) MessageBox.Show(owner, tip, "导出该党员年度党费明细Excel", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    else MessageBox.Show(tip, "导出该党员年度党费明细Excel", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    Logger.Warn("显示导出提示失败：" + ex.Message);
                }
                return;
            }
            long memberId = sel.Id;
            string memberName = sel.Name ?? "";
            int year = _year;
            bool include = _includeTransferred;
            string safeName = MaskHelper.SafeFileName(memberName);
            string suggested = "党员年度党费明细_" + safeName + "_" + year.ToString() + ".xlsx";
            RunExport("导出该党员年度党费明细Excel", suggested, ExcelFilter, ".xlsx",
                delegate(string path)
                {
                    ExcelExportService svc = AppServices.ExcelExport;
                    if (svc == null) throw new InvalidOperationException("Excel 导出服务不可用（AppServices.ExcelExport 为 null）。");
                    return svc.ExportMemberDuesExcel(memberId, year, include, path);
                });
        }

        // ------------------------------------------------------------------ 导出：单月汇总 Tab

        /// <summary>单月汇总 Tab：[导出单月汇总Excel]（导出当前汇总年月 _summaryYm）。</summary>
        private void ExportSummaryMonthExcelClicked(object sender, EventArgs e)
        {
            if (_exporting) return;
            RunMonthExcelExport(_summaryYm);
        }

        /// <summary>单月汇总 Tab：[导出单月党费明细Word]（导出当前汇总年月 _summaryYm）。</summary>
        private void ExportSummaryMonthWordClicked(object sender, EventArgs e)
        {
            if (_exporting) return;
            RunMonthWordExport(_summaryYm);
        }

        // ------------------------------------------------------------------ 导出：支部年度汇总 Tab

        /// <summary>支部年度汇总 Tab：[导出支部党费年度汇总Excel]（复用年度 4 Sheet 工作簿）。</summary>
        private void ExportBranchYearExcelClicked(object sender, EventArgs e)
        {
            if (_exporting) return;
            RunYearExcelExport();
        }

        /// <summary>支部年度汇总 Tab：[导出支部党费年度汇总Word]。</summary>
        private void ExportBranchYearWordClicked(object sender, EventArgs e)
        {
            if (_exporting) return;
            RunBranchYearWordExport();
        }
    }
}
