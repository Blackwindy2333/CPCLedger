using System;
using System.Reflection;
using ClosedXML.Excel;
using PartyLedger.UI;
using PartyLedger.Utils;
using Xunit;

namespace PartyLedger.Tests
{
    /// <summary>主控验收阶段补充的回归断言：覆盖导航离开守卫暴露的公共契约与党费 Excel 显示精度。</summary>
    public class Lead_RegressionTests
    {
        [Fact]
        public void Lead01_DuesExcelFormat_DoesNotRoundThreeDecimals()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("精度");
                ExcelCellHelper.SetDuesNum(ws, 1, 1, 12.345m);
                IXLCell cell = ws.Cell(1, 1);
                Assert.Equal("0.############################", cell.Style.NumberFormat.Format);
                Assert.Equal(12.345d, cell.Value.GetNumber(), 10);
                string shown = cell.GetFormattedString();
                Assert.Contains("12.345", shown);
                Assert.DoesNotContain("12.35", shown);

                // 整数金额不能出现尾随小数点（如 "10."），同时数值保持精确。
                ExcelCellHelper.SetDuesNum(ws, 1, 2, 10.000m);
                Assert.Equal("0", ws.Cell(1, 2).Style.NumberFormat.Format);
                Assert.Equal("10", ws.Cell(1, 2).GetFormattedString());
                Assert.Equal(10d, ws.Cell(1, 2).Value.GetNumber(), 10);
            }
        }

        [Fact]
        public void Lead02_DuesPage_ExposesLeaveGuardUsedByMainFormReflection()
        {
            Type t = typeof(DuesManagePage);
            PropertyInfo has = t.GetProperty("HasUnsavedChanges", BindingFlags.Public | BindingFlags.Instance);
            Assert.NotNull(has);
            Assert.Equal(typeof(bool), has.PropertyType);
            MethodInfo save = t.GetMethod("SavePendingChanges", BindingFlags.Public | BindingFlags.Instance, null, Type.EmptyTypes, null);
            Assert.NotNull(save);
            Assert.Equal(typeof(bool), save.ReturnType);
        }
    }
}
