Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports NativeExcel = Microsoft.Office.Interop.Excel
Imports NUnit.Framework

Namespace ExcelOpsTests.Engines

    Partial Public Class MsExcelOpsTest

        <TestCase(False)>
        <TestCase(True)>
        Public Sub ExcelRecognizesAndRefreshesOpenXmlAuthoredPivotTable(useExcelTable As Boolean)
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim excelCopy = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-excel-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {
                        {"Region", "Year", "Sales"}, {"West", 2025, 9}, {"East", 2025, 4},
                        {"West", 2026, 3}, {"West", 2025, 5}, {"East", 2026, 11}
                    })
                    Dim source As New ExcelRange("Sheet1", "A1:C6")
                    Dim target As New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All)
                    Dim layout As New ExcelPivotTableLayout("Region", "Sales") With {.ColumnField = "Year", .ValueCaption = "Total Sales"}
                    If useExcelTable Then
                        workbook.AddExcelTable(source, "SalesSource")
                        workbook.AddPivotTableFromExcelTable("SalesPivot", "SalesSource", target, layout, FormulaCalculationMode.UseCachedValueOnly)
                    Else
                        workbook.AddPivotTable("SalesPivot", source, target, layout, FormulaCalculationMode.UseCachedValueOnly)
                    End If
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim summary = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                Dim data = DirectCast(excel.Workbook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(summary.PivotTables("SalesPivot"), NativeExcel.PivotTable)
                Assert.That(pivot.Name, [Is].EqualTo("SalesPivot"))
                Assert.That(CDbl(summary.Range("E7").Value2), [Is].EqualTo(32))
                data.Range("C2").Value2 = 19.0
                Assert.That(pivot.RefreshTable(), [Is].True)
                Assert.That(CDbl(summary.Range("E7").Value2), [Is].EqualTo(42))
                excel.Workbook.SaveCopyAs(excelCopy)
                Using reopened As New OpenXmlExcelDataOperations(excelCopy, OpenMode.OpenExistingFile, options)
                    Assert.That(reopened.GetPivotTables("Summary").Single().Name, [Is].EqualTo("SalesPivot"))
                    reopened.WriteCellValue("Sheet1", 1, 2, 29)
                    reopened.RefreshPivotTable("Summary", "SalesPivot", FormulaCalculationMode.UseCachedValueOnly)
                    Assert.That(reopened.LookupCellValue(Of Double)("Summary", 6, 4, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(52))
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
                File.Delete(excelCopy)
            End Try
        End Sub

    End Class

End Namespace