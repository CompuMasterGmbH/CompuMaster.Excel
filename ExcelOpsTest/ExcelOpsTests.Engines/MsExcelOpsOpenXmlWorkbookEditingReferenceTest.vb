Imports System.IO
Imports Color = System.Drawing.Color
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports NativeExcel = Microsoft.Office.Interop.Excel
Imports NUnit.Framework

Namespace ExcelOpsTests.Engines

    Partial Public Class MsExcelOpsTest

        <Test>
        Public Sub ExcelReadsOpenXmlAuthoredDesignRulesTablesAndPrintSettings()
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-editing-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    Dim header As New ExcelRange("Sheet1", "A1:B1")
                    Dim values As New ExcelRange("Sheet1", "B2:B3")
                    book.WriteRangeValues(header.AddressStart, New Object(,) {{"Region", "Amount"}, {"North", 5}, {"South", 12}})
                    book.SetThemeColors(New Dictionary(Of ExcelThemeColorSlot, Color) From {{ExcelThemeColorSlot.Accent1, Color.Green}})
                    book.ApplyCellFormatting(New ExcelRange("Sheet1", "A1"), New ExcelCellFormatting With {
                        .FillStyleColor = New ExcelStyleColor(ExcelThemeColorSlot.Accent1), .Bold = True})
                    book.SetWorksheetTabColor("Sheet1", New ExcelStyleColor(ExcelThemeColorSlot.Accent1))
                    book.SetDataValidation(values, New ExcelDataValidationRule With {
                        .Type = ExcelValidationType.Whole, .Comparison = ExcelRuleOperator.Between, .Formula1 = "1", .Formula2 = "20"})
                    book.SetConditionalFormattingRule(values, New ExcelConditionalRule With {
                        .Type = "cellIs", .Comparison = ExcelRuleOperator.GreaterThan, .Formula1 = "10",
                        .Formatting = New ExcelCellFormatting With {.FillColor = Color.Orange}})
                    book.AddExcelTable(New ExcelRange("Sheet1", "A1:B3"), "SalesData")
                    book.SetCellNote(header.AddressStart, New ExcelCellNote("Report note", "QA"))
                    book.SetWorksheetPrintSettings("Sheet1", New ExcelWorksheetPrintSettings With {
                        .PrintArea = "Sheet1!$A$1:$B$3", .Header = "&CReport"})
                    book.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim sheet = DirectCast(excel.Workbook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                Assert.That(CInt(sheet.Range("A1").Interior.ThemeColor), [Is].EqualTo(CInt(NativeExcel.XlThemeColor.xlThemeColorAccent1)))
                Assert.That(CInt(sheet.Range("A1").Interior.Color), [Is].EqualTo(System.Drawing.ColorTranslator.ToOle(Color.Green)))
                Assert.That(CInt(sheet.Tab.ThemeColor), [Is].EqualTo(CInt(NativeExcel.XlThemeColor.xlThemeColorAccent1)))
                Assert.That(CInt(sheet.Tab.Color), [Is].EqualTo(System.Drawing.ColorTranslator.ToOle(Color.Green)))
                Assert.That(CInt(sheet.Range("B3").DisplayFormat.Interior.Color), [Is].EqualTo(System.Drawing.ColorTranslator.ToOle(Color.Orange)))
                Assert.That(CInt(sheet.Range("B2").Validation.Type), [Is].EqualTo(CInt(NativeExcel.XlDVType.xlValidateWholeNumber)))
                Assert.That(sheet.ListObjects.Item("SalesData").ListColumns.Count, [Is].EqualTo(2))
                Assert.That(sheet.Range("A1").Comment.Text(), [Is].EqualTo("Report note"))
                Assert.That(sheet.PageSetup.PrintArea, [Is].EqualTo("$A$1:$B$3"))
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
            End Try
        End Sub

    End Class

End Namespace
