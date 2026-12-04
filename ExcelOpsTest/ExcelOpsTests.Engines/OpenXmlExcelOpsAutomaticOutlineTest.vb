Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub AutomaticOutlineRecognizesNestedAndAdjacentSummaryFormulas()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book.WriteRangeValues(New ExcelRange("Sheet1", "B2").AddressStart, New Object(,) {{2}, {3}, {Nothing}, {5}, {6}})
            book.WriteCellFormula("Sheet1", 3, 1, "SUM(B2:B3)", False)
            book.WriteCellFormula("Sheet1", 6, 1, "SUBTOTAL(9,B5:B6)", False)
            book.WriteCellFormula("Sheet1", 7, 1, "SUBTOTAL(9,B2:B7)", False)
            Assert.That(book.ApplyAutomaticWorksheetOutline(New ExcelRange("Sheet1", "A1:B8")), [Is].EqualTo(3))
            Assert.That(Enumerable.Range(0, 8).Select(Function(row) book.GetRowOutline("Sheet1", row).Level), [Is].EqualTo({0, 2, 2, 1, 2, 2, 1, 0}))
            book.ShowRowOutlineLevels("Sheet1", 2)
            Assert.That(book.GetRowOutline("Sheet1", 1).Hidden, [Is].True)
            Assert.That(book.GetRowOutlineCollapsedMarker("Sheet1", 3), [Is].True)
            Assert.That(book.GetRowOutline("Sheet1", 3).Hidden, [Is].False)
        End Using
    End Sub

    <Test>
    Public Sub WorksheetSubtotalsIncludeBlankKeysInGrandTotalAndStorePageBreaks()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableCalculationEngine = False, .DisableInitialCalculation = True
        }
        Dim source As New ExcelRange("Sheet1", "A1:B6")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options), output As New MemoryStream()
            book.WriteRangeValues(source.AddressStart, New Object(,) {{"Team", "Amount"}, {"East", 2}, {"East", 3},
                                                                    {Nothing, 4}, {Nothing, 5}, {"West", 6}})
            book.WriteCellFormula("Sheet1", 0, 4, "B6", False)
            Assert.That(book.AddWorksheetSubtotals(source, {0}, {1}, ExcelSubtotalFunction.Sum, pageBreaks:=True), [Is].EqualTo(3))
            Assert.That(book.LookupCellFormula("Sheet1", 3, 1), [Is].EqualTo("SUBTOTAL(9,B2:B3)"))
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 8, 1, FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(20.0))
            Assert.That(book.LookupCellFormula("Sheet1", 0, 4), [Is].EqualTo("B7"))
            Assert.That(Enumerable.Range(0, 9).Select(Function(row) book.GetRowOutline("Sheet1", row).Level),
                        [Is].EqualTo({0, 2, 2, 1, 1, 1, 2, 1, 0}))
            Assert.That(book.GetWorksheetPrintSettings("Sheet1").RowBreaks, [Is].EqualTo({4, 9}))
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
        End Using
    End Sub

    <Test>
    Public Sub WorksheetSubtotalsSupportNestedSummariesAboveAndVisibilitySensitiveFormulas()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableCalculationEngine = False, .DisableInitialCalculation = True
        }
        Dim source As New ExcelRange("Sheet1", "A1:C5")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book.WriteRangeValues(source.AddressStart, New Object(,) {{"Region", "Dept", "Amount"}, {"East", "A", 2}, {"East", "A", 3},
                                                                    {"East", "B", 8}, {"West", "B", 7}})
            book.SetRowHidden("Sheet1", 2, True)
            Assert.That(book.AddWorksheetSubtotals(source, {0, 1}, {2}, ExcelSubtotalFunction.Sum,
                                                   summaryBelow:=False, excludeManuallyHiddenRows:=True), [Is].EqualTo(6))
            Assert.That(book.GetWorksheetOutlineSettings("Sheet1").SummaryBelow, [Is].False)
            Assert.That(book.LookupCellFormula("Sheet1", 1, 2), Does.StartWith("SUBTOTAL(109,"))
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 1, 2, FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(17.0))
            Assert.That(book.GetRowOutline("Sheet1", 4).Level, [Is].EqualTo(3))
            Assert.That(book.GetRowOutline("Sheet1", 5).Hidden, [Is].True)
        End Using
    End Sub

End Class
