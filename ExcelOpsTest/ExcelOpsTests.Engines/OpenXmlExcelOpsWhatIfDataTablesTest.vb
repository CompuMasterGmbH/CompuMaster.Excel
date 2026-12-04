Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub WhatIfTablesSupportAllThreeNativeOrientationsAndReplacement()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableCalculationEngine = False, .DisableInitialCalculation = True
        }
        Const cacheOnly = FormulaCalculationMode.UseCachedValueOnly
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options), output As New MemoryStream()
            Dim a1 = New ExcelRange("Sheet1", "A1").AddressStart
            Dim b1 = New ExcelRange("Sheet1", "B1").AddressStart
            book.WriteRangeValues(a1, New Object(,) {{4, 10}})
            Dim twoInputs As New ExcelRange("Sheet1", "D2:F4")
            book.WriteRangeValues(twoInputs.AddressStart, New Object(,) {{Nothing, 2, 3}, {20, Nothing, Nothing}, {30, Nothing, Nothing}})
            book.WriteCellFormula("Sheet1", 1, 3, "$A$1*$B$1", False)
            book.SetWhatIfDataTable(twoInputs, a1, b1, immediatelyCalculate:=True)
            Assert.That(book.ReadRangeValues(New ExcelRange("Sheet1", "E3:F4"), cacheOnly).Cast(Of Object)(),
                        [Is].EqualTo({40.0, 60.0, 60.0, 90.0}))

            Dim rowOnly As New ExcelRange("Sheet1", "D6:F7")
            book.WriteRangeValues(rowOnly.AddressStart, New Object(,) {{Nothing, 2, 3}})
            book.WriteCellFormula("Sheet1", 6, 3, "$A$1*3", False)
            book.SetWhatIfDataTable(rowOnly, a1)
            Assert.That(book.HasMissingCachedFormulaResult("Sheet1", 6, 5), [Is].True)
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 6, 5, FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(9.0))

            Dim columnOnly As New ExcelRange("Sheet1", "D9:F11")
            book.WriteRangeValues(columnOnly.AddressStart, New Object(,) {{Nothing, Nothing, Nothing}, {5, Nothing, Nothing}, {6, Nothing, Nothing}})
            book.WriteCellFormula("Sheet1", 8, 4, "$B$1*2", False)
            book.WriteCellFormula("Sheet1", 8, 5, "$B$1*3", False)
            book.SetWhatIfDataTable(columnOnly, columnInputCell:=b1, immediatelyCalculate:=True)
            Assert.That(book.ReadRangeValues(New ExcelRange("Sheet1", "E10:F11"), cacheOnly).Cast(Of Object)(),
                        [Is].EqualTo({10.0, 15.0, 12.0, 18.0}))
            book.SetWhatIfDataTable(twoInputs, b1, a1, immediatelyCalculate:=True)
            Assert.That(book.GetWhatIfDataTables("Sheet1").First().RowInput.Address, [Is].EqualTo("B1"))
            Assert.That(book.GetWhatIfDataTables("Sheet1").Last().ColumnInput.Address, [Is].EqualTo("B1"))
            Assert.That(book.LookupCellValue(Of Double)(b1, cacheOnly), [Is].EqualTo(10.0))

            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Assert.That(reopened.GetWhatIfDataTables("Sheet1").Count, [Is].EqualTo(3))
                Assert.That(reopened.LookupCellValue(Of Double)("Sheet1", 10, 5, cacheOnly), [Is].EqualTo(18.0))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub WhatIfTablesRejectObstructionsAndClearOnlyTheResultCells()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableCalculationEngine = False, .DisableInitialCalculation = True
        }
        Dim layout As New ExcelRange("Sheet1", "D2:E3")
        Dim input = New ExcelRange("Sheet1", "A1").AddressStart
        Dim anchor = New ExcelRange("Sheet1", "E3").AddressStart
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book.WriteRangeValues(layout.AddressStart, New Object(,) {{Nothing, 2}, {Nothing, 19}})
            book.WriteCellFormula("Sheet1", 2, 3, "A1+5", False)
            Assert.Throws(Of NotSupportedException)(Sub() book.SetWhatIfDataTable(layout, input))
            Assert.That(book.LookupCellValue(Of Double)(anchor, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(19.0))
            book.WriteCellValue(anchor, DirectCast(Nothing, Object))
            book.ApplyCellFormatting(New ExcelRange("Sheet1", "E3"), New ExcelCellFormatting With {.Italic = True})
            book.SetWhatIfDataTable(layout, input, immediatelyCalculate:=True)
            Assert.That(book.LookupCellValue(Of Double)(anchor, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(7.0))
            Assert.That(book.RemoveWhatIfDataTable(anchor), [Is].True)
            Assert.That(book.RemoveWhatIfDataTable(anchor), [Is].False)
            Assert.That(book.IsEmptyCell(anchor), [Is].True)
            Assert.That(book.GetCellFormatting(anchor).Italic, [Is].True)
            Assert.That(book.LookupCellFormula("Sheet1", 2, 3), [Is].EqualTo("A1+5"))
        End Using
    End Sub

End Class
