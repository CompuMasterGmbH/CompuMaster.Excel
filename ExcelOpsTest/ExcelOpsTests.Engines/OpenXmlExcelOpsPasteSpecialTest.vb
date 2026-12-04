Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub ReplaceRangeFormulaTextValidatesAllMatchesAndKeepsValuesAndStyles()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableCalculationEngine = False, .DisableInitialCalculation = True
        }
        Dim area As New ExcelRange("Sheet1", "A1:D1")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book.WriteRangeValues(area.AddressStart, New Object(,) {{3, 10, Nothing, "A1+1"}})
            book.WriteCellFormula("Sheet1", 0, 2, "A1+1", True)
            book.ApplyCellFormatting(New ExcelRange("Sheet1", "C1"), New ExcelCellFormatting With {.Italic = True})
            Assert.Throws(Of ArgumentException)(Sub() book.ReplaceRangeFormulaText(area, "=A1+1", "B1", matchEntireCell:=True))
            Assert.That(book.LookupCellFormula("Sheet1", 0, 2), [Is].EqualTo("A1+1"))
            Assert.That(book.ReplaceRangeFormulaText(area, "A1", "B1"), [Is].EqualTo(1))
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 0, 2, FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(11.0))
            Assert.That(book.LookupCellValueAsObject("Sheet1", 0, 3, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("A1+1"))
            Assert.That(book.GetCellFormatting(New ExcelRange("Sheet1", "C1").AddressStart).Italic, [Is].True)
        End Using
    End Sub

    <Test>
    Public Sub PasteSpecialTransposesFormulasWithExcelReferenceSemantics()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableCalculationEngine = False, .DisableInitialCalculation = True
        }
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options), output As New MemoryStream()
            book.WriteRangeValues(New ExcelRange("Sheet1", "A1").AddressStart, New Object(,) {{2}})
            book.WriteRangeValues(New ExcelRange("Sheet1", "C2").AddressStart, New Object(,) {{8}})
            book.WriteRangeValues(New ExcelRange("Sheet1", "E2:E5").AddressStart, New Object(,) {{6}, {9}, {12}, {25}})
            book.WriteCellFormula("Sheet1", 1, 1, "$A2+A$1+A2", False)
            book.ApplyCellFormatting(New ExcelRange("Sheet1", "B2"), New ExcelCellFormatting With {.NumberFormat = "0.00"})
            book.ApplyCellFormatting(New ExcelRange("Sheet1", "E3"), New ExcelCellFormatting With {.Italic = True})
            book.PasteRangeSpecial(New ExcelRange("Sheet1", "B2:D2"), New ExcelRange("Sheet1", "E3").AddressStart,
                                   ExcelRangePasteMode.FormulasAndNumberFormats, transpose:=True, skipBlanks:=True)
            Assert.That(book.LookupCellFormula("Sheet1", 2, 4), [Is].EqualTo("$A2+A$1+E2"))
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 2, 4, FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(8.0))
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 3, 4, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(8.0))
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 4, 4, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(25.0))
            Assert.That(book.LookupCellFormat("Sheet1", 2, 4), [Is].EqualTo("0.00"))
            Assert.That(book.GetCellFormatting(New ExcelRange("Sheet1", "E3").AddressStart).Italic, [Is].True)

            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
        End Using
    End Sub

    <Test>
    Public Sub PasteSpecialKeepsAnOverlappingSnapshotAndRejectsUnsupportedTransposeBeforeWriting()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book.WriteRangeValues(New ExcelRange("Sheet1", "A1").AddressStart, New Object(,) {{2, 3, 4}, {8, Nothing, 14}})
            book.ApplyCellFormatting(New ExcelRange("Sheet1", "A1"), New ExcelCellFormatting With {.Italic = True})
            book.PasteRangeSpecial(New ExcelRange("Sheet1", "A1:B1"), New ExcelRange("Sheet1", "B1").AddressStart,
                                   ExcelRangePasteMode.Values)
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 0, 2, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(3.0))
            book.PasteRangeSpecial(New ExcelRange("Sheet1", "A1"), New ExcelRange("Sheet1", "C1").AddressStart, ExcelRangePasteMode.Formats)
            Assert.That(book.GetCellFormatting(New ExcelRange("Sheet1", "C1").AddressStart).Italic, [Is].True)
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 0, 2, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(3.0))

            book.WriteCellFormula("Sheet1", 0, 1, "SUM(A:A)", False)
            Assert.Throws(Of NotSupportedException)(Sub() book.PasteRangeSpecial(New ExcelRange("Sheet1", "A1:B1"),
                New ExcelRange("Sheet1", "C2").AddressStart, ExcelRangePasteMode.Formulas, transpose:=True))
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 1, 2, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(14.0))
        End Using
    End Sub

End Class
