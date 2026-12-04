Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub AdvancedFillSupportsMonthEndsWeekdaysGrowthAndRepeatingLists()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            Dim a As New ExcelRange("Sheet1", "A1:A4")
            Dim b As New ExcelRange("Sheet1", "B1:B4")
            Dim c As New ExcelRange("Sheet1", "C1:C4")
            Dim d As New ExcelRange("Sheet1", "D1:D4")
            Const mode = FormulaCalculationMode.UseCachedValueOnly
            book.FillRangeDateSeries(a, New DateTime(2024, 1, 31), 1, ExcelDateSeriesUnit.Month)
            book.FillRangeDateSeries(b, New DateTime(2024, 1, 31), 1, ExcelDateSeriesUnit.Weekday)
            book.FillRangeGrowthSeries(c, 3, 2)
            book.FillRangeCustomList(d, {"Low", "Medium", "High"}, 1, reverse:=True)
            Assert.That(book.ReadRangeValues(a, mode).Cast(Of Object)(),
                        [Is].EqualTo({New DateTime(2024, 1, 31), New DateTime(2024, 2, 29), New DateTime(2024, 3, 31), New DateTime(2024, 4, 30)}))
            Assert.That(book.ReadRangeValues(b, mode).Cast(Of Object)(),
                        [Is].EqualTo({New DateTime(2024, 1, 31), New DateTime(2024, 2, 1), New DateTime(2024, 2, 2), New DateTime(2024, 2, 5)}))
            Assert.That(book.ReadRangeValues(c, mode).Cast(Of Object)(), [Is].EqualTo({3.0, 6.0, 12.0, 24.0}))
            Assert.That(book.ReadRangeValues(d, mode).Cast(Of Object)(), [Is].EqualTo({"Medium", "Low", "High", "Medium"}))
        End Using
    End Sub

    <Test>
    Public Sub FixedWidthTextKeepsLeadingZeroesAndSupportsOverlappingOutput()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            Dim source As New ExcelRange("Sheet1", "A1:A2")
            book.WriteRangeValues(source.AddressStart, New Object(,) {{"004 North   OK", "stale", "stale"}, {"001 South", "stale", "stale"}})
            book.SplitRangeFixedWidthText(source, source.AddressStart, {0, 3, 12})
            Assert.That(book.ReadRangeValues(New ExcelRange("Sheet1", "A1:C2"), FormulaCalculationMode.UseCachedValueOnly).Cast(Of Object)(),
                        [Is].EqualTo({"004", "North", "OK", "001", "South", Nothing}))
        End Using
    End Sub

    <Test>
    Public Sub ConsolidationByPositionSupportsResultsAndLiveSourceFormulas()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableCalculationEngine = False, .DisableInitialCalculation = True
        }
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book.AddSheet("Other Region")
            Dim first As New ExcelRange("Sheet1", "A1:B2")
            Dim second As New ExcelRange("Other Region", "C3:D4")
            book.WriteRangeValues(first.AddressStart, New Object(,) {{3, 5}, {Nothing, 1}})
            book.WriteRangeValues(second.AddressStart, New Object(,) {{8, 7}, {4, 2}})
            book.ConsolidateRangesByPosition({first, second}, first.AddressStart, ExcelSubtotalFunction.Sum)
            Assert.That(book.ReadRangeValues(first, FormulaCalculationMode.UseCachedValueOnly).Cast(Of Object)(), [Is].EqualTo({11.0, 12.0, 4.0, 3.0}))
            Assert.Throws(Of ArgumentException)(Sub() book.ConsolidateRangesByPosition({first, second}, first.AddressStart,
                                                                                      ExcelSubtotalFunction.Average, linkToSources:=True))
            book.ConsolidateRangesByPosition({first, second}, New ExcelRange("Sheet1", "E1").AddressStart,
                                             ExcelSubtotalFunction.Average, linkToSources:=True)
            Assert.That(book.LookupCellFormula("Sheet1", 0, 4), [Is].EqualTo("AVERAGE(Sheet1!$A$1,'Other Region'!$C$3)"))
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 0, 4, FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(9.5))
        End Using
    End Sub

End Class
