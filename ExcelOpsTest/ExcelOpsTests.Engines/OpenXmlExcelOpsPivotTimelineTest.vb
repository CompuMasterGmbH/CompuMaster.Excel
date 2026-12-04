Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub PivotTimelineCanBeAuthoredFromAnUngroupedDateFieldAndRefreshItsSelection()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options), output As New MemoryStream()
            book.AddSheet("Summary")
            book.AddSheet("Dashboard")
            Dim source As New ExcelRange("Sheet1", "A1:B5")
            book.WriteRangeValues(source.AddressStart, New Object(,) {{"OrderDate", "Amount"}, {New DateTime(2025, 1, 15), 10},
                                                                    {New DateTime(2025, 2, 15), 20}, {New DateTime(2025, 3, 15), 35},
                                                                    {New DateTime(2025, 4, 15), 50}})
            book.AddPivotTable("OrderPivot", source, New ExcelRange("Summary", "B2").AddressStart,
                               New ExcelPivotTableLayout({"OrderDate"}, {New ExcelPivotValueField("Amount", caption:="Revenue")}), cached)
            book.AddPivotTimeline("Summary", "OrderPivot", "OrderDate", New ExcelRange("Dashboard", "B2:J11"),
                                 "OrderTimeline", "Order date")
            Assert.Throws(Of ArgumentException)(Sub() book.AddPivotTimeline("Summary", "OrderPivot", "OrderDate",
                New ExcelRange("Dashboard", "B2:J11"), "OrderTimeline"))
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Dim control = reopened.GetPivotControls().Single()
                Assert.That(control.IsTimeline, [Is].True)
                Assert.That(control.SourceField, [Is].EqualTo("OrderDate"))
                reopened.SetPivotTimelineSelection("OrderTimeline", New DateTime(2025, 2, 1), New DateTime(2025, 3, 31), cached)
                Dim bottom = New ExcelRange("Summary", reopened.GetPivotTables("Summary").Single().Address).AddressEnd
                Assert.That(reopened.LookupCellValue(Of Double)(bottom, cached), [Is].EqualTo(55.0))
            End Using
        End Using
    End Sub

End Class
