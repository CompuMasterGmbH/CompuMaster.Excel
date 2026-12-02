Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    Private Shared ReadOnly PivotSampleRows As Object(,) = {
        {"Region", "Year", "Sales"}, {"West", 2025, 9}, {"East", 2025, 4},
        {"West", 2026, 3}, {"West", 2025, 5}, {"East", 2026, 11}
    }

    <Test>
    Public Sub EngineAuthorsAndRefreshesAnExcelPivotTable()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableInitialCalculation = True, .DisableCalculationEngine = False
        }
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              snapshot As New MemoryStream(), removed As New MemoryStream()
            workbook.AddSheet("Summary")
            workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotSampleRows)
            workbook.AddExcelTable(New ExcelRange("Sheet1", "A1:C6"), "SalesSource")
            Dim target As New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All)
            workbook.AddPivotTableFromExcelTable("SalesPivot", "SalesSource", target,
                New ExcelPivotTableLayout("Region", "Sales") With {.ColumnField = "Year", .ValueCaption = "Total Sales"}, cached)

            Dim pivot = workbook.GetPivotTables("Summary").Single()
            Assert.That(pivot.Address, [Is].EqualTo("B3:E7"))
            Assert.That(pivot.SourceKind, [Is].EqualTo("worksheet"))
            Assert.That(pivot.SourceName, [Is].EqualTo("SalesSource"))
            Assert.That(pivot.Fields, [Is].EqualTo({"Region", "Year", "Sales"}))
            Assert.That(workbook.LookupCellValue(Of Double)(New ExcelCell("Summary", "C5", ExcelCell.ValueTypes.All), cached), [Is].EqualTo(4))
            Assert.That(workbook.LookupCellValue(Of Double)(New ExcelCell("Summary", "E7", ExcelCell.ValueTypes.All), cached), [Is].EqualTo(32))
            workbook.WriteCellFormula("Summary", 0, 7, "GETPIVOTDATA(""Total Sales"",B3,""Region"",""East"",""Year"",2025)", True)
            Assert.That(workbook.LookupCellValue(Of Double)("Summary", 0, 7, cached), [Is].EqualTo(4))
            workbook.SetPivotTableRefreshOnOpen("Summary", "SalesPivot", True)
            workbook.SaveCopyTo(snapshot, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(snapshot)
            snapshot.Position = 0

            Using reopened As New OpenXmlExcelDataOperations(snapshot, options)
                Assert.That(reopened.GetPivotTables("Summary").Single().RefreshOnOpen, [Is].True)
                reopened.WriteRangeValues(New ExcelCell("Sheet1", "A7", ExcelCell.ValueTypes.All), New Object(,) {{"North", 2027, 23}})
                reopened.ResizeExcelTable("SalesSource", New ExcelRange("Sheet1", "A1:C7"))
                reopened.RefreshPivotTable("Summary", "SalesPivot", cached)
                Assert.That(reopened.GetPivotTables("Summary").Single().Address, [Is].EqualTo("B3:F8"))
                Assert.That(reopened.LookupCellValue(Of Double)(New ExcelCell("Summary", "F8", ExcelCell.ValueTypes.All), cached), [Is].EqualTo(55))
                reopened.SetPivotTableLayout("Summary", "SalesPivot",
                    New ExcelPivotTableLayout("Region", "Sales") With {.Aggregation = ExcelPivotAggregation.Average}, cached)
                Assert.That(reopened.GetPivotTables("Summary").Single().Address, [Is].EqualTo("B3:C7"))
                Assert.That(reopened.IsEmptyCell(New ExcelCell("Summary", "F8", ExcelCell.ValueTypes.All)), [Is].True)
                Assert.That(reopened.LookupCellValue(Of Double)(New ExcelCell("Summary", "C7", ExcelCell.ValueTypes.All), cached), [Is].EqualTo(55.0 / 6))
                reopened.SetPivotTableLayout("Summary", "SalesPivot",
                    New ExcelPivotTableLayout("Region", "Region") With {.Aggregation = ExcelPivotAggregation.Count}, cached)
                Assert.That(reopened.LookupCellValue(Of Double)("Summary", 6, 2, cached), [Is].EqualTo(6))
                reopened.SetPivotTableSourceRange("Summary", "SalesPivot", New ExcelRange("Sheet1", "A1:C3"), cached)
                Assert.That(reopened.GetPivotTables("Summary").Single().SourceAddress, [Is].EqualTo("A1:C3"))
                Assert.That(reopened.LookupCellValue(Of Double)("Summary", 5, 2, cached), [Is].EqualTo(2))
                Assert.That(reopened.RemovePivotTable("Summary", "SalesPivot"), [Is].True)
                Assert.That(reopened.RemovePivotTable("Summary", "SalesPivot"), [Is].False)
                Assert.That(reopened.GetPivotTables("Summary"), [Is].Empty)
                Assert.That(reopened.LookupCellValue(Of Double)("Sheet1", 6, 2, cached), [Is].EqualTo(23))
                reopened.SaveCopyTo(removed, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(removed)
            removed.Position = 0
            Using file = SpreadsheetDocument.Open(removed, False)
                Assert.That(file.WorkbookPart.PivotTableCacheDefinitionParts, [Is].Empty)
            End Using
        End Using
    End Sub

    <Test>
    Public Sub OversizePivotRangeIsRejectedBeforeGeneratingItsRecordCache()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .OpenXmlPackageLoadLimits = New OpenXmlPackageLoadLimits(maxXmlPartBytes:=32768)
        }
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotSampleRows)
            Dim target As New ExcelCell("Sheet1", "F1", ExcelCell.ValueTypes.All)
            Assert.Throws(Of InvalidDataException)(Sub() workbook.AddPivotTable("SalesPivot",
                New ExcelRange("Sheet1", "A1:C10000"), target, New ExcelPivotTableLayout("Region", "Sales"),
                FormulaCalculationMode.UseCachedValueOnly))
            Assert.That(workbook.GetPivotTables("Sheet1"), [Is].Empty)
        End Using
    End Sub

    <Test>
    Public Sub CreatingOrGrowingAPivotPreservesExistingCellsOnRejection()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            workbook.AddSheet("Summary")
            workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotSampleRows)
            workbook.AddExcelTable(New ExcelRange("Sheet1", "A1:C6"), "SalesSource")
            Dim target As New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All)
            Dim layout As New ExcelPivotTableLayout("Region", "Sales")
            workbook.WriteCellValue("Summary", 3, 1, "Must stay")
            Assert.Throws(Of ArgumentException)(Sub() workbook.AddPivotTableFromExcelTable("SalesPivot", "SalesSource", target, layout, cached))
            Assert.That(workbook.GetPivotTables("Summary"), [Is].Empty)

            workbook.WriteCellValue(Of String)("Summary", 3, 1, Nothing)
            workbook.AddPivotTableFromExcelTable("SalesPivot", "SalesSource", target, layout, cached)
            workbook.WriteRangeValues(New ExcelCell("Sheet1", "A7", ExcelCell.ValueTypes.All), New Object(,) {{"North", 2027, 23}})
            workbook.ResizeExcelTable("SalesSource", New ExcelRange("Sheet1", "A1:C7"))
            workbook.WriteCellValue("Summary", 6, 1, "Keep this too")
            Assert.Throws(Of ArgumentException)(Sub() workbook.RefreshPivotTable("Summary", "SalesPivot", cached))
            Assert.That(workbook.GetPivotTables("Summary").Single().Address, [Is].EqualTo("B3:C6"))
            Assert.That(workbook.LookupCellValue(Of Double)("Summary", 5, 2, cached), [Is].EqualTo(32))
            Assert.That(workbook.LookupCellValue(Of String)("Summary", 6, 1, cached), [Is].EqualTo("Keep this too"))
        End Using
    End Sub

End Class