Imports System.Globalization
Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <TestCase(False)>
    <TestCase(True)>
    Public Sub MixedTypeSortMatchesExcelOrderingWithBlanksLastAndStableErrors(descending As Boolean)
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {.DisableCalculationEngine = False}
        Dim range As New ExcelRange("Sheet1", "A1:B15")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book.WriteRangeValues(range.AddressStart, New Object(,) {
                {"Key", "ID"}, {"2", "number-text-2"}, {False, "false"}, {Nothing, "error-na"},
                {Nothing, "blank"}, {5, "number-5"}, {"a", "text-a"}, {Nothing, "error-div"},
                {True, "true"}, {-1, "negative"}, {New DateTime(2026, 12, 2), "date"},
                {Nothing, "error-value"}, {"10", "number-text-10"}, {"z", "text-z"}, {-1, "negative-2"}
            })
            book.WriteCellFormula("Sheet1", 3, 0, "NA()", False)
            book.WriteCellFormula("Sheet1", 7, 0, "1/0", False)
            book.WriteCellFormula("Sheet1", 11, 0, "VALUE(""fail"")", False)
            book.RecalculateAll()
            book.SortRange(range, {New ExcelSortKey(0, descending)}, CultureInfo.GetCultureInfo("en-US"))
            Dim ascendingIds = {"negative", "negative-2", "number-5", "date", "number-text-10", "number-text-2",
                                "text-a", "text-z", "false", "true", "error-na", "error-div", "error-value", "blank"}
            Dim descendingIds = {"error-na", "error-div", "error-value", "true", "false", "text-z", "text-a",
                                 "number-text-2", "number-text-10", "date", "number-5", "negative", "negative-2", "blank"}
            Assert.That(book.ReadRangeValues(New ExcelRange("Sheet1", "B2:B15"), FormulaCalculationMode.UseCachedValueOnly).Cast(Of Object)(),
                        [Is].EqualTo(If(descending, descendingIds, ascendingIds)))
        End Using
    End Sub

    <TestCase(False)>
    <TestCase(True)>
    Public Sub SortLeavesManualOutlineAndFilteredRowsAtTheirCoordinates(table As Boolean)
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {.DisableCalculationEngine = False}
        Dim range As New ExcelRange("Sheet1", "A1:B10")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book.WriteRangeValues(range.AddressStart, New Object(,) {
                {"Key", "Group"}, {9, "show"}, {8, "show"}, {7, "hide"}, {6, "show"},
                {5, "show"}, {4, "hide"}, {3, "show"}, {2, "show"}, {1, "show"}
            })
            Dim filters = {New ExcelValueFilter(1, {"show"})}
            If table Then
                book.AddExcelTable(range, "SortableEntries")
                book.SetExcelTableValueFilters("Sheet1", "SortableEntries", filters)
            Else
                book.SetWorksheetValueFilters(range, filters)
            End If
            book.SetRowOutline("Sheet1", 4, 4, 0, hidden:=True)
            book.GroupRows("Sheet1", 5, 5)
            book.SetRowGroupCollapsed("Sheet1", 5, 5, True)
            If table Then
                book.SortExcelTable("Sheet1", "SortableEntries", {New ExcelSortKey("Key")})
            Else
                book.SortRange(range, {New ExcelSortKey(0)})
            End If
            Assert.That(book.ReadRangeValues(New ExcelRange("Sheet1", "A2:A10"), FormulaCalculationMode.UseCachedValueOnly).Cast(Of Object)(),
                        [Is].EqualTo({1.0, 2.0, 7.0, 6.0, 5.0, 4.0, 3.0, 8.0, 9.0}))
            Assert.That(Enumerable.Range(1, 9).Where(Function(row) book.GetRowOutline("Sheet1", row).Hidden), [Is].EqualTo({3, 4, 5, 6}))
            Assert.That(book.GetRowOutlineCollapsedMarker("Sheet1", 6), [Is].True)
        End Using
    End Sub

    <TestCase(False)>
    <TestCase(True)>
    Public Sub SortStoresDirectionEvenWhenAllRowsAreFilteredOut(table As Boolean)
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim range As New ExcelRange("Sheet1", "A1:B3")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            book.WriteRangeValues(range.AddressStart, New Object(,) {{"Key", "Group"}, {2, "one"}, {1, "two"}})
            Dim filters = {New ExcelValueFilter(1, {"empty"})}
            If table Then
                book.AddExcelTable(range, "SortableEntries")
                book.SetExcelTableValueFilters("Sheet1", "SortableEntries", filters)
                book.SortExcelTable("Sheet1", "SortableEntries", {New ExcelSortKey("Key", descending:=True)})
            Else
                book.SetWorksheetValueFilters(range, filters)
                book.SortRange(range, {New ExcelSortKey(0, descending:=True)})
            End If
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim sheet = file.WorkbookPart.WorksheetParts.Single()
                Dim state = If(table, sheet.TableDefinitionParts.Single().Table.GetFirstChild(Of SortState)(),
                               sheet.Worksheet.GetFirstChild(Of AutoFilter)().GetFirstChild(Of SortState)())
                Assert.That(state.Reference.Value, [Is].EqualTo("A2:B3"))
                Assert.That(state.Elements(Of SortCondition)().Single().Descending.Value, [Is].True)
            End Using
        End Using
    End Sub

    <Test>
    Public Sub SubtotalUsesTableFilterChangesBeforeSavingAndSeesOutlineVisibility()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {.DisableCalculationEngine = False}
        Dim range As New ExcelRange("Sheet1", "A1:B6")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book.WriteRangeValues(range.AddressStart, New Object(,) {
                {"Group", "Amount"}, {"show", 10}, {"hide", 20}, {"show", 30}, {"show", 40}, {"show", 50}, {"show", 60}
            })
            book.AddExcelTable(range, "SubtotalInputs")
            book.SetExcelTableValueFilters("Sheet1", "SubtotalInputs", {New ExcelValueFilter(0, {"show"})})
            book.SetRowOutline("Sheet1", 3, 3, 0, hidden:=True)
            book.SetRowOutline("Sheet1", 6, 6, 0, hidden:=True)
            book.GroupRows("Sheet1", 4, 4)
            book.SetRowGroupCollapsed("Sheet1", 4, 4, True)
            book.WriteCellFormula("Sheet1", 0, 3, "SUBTOTAL(9,B2:B7)", False)
            book.WriteCellFormula("Sheet1", 1, 3, "SUBTOTAL(109,B2:B7)", False)
            book.RecalculateAll()
            Assert.That(book.LookupCellValue(Of Double)(New ExcelCell("Sheet1", "D1", ExcelCell.ValueTypes.All), FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(60))
            Assert.That(book.LookupCellValue(Of Double)(New ExcelCell("Sheet1", "D2", ExcelCell.ValueTypes.All), FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(60))
            book.SetExcelTableValueFilters("Sheet1", "SubtotalInputs", Array.Empty(Of ExcelValueFilter)())
            book.RecalculateAll()
            Assert.That(book.LookupCellValue(Of Double)(New ExcelCell("Sheet1", "D1", ExcelCell.ValueTypes.All), FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(210))
            Assert.That(book.LookupCellValue(Of Double)(New ExcelCell("Sheet1", "D2", ExcelCell.ValueTypes.All), FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(80))
        End Using
    End Sub

    <Test>
    Public Sub WholeAxisInsertAndDeleteKeepNestedOutlineBoundariesLikeExcel()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book.GroupRows("Sheet1", 2, 7)
            book.GroupRows("Sheet1", 4, 5)
            book.SetRowGroupCollapsed("Sheet1", 4, 5, True)
            book.GroupColumns("Sheet1", 2, 7)
            book.GroupColumns("Sheet1", 4, 5)
            book.SetColumnGroupCollapsed("Sheet1", 4, 5, True)
            book.AddRow("Sheet1", 5, 1, updateFormulasAndReferences:=True)
            book.AddColumn("Sheet1", 5, 1, updateFormulasAndReferences:=True)
            Dim afterInsert = {(1, False), (1, False), (2, True), (2, False), (2, True), (1, False), (1, False), (0, False)}
            Assert.That(Enumerable.Range(2, 8).Select(Function(row) book.GetRowOutline("Sheet1", row)), [Is].EqualTo(afterInsert))
            Assert.That(Enumerable.Range(2, 8).Select(Function(column) book.GetColumnOutline("Sheet1", column)), [Is].EqualTo(afterInsert))
            Assert.That(book.GetRowOutlineCollapsedMarker("Sheet1", 7), [Is].True)
            Assert.That(book.GetColumnOutlineCollapsedMarker("Sheet1", 7), [Is].True)
            book.RemoveRows("Sheet1", 5, 1, updateFormulasAndReferences:=True)
            book.RemoveColumns("Sheet1", 5, 1, updateFormulasAndReferences:=True)
            Dim afterDelete = {(1, False), (1, False), (2, True), (2, True), (1, False), (1, False), (0, False)}
            Assert.That(Enumerable.Range(2, 7).Select(Function(row) book.GetRowOutline("Sheet1", row)), [Is].EqualTo(afterDelete))
            Assert.That(Enumerable.Range(2, 7).Select(Function(column) book.GetColumnOutline("Sheet1", column)), [Is].EqualTo(afterDelete))
            Assert.That(book.GetRowOutlineCollapsedMarker("Sheet1", 6), [Is].True)
            Assert.That(book.GetColumnOutlineCollapsedMarker("Sheet1", 6), [Is].True)
        End Using
    End Sub

    <Test>
    Public Sub SheetCopyKeepsOutlineAndRemapsFilterAndSortDifferentialStyles()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {.DisableCalculationEngine = False}
        Using source As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              target As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            Dim range As New ExcelRange("Sheet1", "A1:B6")
            source.WriteRangeValues(range.AddressStart, New Object(,) {{"Key", "ID"}, {9, 1}, {8, 2}, {7, 3}, {6, 4}, {5, 5}})
            Dim orange As New ExcelStyleColor(System.Drawing.Color.Orange)
            source.ApplyCellFormatting(New ExcelRange("Sheet1", "A2:A4"), New ExcelCellFormatting With {.FillStyleColor = orange})
            source.ApplyCellFormatting(New ExcelRange("Sheet1", "B4"), New ExcelCellFormatting With {.FontColor = System.Drawing.Color.Blue})
            source.SetWorksheetVisualFilters(range, {ExcelVisualFilter.CellColor(0, orange)})
            source.SortRange(range, {New ExcelSortKey(1).WithFontColor(New ExcelStyleColor(System.Drawing.Color.Blue))})
            source.GroupRows("Sheet1", 4, 5)
            source.SetRowGroupCollapsed("Sheet1", 4, 5, True)
            source.GroupColumns("Sheet1", 4, 6)
            source.SetColumnGroupCollapsed("Sheet1", 4, 6, True)
            target.SetWorksheetVisualFilters(range, {ExcelVisualFilter.CellColor(0, New ExcelStyleColor(System.Drawing.Color.Red))})
            Dim copied = source.CopySheet("Sheet1", target, CopyWorksheetFormulaMode.PreserveFormulas).TargetSheetName
            Assert.That(target.GetRowOutline(copied, 4), [Is].EqualTo((1, True)))
            Assert.That(target.GetColumnOutline(copied, 4), [Is].EqualTo((1, True)))
            Assert.That(target.GetVisualFilters(copied).Single().Color.Rgb.Value.ToArgb(), [Is].EqualTo(System.Drawing.Color.Orange.ToArgb()))
            target.ReapplyWorksheetValueFilters(copied)
            Assert.That(target.GetRowOutline(copied, 1).Hidden, [Is].False)
            Assert.That(target.GetRowOutline(copied, 5).Hidden, [Is].True)
            target.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim sheet = file.WorkbookPart.Workbook.Sheets.Elements(Of Sheet)().Single(Function(item) item.Name.Value = copied)
                Dim worksheet = DirectCast(file.WorkbookPart.GetPartById(sheet.Id.Value), WorksheetPart).Worksheet
                Dim dxf = file.WorkbookPart.WorkbookStylesPart.Stylesheet.DifferentialFormats.Elements(Of DifferentialFormat)().ToArray()
                Dim filterId = CInt(worksheet.Descendants(Of ColorFilter)().Single().FormatId.Value)
                Dim sortId = CInt(worksheet.Descendants(Of SortCondition)().Single().FormatId.Value)
                Assert.That(filterId, [Is].Not.Zero)
                Assert.That(dxf(filterId).Fill.PatternFill.ForegroundColor.Rgb.Value, [Is].EqualTo("FFFFA500"))
                Assert.That(dxf(sortId).Font.Color.Rgb.Value, [Is].EqualTo("FF0000FF"))
            End Using
        End Using
    End Sub

End Class
