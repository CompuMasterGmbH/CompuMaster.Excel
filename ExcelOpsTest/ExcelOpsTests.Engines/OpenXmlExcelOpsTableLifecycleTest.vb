Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports ChartXml = DocumentFormat.OpenXml.Drawing.Charts
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub RenameExcelTableUpdatesFormulaReferencesAndRefreshesNamedPivotSource()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableInitialCalculation = True, .DisableCalculationEngine = False
        }
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using original As New MemoryStream(), saved As New MemoryStream()
            Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                book.AddSheet("Summary")
                book.WriteRangeValues(New ExcelRange("Sheet1", "A1:C6").AddressStart, PivotSampleRows)
                book.AddExcelTable(New ExcelRange("Sheet1", "A1:C6"), "OldSales")
                book.WriteRangeValues(New ExcelRange("Sheet1", "E1:F2").AddressStart, New Object(,) {{"Code", "Amount"}, {"One", 1}})
                book.AddExcelTable(New ExcelRange("Sheet1", "E1:F2"), "ExistingTable")
                book.SetExcelTableValueFilters("Sheet1", "OldSales", {New ExcelValueFilter(0, {"East"})})
                book.SetDefinedName(New ExcelDefinedName("SalesAlias", "OldSales[Sales]"))
                book.WriteCellFormula("Summary", 0, 7, "SUM(OldSales[Sales])", True)
                book.WriteCellFormula("Summary", 1, 7, "SUM(OldSales)", True)
                book.WriteCellFormula("Summary", 2, 7, "LET(OldSales,2,OldSales+SUM(OldSales[Sales]))", False)
                book.WriteCellFormula("Summary", 3, 7, """OldSales[Sales]""", True)
                book.WriteCellFormula("Summary", 4, 7, "LAMBDA(OldSales,OldSales+SUM(OldSales[Sales]))(2)", False)
                book.AddPivotTableFromExcelTable("SalesPivot", "OldSales", New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All),
                    New ExcelPivotTableLayout("Region", "Sales"), cached)
                book.AddWorksheetChart(New ExcelRange("Sheet1", "J2:Q14"), "Sales chart", ExcelWorksheetChartType.Column,
                    {New ExcelWorksheetChartSeries(New ExcelRange("Sheet1", "C2:C6"), New ExcelRange("Sheet1", "A2:A6"), "Sales")})
                book.RecalculateCell("Summary", 0, 7)
                book.SaveCopyTo(original, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            original.Position = 0
            Using file = SpreadsheetDocument.Open(original, True)
                Dim sheet = file.WorkbookPart.WorksheetParts.First()
                Dim table = sheet.TableDefinitionParts.Single(Function(part) part.Table.DisplayName.Value = "OldSales").Table
                table.TableColumns.Elements(Of TableColumn)().Last().CalculatedColumnFormula = New CalculatedColumnFormula("SUM(OldSales[Year])")
                table.Save()
                Dim chart = sheet.DrawingsPart.ChartParts.Single().ChartSpace
                Dim formula = chart.Descendants(Of ChartXml.NumberReference)().Single().Formula
                formula.Text = "OldSales[Sales]"
                chart.Save()
            End Using
            original.Position = 0
            Using book As New OpenXmlExcelDataOperations(original, options)
                Assert.Throws(Of ArgumentException)(Sub() book.RenameExcelTable("Sheet1", "OldSales", "ExistingTable"))
                Assert.Throws(Of ArgumentException)(Sub() book.RenameExcelTable("Sheet1", "OldSales", "SalesAlias"))
                Assert.That(book.LookupCellFormula("Summary", 0, 7), [Is].EqualTo("SUM(OldSales[Sales])"))
                book.RenameExcelTable("Sheet1", "oldsales", "LedgerSales")
                Assert.That(book.LookupCellFormula("Summary", 0, 7), [Is].EqualTo("SUM(LedgerSales[Sales])"))
                Assert.That(book.LookupCellValue(Of Double)("Summary", 0, 7, cached), [Is].EqualTo(32))
                Assert.That(book.LookupCellFormula("Summary", 1, 7), [Is].EqualTo("SUM(LedgerSales)"))
                Assert.That(book.LookupCellFormula("Summary", 2, 7), Does.Contain("LET(OldSales,2,OldSales+SUM(LedgerSales[Sales]))"))
                Assert.That(book.LookupCellFormula("Summary", 3, 7), [Is].EqualTo("""OldSales[Sales]"""))
                Assert.That(book.LookupCellFormula("Summary", 4, 7), Does.Contain("LAMBDA(OldSales,OldSales+SUM(LedgerSales[Sales]))(2)"))
                Assert.That(book.GetDefinedNames().Single(Function(item) item.Name = "SalesAlias").Formula, [Is].EqualTo("LedgerSales[Sales]"))
                Assert.That(book.GetValueFilters("Sheet1", "LedgerSales").Single().Values, [Is].EqualTo({"East"}))
                Assert.That(book.GetPivotTables("Summary").Single().SourceName, [Is].EqualTo("LedgerSales"))
                book.RefreshPivotTable("Summary", "SalesPivot", cached)
                book.SaveCopyTo(saved, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(saved)
            saved.Position = 0
            Using file = SpreadsheetDocument.Open(saved, False)
                Dim sheet = file.WorkbookPart.WorksheetParts.First()
                Dim table = sheet.TableDefinitionParts.Single(Function(part) part.Table.DisplayName.Value = "LedgerSales").Table
                Assert.That(table.Name.Value, [Is].EqualTo("LedgerSales"))
                Assert.That(table.TableColumns.Elements(Of TableColumn)().Last().CalculatedColumnFormula.Text, [Is].EqualTo("SUM(LedgerSales[Year])"))
                Assert.That(sheet.DrawingsPart.ChartParts.Single().ChartSpace.Descendants(Of ChartXml.NumberReference)().Single().Formula.Text,
                            [Is].EqualTo("LedgerSales[Sales]"))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub RemoveExcelTableConvertsStructuredFormulasAndClearsOnlyFilteredRows()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableInitialCalculation = True, .DisableCalculationEngine = False
        }
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using original As New MemoryStream(), saved As New MemoryStream()
            Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                book.AddSheet("Summary")
                book.WriteRangeValues(New ExcelRange("Sheet1", "A1:C4").AddressStart,
                    New Object(,) {{"Region", "Sales", "Twice"}, {"East", 10, Nothing}, {"West", 20, Nothing}, {"Totals", Nothing, Nothing}})
                book.WriteRangeValues(New ExcelRange("Sheet1", "E1:E3").AddressStart, New Object(,) {{"Adjust"}, {3}, {4}})
                book.AddExcelTable(New ExcelRange("Sheet1", "E1:E3"), "SalesAdjustment")
                book.AddExcelTable(New ExcelRange("Sheet1", "A1:C3"), "SalesToConvert")
                book.WriteCellFormula("Sheet1", 1, 2, "[@Sales]*2+SUM(SalesAdjustment[Adjust])", False)
                book.WriteCellFormula("Sheet1", 2, 2, "[@Sales]*2+SUM(SalesAdjustment[Adjust])", False)
                book.WriteCellFormula("Sheet1", 3, 1, "SUBTOTAL(109,[Sales])", False)
                book.WriteCellFormula("Summary", 0, 7, "SUM(SalesToConvert[Sales])", False)
                book.WriteCellFormula("Summary", 1, 7, "SalesToConvert[[#Totals],[Sales]]", False)
                book.SetDefinedName(New ExcelDefinedName("SalesColumn", "SalesToConvert[Sales]"))
                book.ApplyCellFormatting(New ExcelRange("Sheet1", "B2"), New ExcelCellFormatting With {.Bold = True})
                book.RecalculateCell("Sheet1", 1, 2)
                book.RecalculateCell("Sheet1", 2, 2)
                book.AddPivotTableFromExcelTable("SalesPivot", "SalesToConvert", New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All),
                    New ExcelPivotTableLayout("Region", "Sales"), cached)
                book.SaveCopyTo(original, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            original.Position = 0
            Using file = SpreadsheetDocument.Open(original, True)
                Dim table = file.WorkbookPart.WorksheetParts.First().TableDefinitionParts.
                    Single(Function(part) part.Table.DisplayName.Value = "SalesToConvert").Table
                table.Reference = "A1:C4"
                table.TotalsRowCount = 1UI
                table.TotalsRowShown = True
                table.TableColumns.Elements(Of TableColumn)().ElementAt(1).TotalsRowFunction = TotalsRowFunctionValues.Sum
                table.Save()
            End Using
            original.Position = 0
            Using book As New OpenXmlExcelDataOperations(original, options)
                book.SetExcelTableValueFilters("Sheet1", "SalesToConvert", {New ExcelValueFilter(0, {"East"})})
                book.GroupRows("Sheet1", 1, 1)
                book.SetRowGroupCollapsed("Sheet1", 1, 1, True)
                Assert.That(book.GetRowOutline("Sheet1", 2).Hidden, [Is].True)
                Assert.That(book.RemoveExcelTable("Sheet1", "salestoconvert"), [Is].True)
                Assert.That(book.RemoveExcelTable("Sheet1", "SalesToConvert"), [Is].False)
                Assert.That(book.GetExcelTables("Sheet1").Single().Name, [Is].EqualTo("SalesAdjustment"))
                Assert.That(book.GetRowOutline("Sheet1", 1).Hidden, [Is].True)
                Assert.That(book.GetRowOutline("Sheet1", 2).Hidden, [Is].False)
                Assert.That(book.GetCellFormatting(New ExcelCell("Sheet1", "B2", ExcelCell.ValueTypes.All)).Bold, [Is].True)
                Assert.That(book.LookupCellFormula("Sheet1", 1, 2), [Is].EqualTo("Sheet1!$B2*2+SUM(SalesAdjustment[Adjust])"))
                Assert.That(book.LookupCellFormula("Sheet1", 2, 2), [Is].EqualTo("Sheet1!$B3*2+SUM(SalesAdjustment[Adjust])"))
                Assert.That(book.LookupCellFormula("Sheet1", 3, 1), [Is].EqualTo("SUBTOTAL(109,Sheet1!$B$2:$B$3)"))
                Assert.That(book.LookupCellFormula("Summary", 0, 7), [Is].EqualTo("SUM(Sheet1!$B$2:$B$3)"))
                Assert.That(book.LookupCellFormula("Summary", 1, 7), [Is].EqualTo("Sheet1!$B$4"))
                Assert.That(book.GetDefinedNames().Single(Function(item) item.Name = "SalesColumn").Formula, [Is].EqualTo("Sheet1!$B$2:$B$3"))
                Dim pivot = book.GetPivotTables("Summary").Single()
                Assert.That(pivot.SourceAddress, [Is].EqualTo("A1:C3"))
                Assert.That(pivot.SourceSheet, [Is].EqualTo("Sheet1"))
                Assert.That(pivot.SourceName, [Is].Null)
                book.RecalculateAll()
                Assert.That(book.LookupCellValue(Of Double)("Sheet1", 3, 1, cached), [Is].EqualTo(20))
                Assert.That(book.LookupCellValue(Of Double)("Summary", 0, 7, cached), [Is].EqualTo(30))
                book.RefreshPivotTable("Summary", "SalesPivot", cached)
                book.SaveCopyTo(saved, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(saved)
        End Using
    End Sub

    <Test>
    Public Sub TableHeadersToggleWithoutMovingDataAndPivotRefreshUsesSavedColumnNames()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableInitialCalculation = True, .DisableCalculationEngine = False
        }
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            book.AddSheet("Summary")
            book.WriteRangeValues(New ExcelRange("Sheet1", "A1:C6").AddressStart, PivotSampleRows)
            book.AddExcelTable(New ExcelRange("Sheet1", "A1:C6"), "HiddenHeaders")
            book.AddPivotTableFromExcelTable("HeaderPivot", "HiddenHeaders", New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All),
                New ExcelPivotTableLayout("Region", "Sales"), cached)
            book.SetExcelTableValueFilters("Sheet1", "HiddenHeaders", {New ExcelValueFilter(0, {"East"})})
            book.SetWorkbookProtection(structureLocked:=True)
            Assert.That(book.GetRowOutline("Sheet1", 1).Hidden, [Is].True)
            book.SetExcelTableHeadersVisible("Sheet1", "HiddenHeaders", False)
            Dim table = book.GetExcelTables("Sheet1").Single()
            Assert.That(table.HasHeaders, [Is].False)
            Assert.That(table.Address, [Is].EqualTo("A2:C6"))
            Assert.That(table.ColumnNames, [Is].EqualTo({"Region", "Year", "Sales"}))
            Assert.That(book.GetValueFilters("Sheet1", "HiddenHeaders"), [Is].Empty)
            Assert.That(book.GetRowOutline("Sheet1", 1).Hidden, [Is].False)
            Assert.That(book.IsEmptyCell(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All)), [Is].True)
            Assert.That(book.LookupCellValue(Of String)("Sheet1", 1, 0, cached), [Is].EqualTo("West"))
            book.WriteCellValue("Sheet1", 1, 2, 20)
            book.RefreshPivotTable("Summary", "HeaderPivot", cached)
            Assert.That(book.LookupCellValue(Of Double)("Summary", 5, 2, cached), [Is].EqualTo(43))

            book.WriteCellValue("Sheet1", 0, 0, "Existing contents")
            Assert.Throws(Of NotSupportedException)(Sub() book.SetExcelTableHeadersVisible("Sheet1", "HiddenHeaders", True))
            Assert.That(book.LookupCellValue(Of String)("Sheet1", 0, 0, cached), [Is].EqualTo("Existing contents"))
            Assert.That(book.GetExcelTables("Sheet1").Single().HasHeaders, [Is].False)
            book.WriteCellValue("Sheet1", 0, 0, DirectCast(Nothing, String))
            book.SetExcelTableHeadersVisible("Sheet1", "HiddenHeaders", True)
            Assert.That(book.GetExcelTables("Sheet1").Single().HasHeaders, [Is].True)
            Assert.That(book.LookupCellValue(Of String)("Sheet1", 0, 0, cached), [Is].EqualTo("Region"))
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim saved = file.WorkbookPart.WorksheetParts.First().TableDefinitionParts.Single().Table
                Assert.That(saved.GetFirstChild(Of AutoFilter)().Reference.Value, [Is].EqualTo("A1:C6"))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub TableTotalsShiftOnlyTableColumnsAndRetainCustomSettingsWhenHidden()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableInitialCalculation = True, .DisableCalculationEngine = False
        }
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream(), hidden As New MemoryStream()
            book.AddSheet("Summary")
            book.WriteRangeValues(New ExcelRange("Sheet1", "A1:B4").AddressStart,
                New Object(,) {{"Region", "Sales"}, {"East", 12}, {"West", 20}, {"Below", 99}})
            book.WriteCellValue("Sheet1", 3, 2, "Outside")
            book.AddExcelTable(New ExcelRange("Sheet1", "A1:B3"), "SalesTotals")
            book.SetExcelTableValueFilters("Sheet1", "SalesTotals", {New ExcelValueFilter(0, {"East"})})
            book.SortExcelTable("Sheet1", "SalesTotals", {New ExcelSortKey("Sales", descending:=True)})
            book.WriteCellFormula("Summary", 0, 7, "Sheet1!$B$4", False)
            book.AddPivotTableFromExcelTable("TotalsPivot", "SalesTotals", New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All),
                New ExcelPivotTableLayout("Region", "Sales"), cached)

            Dim totals = {ExcelTableTotal.ForLabel(0, "Sum"), New ExcelTableTotal(1, ExcelTableTotalFunction.Sum)}
            book.SetExcelTableTotalsRow("Sheet1", "SalesTotals", True, totals)
            Assert.That(book.GetExcelTables("Sheet1").Single().HasTotalsRow, [Is].True)
            Assert.That(book.GetExcelTables("Sheet1").Single().Address, [Is].EqualTo("A1:B4"))
            Assert.That(book.LookupCellFormula("Sheet1", 3, 1), [Is].EqualTo("SUBTOTAL(109,[Sales])"))
            Assert.That(book.LookupCellFormula("Summary", 0, 7), [Is].EqualTo("Sheet1!$B$5"))
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 4, 1, cached), [Is].EqualTo(99))
            Assert.That(book.LookupCellValue(Of String)("Sheet1", 3, 2, cached), [Is].EqualTo("Outside"))
            Assert.That(book.GetRowOutline("Sheet1", 2).Hidden, [Is].True)
            book.RecalculateCell("Sheet1", 3, 1)
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 3, 1, cached), [Is].EqualTo(12))
            book.RefreshPivotTable("Summary", "TotalsPivot", cached)
            Assert.That(book.LookupCellValue(Of Double)("Summary", 5, 2, cached), [Is].EqualTo(32))

            book.SetExcelTableTotalsRow("Sheet1", "SalesTotals", True, {ExcelTableTotal.ForFormula(1, "=SUBTOTAL(109,[Sales])+1")})
            book.SetExcelTableTotalsRow("Sheet1", "SalesTotals", False)
            Assert.That(book.GetExcelTables("Sheet1").Single().HasTotalsRow, [Is].False)
            Assert.That(book.LookupCellFormula("Summary", 0, 7), [Is].EqualTo("Sheet1!$B$4"))
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 3, 1, cached), [Is].EqualTo(99))
            book.SaveCopyTo(hidden, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(hidden)
            hidden.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(hidden, options)
                Assert.That(reopened.GetExcelTableTotals("Sheet1", "SalesTotals").Single().Calculation, [Is].EqualTo(ExcelTableTotalFunction.Custom))
                reopened.SetExcelTableTotalsRow("Sheet1", "SalesTotals", True)
                Assert.That(reopened.LookupCellFormula("Sheet1", 3, 1), [Is].EqualTo("SUBTOTAL(109,[Sales])+1"))
                reopened.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim saved = file.WorkbookPart.WorksheetParts.First().TableDefinitionParts.Single().Table
                Assert.That(saved.GetFirstChild(Of AutoFilter)().Reference.Value, [Is].EqualTo("A1:B3"))
                Assert.That(saved.GetFirstChild(Of SortState)().Reference.Value, [Is].EqualTo("A2:B3"))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub RemovingAFilteredAndSortedColumnReappliesDateGroupsAndKeepsTheRemainingKey()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            Dim range As New ExcelRange("Sheet1", "A1:C6")
            book.WriteRangeValues(range.AddressStart, New Object(,) {
                {"Region", "Date", "Sales"}, {"East", New DateTime(2026, 12, 1), 5}, {"West", New DateTime(2026, 12, 2), 8},
                {"East", New DateTime(2026, 12, 3), 9}, {"West", New DateTime(2027, 1, 1), 10}, {"East", New DateTime(2027, 1, 2), 11}
            })
            book.AddExcelTable(range, "Selections")
            book.GroupRows("Sheet1", 3, 3)
            book.SetRowGroupCollapsed("Sheet1", 3, 3, True)
            book.SetExcelTableDateGroupFilters("Sheet1", "Selections",
                {New ExcelDateGroupFilter(1, {New ExcelDateFilterSelection(New DateTime(2026, 12, 1), ExcelDateFilterPrecision.Month)})},
                {New ExcelValueFilter(0, {"East"})})
            book.SortExcelTable("Sheet1", "Selections", {New ExcelSortKey("Region"), New ExcelSortKey("Sales", descending:=True)})
            Assert.That(book.GetRowOutline("Sheet1", 2).Hidden, [Is].True)
            book.RemoveColumns("Sheet1", 0, 1, updateFormulasAndReferences:=True)
            Assert.That(book.GetRowOutline("Sheet1", 2).Hidden, [Is].False)
            Assert.That(book.GetRowOutline("Sheet1", 3), [Is].EqualTo((1, True)))
            Assert.That(book.GetRowOutline("Sheet1", 4).Hidden, [Is].True)
            Assert.That(book.GetDateGroupFilters("Sheet1", "Selections").Single().ColumnIndex, [Is].Zero)
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim table = file.WorkbookPart.WorksheetParts.Single().TableDefinitionParts.Single().Table
                Dim sort = table.GetFirstChild(Of SortState)()
                Assert.That(table.Reference.Value, [Is].EqualTo("A1:B6"))
                Assert.That(sort.Reference.Value, [Is].EqualTo("A2:B6"))
                Assert.That(sort.Elements(Of SortCondition)().Single().Reference.Value, [Is].EqualTo("B2:B6"))
                Assert.That(sort.Elements(Of SortCondition)().Single().Descending.Value, [Is].True)
            End Using
        End Using
    End Sub

    <Test>
    Public Sub TableBodyEditsKeepAdjacentCellsAndRestoreCalculatedColumnsAfterEmptying()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableInitialCalculation = True, .DisableCalculationEngine = False
        }
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using original As New MemoryStream(), saved As New MemoryStream()
            Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                book.WriteRangeValues(New ExcelRange("Sheet1", "A1:C4").AddressStart,
                    New Object(,) {{"Region", "Sales", "Double"}, {"East", 12, Nothing}, {"West", 20, Nothing}, {"Below", 99, Nothing}})
                book.WriteCellValue("Sheet1", 1, 3, "Right")
                book.WriteCellValue("Sheet1", 3, 3, "Outside")
                book.AddExcelTable(New ExcelRange("Sheet1", "A1:C3"), "SalesData")
                For row = 1 To 2
                    book.WriteCellFormula("Sheet1", row, 2, "[@Sales]*2", False)
                Next
                book.SaveCopyTo(original, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            original.Position = 0
            Using file = SpreadsheetDocument.Open(original, True)
                Dim table = file.WorkbookPart.WorksheetParts.Single().TableDefinitionParts.Single().Table
                table.TableColumns.Elements(Of TableColumn)().Last().CalculatedColumnFormula = New CalculatedColumnFormula("[@Sales]*2")
                table.Save()
            End Using
            original.Position = 0
            Using book As New OpenXmlExcelDataOperations(original, options)
                book.SetExcelTableValueFilters("Sheet1", "SalesData", {New ExcelValueFilter(0, {"East"})})
                Assert.Throws(Of StructuralReferenceCompatibilityException)(Sub() book.AddExcelTableRows("Sheet1", "SalesData", 1, 1))
                Assert.Throws(Of StructuralReferenceCompatibilityException)(Sub() book.RemoveExcelTableRows("Sheet1", "SalesData", 0, 1))
                book.AddExcelTableRows("Sheet1", "SalesData", 2, 1)
                Assert.That(book.GetExcelTables("Sheet1").Single().DataRowCount, [Is].EqualTo(3))
                Assert.That(book.LookupCellFormula("Sheet1", 3, 2), [Is].EqualTo("[@Sales]*2"))
                Assert.That(book.LookupCellValue(Of Double)("Sheet1", 4, 1, cached), [Is].EqualTo(99))
                book.SetExcelTableValueFilters("Sheet1", "SalesData", Array.Empty(Of ExcelValueFilter)())
                book.RemoveExcelTableRows("Sheet1", "SalesData", 2, 1)

                book.AddExcelTableRows("Sheet1", "SalesData", 1, 1)
                Assert.That(book.GetExcelTables("Sheet1").Single().DataRowCount, [Is].EqualTo(3))
                Assert.That(book.LookupCellFormula("Sheet1", 2, 2), [Is].EqualTo("[@Sales]*2"))
                Assert.That(book.LookupCellValue(Of Double)("Sheet1", 3, 1, cached), [Is].EqualTo(20))
                Assert.That(book.LookupCellValue(Of String)("Sheet1", 3, 3, cached), [Is].EqualTo("Outside"))
                book.RemoveExcelTableRows("Sheet1", "SalesData", 1, 1)
                Assert.That(book.LookupCellValue(Of Double)("Sheet1", 2, 1, cached), [Is].EqualTo(20))
                Assert.That(book.LookupCellValue(Of Double)("Sheet1", 3, 1, cached), [Is].EqualTo(99))

                book.AddExcelTableColumns("Sheet1", "SalesData", 3, 1)
                Assert.That(book.LookupCellValue(Of String)("Sheet1", 1, 4, cached), [Is].EqualTo("Right"))
                Assert.That(book.LookupCellValue(Of String)("Sheet1", 3, 3, cached), [Is].EqualTo("Outside"))
                book.RemoveExcelTableColumns("Sheet1", "SalesData", 3, 1)
                Assert.That(book.LookupCellValue(Of String)("Sheet1", 1, 3, cached), [Is].EqualTo("Right"))

                book.SetExcelTableValueFilters("Sheet1", "SalesData", Array.Empty(Of ExcelValueFilter)())
                book.RemoveExcelTableRows("Sheet1", "SalesData", 0, 2)
                Assert.That(book.GetExcelTables("Sheet1").Single().DataRowCount, [Is].Zero)
                Assert.That(book.GetExcelTables("Sheet1").Single().Address, [Is].EqualTo("A1:C2"))
                Assert.That(book.LookupCellValue(Of Double)("Sheet1", 2, 1, cached), [Is].EqualTo(99))
                book.AddExcelTableRows("Sheet1", "SalesData", 0, 2)
                Assert.That(book.GetExcelTables("Sheet1").Single().Address, [Is].EqualTo("A1:C3"))
                Assert.That(book.GetExcelTables("Sheet1").Single().DataRowCount, [Is].EqualTo(2))
                Assert.That(book.LookupCellFormula("Sheet1", 1, 2), [Is].EqualTo("[@Sales]*2"))
                Assert.That(book.LookupCellFormula("Sheet1", 2, 2), [Is].EqualTo("[@Sales]*2"))
                Assert.That(book.LookupCellValue(Of Double)("Sheet1", 3, 1, cached), [Is].EqualTo(99))
                book.SaveCopyTo(saved, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(saved)
        End Using
    End Sub

    <Test>
    Public Sub TableDuplicateRemovalKeepsFirstHiddenRecordReappliesRankAndRetainsTotals()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableInitialCalculation = True, .DisableCalculationEngine = False
        }
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            Dim range As New ExcelRange("Sheet1", "A1:D6")
            book.WriteRangeValues(range.AddressStart, New Object(,) {
                {"Key", "Region", "Sales", "Double"},
                {"A", "Hide", 9, Nothing}, {"A", "Show", 90, Nothing}, {"B", "Show", 18, Nothing},
                {"C", "Show", 12, Nothing}, {"B", "Show", 45, Nothing}
            })
            book.AddExcelTable(range, "Duplicates")
            For row = 1 To 5
                book.WriteCellFormula("Sheet1", row, 3, "C" & (row + 1).ToString() & "*2", False)
            Next
            book.WriteCellValue("Sheet1", 8, 0, "Outside below")
            book.WriteCellValue("Sheet1", 4, 4, "Outside right")
            book.WriteCellFormula("Sheet1", 0, 6, "D5", False)
            book.SetExcelTableTotalsRow("Sheet1", "Duplicates", True,
                {ExcelTableTotal.ForLabel(0, "Total"), New ExcelTableTotal(2, ExcelTableTotalFunction.Sum)})
            book.SetExcelTableTopFilters("Sheet1", "Duplicates", {New ExcelTopFilter(2, 1)},
                {New ExcelComparisonFilter(1, ExcelRuleOperator.Equal, "Show")})
            Assert.That(book.GetRowOutline("Sheet1", 1).Hidden, [Is].True)
            Assert.That(book.GetRowOutline("Sheet1", 2).Hidden, [Is].False)

            Assert.That(book.RemoveExcelTableDuplicates("Sheet1", "Duplicates", {0}), [Is].EqualTo(2))
            Assert.That(book.GetExcelTables("Sheet1").Single().Address, [Is].EqualTo("A1:D5"))
            Assert.That(book.GetExcelTables("Sheet1").Single().HasTotalsRow, [Is].True)
            Assert.That(book.LookupCellValue(Of String)("Sheet1", 1, 1, cached), [Is].EqualTo("Hide"))
            Assert.That(book.LookupCellFormula("Sheet1", 2, 3), [Is].EqualTo("C3*2"))
            Assert.That(book.LookupCellFormula("Sheet1", 3, 3), [Is].EqualTo("C4*2"))
            Assert.That(book.LookupCellFormula("Sheet1", 4, 2), [Is].EqualTo("SUBTOTAL(109,[Sales])"))
            Assert.That(book.LookupCellFormula("Sheet1", 0, 6), [Is].EqualTo("D5"))
            Assert.That(book.LookupCellValue(Of String)("Sheet1", 4, 4, cached), [Is].EqualTo("Outside right"))
            Assert.That(book.LookupCellValue(Of String)("Sheet1", 9, 0, cached), [Is].EqualTo("Outside below"))
            Assert.That(Enumerable.Range(1, 3).Where(Function(row) Not book.GetRowOutline("Sheet1", row).Hidden), [Is].EqualTo({2}))
            Assert.That(book.RemoveExcelTableDuplicates("Sheet1", "Duplicates", {0}), [Is].Zero)
            book.RecalculateCell("Sheet1", 4, 2)
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 4, 2, cached), [Is].EqualTo(18))
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim filter = file.WorkbookPart.WorksheetParts.Single().TableDefinitionParts.Single().Table.GetFirstChild(Of AutoFilter)()
                Assert.That(filter.Reference.Value, [Is].EqualTo("A1:D4"))
                Assert.That(filter.Descendants(Of Top10)().Single().FilterValue.Value, [Is].EqualTo(18))
            End Using
        End Using
    End Sub

End Class
