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

End Class
