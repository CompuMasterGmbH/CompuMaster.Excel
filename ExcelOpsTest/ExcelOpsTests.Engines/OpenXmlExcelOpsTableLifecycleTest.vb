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

End Class
