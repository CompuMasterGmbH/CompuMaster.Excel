Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

<TestFixture>
Public Class OpenXmlExcelOpsWorksheetPreviewTest

    ' An interactive preview must distinguish saved empty results and errors from missing formula results.
    <Test, SetCulture("en-US")>
    Public Sub ReadsCachedFormattedResultsWithoutRecalculatingOrChangingFormulaCells()
        Dim data = CreateWorkbook(
            Sub(part, sheets)
                Dim styles = part.AddNewPart(Of WorkbookStylesPart)()
                styles.Stylesheet = New Stylesheet(
                    New Fonts(New Font(New FontName With {.Val = "Calibri"}, New FontSize With {.Val = 11})) With {.Count = 1UI},
                    New Fills(New Fill(New PatternFill With {.PatternType = PatternValues.None}),
                              New Fill(New PatternFill With {.PatternType = PatternValues.Gray125})) With {.Count = 2UI},
                    New Borders(New Border()) With {.Count = 1UI},
                    New CellStyleFormats(New CellFormat()) With {.Count = 1UI},
                    New CellFormats(New CellFormat(), New CellFormat With {.NumberFormatId = 9UI, .ApplyNumberFormat = True}) With {.Count = 2UI})
                Dim row As New Row(
                    New Cell(New CellFormula("1/2"), New CellValue("0.25")) With {.CellReference = "A1", .StyleIndex = 1UI},
                    New Cell(New CellFormula("1+1")) With {.CellReference = "B1"},
                    New Cell(New CellFormula("IF(TRUE,"""",""text"")"), New CellValue("")) With {.CellReference = "C1", .DataType = CellValues.String},
                    New Cell(New CellValue("#DIV/0!")) With {.CellReference = "D1", .DataType = CellValues.Error}) With {.RowIndex = 1UI}
                AddWorksheet(part, sheets, "Overview", New Worksheet(New SheetData(row)))
            End Sub)

        Using book As New OpenXmlExcelDataOperations(data, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly)),
              saved As New MemoryStream()
            Dim preview = book.ReadWorksheetPreview("Overview", 0, 0, 1, 4)
            Dim cells = preview.Cells.ToDictionary(Function(cell) cell.ColumnIndex)

            Using Assert.EnterMultipleScope()
                Assert.That(cells(0).Text, [Is].EqualTo("25%"))
                Assert.That(cells(0).Formula, [Is].EqualTo("1/2"))
                Assert.That(cells(0).IsFormulaResultMissing, [Is].False)
                Assert.That(cells(0).Formatting.NumberFormat, [Is].EqualTo("0%"))
                Assert.That(cells(1).Formula, [Is].EqualTo("1+1"))
                Assert.That(cells(1).Text, [Is].Empty)
                Assert.That(cells(1).IsFormulaResultMissing, [Is].True)
                Assert.That(cells(2).Text, [Is].Empty)
                Assert.That(cells(2).IsFormulaResultMissing, [Is].False)
                Assert.That(cells(3).Text, [Is].EqualTo("#DIV/0!"))
                Assert.That(cells(3).Formula, [Is].Null)
                Assert.That(book.HasMissingCachedFormulaResult("Overview", 0, 1), [Is].True)
            End Using

            book.SaveCopyTo(saved, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            saved.Position = 0
            Using document = SpreadsheetDocument.Open(saved, False)
                Dim sheet = document.WorkbookPart.WorksheetParts.Single().Worksheet
                Dim storedCells = sheet.Descendants(Of Cell)().ToDictionary(Function(cell) cell.CellReference.Value)
                Assert.That(storedCells("A1").CellValue.Text, [Is].EqualTo("0.25"))
                Assert.That(storedCells("B1").CellValue, [Is].Null)
            End Using
        End Using
    End Sub

    ' Only visible worksheets appear in the preview's tab list, in workbook order.
    <Test>
    Public Sub ListsVisibleWorksheetsRatherThanHiddenOrChartTabs()
        Dim data = CreateWorkbook(
            Sub(part, sheets)
                AddWorksheet(part, sheets, "Overview", New Worksheet(New SheetData()))
                AddWorksheet(part, sheets, "Hidden", New Worksheet(New SheetData())).State = SheetStateValues.Hidden
                Dim chart = part.AddNewPart(Of ChartsheetPart)()
                chart.Chartsheet = New Chartsheet(New ChartSheetViews(New ChartSheetView With {.WorkbookViewId = 0UI}))
                sheets.AppendChild(New Sheet With {.Name = "Chart", .Id = part.GetIdOfPart(chart), .SheetId = 3UI})
                AddWorksheet(part, sheets, "Very hidden", New Worksheet(New SheetData())).State = SheetStateValues.VeryHidden
                AddWorksheet(part, sheets, "Detail", New Worksheet(New SheetData()))
            End Sub)

        Using book As New OpenXmlExcelDataOperations(data, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            Assert.That(book.GetWorksheetPreviewNames(), [Is].EqualTo(New String() {"Overview", "Detail"}))
        End Using
    End Sub

    ' A viewport that intersects a merge still needs the anchor's text after the anchor scrolls out of view.
    <Test>
    Public Sub ReturnsIntersectingMergeAnchorsAndStoredSheetGeometry()
        Dim data = CreateWorkbook(
            Sub(part, sheets)
                Dim pane As New Pane With {.HorizontalSplit = 1, .VerticalSplit = 1, .TopLeftCell = "B2",
                                          .ActivePane = PaneValues.BottomRight, .State = PaneStateValues.Frozen}
                Dim view As New SheetView(pane) With {.WorkbookViewId = 0UI, .ShowGridLines = False}
                Dim columns As New Columns(
                    New Column With {.Min = 2UI, .Max = 2UI, .Width = 12, .Hidden = True, .CustomWidth = True},
                    New Column With {.Min = 3UI, .Max = 3UI, .Width = 18, .CustomWidth = True})
                Dim sheetData As New SheetData(
                    New Row(TextCell("A1", "Merged heading")) With {.RowIndex = 1UI},
                    New Row With {.RowIndex = 2UI, .Hidden = True},
                    New Row With {.RowIndex = 3UI, .Height = 24, .CustomHeight = True})
                Dim worksheet As New Worksheet(New SheetDimension With {.Reference = "A1"}, New SheetViews(view),
                    New SheetFormatProperties With {.DefaultRowHeight = 15}, columns, sheetData,
                    New MergeCells(New MergeCell With {.Reference = "A1:C3"}))
                AddWorksheet(part, sheets, "Overview", worksheet)
            End Sub)

        Using book As New OpenXmlExcelDataOperations(data, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            Dim info = book.GetWorksheetPreviewInfo("Overview")
            Dim preview = book.ReadWorksheetPreview("Overview", 1, 1, 2, 2)
            Dim anchor = preview.Cells.Single()
            Dim merge = preview.MergedRanges.Single()

            Using Assert.EnterMultipleScope()
                Assert.That(info.RowCount, [Is].EqualTo(3))
                Assert.That(info.ColumnCount, [Is].EqualTo(3))
                Assert.That(info.FrozenRows, [Is].EqualTo(1))
                Assert.That(info.FrozenColumns, [Is].EqualTo(1))
                Assert.That(info.ShowGridLines, [Is].False)
                Assert.That(preview.RowHeights, [Is].EqualTo(New Double() {0, 32}))
                Assert.That(preview.ColumnWidths(0), [Is].Zero)
                Assert.That(preview.ColumnWidths(1), [Is].GreaterThan(0))
                Assert.That(merge.LocalAddress(), [Is].EqualTo("A1:C3"))
                Assert.That(anchor.RowIndex, [Is].Zero)
                Assert.That(anchor.ColumnIndex, [Is].Zero)
                Assert.That(anchor.Text, [Is].EqualTo("Merged heading"))
            End Using
        End Using
    End Sub

    ' The preview can seek to the grid edge and returns only existing cells in sparse viewports.
    <Test>
    Public Sub ReadsSparseViewportsAtTheGridEdgeAndBoundsRequests()
        Dim data = CreateWorkbook(
            Sub(part, sheets)
                Dim sheetData As New SheetData(
                    New Row(TextCell("A1", "First")) With {.RowIndex = 1UI},
                    New Row(TextCell("XFD1048576", "Last")) With {.RowIndex = 1048576UI})
                AddWorksheet(part, sheets, "Overview", New Worksheet(sheetData))
            End Sub)

        Using book As New OpenXmlExcelDataOperations(data, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            Dim info = book.GetWorksheetPreviewInfo("Overview")
            Dim empty = book.ReadWorksheetPreview("Overview", 500000, 7000, 100, 100)
            Dim corner = book.ReadWorksheetPreview("Overview", 1048574, 16382, 2, 2).Cells.Single()

            Using Assert.EnterMultipleScope()
                Assert.That(info.RowCount, [Is].EqualTo(1048576))
                Assert.That(info.ColumnCount, [Is].EqualTo(16384))
                Assert.That(empty.Cells, [Is].Empty)
                Assert.That(empty.RowHeights, Has.Count.EqualTo(100))
                Assert.That(empty.ColumnWidths, Has.Count.EqualTo(100))
                Assert.That(corner.RowIndex, [Is].EqualTo(1048575))
                Assert.That(corner.ColumnIndex, [Is].EqualTo(16383))
                Assert.That(corner.Text, [Is].EqualTo("Last"))
                Assert.Throws(Of ArgumentOutOfRangeException)(Sub() book.ReadWorksheetPreview("Overview", 0, 0, 101, 100))
                Assert.Throws(Of ArgumentOutOfRangeException)(Sub() book.ReadWorksheetPreview("Overview", 1048575, 0, 2, 1))
                Assert.Throws(Of ArgumentOutOfRangeException)(Sub() book.ReadWorksheetPreview("Overview", 0, -1, 1, 1))
            End Using
        End Using
    End Sub

    Private Shared Function CreateWorkbook(configure As Action(Of WorkbookPart, Sheets)) As Byte()
        Using stream As New MemoryStream()
            Using document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook)
                Dim part = document.AddWorkbookPart()
                Dim sheets As New Sheets()
                part.Workbook = New Workbook(New BookViews(New WorkbookView()), sheets)
                configure(part, sheets)
            End Using
            Return stream.ToArray()
        End Using
    End Function

    Private Shared Function AddWorksheet(part As WorkbookPart, sheets As Sheets, name As String, worksheet As Worksheet) As Sheet
        Dim sheetPart = part.AddNewPart(Of WorksheetPart)()
        sheetPart.Worksheet = worksheet
        Return sheets.AppendChild(New Sheet With {.Name = name, .Id = part.GetIdOfPart(sheetPart),
                                                 .SheetId = CUInt(sheets.ChildElements.Count + 1)})
    End Function

    Private Shared Function TextCell(address As String, value As String) As Cell
        Return New Cell(New InlineString(New Text(value))) With {.CellReference = address, .DataType = CellValues.InlineString}
    End Function

End Class
