Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework
Imports Color = System.Drawing.Color
Imports Excel2010 = DocumentFormat.OpenXml.Office2010.Excel
Imports OfficeExcel = DocumentFormat.OpenXml.Office.Excel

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

    ' A preview may combine resolved rules, but an unresolved rule affects only its own cells.
    <Test, SetCulture("en-US")>
    Public Sub AppliesLiteralConditionalRulesInPriorityOrderUsingOnlyCachedValues()
        Dim data = CreateWorkbook(
            Sub(part, sheets)
                Dim styles = part.AddNewPart(Of WorkbookStylesPart)()
                styles.Stylesheet = New Stylesheet(New DifferentialFormats(
                    New DifferentialFormat(RuleFill("FF008000"), New NumberingFormat With {.NumberFormatId = 164UI, .FormatCode = "0.00"}),
                    New DifferentialFormat(RuleFill("FFFF0000"), New Font(New Bold())),
                    New DifferentialFormat(RuleFill("FF0000FF"))))
                Dim row As New Row(
                    New Cell(New CellValue("5")) With {.CellReference = "A1"},
                    New Cell(New CellValue("5")) With {.CellReference = "B1"},
                    New Cell(New CellValue("5")) With {.CellReference = "C1"},
                    New Cell(New CellFormula("2+3")) With {.CellReference = "D1"},
                    New Cell(New CellValue("#N/A")) With {.CellReference = "E1", .DataType = CellValues.Error},
                    New Cell(New CellFormula("1+1"), New CellValue("5")) With {.CellReference = "F1"},
                    TextCell("G1", "Ready"),
                    New Cell(New CellValue("1")) With {.CellReference = "H1", .DataType = CellValues.Boolean},
                    New Cell(New CellValue("5")) With {.CellReference = "I1"},
                    New Cell(New CellValue("5")) With {.CellReference = "J1"}) With {.RowIndex = 1UI}

                Dim extendedRule As New Excel2010.ConditionalFormattingRule(New OfficeExcel.Formula("I1>0")) With {
                    .Priority = 6, .Id = "{48B211A5-7399-470B-88C9-A9A3211334B2}"
                }
                extendedRule.SetAttribute(New OpenXmlAttribute("type", "", "expression"))
                Dim extended As New Excel2010.ConditionalFormatting(extendedRule, New OfficeExcel.ReferenceSequence("I1"))
                Dim extension As New WorksheetExtension(New Excel2010.ConditionalFormattings(extended)) With {
                    .Uri = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}"
                }
                Dim worksheet As New Worksheet(New SheetData(row),
                    ConditionalGroup("A1:XFD1048576", New ConditionalFormattingRule(New Formula("0"), New Formula("10")) With {
                        .Type = ConditionalFormatValues.CellIs, .Operator = ConditionalFormattingOperatorValues.Between, .Priority = 9, .FormatId = 1UI}),
                    ConditionalGroup("A1:XFD1048576", New ConditionalFormattingRule(New Formula("3")) With {
                        .Type = ConditionalFormatValues.CellIs, .Operator = ConditionalFormattingOperatorValues.GreaterThan, .Priority = 3, .FormatId = 0UI}),
                    ConditionalGroup("A1", New ConditionalFormattingRule(New Formula("5")) With {
                        .Type = ConditionalFormatValues.CellIs, .Operator = ConditionalFormattingOperatorValues.Equal, .Priority = 1, .FormatId = 2UI, .StopIfTrue = True}),
                    ConditionalGroup("A1 B1", New ConditionalFormattingRule(New Formula("A1>0")) With {
                        .Type = ConditionalFormatValues.Expression, .Priority = 5, .FormatId = 1UI}),
                    ConditionalGroup("E1", New ConditionalFormattingRule(New Formula("""#N/A""")) With {
                        .Type = ConditionalFormatValues.CellIs, .Operator = ConditionalFormattingOperatorValues.Equal, .Priority = 2, .FormatId = 2UI}),
                    ConditionalGroup("G1", New ConditionalFormattingRule(New Formula("""ready""")) With {
                        .Type = ConditionalFormatValues.CellIs, .Operator = ConditionalFormattingOperatorValues.Equal, .Priority = 7, .FormatId = 2UI}),
                    ConditionalGroup("H1", New ConditionalFormattingRule(New Formula("TRUE")) With {
                        .Type = ConditionalFormatValues.CellIs, .Operator = ConditionalFormattingOperatorValues.Equal, .Priority = 8, .FormatId = 2UI}),
                    ConditionalGroup("J1", New ConditionalFormattingRule(New Formula("B1")) With {
                        .Type = ConditionalFormatValues.CellIs, .Operator = ConditionalFormattingOperatorValues.Equal, .Priority = 4, .FormatId = 2UI}),
                    New WorksheetExtensionList(extension))
                AddWorksheet(part, sheets, "Overview", worksheet)
            End Sub)

        Using book As New OpenXmlExcelDataOperations(data, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            Dim baseAppearance = book.ReadWorksheetPreview("Overview", 0, 0, 1, 10).Cells
            Dim cells = book.ReadWorksheetPreview("Overview", 0, 0, 1, 10, showConditionalFormatting:=True).Cells.ToDictionary(Function(cell) cell.ColumnIndex)

            Using Assert.EnterMultipleScope()
                Assert.That(baseAppearance(2).Text, [Is].EqualTo("5"))
                Assert.That(baseAppearance.All(Function(cell) Not cell.BackgroundColor.HasValue), [Is].True)
                Assert.That(cells(0).BackgroundColor?.ToArgb(), [Is].EqualTo(Color.Blue.ToArgb()))
                Assert.That(cells(0).Formatting.Bold, [Is].False)
                Assert.That(cells(1).BackgroundColor, [Is].Null)
                Assert.That(cells(1).Text, [Is].EqualTo("5"))
                Assert.That(cells(2).BackgroundColor?.ToArgb(), [Is].EqualTo(Color.Green.ToArgb()))
                Assert.That(cells(2).Formatting.Bold, [Is].True)
                Assert.That(cells(2).Text, [Is].EqualTo("5.00"))
                Assert.That(cells(3).IsFormulaResultMissing, [Is].True)
                Assert.That(cells(3).BackgroundColor, [Is].Null)
                Assert.That(cells(4).Text, [Is].EqualTo("#N/A"))
                Assert.That(cells(4).BackgroundColor, [Is].Null)
                Assert.That(cells(5).Formula, [Is].EqualTo("1+1"))
                Assert.That(cells(5).Text, [Is].EqualTo("5.00"))
                Assert.That(cells(6).BackgroundColor?.ToArgb(), [Is].EqualTo(Color.Blue.ToArgb()))
                Assert.That(cells(7).BackgroundColor?.ToArgb(), [Is].EqualTo(Color.Blue.ToArgb()))
                Assert.That(cells(8).BackgroundColor, [Is].Null)
                Assert.That(cells(9).BackgroundColor, [Is].Null)
                Assert.That(book.HasUnsavedChanges, [Is].False)
                Assert.That(book.GetCellFormatting(New ExcelCell("Overview", "C1", ExcelCell.ValueTypes.All)).Bold, [Is].False)
            End Using
        End Using
    End Sub

    ' A merged cell can display an anchor that lies outside the requested rectangle.
    <Test>
    Public Sub FormatsVisibleMergedContentUsingTheAnchorRule()
        Dim data = CreateWorkbook(
            Sub(part, sheets)
                Dim styles = part.AddNewPart(Of WorkbookStylesPart)()
                styles.Stylesheet = New Stylesheet(New DifferentialFormats(New DifferentialFormat(RuleFill("FF0000FF"))))
                Dim row As New Row(New Cell(New CellValue("5")) With {.CellReference = "A1"}) With {.RowIndex = 1UI}
                Dim worksheet As New Worksheet(New SheetData(row),
                    New MergeCells(New MergeCell With {.Reference = "A1:C3"}),
                    ConditionalGroup("A1", New ConditionalFormattingRule(New Formula("5")) With {
                        .Type = ConditionalFormatValues.CellIs, .Operator = ConditionalFormattingOperatorValues.Equal, .Priority = 1, .FormatId = 0UI}))
                AddWorksheet(part, sheets, "Overview", worksheet)
            End Sub)

        Using book As New OpenXmlExcelDataOperations(data, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            Dim preview = book.ReadWorksheetPreview("Overview", 1, 1, 2, 2, showConditionalFormatting:=True)
            Dim anchor = preview.Cells.Single()
            Assert.That((anchor.RowIndex, anchor.ColumnIndex), [Is].EqualTo((0, 0)))
            Assert.That(anchor.BackgroundColor?.ToArgb(), [Is].EqualTo(Color.Blue.ToArgb()))
        End Using
    End Sub

    ' An unreadable rule scope leaves the viewport readable in its base styles.
    <TestCase("A:A"), TestCase("#REF!")>
    Public Sub UnreadableConditionalRuleScopeLeavesBaseFormatting(references As String)
        Dim data = CreateWorkbook(
            Sub(part, sheets)
                Dim styles = part.AddNewPart(Of WorkbookStylesPart)()
                styles.Stylesheet = New Stylesheet(New DifferentialFormats(New DifferentialFormat(RuleFill("FF0000FF"))))
                Dim row As New Row(New Cell(New CellValue("5")) With {.CellReference = "A1"}) With {.RowIndex = 1UI}
                Dim worksheet As New Worksheet(New SheetData(row),
                    ConditionalGroup("A1", New ConditionalFormattingRule(New Formula("5")) With {
                        .Type = ConditionalFormatValues.CellIs, .Operator = ConditionalFormattingOperatorValues.Equal, .Priority = 1, .FormatId = 0UI}),
                    ConditionalGroup(references, New ConditionalFormattingRule(New Formula("A1>0")) With {
                        .Type = ConditionalFormatValues.Expression, .Priority = 2, .FormatId = 0UI}))
                AddWorksheet(part, sheets, "Overview", worksheet)
            End Sub)

        Using book As New OpenXmlExcelDataOperations(data, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            Dim cell = book.ReadWorksheetPreview("Overview", 0, 0, 1, 1, showConditionalFormatting:=True).Cells.Single()
            Assert.That(cell.Text, [Is].EqualTo("5"))
            Assert.That(cell.BackgroundColor, [Is].Null)
        End Using
    End Sub

    Private Shared Function RuleFill(argb As String) As Fill
        Return New Fill(New PatternFill(New BackgroundColor With {.Rgb = argb}))
    End Function

    Private Shared Function ConditionalGroup(references As String, rule As ConditionalFormattingRule) As ConditionalFormatting
        Return New ConditionalFormatting(rule) With {
            .SequenceOfReferences = New ListValue(Of StringValue) With {.InnerText = references}
        }
    End Function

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
