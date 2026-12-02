Imports System.IO
Imports Color = System.Drawing.Color
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports DocumentFormat.OpenXml.Validation
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub WorkbookDesignAndCellStyleReferencesSurviveSavingAndCopying()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Const keep = SaveOptionsForDisabledCalculationEngines.NoReset
        Dim reference As New ExcelStyleColor(ExcelThemeColorSlot.Accent1, 0.25)
        Dim original As New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All)
        Dim target As New ExcelCell("Sheet1", "B2", ExcelCell.ValueTypes.All)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              other As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            book.WriteRangeValues(original, New Object(,) {{34, 3}})
            book.SetThemeColors(New Dictionary(Of ExcelThemeColorSlot, Color) From {{ExcelThemeColorSlot.Accent1, Color.Green}})
            book.ApplyCellFormatting(New ExcelRange("Sheet1", "A1"), New ExcelCellFormatting With {
                .FillStyleColor = reference, .FontColor = Color.Navy, .Underline = ExcelFontUnderline.DoubleAccounting,
                .LeftBorder = ExcelCellBorder.FromStyleColor(ExcelBorderLineStyle.DashDot, reference), .TextRotation = -20
            })
            book.AddNamedCellStyle("Corporate", original)
            book.ApplyNamedCellStyle(New ExcelRange("Sheet1", "A2"), "Corporate")
            book.RenameNamedCellStyle("Corporate", "CorporateAccent")
            book.SetWorksheetTabColor("Sheet1", reference)
            book.SetWorksheetZoom("Sheet1", 125)
            book.SetFrozenPanes("Sheet1", 1, 1)
            book.SetColumnWidth("Sheet1", 0, 18)
            book.SetRowHeight("Sheet1", 0, 25)

            book.CopyCellFormatting(original, other, New ExcelRange("Sheet1", "B2"), preserveThemeReferences:=True)
            Assert.That(other.GetCellFormatting(target).FillStyleColor.Theme, [Is].EqualTo(ExcelThemeColorSlot.Accent1))
            book.CopyCellFormatting(original, other, New ExcelRange("Sheet1", "B2"))
            Assert.That(other.GetCellFormatting(target).FillStyleColor.Rgb.HasValue, [Is].True)

            Dim htmlBefore = book.ExportSheetToHtml("Sheet1", New HtmlSheetExportOptions()).ToString()
            book.SetThemeColors(New Dictionary(Of ExcelThemeColorSlot, Color) From {{ExcelThemeColorSlot.Accent1, Color.Maroon}})
            Dim htmlAfter = book.ExportSheetToHtml("Sheet1", New HtmlSheetExportOptions()).ToString()
            Assert.That(htmlAfter, [Is].Not.EqualTo(htmlBefore))
            Assert.That(htmlAfter, Does.Contain("color:#000080"))
            other.CopyWorkbookThemeFrom(book)
            Assert.That(other.GetThemeColors()(ExcelThemeColorSlot.Accent1).ToArgb(), [Is].EqualTo(Color.Maroon.ToArgb()))
            book.SetThemeColors(New Dictionary(Of ExcelThemeColorSlot, Color) From {{ExcelThemeColorSlot.Accent1, Color.Green}})
            book.SaveCopyTo(output, keep, recalculateWorkbook:=False)
            Assert.That(output.CanWrite, [Is].True)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Assert.That(reopened.GetThemeColors()(ExcelThemeColorSlot.Accent1).ToArgb(), [Is].EqualTo(Color.Green.ToArgb()))
                Dim style = reopened.GetCellFormatting(original)
                Assert.That(style.FillStyleColor.Theme, [Is].EqualTo(ExcelThemeColorSlot.Accent1))
                Assert.That(style.FillStyleColor.Tint, [Is].EqualTo(0.25))
                Assert.That(style.FontStyleColor.Rgb.Value.ToArgb(), [Is].EqualTo(Color.Navy.ToArgb()))
                Assert.That(style.LeftBorder.Style, [Is].EqualTo(ExcelBorderLineStyle.DashDot))
                Assert.That(style.Underline, [Is].EqualTo(ExcelFontUnderline.DoubleAccounting))
                Assert.That(style.TextRotation, [Is].EqualTo(-20))
                Assert.That(reopened.GetCellStyleName(New ExcelCell("Sheet1", "A2", ExcelCell.ValueTypes.All)), [Is].EqualTo("CorporateAccent"))
                Assert.That(reopened.GetWorksheetTabColor("Sheet1").Theme, [Is].EqualTo(ExcelThemeColorSlot.Accent1))
                Assert.That(reopened.GetWorksheetZoom("Sheet1"), [Is].EqualTo(125))
                Assert.That(reopened.GetFrozenPanes("Sheet1"), [Is].EqualTo((1, 1)))
                Assert.That(reopened.GetColumnWidth("Sheet1", 0), [Is].EqualTo(18))
                Assert.That(reopened.GetRowHeight("Sheet1", 0), [Is].EqualTo(25))
                Assert.That(reopened.LookupCellValue(Of Integer)(original, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(34))
            End Using
        End Using
    End Sub

    <TestCase(False)>
    <TestCase(True)>
    Public Sub WorksheetTransferPreservesFixedAndThemeTabColors(move As Boolean)
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim fixedColor = Color.Firebrick
        Dim themeColor As New ExcelStyleColor(ExcelThemeColorSlot.Accent1, 0.25)
        Using source As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              target As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            source.AddSheet("Fixed")
            source.AddSheet("Accent")
            source.SetThemeColors(New Dictionary(Of ExcelThemeColorSlot, Color) From {{ExcelThemeColorSlot.Accent1, Color.Green}})
            target.SetThemeColors(New Dictionary(Of ExcelThemeColorSlot, Color) From {{ExcelThemeColorSlot.Accent1, Color.Teal}})
            source.SetWorksheetTabColor("Fixed", New ExcelStyleColor(fixedColor))
            source.SetWorksheetTabColor("Accent", themeColor)

            For Each sourceSheet In {"Fixed", "Accent"}
                Dim result = If(move, source.MoveSheet(sourceSheet, target), source.CopySheet(sourceSheet, target))
                Assert.That(result.TargetSheetName, [Is].EqualTo(sourceSheet))
                Assert.That(source.WorkSheetNames().Contains(sourceSheet), [Is].EqualTo(Not move))
            Next

            target.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Assert.That(reopened.GetWorksheetTabColor("Fixed").Rgb.Value.ToArgb(), [Is].EqualTo(fixedColor.ToArgb()))
                Dim transferred = reopened.GetWorksheetTabColor("Accent")
                Assert.That(transferred.Theme, [Is].EqualTo(ExcelThemeColorSlot.Accent1))
                Assert.That(transferred.Tint, [Is].EqualTo(themeColor.Tint))
                Assert.That(reopened.GetThemeColors()(ExcelThemeColorSlot.Accent1).ToArgb(), [Is].EqualTo(Color.Teal.ToArgb()))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub WorksheetRulesNamesAndTablesSurviveSerializingToAStream()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableCalculationEngine = False, .DisableInitialCalculation = True
        }
        Dim a1 As New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All)
        Dim a2 As New ExcelCell("Sheet1", "A2", ExcelCell.ValueTypes.All)
        Dim dataRange As New ExcelRange("Sheet1", "A2:A3")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            Assert.Throws(Of ArgumentOutOfRangeException)(Sub() book.WriteRangeValues(a1, New Object(,) {{"temporary", Double.NaN}}))
            Assert.That(book.IsEmptyCell(a1), [Is].True)
            book.WriteRangeValues(a1, New Object(,) {{"Amount", "Category"}, {7, "domestic"}, {12, "export"}})
            Dim values = book.ReadRangeValues(New ExcelRange("Sheet1", "A2:B3"), FormulaCalculationMode.UseCachedValueOnly)
            Assert.That(values(0, 0), [Is].EqualTo(7))
            Assert.That(values(1, 1), [Is].EqualTo("export"))
            book.SetDefinedName(New ExcelDefinedName("ReportingAmounts", "'Sheet1'!$A$2:$A$3"))
            book.SetDataValidation(dataRange, New ExcelDataValidationRule With {
                .Type = ExcelValidationType.Whole, .Comparison = ExcelRuleOperator.Between, .Formula1 = "1", .Formula2 = "20",
                .ShowPrompt = True, .Prompt = "Enter a whole number."
            })
            Dim priority = book.SetConditionalFormattingRule(dataRange, New ExcelConditionalRule With {
                .Type = "cellIs", .Comparison = ExcelRuleOperator.GreaterThan, .Formula1 = "2",
                .Formatting = New ExcelCellFormatting With {.FillColor = Color.Orange}
            })
            book.SetConditionalFormattingRule(dataRange, New ExcelConditionalRule With {
                .Type = "expression", .Formula1 = "A2>10",
                .Formatting = New ExcelCellFormatting With {.Italic = True}
            })
            book.AddExcelTable(New ExcelRange("Sheet1", "A1:B3"), "SalesData")
            book.SetExcelTableStyle("Sheet1", "SalesData", "TableStyleLight4", showRowStripes:=False)
            book.WriteCellFormula("Sheet1", 0, 3, "SUM(SalesData[Amount])+SUM(ReportingAmounts)", True)
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 0, 3, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(38))
            Assert.That(book.GetDisplayedCellFormatting(a2, calculateRules:=True).FillStyleColor.Rgb.Value.ToArgb(), [Is].EqualTo(Color.Orange.ToArgb()))
            Assert.That(book.GetDisplayedCellFormatting(New ExcelCell("Sheet1", "A3", ExcelCell.ValueTypes.All), calculateRules:=True).Italic, [Is].True)
            Dim html = book.ExportSheetToHtml("Sheet1", New HtmlSheetExportOptions With {
                .RenderConditionalFormatting = True, .FormulaCalculationMode = FormulaCalculationMode.CalculateIfMissing
            }).ToString()
            Assert.That(html, Does.Contain("background-color:#FFA500"))
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Assert.That(reopened.GetExcelTables("Sheet1").Single().ColumnNames, [Is].EqualTo({"Amount", "Category"}))
                Assert.That(reopened.GetExcelTables("Sheet1").Single().StyleName, [Is].EqualTo("TableStyleLight4"))
                Assert.That(reopened.GetDefinedNames().Single().Formula, [Is].EqualTo("'Sheet1'!$A$2:$A$3"))
                Assert.That(reopened.GetDataValidations("Sheet1").Single().Formula2, [Is].EqualTo("20"))
                Assert.That(reopened.GetConditionalFormattingRules("Sheet1").Count, [Is].EqualTo(2))
                Assert.That(reopened.RemoveConditionalFormattingRule("Sheet1", priority), [Is].True)
                reopened.SetDataValidation(dataRange, Nothing)
                Assert.That(reopened.RemoveDefinedName("ReportingAmounts"), [Is].True)
                Assert.That(reopened.GetDataValidations("Sheet1"), [Is].Empty)
            End Using
        End Using
    End Sub

    <Test>
    Public Sub WorksheetObjectAndPrintEditsSurviveSaving()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim cell As New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            book.WriteRangeValues(cell, New Object(,) {{"Link", "Header"}, {"a", 9}, {"b", 7}})
            Dim picture = book.AddWorksheetPicture(New ExcelRange("Sheet1", "D2:E3"), ImageBytes, "image/png", "Logo", "Company name")
            book.MoveWorksheetPicture(picture, New ExcelRange("Sheet1", "E2:F3"))
            book.ReplaceWorksheetPicture("Sheet1", picture, ImageBytes, "image/png")
            book.SetCellHyperlink(cell, New ExcelCellHyperlink With {.Target = New Uri("https://example.test/"), .ScreenTip = "Website"})
            book.SetCellNote(cell, New ExcelCellNote("Header note", "QA"))
            book.SetWorksheetPrintSettings("Sheet1", New ExcelWorksheetPrintSettings With {
                .PrintArea = "Sheet1!$A$1:$F$3", .PrintTitles = "Sheet1!$1:$1",
                .Landscape = True, .PaperSize = 9UI, .FitToPage = True, .FitToWidth = 1UI,
                .Header = "&CReport", .Footer = "&RPage &P", .LeftMargin = 0.4,
                .RowBreaks = New Integer() {2}, .Gridlines = True
            })
            book.SetRowOutline("Sheet1", 1, 2, 1)
            book.SetColumnOutline("Sheet1", 3, 5, 2, hidden:=False)
            book.SetWorksheetGridlines("Sheet1", False)
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Assert.That(reopened.GetWorksheetPictures("Sheet1").Single().Description, [Is].EqualTo("Company name"))
                Assert.That(reopened.GetCellHyperlink(cell).Target, [Is].EqualTo(New Uri("https://example.test/")))
                Assert.That(reopened.GetCellNote(cell).Text, [Is].EqualTo("Header note"))
                Dim settings = reopened.GetWorksheetPrintSettings("Sheet1")
                Assert.That(settings.PrintArea, [Is].EqualTo("Sheet1!$A$1:$F$3"))
                Assert.That(settings.PrintTitles, [Is].EqualTo("Sheet1!$1:$1"))
                Assert.That(settings.FitToPage, [Is].True)
                Assert.That(settings.Header, [Is].EqualTo("&CReport"))
                Assert.That(settings.RowBreaks, [Is].EqualTo({2}))
                Assert.That(reopened.GetRowOutline("Sheet1", 1), [Is].EqualTo((1, False)))
                Assert.That(reopened.GetColumnOutline("Sheet1", 3), [Is].EqualTo((2, False)))
                Assert.That(reopened.GetWorksheetGridlines("Sheet1"), [Is].False)
                reopened.SetCellNote(cell, Nothing)
                reopened.SetCellHyperlink(cell, Nothing)
                reopened.RemoveWorksheetPicture("Sheet1", picture)
                Assert.That(reopened.GetCellNote(cell), [Is].Null)
                Assert.That(reopened.GetCellHyperlink(cell), [Is].Null)
                Assert.That(reopened.GetWorksheetPictures("Sheet1"), [Is].Empty)
            End Using
        End Using
    End Sub

    <Test>
    Public Sub ExcelChartTitlePositionAndSeriesReferencesCanBeEdited()
        Using book = ChartExportWorkbook("clustered", linkedCache:=True)
            Dim chart = book.GetWorksheetChartObjects("Data").Single()
            book.WriteRangeValues(New ExcelCell("Data", "D1", ExcelCell.ValueTypes.All), New Object(,) {{3}, {21}, {15}})
            book.SetWorksheetChartTitle("Data", chart.Id, "Updated title")
            book.SetWorksheetChartSeriesRanges("Data", chart.Id, 0, New ExcelRange("Data", "D1:D3"), New ExcelRange("Data", "B1:B3"))
            book.MoveWorksheetChart(chart.Id, New ExcelRange("Data", "E2:N16"))
            book.SetThemeColors(New Dictionary(Of ExcelThemeColorSlot, Color) From {{ExcelThemeColorSlot.Accent1, Color.FromArgb(17, 91, 73)}})
            Dim svg = System.Text.Encoding.UTF8.GetString(book.ExportWorksheetCharts("Data").Single().ToArray())
            Assert.That(svg, Does.Contain("Updated title"))
            Assert.That(svg, Does.Contain("#115B49").IgnoreCase)
            Using output As New MemoryStream()
                book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
                output.Position = 0
                Using file = SpreadsheetDocument.Open(output, False)
                    Dim sheet = file.WorkbookPart.WorksheetParts.Single()
                    Dim drawing = sheet.DrawingsPart.WorksheetDrawing
                    Assert.That(drawing.FirstChild.LocalName, [Is].EqualTo("twoCellAnchor"))
                    Dim xml = sheet.DrawingsPart.ChartParts.Single().ChartSpace.OuterXml
                    Assert.That(xml, Does.Contain("Data!$D$1:$D$3"))
                    Assert.That(xml, Does.Contain("Data!$B$1:$B$3"))
                End Using
            End Using
        End Using
    End Sub

    <Test>
    Public Sub SortAndValueFiltersMoveDataAndPersistFilteredRows()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim range As New ExcelRange("Sheet1", "A1:B4")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            book.WriteRangeValues(range.AddressStart, New Object(,) {{"Group", "Amount"}, {"b", 7}, {"a", 9}, {"a", 1}})
            book.SortRangeValues(range, {New ExcelSortKey(0), New ExcelSortKey(1)})
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 1, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(1))
            book.AddExcelTable(range, "SortedData")
            book.SetExcelTableValueFilters("Sheet1", "SortedData", {New ExcelValueFilter(0, {"b"})})
            Assert.That(book.GetRowOutline("Sheet1", 1).Hidden, [Is].True)
            Assert.That(book.GetRowOutline("Sheet1", 3).Hidden, [Is].False)
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Assert.That(reopened.GetValueFilters("Sheet1", "SortedData").Single().Values, [Is].EqualTo({"b"}))
                Assert.That(reopened.GetRowOutline("Sheet1", 2).Hidden, [Is].True)
                reopened.SetExcelTableValueFilters("Sheet1", "SortedData", Array.Empty(Of ExcelValueFilter)())
                Assert.That(reopened.GetRowOutline("Sheet1", 1).Hidden, [Is].False)
            End Using
        End Using
    End Sub

    <Test>
    Public Sub NamedTableSortRebasesFormulasAndLeavesFilteredRowsInPlace()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim range As New ExcelRange("Sheet1", "A1:C5")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            book.WriteRangeValues(range.AddressStart, New Object(,) {{"Group", "Amount", "Formula"}, {"show", 9, Nothing},
                                    {"hide", 1, Nothing}, {"show", 3, Nothing}, {"hide", 2, Nothing}})
            book.WriteCellFormula("Sheet1", 1, 2, "B2+$F2+$F$10+100", False)
            book.WriteCellFormula("Sheet1", 3, 2, "B4+$F4+$F$11+200", False)
            book.WriteCellFormula("Sheet1", 1, 3, "C2+B2", False)
            book.AddExcelTable(range, "SortedData")
            book.SetExcelTableValueFilters("Sheet1", "SortedData", {New ExcelValueFilter(0, {"show"})})

            book.SortExcelTable("Sheet1", "SortedData", {New ExcelSortKey("group", descending:=True), New ExcelSortKey("Amount")})
            Assert.That(book.ReadRangeValues(New ExcelRange("Sheet1", "B2:B5"), FormulaCalculationMode.UseCachedValueOnly).Cast(Of Object)(),
                        [Is].EqualTo({3.0, 1.0, 9.0, 2.0}))
            Assert.That(book.LookupCellFormula("Sheet1", 1, 2), [Is].EqualTo("B2+$F2+$F$11+200"))
            Assert.That(book.LookupCellFormula("Sheet1", 3, 2), [Is].EqualTo("B4+$F4+$F$10+100"))
            Assert.That(book.LookupCellFormula("Sheet1", 1, 3), [Is].EqualTo("C2+B2"))
            Assert.That(book.GetRowOutline("Sheet1", 2).Hidden, [Is].True)
            Assert.That(book.GetRowOutline("Sheet1", 4).Hidden, [Is].True)
            Assert.That(book.GetValueFilters("Sheet1", "SortedData").Single().Values, [Is].EqualTo({"show"}))

            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim table = file.WorkbookPart.WorksheetParts.Single().TableDefinitionParts.Single().Table
                Dim state = table.GetFirstChild(Of SortState)()
                Assert.That(state.Reference.Value, [Is].EqualTo("A2:C5"))
                Assert.That(state.Elements(Of SortCondition)().Select(Function(key) key.Reference.Value), [Is].EqualTo({"A2:A5", "B2:B5"}))
                Assert.That(state.Elements(Of SortCondition)().First().Descending.Value, [Is].True)
            End Using
        End Using
    End Sub

    <Test>
    Public Sub LeftToRightSortKeepsTheHeaderColumnAndAdjustsFormulaColumns()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim range As New ExcelRange("Sheet1", "A1:D2")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            book.WriteRangeValues(range.AddressStart, New Object(,) {{"Sort key", 3, 1, 2}, {"Formula", Nothing, Nothing, Nothing}})
            book.WriteCellFormula("Sheet1", 1, 1, "B1+B$3+$C$4", False)
            book.WriteCellFormula("Sheet1", 1, 2, "C1+C$3+$B$4", False)
            book.SortRange(range, {New ExcelSortKey(0)}, leftToRight:=True, matchCase:=True)
            Assert.That(book.ReadRangeValues(New ExcelRange("Sheet1", "A1:D1"), FormulaCalculationMode.UseCachedValueOnly).Cast(Of Object)(),
                        [Is].EqualTo(New Object() {"Sort key", 1.0, 2.0, 3.0}))
            Assert.That(book.LookupCellFormula("Sheet1", 1, 1), [Is].EqualTo("B1+B$3+$B$4"))
            Assert.That(book.LookupCellFormula("Sheet1", 1, 3), [Is].EqualTo("D1+D$3+$C$4"))
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim state = file.WorkbookPart.WorksheetParts.Single().Worksheet.GetFirstChild(Of SortState)()
                Assert.That(state.Reference.Value, [Is].EqualTo("B1:D2"))
                Assert.That(state.Elements(Of SortCondition)().Single().Reference.Value, [Is].EqualTo("B1:D1"))
                Assert.That(state.ColumnSort.Value, [Is].True)
                Assert.That(state.CaseSensitive.Value, [Is].True)
            End Using
        End Using
    End Sub

    <Test>
    Public Sub NestedOutlinesRetainCollapsedChildrenAndNativeSummaryMarkersThroughSave()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            book.GroupRows("Sheet1", 2, 8)
            book.GroupRows("Sheet1", 2, 3)
            book.GroupRows("Sheet1", 5, 6)
            book.SetRowOutline("Sheet1", 12, 12, 0, hidden:=True)
            book.ShowRowOutlineLevels("Sheet1", 2)
            book.SetRowGroupCollapsed("Sheet1", 2, 8, True)
            book.SetWorksheetOutlineSettings("Sheet1", summaryRight:=False, showSymbols:=True)
            book.GroupColumns("Sheet1", 2, 8)
            book.GroupColumns("Sheet1", 5, 6)
            book.SetColumnGroupCollapsed("Sheet1", 5, 6, True)
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim sheet = file.WorkbookPart.WorksheetParts.Single().Worksheet
                Assert.That(sheet.SheetProperties.OutlineProperties.SummaryRight.Value, [Is].False)
                Assert.That(sheet.SheetProperties.OutlineProperties.ShowOutlineSymbols.Value, [Is].True)
                Assert.That(sheet.GetFirstChild(Of SheetData)().Elements(Of Row)().
                            Where(Function(row) If(row.Collapsed?.Value, False)).Select(Function(row) row.RowIndex.Value),
                            [Is].EqualTo({5UI, 8UI, 10UI}))
                Assert.That(sheet.GetFirstChild(Of Columns)().Elements(Of Column)().
                            Single(Function(column) If(column.Collapsed?.Value, False)).Min.Value, [Is].EqualTo(5UI))
            End Using
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Assert.That(reopened.GetWorksheetOutlineSettings("Sheet1"), [Is].EqualTo((True, False, True)))
                Assert.That(reopened.GetRowOutlineCollapsedMarker("Sheet1", 9), [Is].True)
                Assert.That(reopened.GetColumnOutlineCollapsedMarker("Sheet1", 4), [Is].True)
                reopened.SetRowGroupCollapsed("Sheet1", 2, 8, False)
                Assert.That(reopened.GetRowOutline("Sheet1", 2), [Is].EqualTo((2, True)))
                Assert.That(reopened.GetRowOutline("Sheet1", 4), [Is].EqualTo((1, False)))
                Assert.That(reopened.GetRowOutline("Sheet1", 5), [Is].EqualTo((2, True)))
                reopened.UngroupRows("Sheet1", 2, 3)
                Assert.That(reopened.GetRowOutline("Sheet1", 2), [Is].EqualTo((1, False)))
                reopened.ClearRowOutline("Sheet1")
                Assert.That(reopened.GetRowOutline("Sheet1", 5), [Is].EqualTo((0, False)))
                Assert.That(reopened.GetRowOutline("Sheet1", 12), [Is].EqualTo((0, True)))
                reopened.ShowColumnOutlineLevels("Sheet1", 8)
                Assert.That(reopened.GetColumnOutline("Sheet1", 5), [Is].EqualTo((2, False)))
                reopened.UngroupColumns("Sheet1", 5, 6)
                Assert.That(reopened.GetColumnOutline("Sheet1", 5), [Is].EqualTo((1, False)))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub TableSortKeepsTheTotalRowAndStructuredFormula()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim range As New ExcelRange("Sheet1", "A1:C5")
        Using source As New MemoryStream(), output As New MemoryStream()
            Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                book.WriteRangeValues(range.AddressStart, New Object(,) {{"Name", "Value", "Calculated"}, {"c", 30, Nothing}, {"a", 10, Nothing}, {"b", 20, Nothing}, {"Total", Nothing, Nothing}})
                book.AddExcelTable(range, "Sales")
                For row = 1 To 3
                    book.WriteCellFormula("Sheet1", row, 2, "[@Value]*2", False)
                Next
                book.WriteCellFormula("Sheet1", 4, 1, "SUBTOTAL(109,Sales[Value])", False)
                book.SaveCopyTo(source, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            source.Position = 0
            Using file = SpreadsheetDocument.Open(source, True)
                Dim table = file.WorkbookPart.WorksheetParts.Single().TableDefinitionParts.Single().Table
                table.TotalsRowCount = 1UI
                table.TotalsRowShown = True
                table.GetFirstChild(Of AutoFilter)().Reference = "A1:C4"
                table.TableColumns.Elements(Of TableColumn)().Last().CalculatedColumnFormula = New CalculatedColumnFormula("[@Value]*2")
                table.Save()
            End Using
            source.Position = 0
            Using book As New OpenXmlExcelDataOperations(source, options)
                book.SortExcelTable("Sheet1", "Sales", {New ExcelSortKey("Value", descending:=True)})
                Assert.That(book.ReadRangeValues(New ExcelRange("Sheet1", "A1:A5"), FormulaCalculationMode.UseCachedValueOnly).Cast(Of Object)(),
                            [Is].EqualTo({"Name", "c", "b", "a", "Total"}))
                Assert.That(book.LookupCellFormula("Sheet1", 4, 1), [Is].EqualTo("SUBTOTAL(109,Sales[Value])"))
                For row = 1 To 3
                    Assert.That(book.LookupCellFormula("Sheet1", row, 2), [Is].EqualTo("[@Value]*2"))
                Next
                book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim table = file.WorkbookPart.WorksheetParts.Single().TableDefinitionParts.Single().Table
                Assert.That(table.Reference.Value, [Is].EqualTo("A1:C5"))
                Assert.That(table.GetFirstChild(Of SortState)().Reference.Value, [Is].EqualTo("A2:C4"))
                Assert.That(table.TableColumns.Elements(Of TableColumn)().Last().CalculatedColumnFormula.Text, [Is].EqualTo("[@Value]*2"))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub SortFormatsCustomListsAndIconsPersistExcelSortConditions()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            book.WriteRangeValues(New ExcelRange("Sheet1", "A1:B5").AddressStart,
                New Object(,) {{"Priority", "ID"}, {"Normal", 1}, {"Low", 2}, {"High", 3}, {"Other", 4}})
            book.SortRange(New ExcelRange("Sheet1", "A1:B5"), {New ExcelSortKey(0).WithCustomOrder({"High", "Normal", "Low"})},
                           System.Globalization.CultureInfo.GetCultureInfo("en-US"))
            Assert.That(book.ReadRangeValues(New ExcelRange("Sheet1", "B2:B5"), FormulaCalculationMode.UseCachedValueOnly).Cast(Of Object)(),
                        [Is].EqualTo({3.0, 1.0, 2.0, 4.0}))

            book.AddSheet("Colors")
            book.WriteRangeValues(New ExcelRange("Colors", "A1:B5").AddressStart,
                New Object(,) {{"Key", "ID"}, {"a", 1}, {"b", 2}, {"c", 3}, {"d", 4}})
            book.ApplyCellFormatting(New ExcelRange("Colors", "A3"), New ExcelCellFormatting With {.FontColor = Color.Blue})
            book.ApplyCellFormatting(New ExcelRange("Colors", "A4"), New ExcelCellFormatting With {.FillColor = Color.Orange})
            book.AddExcelTable(New ExcelRange("Colors", "A1:B5"), "ColorTable")
            book.SortExcelTable("Colors", "ColorTable",
                {New ExcelSortKey("Key").WithCellColor(New ExcelStyleColor(Color.Orange)),
                 New ExcelSortKey("Key").WithFontColor(New ExcelStyleColor(Color.Blue))})
            Assert.That(book.ReadRangeValues(New ExcelRange("Colors", "B2:B5"), FormulaCalculationMode.UseCachedValueOnly).Cast(Of Object)(),
                        [Is].EqualTo({3.0, 2.0, 1.0, 4.0}))

            book.AddSheet("Icons")
            book.WriteRangeValues(New ExcelRange("Icons", "A1:B5").AddressStart,
                New Object(,) {{"Value", "ID"}, {10, 1}, {90, 2}, {55, 3}, {80, 4}})
            book.SetConditionalFormattingRule(New ExcelRange("Icons", "A2:A5"), New ExcelConditionalRule With {
                .Type = "iconSet", .Visual = New ExcelConditionalVisual With {.IconSet = "3TrafficLights1", .Thresholds = {
                    New ExcelConditionalThreshold(ExcelConditionalThresholdKind.Num, "0"),
                    New ExcelConditionalThreshold(ExcelConditionalThresholdKind.Num, "40"),
                    New ExcelConditionalThreshold(ExcelConditionalThresholdKind.Num, "70")}}})
            book.SortRange(New ExcelRange("Icons", "A1:B5"), {New ExcelSortKey(0).WithIcon("3TrafficLights1", 2)})
            Assert.That(book.ReadRangeValues(New ExcelRange("Icons", "B2:B5"), FormulaCalculationMode.UseCachedValueOnly).Cast(Of Object)(),
                        [Is].EqualTo({2.0, 4.0, 1.0, 3.0}))

            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim sheets = file.WorkbookPart.WorksheetParts.ToArray()
                Dim custom = sheets.SelectMany(Function(sheet) sheet.Worksheet.Descendants(Of SortCondition)()).
                    Single(Function(condition) condition.CustomList IsNot Nothing)
                Assert.That(custom.CustomList.Value, [Is].EqualTo("High,Normal,Low"))
                Dim colors = sheets.SelectMany(Function(sheet) sheet.TableDefinitionParts).Single().Table.Descendants(Of SortCondition)().ToArray()
                Assert.That(colors.Select(Function(condition) condition.SortBy.Value), [Is].EqualTo({SortByValues.CellColor, SortByValues.FontColor}))
                Assert.That(colors.All(Function(condition) condition.FormatId IsNot Nothing), [Is].True)
                Dim icon = sheets.SelectMany(Function(sheet) sheet.Worksheet.Descendants(Of SortCondition)()).
                    Single(Function(condition) condition.IconId IsNot Nothing)
                Assert.That(icon.IconSet.InnerText, [Is].EqualTo("3TrafficLights1"))
                Assert.That(icon.IconId.Value, [Is].EqualTo(2UI))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub SortExpandsSharedFormulasOnlyWhenTheCompleteGroupCanMove()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using source As New MemoryStream()
            Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                book.WriteRangeValues(New ExcelRange("Sheet1", "A1:B4").AddressStart,
                    New Object(,) {{"Amount", "Double"}, {3, Nothing}, {2, Nothing}, {1, Nothing}})
                book.WriteCellFormula("Sheet1", 1, 1, "A2*2", False)
                book.WriteCellFormula("Sheet1", 2, 1, "A3*2", False)
                book.WriteCellFormula("Sheet1", 3, 1, "A4*2", False)
                book.SaveCopyTo(source, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            source.Position = 0
            Using file = SpreadsheetDocument.Open(source, True)
                Dim sheet = file.WorkbookPart.WorksheetParts.Single().Worksheet
                For Each cell In sheet.Descendants(Of Cell)().Where(Function(item) item.CellFormula IsNot Nothing)
                    Dim anchor = cell.CellReference.Value = "B2"
                    cell.CellFormula = New CellFormula(If(anchor, "A2*2", "")) With {
                        .FormulaType = CellFormulaValues.Shared, .SharedIndex = 0UI,
                        .Reference = If(anchor, "B2:B4", Nothing)}
                Next
                sheet.Save()
            End Using
            source.Position = 0
            Using book As New OpenXmlExcelDataOperations(source, options), output As New MemoryStream()
                Assert.Throws(Of NotSupportedException)(Sub() book.SortRange(New ExcelRange("Sheet1", "A1:B3"), {New ExcelSortKey(0)}))
                Assert.That(book.LookupCellValue(Of Double)("Sheet1", 1, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(3))
                book.SortRange(New ExcelRange("Sheet1", "A1:B4"), {New ExcelSortKey(0)})
                Assert.That(book.LookupCellValue(Of Double)("Sheet1", 1, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(1))
                Assert.That(book.LookupCellFormula("Sheet1", 1, 1), [Is].EqualTo("A2*2"))
                Assert.That(book.LookupCellFormula("Sheet1", 2, 1), [Is].EqualTo("A3*2"))
                Assert.That(book.LookupCellFormula("Sheet1", 3, 1), [Is].EqualTo("A4*2"))
                book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
                AssertWorkbookSchema(output)
                output.Position = 0
                Using file = SpreadsheetDocument.Open(output, False)
                    Assert.That(file.WorkbookPart.WorksheetParts.Single().Worksheet.Descendants(Of CellFormula)().
                                Any(Function(item) item.SharedIndex IsNot Nothing), [Is].False)
                End Using
            End Using
        End Using
    End Sub

    <Test>
    Public Sub RangeToolsFindReplaceAndTransposeWithoutMovingFormulas()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableCalculationEngine = False
        }
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            Dim block As New ExcelRange("Sheet1", "A1:B2")
            book.WriteRangeValues(block.AddressStart, New Object(,) {{"id*1", "note"}, {"ID*2", Nothing}})
            book.WriteCellFormula("Sheet1", 1, 1, "NA()", False)
            book.RecalculateAll(OpenXmlExternalReferenceMode.PreferOpenWorkbooks, OpenXmlCalculationCompatibility.ExcelWorksheetErrors)
            Assert.That(book.FindRangeCells(block, "id~*?", matchEntireCell:=True).Select(Function(cell) cell.Address),
                        [Is].EqualTo({"A1", "A2"}))
            Assert.That(book.FindRangeCells(block, "=NA()", matchEntireCell:=True, searchFormulas:=True).
                        Select(Function(cell) cell.Address), [Is].EqualTo({"B2"}))
            Assert.That(book.ReplaceRangeText(block, "id~*", "$", matchCase:=True), [Is].EqualTo(1))
            Assert.That(book.LookupCellValue(Of String)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("$1"))
            book.PasteRangeValues(block, block.AddressStart, FormulaCalculationMode.UseCachedValueOnly, transpose:=True)
            Assert.That(book.LookupCellValue(Of String)("Sheet1", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("ID*2"))
            Assert.That(book.LookupCellValue(Of String)("Sheet1", 1, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("note"))
            Assert.That(book.LookupCellFormula("Sheet1", 1, 1), [Is].Null.Or.Empty)
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim errorCell = file.WorkbookPart.WorksheetParts.Single().Worksheet.Descendants(Of Cell)().
                    Single(Function(cell) cell.CellReference.Value = "B2")
                Assert.That(errorCell.DataType.Value, [Is].EqualTo(CellValues.Error))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub RangeToolsCompactDuplicatesFillRelativeFormulasAndSplitQuotedText()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            Dim block As New ExcelRange("Sheet1", "A1:C5")
            book.WriteRangeValues(block.AddressStart,
                New Object(,) {{"Company", "Region", "ID"}, {"a", "East", 1}, {"A", "East", 2}, {"b", "East", 3}, {"a", "West", 4}})
            book.WriteCellValue("Sheet1", 4, 3, "Outside")
            book.ApplyCellFormatting(New ExcelRange("Sheet1", "C4"), New ExcelCellFormatting With {.Bold = True})
            Assert.That(book.RemoveRangeDuplicates(block, {0, 1}), [Is].EqualTo(1))
            Assert.That(book.ReadRangeValues(New ExcelRange("Sheet1", "C2:C5"), FormulaCalculationMode.UseCachedValueOnly).Cast(Of Object)(),
                        [Is].EqualTo(New Object() {1.0, 3.0, 4.0, Nothing}))
            Assert.That(book.GetCellFormatting(New ExcelRange("Sheet1", "C3").AddressStart).Bold, [Is].True)
            Assert.That(book.LookupCellValue(Of String)("Sheet1", 4, 3, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("Outside"))

            book.FillRangeSeries(New ExcelRange("Sheet1", "F1:F3"), 3, 5)
            book.WriteCellFormula("Sheet1", 0, 6, "F1+$F$1", False)
            book.FillRangeDown(New ExcelRange("Sheet1", "G1:G3"))
            book.FillRangeRight(New ExcelRange("Sheet1", "G1:H3"))
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 2, 5, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(13))
            Assert.That(book.LookupCellFormula("Sheet1", 2, 6), [Is].EqualTo("F3+$F$1"))
            Assert.That(book.LookupCellFormula("Sheet1", 2, 7), [Is].EqualTo("G3+$F$1"))

            book.WriteCellValue("Sheet1", 0, 9, "001,""one,two"",z")
            book.WriteCellValue("Sheet1", 1, 9, "002,last")
            Dim text = New ExcelRange("Sheet1", "J1:J2")
            Assert.That(book.SplitRangeText(text, text.AddressStart, {","}), [Is].EqualTo(3))
            Assert.That(book.ReadRangeValues(New ExcelRange("Sheet1", "J1:L2"), FormulaCalculationMode.UseCachedValueOnly).Cast(Of Object)(),
                        [Is].EqualTo(New Object() {"001", "one,two", "z", "002", "last", Nothing}))
        End Using
    End Sub

    <Test>
    Public Sub SplitPanesAndPrintPageVariantsRoundTripThroughThePublicApi()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            book.SetFrozenPanes("Sheet1", 1, 1)
            book.SetSplitPanes("Sheet1", 72.5, 48, "D5")
            Assert.That(book.GetFrozenPanes("Sheet1"), [Is].EqualTo((0, 0)))
            book.SetWorksheetPrintSettings("Sheet1", New ExcelWorksheetPrintSettings With {
                .Header = "&COdd", .Footer = "&ROrdinary",
                .FirstPageHeader = "&CFirst", .FirstPageFooter = "&RFirst &P",
                .EvenPageHeader = "&CEven", .EvenPageFooter = "&REven &P",
                .DifferentFirstPage = True, .DifferentOddAndEvenPages = True
            })
            book.SetWorksheetPrintSettings("Sheet1", New ExcelWorksheetPrintSettings With {.Landscape = True, .FirstPageFooter = ""})
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Assert.That(reopened.GetSplitPanes("Sheet1"), [Is].EqualTo((72.5, 48.0, "D5")))
                Dim settings = reopened.GetWorksheetPrintSettings("Sheet1")
                Assert.That(settings.FirstPageHeader, [Is].EqualTo("&CFirst"))
                Assert.That(settings.FirstPageFooter, [Is].Null)
                Assert.That(settings.EvenPageHeader, [Is].EqualTo("&CEven"))
                Assert.That(settings.EvenPageFooter, [Is].EqualTo("&REven &P"))
                Assert.That(settings.DifferentFirstPage, [Is].True)
                Assert.That(settings.DifferentOddAndEvenPages, [Is].True)
                Assert.That(settings.Header, [Is].EqualTo("&COdd"))
                reopened.SetSplitPanes("Sheet1", 0, 0)
                Assert.That(reopened.GetSplitPanes("Sheet1"), [Is].EqualTo((0.0, 0.0, DirectCast(Nothing, String))))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub ReapplyingATableFilterShowsNewMatchesAndRetainsCollapsedRows()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim range As New ExcelRange("Sheet1", "A1:B5")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book.WriteRangeValues(range.AddressStart, New Object(,) {{"Key", "Flag"}, {1, "yes"}, {2, "no"}, {3, "yes"}, {4, "yes"}})
            book.AddExcelTable(range, "Selections")
            book.GroupRows("Sheet1", 3, 3)
            book.SetExcelTableValueFilters("Sheet1", "Selections", {New ExcelValueFilter(1, {"yes"})})
            book.SetRowGroupCollapsed("Sheet1", 3, 3, True)
            book.WriteCellValue("Sheet1", 1, 1, "no")
            book.WriteCellValue("Sheet1", 2, 1, "yes")
            book.ReapplyExcelTableValueFilters("Sheet1", "Selections")
            Assert.That(book.GetRowOutline("Sheet1", 1).Hidden, [Is].True)
            Assert.That(book.GetRowOutline("Sheet1", 2).Hidden, [Is].False)
            Assert.That(book.GetRowOutline("Sheet1", 3).Hidden, [Is].True)
            Assert.That(book.GetRowOutline("Sheet1", 4).Hidden, [Is].False)
        End Using
    End Sub

    <Test>
    Public Sub SheetAndWorkbookPermissionsAndEditableRangesSurviveSaving()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            Dim areas = {New ExcelRange("Sheet1", "C2:C4"), New ExcelRange("Sheet1", "D6")}
            Dim actions = ExcelWorksheetAllowedActions.SelectUnlockedCells Or ExcelWorksheetAllowedActions.AutoFilter Or ExcelWorksheetAllowedActions.InsertRows
            Assert.That(book.GetWorksheetAllowedActions("Sheet1"), [Is].Null)
            book.SetWorksheetEditableRange("Sheet1", "Inputs", areas)
            book.SetWorksheetAllowedActions("Sheet1", actions)
            book.SetWorkbookProtection(structureLocked:=True)
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Assert.That(reopened.GetWorkbookProtection(), [Is].EqualTo((True, False)))
                Assert.That(reopened.GetWorksheetAllowedActions("Sheet1"), [Is].EqualTo(actions))
                Assert.That(reopened.GetWorksheetEditableRanges("Sheet1").Single(), [Is].EqualTo(("Inputs", "C2:C4 D6", False)))
                Assert.Throws(Of NotSupportedException)(Sub() reopened.SetWorksheetEditableRange("Sheet1", "Inputs", Nothing))
                reopened.UnprotectSheet("Sheet1")
                reopened.SetWorksheetEditableRange("Sheet1", "Inputs", Nothing)
                Assert.That(reopened.GetWorksheetEditableRanges("Sheet1"), [Is].Empty)
                reopened.SetWorkbookProtection(structureLocked:=False)
                Assert.That(reopened.GetWorkbookProtection(), [Is].EqualTo((False, False)))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub NewClassicChartCanReplaceSeriesAndBeRemovedWithoutChangingSourceCells()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            book.WriteRangeValues(New ExcelRange("Sheet1", "A1:C3").AddressStart,
                New Object(,) {{"Region", "Plan", "Actual"}, {"North", 5, 6}, {"South", 7, 9}})
            Dim categories As New ExcelRange("Sheet1", "A2:A3")
            Dim plan As New ExcelWorksheetChartSeries(New ExcelRange("Sheet1", "B2:B3"), categories, "Plan")
            Dim actual As New ExcelWorksheetChartSeries(New ExcelRange("Sheet1", "C2:C3"), categories, "Actual")
            Assert.Throws(Of ArgumentException)(Sub() book.AddWorksheetChart(New ExcelRange("Sheet1", "F2:N16"),
                "Invalid", ExcelWorksheetChartType.Pie, {plan, actual}))
            Assert.That(book.GetWorksheetChartObjects("Sheet1"), [Is].Empty)
            Dim id = book.AddWorksheetChart(New ExcelRange("Sheet1", "F2:N16"), "Sales chart", ExcelWorksheetChartType.Column,
                                            {plan, actual}, "Sales by region")
            book.SetWorksheetChartSeries("Sheet1", id, {actual})
            Assert.That(book.GetWorksheetChartObjects("Sheet1").Single().Name, [Is].EqualTo("Sales chart"))
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim chart = file.WorkbookPart.WorksheetParts.Single().DrawingsPart.ChartParts.Single().ChartSpace.OuterXml
                Assert.That(chart, Does.Contain("Sales by region").And.Contain("Actual").And.Contain("Sheet1!$C$2:$C$3"))
                Assert.That(chart, Does.Not.Contain("Sheet1!$B$2:$B$3"))
            End Using
            Dim svg = System.Text.Encoding.UTF8.GetString(book.ExportWorksheetCharts("Sheet1").Single().ToArray())
            Assert.That(svg, Does.Contain("Sales by region").And.Contain("North"))
            book.RemoveWorksheetChart("Sheet1", id)
            Assert.That(book.GetWorksheetChartObjects("Sheet1"), [Is].Empty)
            Assert.That(book.LookupCellValue(Of Double)("Sheet1", 2, 2, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(9))
        End Using
    End Sub

    <Test>
    Public Sub SortRejectsValidationBeforeMutatingTheSheet()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim range As New ExcelRange("Sheet1", "A1:B4")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book.WriteRangeValues(range.AddressStart, New Object(,) {{"Key", "Label"}, {9, "visible"}, {1, "hidden"}, {3, "visible"}})
            book.SetDataValidation(New ExcelRange("Sheet1", "A2:A4"), New ExcelDataValidationRule With {
                .Type = ExcelValidationType.Whole, .Comparison = ExcelRuleOperator.GreaterThan, .Formula1 = "0"})
            Assert.Throws(Of NotSupportedException)(Sub() book.SortRange(range, {New ExcelSortKey(0)}))
            Assert.That(book.ReadRangeValues(New ExcelRange("Sheet1", "A2:A4"), FormulaCalculationMode.UseCachedValueOnly).Cast(Of Object)(),
                        [Is].EqualTo({9.0, 1.0, 3.0}))
        End Using
    End Sub

    <Test>
    Public Sub OutlineAndValueFiltersRetainBothReasonsToHideRows()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim range As New ExcelRange("Sheet1", "A1:B4")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book.WriteRangeValues(range.AddressStart, New Object(,) {{"Key", "Label"}, {9, "visible"}, {1, "hidden"}, {3, "visible"}})
            book.GroupRows("Sheet1", 1, 3)
            Dim criteria = {New ExcelValueFilter(1, {"visible"})}
            book.SetWorksheetValueFilters(range, criteria)
            book.SetRowGroupCollapsed("Sheet1", 1, 3, True)
            book.SetWorksheetValueFilters(range, Array.Empty(Of ExcelValueFilter)())
            Assert.That(Enumerable.Range(1, 3).All(Function(row) book.GetRowOutline("Sheet1", row).Hidden), [Is].True)
            book.SetWorksheetValueFilters(range, criteria)
            book.SetRowGroupCollapsed("Sheet1", 1, 3, False)
            Assert.That(book.GetRowOutline("Sheet1", 1), [Is].EqualTo((1, False)))
            Assert.That(book.GetRowOutline("Sheet1", 2), [Is].EqualTo((1, True)))
            Assert.That(book.GetRowOutline("Sheet1", 3), [Is].EqualTo((1, False)))
            book.SetWorksheetValueFilters(range, Array.Empty(Of ExcelValueFilter)())
            Assert.That(book.GetRowOutline("Sheet1", 2), [Is].EqualTo((1, False)))
        End Using
    End Sub

    <Test>
    Public Sub ConditionalVisualRulesRenderColorScalesBarsAndIcons()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            book.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {{0, 0, 0}, {50, 50, 50}, {100, 100, 100}})
            Dim limits As ExcelConditionalThreshold() = {
                New ExcelConditionalThreshold(ExcelConditionalThresholdKind.Min),
                New ExcelConditionalThreshold(ExcelConditionalThresholdKind.Max)}
            book.SetConditionalFormattingRule(New ExcelRange("Sheet1", "A1:A3"), New ExcelConditionalRule With {
                .Type = "colorScale", .Visual = New ExcelConditionalVisual With {.Thresholds = limits,
                .Colors = {New ExcelStyleColor(Color.Black), New ExcelStyleColor(Color.White)}}})
            book.SetConditionalFormattingRule(New ExcelRange("Sheet1", "B1:B3"), New ExcelConditionalRule With {
                .Type = "dataBar", .Visual = New ExcelConditionalVisual With {.Thresholds = limits, .Colors = {New ExcelStyleColor(Color.Blue)}}})
            book.SetConditionalFormattingRule(New ExcelRange("Sheet1", "C1:C3"), New ExcelConditionalRule With {
                .Type = "iconSet", .Visual = New ExcelConditionalVisual With {.IconSet = "3TrafficLights1", .Thresholds = {
                    New ExcelConditionalThreshold(ExcelConditionalThresholdKind.Percent, "0"),
                    New ExcelConditionalThreshold(ExcelConditionalThresholdKind.Percent, "33"),
                    New ExcelConditionalThreshold(ExcelConditionalThresholdKind.Percent, "66")}}})
            Dim savedRules = book.GetConditionalFormattingRules("Sheet1")
            Assert.That(savedRules.Select(Function(rule) rule.Type), [Is].EqualTo({"colorScale", "dataBar", "iconSet"}))
            Assert.That(savedRules(0).Visual.Thresholds.Select(Function(stopValue) stopValue.Kind),
                        [Is].EqualTo({ExcelConditionalThresholdKind.Min, ExcelConditionalThresholdKind.Max}))
            Dim formatting = book.GetDisplayedCellFormatting(New ExcelCell("Sheet1", "A2", ExcelCell.ValueTypes.All))
            Assert.That(formatting.FillStyleColor, [Is].Not.Null)
            Assert.That(formatting.FillStyleColor.Rgb.Value.ToArgb(), [Is].EqualTo(Color.FromArgb(128, 128, 128).ToArgb()))
            book.AddWorksheetPicture(New ExcelRange("Sheet1", "D1:E3"), Convert.FromBase64String(HtmlPictureBase64), "image/png", "Logo")
            Dim htmlOptions As New HtmlSheetExportOptions With {.RenderConditionalFormatting = True, .PictureOutputMode = HtmlPictureOutputMode.Embed}
            Dim html = book.ExportSheetToHtml("Sheet1", htmlOptions).ToString()
            Assert.That(html, Does.Contain(HtmlPictureUri))
            Assert.That(html, Does.Contain("background-color:#808080"))
            Assert.That(html, Does.Contain("linear-gradient(to right"))
            Assert.That(html, Does.Contain("excel-conditional-icon"))
            htmlOptions.ResourceLimits = New HtmlExportResourceLimits(maxTotalOutputCharacters:=html.Length - 1)
            Assert.Throws(Of HtmlExportLimitExceededException)(Sub() book.ExportSheetToHtml("Sheet1", htmlOptions))
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Dim rules = reopened.GetConditionalFormattingRules("Sheet1")
                Assert.That(rules.Select(Function(rule) rule.Type), [Is].EqualTo({"colorScale", "dataBar", "iconSet"}))
                Assert.That(rules(2).Visual.IconSet, [Is].EqualTo("3TrafficLights1"))
            End Using
        End Using
    End Sub

    Private Shared Sub AssertWorkbookSchema(stream As MemoryStream)
        Using snapshot As New MemoryStream(stream.ToArray()), file = SpreadsheetDocument.Open(snapshot, False)
            Dim issues = New OpenXmlValidator().Validate(file).Select(Function(issue) issue.Description).ToArray()
            Assert.That(issues, [Is].Empty, String.Join(Environment.NewLine, issues))
        End Using
    End Sub

End Class
