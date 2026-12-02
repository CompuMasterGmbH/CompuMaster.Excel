Imports System.IO
Imports Color = System.Drawing.Color
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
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
