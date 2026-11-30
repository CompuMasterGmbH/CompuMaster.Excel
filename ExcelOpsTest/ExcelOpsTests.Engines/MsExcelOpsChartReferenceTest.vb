Imports System.Globalization
Imports System.IO
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework
Imports ChartXml = DocumentFormat.OpenXml.Drawing.Charts
Imports DrawingXml = DocumentFormat.OpenXml.Drawing.Spreadsheet
Imports ExtendedChartXml = DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing
Imports NativeExcel = Microsoft.Office.Interop.Excel

Namespace ExcelOpsTests.Engines

    Partial Public Class MsExcelOpsTest

        Private Const ChartDataSheet As String = "Chart Data"
        Private Const ChartDashboardSheet As String = "Dashboard"
        Private Const ChartViewSheet As String = "Chart View"
        Private Const RenamedChartDataSheet As String = "O'Brien Data"

        <TestCase(51, False)>
        <TestCase(52, False)>
        <TestCase(53, False)>
        <TestCase(51, True)>
        Public Sub ChartExport_OpenXmlMatchesNativeDashboardPlot(chartType As Integer, secondaryAxis As Boolean)
            Dim caseDirectory = CreateChartTestDirectory()
            Dim input = Path.Combine(caseDirectory, "dashboard.xlsx")
            Dim excel As MsExcelDataOperations = Nothing
            Try
                excel = CreateChartWorkbook()
                Dim data = DirectCast(excel.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                Dim categories = {"North", "West", "South"}
                Dim secondaryValues = {5.0, 15, 25}
                data.Range("D2").Value2 = "Budget"
                For index = 0 To categories.Length - 1
                    DirectCast(data.Cells(index + 3, 2), NativeExcel.Range).Value2 = categories(index)
                    DirectCast(data.Cells(index + 3, 4), NativeExcel.Range).Value2 = secondaryValues(index)
                Next
                Dim frame = AddEmbeddedReferenceChart(data)
                frame.Width = 360
                frame.Height = 240
                Dim chart = frame.Chart
                ConfigureReferenceChart(chart, CType(chartType, NativeExcel.XlChartType))
                Dim series = DirectCast(chart.SeriesCollection(), NativeExcel.SeriesCollection)
                SetReferenceSeriesFill(series.Item(1), &HBD814F)
                Dim second = series.NewSeries()
                Dim qualifier = ChartSheetQualifier(ChartDataSheet)
                second.Formula = "=SERIES(" & qualifier & "$D$2," & qualifier & "$B$3:$B$5," & qualifier & "$D$3:$D$5,2)"
                SetReferenceSeriesFill(second, &H4D50C0)
                If secondaryAxis Then
                    second.ChartType = NativeExcel.XlChartType.xlLineMarkers
                    second.AxisGroup = NativeExcel.XlAxisGroup.xlSecondary
                    Dim axis = DirectCast(chart.Axes(NativeExcel.XlAxisType.xlValue, NativeExcel.XlAxisGroup.xlSecondary), NativeExcel.Axis)
                    axis.MinimumScale = 0
                    axis.MaximumScale = 100
                    axis.MajorUnit = 20
                End If
                Dim primary = DirectCast(chart.Axes(NativeExcel.XlAxisType.xlValue), NativeExcel.Axis)
                primary.MinimumScale = 0
                primary.MaximumScale = If(chartType = 53, 1, 60)
                primary.MajorUnit = If(chartType = 53, 0.25, 10)
                If chartType = 53 Then primary.TickLabels.NumberFormat = "0%"
                chart.HasLegend = True
                chart.Legend.Position = NativeExcel.XlLegendPosition.xlLegendPositionBottom
                frame.Activate()
                Dim plot = chart.PlotArea
                plot.InsideLeft = 51
                plot.InsideTop = 53
                plot.InsideWidth = 260
                plot.InsideHeight = 140
                excel.SaveAs(input, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                Dim expectedPlot = {plot.InsideLeft * 4 / 3, plot.InsideTop * 4 / 3, plot.InsideWidth * 4 / 3, plot.InsideHeight * 4 / 3}
                excel.Close()

                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
                Using openXml As New OpenXmlExcelDataOperations(input, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    Dim image = openXml.ExportWorksheetCharts(ChartDataSheet).Single()
                    Dim svg As XElement
                    Using stream = image.OpenRead()
                        svg = XElement.Load(stream)
                    End Using
                    Dim ns = svg.Name.Namespace
                    Dim clip = svg.Descendants(ns + "clipPath").Single().Element(ns + "rect")
                    Dim rendered = {"x", "y", "width", "height"}.Select(Function(name) CDbl(clip.Attribute(name))).ToArray()
                    Assert.That(rendered, [Is].EqualTo(expectedPlot).Within(2.0))
                    Dim labels = svg.Elements(ns + "text").Select(Function(label) label.Value).ToArray()
                    Assert.That(labels.Where(Function(label) categories.Contains(label)), [Is].EqualTo(categories))
                    Assert.That(labels.Where(Function(label) label = "Revenue" OrElse label = "Budget"), [Is].EqualTo({"Revenue", "Budget"}))
                    Assert.That(labels, Does.Contain(If(chartType = 53, "100%", "60")))
                    Dim marks = svg.Elements(ns + "g").Single(Function(item) item.Attribute("clip-path") IsNot Nothing)
                    Dim bars = marks.Elements(ns + "rect").ToArray()
                    Assert.That(bars, Has.Length.EqualTo(If(secondaryAxis, 3, 6)))
                    Dim actualSeries = bars.Where(Function(bar) CStr(bar.Attribute("fill")) = "#4F81BD").
                        Select(Function(bar) CDbl(bar.Attribute("height")) / rendered(3)).ToArray()
                    Dim primaryValues = {10.0, 20, 30}
                    Dim expectedHeight = primaryValues.Select(Function(value, index) value /
                        If(chartType = 53, value + secondaryValues(index), 60)).ToArray()
                    Assert.That(actualSeries, [Is].EqualTo(expectedHeight).Within(0.001))
                    If secondaryAxis Then
                        Assert.That(labels, Does.Contain("100"))
                        Assert.That(marks.Elements(ns + "circle").Count(), [Is].EqualTo(3))
                    Else
                        Dim budget = bars.Where(Function(bar) CStr(bar.Attribute("fill")) = "#C0504D").
                            Select(Function(bar) CDbl(bar.Attribute("height")) / rendered(3)).ToArray()
                        Dim expectedBudget = secondaryValues.Select(Function(value, index) value /
                            If(chartType = 53, value + primaryValues(index), 60)).ToArray()
                        Assert.That(budget, [Is].EqualTo(expectedBudget).Within(0.001))
                    End If
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                Directory.Delete(caseDirectory, True)
            End Try
        End Sub

        Private Shared Sub SetReferenceSeriesFill(series As NativeExcel.Series, rgb As Integer)
            Dim chartFormat = CallByName(series, "Format", CallType.Get)
            Dim fill = CallByName(chartFormat, "Fill", CallType.Get)
            Dim color = CallByName(fill, "ForeColor", CallType.Get)
            CallByName(color, "RGB", CallType.Let, rgb)
        End Sub

        ' The PNG exported by Excel must render real chart content and remain usable after the workbook closes.
        <Test>
        Public Sub ChartExport_RendersEmbeddedChartsAndChartSheet()
            Dim workbook = CreateChartWorkbook()
            Dim sheetImage As System.Drawing.Image = Nothing
            Dim embeddedImages = Array.Empty(Of System.Drawing.Image)()
            Try
                Dim data = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                workbook.AddSheet(ChartDashboardSheet)
                Dim first = AddEmbeddedReferenceChart(data)
                Dim second = AddEmbeddedReferenceChart(data)
                second.Width = 360
                Dim chartSheet = AddReferenceChartSheet(workbook.Workbook, data)
                ConfigureReferenceChart(first.Chart, NativeExcel.XlChartType.xlColumnClustered)
                ConfigureReferenceChart(second.Chart, NativeExcel.XlChartType.xlLineMarkers)
                ConfigureReferenceChart(chartSheet, NativeExcel.XlChartType.xlColumnClustered)

                workbook.SelectSheet(ChartDashboardSheet)
                Assert.That(workbook.ExportChartImage(ChartDashboardSheet), [Is].Empty)
                Assert.Throws(Of ArgumentException)(Sub() workbook.ExportChartImage(ChartViewSheet))
                Assert.Throws(Of ArgumentException)(Sub() workbook.ExportChartSheetImage(ChartDataSheet))
                embeddedImages = workbook.ExportChartImage(ChartDataSheet)
                sheetImage = workbook.ExportChartSheetImage(ChartViewSheet)
                Assert.That(DirectCast(workbook.Workbook.ActiveSheet, NativeExcel.Worksheet).Name, [Is].EqualTo(ChartDashboardSheet))
                Assert.That(embeddedImages.Length, [Is].EqualTo(2))
                Assert.That(embeddedImages(1).Width, [Is].GreaterThan(embeddedImages(0).Width))
                workbook.Close()

                AssertChartImageContent(sheetImage)
                For Each image In embeddedImages
                    AssertChartImageContent(image)
                Next
            Finally
                If Not workbook.IsClosed Then workbook.Close()
                sheetImage?.Dispose()
                For Each image In embeddedImages
                    image.Dispose()
                Next
            End Try
        End Sub

        ' Verifies that encoded export preserves native image bytes, metadata and chart order.
        <TestCase(Nothing, "png", "image/png", "89504E47")>
        <TestCase(".JPEG", "jpg", "image/jpeg", "FFD8FF")>
        <TestCase("gif", "gif", "image/gif", "474946")>
        Public Sub ChartExport_EncodedNativeFilters(formatAlias As String, extension As String, mediaType As String, signature As String)
            Dim options = If(formatAlias Is Nothing, Nothing, New ChartExportOptions With {.Backend = ChartRenderBackend.NativeExcel, .Format = formatAlias})
            Dim embedded As IReadOnlyList(Of RenderedChart) = Nothing
            Dim chartSheet As RenderedChart = Nothing
            Dim workbook = CreateChartWorkbook()
            Try
                Dim data = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                Dim first = AddEmbeddedReferenceChart(data)
                Dim second = AddEmbeddedReferenceChart(data)
                Dim sheet = AddReferenceChartSheet(workbook.Workbook, data)
                ConfigureReferenceChart(first.Chart, NativeExcel.XlChartType.xlColumnClustered)
                ConfigureReferenceChart(second.Chart, NativeExcel.XlChartType.xlLineMarkers)
                ConfigureReferenceChart(sheet, NativeExcel.XlChartType.xlColumnClustered)
                embedded = workbook.ExportWorksheetCharts(ChartDataSheet, options)
                Assert.That(embedded.Select(Function(image) image.Name), [Is].EqualTo({first.Name, second.Name}))
                chartSheet = workbook.ExportChartSheet(ChartViewSheet, options)
                Assert.That(chartSheet.Name, [Is].EqualTo(ChartViewSheet))

                Assert.Throws(Of NotSupportedException)(
                    Sub() workbook.ExportChartSheet(ChartViewSheet, New ChartExportOptions With {.Backend = ChartRenderBackend.OpenXmlSvg}))
                Assert.Throws(Of NotSupportedException)(
                    Sub() workbook.ExportChartSheet(ChartViewSheet, New ChartExportOptions With {.Format = "svg"}))
                Assert.Throws(Of NotSupportedException)(
                    Sub() workbook.ExportChartSheet(ChartViewSheet, New ChartExportOptions With {.UseCurrentWorksheetValues = True}))

                If formatAlias Is Nothing Then
                    sheet.Activate()
                    Assert.That(workbook.SelectedSheetName(), [Is].EqualTo(ChartViewSheet))
                    Dim htmlOptions As New HtmlWorkbookExportOptions With {
                        .ExportWorkSheets = False, .ExportChartSheets = True, .ChartOutputMode = HtmlChartOutputMode.Embed
                    }
                    Assert.That(workbook.ExportWorkbookToHtml(htmlOptions).ToString(), Does.Contain("src=""data:image/png;base64,"))

                    Dim outputDirectory = CreateChartTestDirectory()
                    Try
                        Dim target = Path.Combine(outputDirectory, "chart.html")
                        htmlOptions.ChartOutputMode = HtmlChartOutputMode.Files
                        workbook.ExportWorkbookToHtml(target, htmlOptions)
                        Dim asset = Directory.EnumerateFiles(outputDirectory, "*.png", SearchOption.AllDirectories).Single()
                        Dim source = Path.GetFileName(Path.GetDirectoryName(asset)) & "/" & Path.GetFileName(asset)
                        Assert.That(File.ReadAllBytes(asset).Take(4), [Is].EqualTo(New Byte() {&H89, &H50, &H4E, &H47}))
                        Assert.That(File.ReadAllText(target), Does.Contain("src=""" & source & """"))
                    Finally
                        Directory.Delete(outputDirectory, True)
                    End Try
                End If
            Finally
                workbook.Close()
            End Try
            For Each image In embedded.Concat({chartSheet})
                Assert.That(image.FileExtension, [Is].EqualTo(extension))
                Assert.That(image.MediaType, [Is].EqualTo(mediaType))
                Assert.That(BitConverter.ToString(image.ToArray(), 0, signature.Length \ 2).Replace("-", ""), [Is].EqualTo(signature))
                Using stream = image.OpenRead(), decoded = System.Drawing.Image.FromStream(stream)
                    AssertChartImageContent(decoded)
                End Using
            Next
        End Sub

        Private Shared Sub AssertChartImageContent(image As System.Drawing.Image)
            Assert.That(image.Width, [Is].GreaterThan(100))
            Assert.That(image.Height, [Is].GreaterThan(100))
            Using bitmap As New System.Drawing.Bitmap(image)
                Dim background = bitmap.GetPixel(0, 0).ToArgb()
                Dim differentPixels = 0
                For row = 0 To bitmap.Height - 1 Step 7
                    For column = 0 To bitmap.Width - 1 Step 7
                        If bitmap.GetPixel(column, row).ToArgb() <> background Then differentPixels += 1
                    Next
                Next
                Assert.That(differentPixels, [Is].GreaterThan(20), "The chart is rendered rather than a blank image.")
            End Using
        End Sub

        ' Checks live titles and placement, and saved chart references and point caches for all three placements.
        <TestCase("RowAbove", "$C$3", "$B$4:$B$6", "$C$4:$C$6", "$F$4", "$H$11", "0=10,1=20,2=30")>
        <TestCase("FirstRow", "$C$2", "$B$4:$B$6", "$C$4:$C$6", "$F$4", "$H$11", "0=10,1=20,2=30")>
        <TestCase("InsideRows", "$C$2", "$B$3:$B$6", "$C$3:$C$6", "$F$3", "$H$11", "0=10,2=20,3=30")>
        <TestCase("AfterRows", "$C$2", "$B$3:$B$5", "$C$3:$C$5", "$F$3", "$H$11", "0=10,1=20,2=30")>
        <TestCase("DeleteRow", "$C$2", "$B$3:$B$4", "$C$3:$C$4", "$F$3", "$H$9", "0=10,1=30")>
        <TestCase("DeleteDataRows", "$C$2", Nothing, "#REF!", "#REF!", "$H$7", "0=1")>
        <TestCase("InsertColumn", "$D$2", "$C$3:$C$5", "$D$3:$D$5", "$G$3", "$I$10", "0=10,1=20,2=30")>
        <TestCase("DeleteCategories", "$B$2", Nothing, "$B$3:$B$5", "$E$3", "$G$10", "0=10,1=20,2=30")>
        <TestCase("DeleteValues", Nothing, "$B$3:$B$5", "#REF!", "$E$3", "$G$10", "0=1")>
        <TestCase("ShiftValueCells", "$C$2", "$B$3:$B$5", "$C$3:$C$6", "$F$3", "$H$10", "0=10,2=20,3=30")>
        <TestCase("Rename", "$C$2", "$B$3:$B$5", "$C$3:$C$5", "$F$3", "$H$10", "0=10,1=20,2=30")>
        Public Sub ChartReferences_ExcelStructuralEdits(operation As String, seriesName As String, categories As String,
                                                      values As String, title As String, anchor As String, valueCache As String)
            Dim caseDirectory = CreateChartTestDirectory()
            Dim output = Path.Combine(caseDirectory, "charts.xlsx")
            Dim input = Path.Combine(caseDirectory, "before.xlsx")
            Dim openXmlOutput = Path.Combine(caseDirectory, "openxml.xlsx")
            Dim workbook As MsExcelDataOperations = Nothing
            Try
                workbook = CreateChartWorkbook()
                Dim data = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                workbook.AddSheet(ChartDashboardSheet, Nothing)
                Dim dashboard = DirectCast(workbook.Workbook.Worksheets.Item(ChartDashboardSheet), NativeExcel.Worksheet)
                Dim dataChart = AddEmbeddedReferenceChart(data)
                Dim dashboardChart = AddEmbeddedReferenceChart(dashboard)
                Dim chartSheet = AddReferenceChartSheet(workbook.Workbook, dashboard)
                ' Create all chart containers before assigning their series so Excel has finished its default data selection.
                ConfigureReferenceChart(dataChart.Chart, NativeExcel.XlChartType.xlColumnClustered)
                ConfigureReferenceChart(dashboardChart.Chart, NativeExcel.XlChartType.xlXYScatter)
                ConfigureReferenceChart(chartSheet, NativeExcel.XlChartType.xlColumnClustered)
                Assert.That(workbook.ChartSheetNames(), [Is].EqualTo({ChartViewSheet}))

                workbook.SaveAs(input, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                ApplyChartDataEdit(workbook, operation)
                Dim qualifier = ChartSheetQualifier(data.Name)
                Assert.That(dataChart.TopLeftCell.Address(), [Is].EqualTo(anchor), "Data-sheet drawing anchor")
                Assert.That(dashboardChart.TopLeftCell.Address(), [Is].EqualTo("$H$10"), "Dashboard drawing anchor")
                For Each chart In {dataChart.Chart, dashboardChart.Chart, chartSheet}
                    Assert.That(chart.ChartTitle.Formula, [Is].EqualTo("=" & qualifier & title))
                Next

                Dim editedSheetName = data.Name
                workbook.SaveAs(output, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                workbook.Close()

                Using document = SpreadsheetDocument.Open(output, False)
                    Dim book = document.WorkbookPart
                    Dim savedData = DirectCast(FindChartSourcePart(book, editedSheetName), WorksheetPart)
                    Dim savedDashboard = DirectCast(FindChartSourcePart(book, ChartDashboardSheet), WorksheetPart)
                    Dim savedChartSheet = DirectCast(FindChartSourcePart(book, ChartViewSheet), ChartsheetPart)
                    AssertSavedChartReferences(savedData.DrawingsPart.ChartParts.Single(), qualifier, seriesName, categories, values, title, valueCache)
                    AssertSavedChartReferences(savedDashboard.DrawingsPart.ChartParts.Single(), qualifier, seriesName, categories, values, title, valueCache)
                    AssertSavedChartReferences(savedChartSheet.DrawingsPart.ChartParts.Single(), qualifier, seriesName, categories, values, title, valueCache)
                End Using

                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
                Using editor As New OpenXmlExcelDataOperations(input, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    ApplyChartDataEdit(editor, operation)
                    editor.SaveCopyAs(openXmlOutput, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                Using document = SpreadsheetDocument.Open(openXmlOutput, False)
                    Dim book = document.WorkbookPart
                    Dim savedData = DirectCast(FindChartSourcePart(book, editedSheetName), WorksheetPart)
                    Dim savedDashboard = DirectCast(FindChartSourcePart(book, ChartDashboardSheet), WorksheetPart)
                    Dim savedChartSheet = DirectCast(FindChartSourcePart(book, ChartViewSheet), ChartsheetPart)
                    AssertSavedChartReferences(savedData.DrawingsPart.ChartParts.Single(), qualifier, seriesName, categories, values, title, valueCache)
                    AssertSavedChartReferences(savedDashboard.DrawingsPart.ChartParts.Single(), qualifier, seriesName, categories, values, title, valueCache)
                    AssertSavedChartReferences(savedChartSheet.DrawingsPart.ChartParts.Single(), qualifier, seriesName, categories, values, title, valueCache)
                    Dim marker = savedData.DrawingsPart.WorksheetDrawing.Descendants(Of DrawingXml.FromMarker)().Single()
                    Dim address = New ExcelCell(editedSheetName, Integer.Parse(marker.GetFirstChild(Of DrawingXml.RowId)().Text, CultureInfo.InvariantCulture),
                                                Integer.Parse(marker.GetFirstChild(Of DrawingXml.ColumnId)().Text, CultureInfo.InvariantCulture), ExcelCell.ValueTypes.All)
                    Assert.That(address.Address(False, True, True), [Is].EqualTo(anchor), "Open XML drawing anchor")
                End Using
                workbook = Me.CreateInstance(openXmlOutput, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                Assert.That(workbook.ChartSheetNames(), [Is].EqualTo({ChartViewSheet}))
                Dim reopenedData = DirectCast(workbook.Workbook.Worksheets.Item(editedSheetName), NativeExcel.Worksheet)
                Dim reopenedChart = DirectCast(reopenedData.ChartObjects(1), NativeExcel.ChartObject)
                Assert.That(reopenedChart.TopLeftCell.Address(), [Is].EqualTo(anchor), "Reopened Open XML drawing anchor")
            Finally
                If workbook IsNot Nothing AndAlso Not workbook.IsClosed Then workbook.Close()
                Directory.Delete(caseDirectory, True)
            End Try
        End Sub

        <TestCase(51, "DeleteValues")>
        <TestCase(51, "DeleteDataRows")>
        <TestCase(51, "DeleteCategories")>
        <TestCase(51, "DeleteTitleRow")>
        <TestCase(-4169, "DeleteValues")>
        <TestCase(-4169, "DeleteDataRows")>
        <TestCase(-4169, "DeleteCategories")>
        <TestCase(-4169, "DeleteTitleRow")>
        <TestCase(65, "DeleteValues")>
        <TestCase(65, "DeleteDataRows")>
        <TestCase(65, "DeleteCategories")>
        <TestCase(65, "DeleteTitleRow")>
        Public Sub ChartReferences_OpenXmlMatchesExcelMultiSeriesDeletion(chartType As Integer, operation As String)
            Dim caseDirectory = CreateChartTestDirectory()
            Dim input = Path.Combine(caseDirectory, "before.xlsx")
            Dim expected = Path.Combine(caseDirectory, "excel-edited.xlsx")
            Dim output = Path.Combine(caseDirectory, "openxml-edited.xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
            Dim workbook As MsExcelDataOperations = Nothing
            Try
                workbook = CreateChartWorkbook()
                Dim data = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                data.Range("E2").Value2 = "Costs"
                For row = 3 To 5
                    data.Range("E" & row).Value2 = row * 7
                    If chartType <> -4169 Then data.Range("B" & row).Value2 = "Item " & row
                Next
                Dim chart = AddEmbeddedReferenceChart(data).Chart
                chart.ChartType = CType(chartType, NativeExcel.XlChartType)
                Dim series = DirectCast(chart.SeriesCollection(), NativeExcel.SeriesCollection)
                Dim qualifier = ChartSheetQualifier(ChartDataSheet)
                While series.Count > 0
                    series.Item(1).Delete()
                End While
                For Each column As String In {"C", "E"}
                    Dim entry = series.NewSeries()
                    Dim order = If(column = "C", "1", "2")
                    entry.Formula = "=SERIES(" & qualifier & "$" & column & "$2," & qualifier & "$B$3:$B$5," &
                                    qualifier & "$" & column & "$3:$" & column & "$5," & order & ")"
                Next
                workbook.SaveAs(input, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                ApplyChartDataEdit(workbook, operation)
                workbook.SaveAs(expected, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                workbook.Close()

                Using editor As New OpenXmlExcelDataOperations(input, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    ApplyChartDataEdit(editor, operation)
                    editor.SaveCopyAs(output, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                Assert.That(ReadClassicSeries(output), [Is].EqualTo(ReadClassicSeries(expected)))
                workbook = Me.CreateInstance(output, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                Dim reopened = GetFirstEmbeddedChart(workbook, ChartDataSheet)
                Assert.That(CInt(reopened.ChartType), [Is].EqualTo(chartType))
                Assert.That(DirectCast(reopened.SeriesCollection(), NativeExcel.SeriesCollection).Count, [Is].EqualTo(2))
            Finally
                If workbook IsNot Nothing AndAlso Not workbook.IsClosed Then workbook.Close()
                Directory.Delete(caseDirectory, True)
            End Try
        End Sub

        Private Shared Function ReadClassicSeries(path As String, Optional expectedCount As Integer = 2) As String()
            Using document = SpreadsheetDocument.Open(path, False)
                Dim sheet = DirectCast(FindChartSourcePart(document.WorkbookPart, ChartDataSheet), WorksheetPart)
                Dim chart = sheet.DrawingsPart.ChartParts.Single().ChartSpace
                Dim series = chart.Descendants().Where(Function(item) item.LocalName = "ser").ToArray()
                Assert.That(series.Length, [Is].EqualTo(expectedCount))
                Return series.Select(Function(item)
                    Dim references = item.Descendants(Of ChartXml.Formula)().Select(Function(formula)
                        Dim reference = formula.Parent
                        Dim cache = If(DirectCast(reference.GetFirstChild(Of ChartXml.NumberingCache)(), OpenXmlElement),
                                       reference.GetFirstChild(Of ChartXml.StringCache)())
                        Dim points = If(cache?.ChildElements.Where(Function(child) child.LocalName = "pt").Select(
                            Function(point) point.GetAttribute("idx", "").Value & "=" & point.InnerText), Array.Empty(Of String)())
                        Return reference.Parent.LocalName & "=" & formula.Text & ":" &
                               If(cache?.GetFirstChild(Of ChartXml.PointCount)()?.Val?.Value.ToString(), "") & ":" & String.Join(",", points)
                    End Function)
                    Return item.Parent.LocalName & ":" & String.Join("|", references)
                End Function).ToArray()
            End Using
        End Function

        <TestCase(51, True)>
        <TestCase(51, False)>
        <TestCase(123, True)>
        <TestCase(123, False)>
        Public Sub ChartReferences_OpenXmlMatchesExcelWhenClearingTableBody(chartType As Integer, useTable As Boolean)
            Dim caseDirectory = CreateChartTestDirectory()
            Dim input = Path.Combine(caseDirectory, "table-chart.xlsx")
            Dim expected = Path.Combine(caseDirectory, "excel-edited.xlsx")
            Dim output = Path.Combine(caseDirectory, "openxml-edited.xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
            Dim workbook As MsExcelDataOperations = Nothing
            Try
                workbook = CreateChartWorkbook()
                Dim sheet = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                sheet.Range("B2").Value2 = "Category"
                sheet.Range("D2").Value2 = "Count"
                sheet.Range("F9").Value2 = "Category"
                sheet.Range("G9").Value2 = "Outside sales"
                For point = 1 To 3
                    sheet.Range("B" & point + 2).Value2 = "Category " & point
                    sheet.Range("D" & point + 2).Value2 = point
                    sheet.Range("F" & point + 9).Value2 = "Outside " & point
                    sheet.Range("G" & point + 9).Value2 = point * 20
                Next
                sheet.ListObjects.Add(NativeExcel.XlListObjectSourceType.xlSrcRange, sheet.Range("B2:D5"), Type.Missing, NativeExcel.XlYesNoGuess.xlYes)
                sheet.Range(If(useTable, "B2:C5", "F9:G12")).Select()
                sheet.Shapes.AddChart2(-1, CType(chartType, NativeExcel.XlChartType), 240, 120, 220, 150)
                DirectCast(sheet.ChartObjects(1), NativeExcel.ChartObject).Placement = NativeExcel.XlPlacement.xlMoveAndSize
                workbook.SaveAs(input, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                workbook.RemoveRows(ChartDataSheet, 2, 3, True)
                workbook.SaveAs(expected, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                workbook.Close()

                Using editor As New OpenXmlExcelDataOperations(input, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    editor.RemoveRows(ChartDataSheet, 2, 3, True)
                    editor.SaveCopyAs(output, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                Using document = SpreadsheetDocument.Open(output, False)
                    Dim result = DirectCast(FindChartSourcePart(document.WorkbookPart, ChartDataSheet), WorksheetPart)
                    Assert.That(result.TableDefinitionParts.Single().Table.Reference.Value, [Is].EqualTo("B2:D3"))
                End Using
                If chartType = 123 Then
                    Dim native = ChartExReferences(expected, ChartDataSheet)
                    Dim actual = ChartExReferences(output, ChartDataSheet)
                    Assert.That(actual.References, [Is].EqualTo(native.References))
                    Assert.That(actual.SeriesLayouts, [Is].EqualTo(native.SeriesLayouts))
                    Assert.That(actual.Anchors, [Is].EqualTo(native.Anchors))
                Else
                    Assert.That(ReadClassicSeries(output, 1), [Is].EqualTo(ReadClassicSeries(expected, 1)))
                End If
                workbook = Me.CreateInstance(output, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                Dim reopened = GetFirstEmbeddedChart(workbook, ChartDataSheet)
                Assert.That(CInt(reopened.ChartType), [Is].EqualTo(chartType))
                Assert.That(DirectCast(reopened.SeriesCollection(), NativeExcel.SeriesCollection).Count, [Is].EqualTo(1))
            Finally
                If workbook IsNot Nothing AndAlso Not workbook.IsClosed Then workbook.Close()
                Directory.Delete(caseDirectory, True)
            End Try
        End Sub

        <TestCase(117, "Rename")>
        <TestCase(118, "Rename")>
        <TestCase(117, "InsideRows")>
        <TestCase(118, "InsideRows")>
        <TestCase(119, "InsideRows")>
        <TestCase(120, "InsideRows")>
        <TestCase(121, "InsideRows")>
        <TestCase(122, "InsideRows")>
        <TestCase(123, "InsideRows")>
        <TestCase(140, "InsideRows")>
        <TestCase(117, "DeleteRow")>
        <TestCase(118, "InsertColumn")>
        <TestCase(117, "DeleteCategories")>
        <TestCase(119, "DeleteCategories")>
        <TestCase(120, "DeleteCategories")>
        <TestCase(121, "DeleteCategories")>
        <TestCase(123, "DeleteCategories")>
        <TestCase(140, "DeleteCategories")>
        <TestCase(117, "DeleteTitleRow")>
        <TestCase(118, "DeleteTitleRow")>
        <TestCase(117, "DeleteValues")>
        <TestCase(118, "DeleteValues")>
        <TestCase(119, "DeleteValues")>
        <TestCase(120, "DeleteValues")>
        <TestCase(121, "DeleteValues")>
        <TestCase(122, "DeleteValues")>
        <TestCase(123, "DeleteValues")>
        <TestCase(140, "DeleteValues")>
        <TestCase(117, "DeleteDataRows")>
        <TestCase(118, "DeleteDataRows")>
        <TestCase(117, "DeleteSeriesRow")>
        <TestCase(119, "DeleteSeriesRow")>
        <TestCase(120, "DeleteSeriesRow")>
        <TestCase(121, "DeleteSeriesRow")>
        <TestCase(123, "DeleteSeriesRow")>
        <TestCase(117, "DeleteSeriesFirstRow")>
        <TestCase(119, "DeleteSeriesThenLast")>
        Public Sub ChartReferences_OpenXmlMatchesExcelChartExSourcesAndDrawingAnchors(chartType As Integer, operation As String)
            Dim caseDirectory = CreateChartTestDirectory()
            Dim input = Path.Combine(caseDirectory, "chartex.xlsx")
            Dim expected = Path.Combine(caseDirectory, "excel-edited.xlsx")
            Dim output = Path.Combine(caseDirectory, "openxml-edited.xlsx")
            Dim resultSheet = If(operation = "Rename", RenamedChartDataSheet, ChartDataSheet)
            Dim workbook As MsExcelDataOperations = Nothing
            Dim mapApplication As CompuMaster.Excel.MsExcelCom.MsExcelApplicationWrapper = Nothing
            Try
                If chartType = 140 Then mapApplication = NewMapChartApplication()
                workbook = CreateChartWorkbook(mapApplication)
                Dim data = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                data.Range("B2").Value2 = "Category"
                Dim numericOnly = chartType = 118 OrElse chartType = 122
                If Not numericOnly Then
                    Dim categories = If(chartType = 140, {"Germany", "France", "Canada"}, {"Category 3", "Category 4", "Category 5"})
                    For point = 3 To 5
                        data.Range("B" & point).Value2 = categories(point - 3)
                    Next
                End If
                Dim multipleSeries = operation.StartsWith("DeleteSeries", StringComparison.Ordinal)
                If multipleSeries Then
                    data.Range("D2").Value2 = "Profit"
                    data.Range("E2").Value2 = "Visits"
                    For point = 3 To 5
                        data.Range("D" & point).Value2 = point * 9
                        data.Range("E" & point).Value2 = point * 8
                    Next
                End If
                data.Range(If(numericOnly, "C2:C5", If(multipleSeries, "B2:E5", "B2:C5"))).Select()
                data.Shapes.AddChart2(-1, CType(chartType, NativeExcel.XlChartType), 240, 120, 220, 150)
                DirectCast(data.ChartObjects(1), NativeExcel.ChartObject).Placement = NativeExcel.XlPlacement.xlMoveAndSize
                workbook.SaveAs(input, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                ApplyChartDataEdit(workbook, operation)
                workbook.SaveAs(expected, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                workbook.Close()

                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
                Using editor As New OpenXmlExcelDataOperations(input, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    ApplyChartDataEdit(editor, operation)
                    editor.SaveCopyAs(output, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                Dim native = ChartExReferences(expected, resultSheet)
                Dim edited = ChartExReferences(output, resultSheet)
                Dim emptyChart = operation = "DeleteValues" OrElse operation = "DeleteDataRows" OrElse operation = "DeleteSeriesThenLast"
                Assert.That(native.HasChartData, [Is].EqualTo(Not emptyChart))
                If multipleSeries AndAlso Not emptyChart Then Assert.That(native.SeriesLayouts.Length, [Is].EqualTo(2))
                Assert.That(edited.References, [Is].EqualTo(native.References))
                Assert.That(edited.Anchors, [Is].EqualTo(native.Anchors))
                Assert.That(edited.HasChartData, [Is].EqualTo(native.HasChartData))
                Assert.That(edited.SeriesLayouts, [Is].EqualTo(native.SeriesLayouts))
                Assert.That(edited.AxisCount, [Is].EqualTo(native.AxisCount))

                If emptyChart Then
                    ' The saved part verifies the empty series and axes. Reopen the workbook to verify the chart object remains.
                    If chartType = 140 Then
                        ' Exercise the native and Open XML map packages in fresh Excel processes.
                        For Each path In {expected, output}
                            Using application = NewMapChartApplication()
                                Dim reopened As New MsExcelDataOperations(path, ExcelDataOperationsBase.OpenMode.OpenExistingFile, application, False, options)
                                Try
                                    AssertSingleEmbeddedChart(reopened, resultSheet)
                                Finally
                                    reopened.Close()
                                End Try
                            End Using
                        Next
                    Else
                        workbook = Me.CreateInstance(output, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                        AssertSingleEmbeddedChart(workbook, resultSheet)
                    End If
                    Return
                End If
                workbook = Me.CreateInstance(expected, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                Dim nativeChart = GetFirstEmbeddedChart(workbook, resultSheet)
                Dim nativeType = CInt(nativeChart.ChartType)
                Dim nativeSeries = DirectCast(nativeChart.SeriesCollection(), NativeExcel.SeriesCollection).Count
                workbook.Close()
                workbook = Me.CreateInstance(output, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                Dim chart = GetFirstEmbeddedChart(workbook, resultSheet)
                Assert.That(CInt(chart.ChartType), [Is].EqualTo(nativeType))
                Assert.That(DirectCast(chart.SeriesCollection(), NativeExcel.SeriesCollection).Count, [Is].EqualTo(nativeSeries))
            Finally
                Try
                    If workbook IsNot Nothing AndAlso Not workbook.IsClosed Then workbook.Close()
                Finally
                    mapApplication?.Dispose()
                    Directory.Delete(caseDirectory, True)
                End Try
            End Try
        End Sub

        Private Shared Function NewMapChartApplication() As CompuMaster.Excel.MsExcelCom.MsExcelApplicationWrapper
            Dim application As New CompuMaster.Excel.MsExcelCom.MsExcelApplicationWrapper()
            application.ComObjectStronglyTyped.ScreenUpdating = True
            Return application
        End Function

        Private Shared Sub AssertSingleEmbeddedChart(workbook As MsExcelDataOperations, sheet As String)
            Dim owner = DirectCast(workbook.Workbook.Worksheets.Item(sheet), NativeExcel.Worksheet)
            Assert.That(DirectCast(owner.ChartObjects(), NativeExcel.ChartObjects).Count, [Is].EqualTo(1))
        End Sub

        Private Shared Function GetFirstEmbeddedChart(workbook As MsExcelDataOperations, sheet As String) As NativeExcel.Chart
            Dim worksheet = DirectCast(workbook.Workbook.Worksheets.Item(sheet), NativeExcel.Worksheet)
            Return DirectCast(worksheet.ChartObjects(1), NativeExcel.ChartObject).Chart
        End Function

        Private Shared Function ChartExReferences(path As String, sheet As String) As (References As String(), Anchors As String(),
                                                                                      HasChartData As Boolean, SeriesLayouts As String(), AxisCount As Integer)
            Using stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite),
                  document = SpreadsheetDocument.Open(stream, False)
                Dim book = document.WorkbookPart
                Dim owner = FindChartSourcePart(book, sheet)
                Dim drawing = owner.Parts.Select(Function(item) item.OpenXmlPart).OfType(Of DrawingsPart)().Single()
                Dim chart = drawing.Parts.Select(Function(part) part.OpenXmlPart).OfType(Of ExtendedChartPart)().Single()
                Dim names = book.Workbook.DefinedNames.Elements(Of DefinedName)().ToDictionary(Function(item) item.Name.Value, Function(item) item.Text)
                Dim namesUsed = chart.ChartSpace.Descendants(Of ExtendedChartXml.Formula)().Select(Function(formula) names(formula.Text)).ToArray()
                Dim anchors = drawing.WorksheetDrawing.Descendants(Of DrawingXml.MarkerType)().
                    Select(Function(marker) String.Join(",", marker.ChildElements.Select(Function(element) element.InnerText))).ToArray()
                Dim chartSpace = chart.ChartSpace
                Dim series = chartSpace.Descendants(Of ExtendedChartXml.Series)().Select(
                    Function(item) item.LayoutId?.Value.ToString() & ":" & item.GetFirstChild(Of ExtendedChartXml.DataId)()?.Val?.Value.ToString()
                ).ToArray()
                Return (namesUsed, anchors, chartSpace.ChartData IsNot Nothing, series, chartSpace.Descendants(Of ExtendedChartXml.Axis)().Count())
            End Using
        End Function

        <TestCase("OnData", False)>
        <TestCase("OnData", True)>
        <TestCase("Dashboard", False)>
        <TestCase("Dashboard", True)>
        <TestCase("ChartSheet", False)>
        <TestCase("ChartSheet", True)>
        <TestCase("Group", False)>
        <TestCase("Group", True)>
        <TestCase("UniqueGroup", True)>
        <TestCase("AfterGroup", True)>
        <TestCase("UniqueAfterGroup", True)>
        <TestCase("DashboardGroup", True)>
        <TestCase("UniqueDashboardGroup", True)>
        <TestCase("AfterDashboardGroup", True)>
        Public Sub WorksheetTransfer_OpenXmlMatchesExcelChartExSourcesAndExistingCharts(placement As String, move As Boolean)
            Dim caseDirectory = CreateTransferTestDirectory()
            Dim sourcePath = Path.Combine(caseDirectory, TransferSourceFile)
            Dim targetPath = Path.Combine(caseDirectory, TransferTargetFile)
            Dim expected = Path.Combine(caseDirectory, "excel-charts.xlsx")
            Dim target As MsExcelDataOperations = Nothing
            Dim source As MsExcelDataOperations = Nothing
            Const dataName As String = "Data Set"
            Dim group = placement.EndsWith("Group", StringComparison.Ordinal)
            Dim collision = Not placement.StartsWith("Unique", StringComparison.Ordinal)
            Dim chartBeforeData = Not placement.Contains("After")
            Dim existingChartSheet = If(collision, dataName, "Existing Data")
            Try
                If group Then ResetChartTransferExcelProcess()
                source = CreateTransferSource()
                target = CreateTransferTarget(collision)
                If Not collision Then target.AddSheet(existingChartSheet, Nothing)
                AddTransferTreemap(target.Workbook, existingChartSheet)
                Dim chart = AddTransferTreemap(source.Workbook, dataName)
                Dim host = dataName
                If placement.Contains("Dashboard") Then
                    host = "Remain"
                    chart.Location(NativeExcel.XlChartLocation.xlLocationAsObject, host)
                ElseIf placement = "ChartSheet" OrElse group Then
                    host = ChartViewSheet
                    chart.Location(NativeExcel.XlChartLocation.xlLocationAsNewSheet, host)
                End If
                If group Then
                    Dim data = TransferSheet(source.Workbook, dataName)
                    If host = ChartViewSheet Then
                        Dim tab = DirectCast(source.Workbook.Charts.Item(host), NativeExcel.Chart)
                        If chartBeforeData Then tab.Move(Before:=data) Else tab.Move(After:=data)
                    Else
                        Dim tab = TransferSheet(source.Workbook, host)
                        If chartBeforeData Then tab.Move(Before:=data) Else tab.Move(After:=data)
                    End If
                End If
                Dim selected = If(group, {dataName, host}, {host})
                Dim knownMoveDifference = move AndAlso group AndAlso chartBeforeData AndAlso (host = ChartViewSheet OrElse collision)

                source.SaveAs(sourcePath, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                target.SaveAs(targetPath, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                Dim native = If(move, source.MoveSheets(selected, target, 0), source.CopySheets(selected, target, 0))
                Dim nativeHost = If(group, host, native.Single().TargetSheetName)
                Dim transferredDataName As String = Nothing
                If group Then
                    transferredDataName = native.Single(Function(item) item.TargetSheetName <> host).TargetSheetName
                    target.AddRow(transferredDataName, 3, 1, True)
                End If
                target.SaveCopyAs(expected, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                target.Close()
                source.Close()

                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
                If knownMoveDifference Then
                    Assert.That(ChartExReferences(expected, nativeHost).References, [Is].Empty)
                    Using origin As New OpenXmlExcelDataOperations(sourcePath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options),
                          destination As New OpenXmlExcelDataOperations(targetPath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                        Dim sourceSheets = origin.SheetNames()
                        Dim targetSheets = destination.SheetNames()
                        Assert.Throws(Of StructuralReferenceCompatibilityException)(Sub() origin.MoveSheets(selected, destination, 0))
                        Assert.That(origin.SheetNames(), [Is].EqualTo(sourceSheets))
                        Assert.That(destination.SheetNames(), [Is].EqualTo(targetSheets))
                    End Using
                    options.AllowKnownStructuralReferenceDifferences = True
                End If
                Using origin As New OpenXmlExcelDataOperations(sourcePath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options),
                      destination As New OpenXmlExcelDataOperations(targetPath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    Dim actual = If(move, origin.MoveSheets(selected, destination, 0), origin.CopySheets(selected, destination, 0))
                    Assert.That(actual.Select(Function(item) item.TargetSheetName), [Is].EqualTo(native.Select(Function(item) item.TargetSheetName)))
                    If transferredDataName IsNot Nothing Then destination.AddRow(transferredDataName, 3, 1, True)
                    If move Then origin.Save()
                    destination.Save()
                End Using
                Dim references = ChartExReferences(targetPath, nativeHost).References
                If knownMoveDifference Then
                    Dim qualifier = ChartSheetQualifier(transferredDataName)
                    Assert.That(references, [Is].EqualTo({qualifier & "$B$3:$B$6", qualifier & "$C$3:$C$6", qualifier & "$C$2"}))
                Else
                    Assert.That(references, [Is].EqualTo(ChartExReferences(expected, nativeHost).References))
                End If
                Assert.That(ChartExReferences(targetPath, existingChartSheet).References, [Is].EqualTo(ChartExReferences(expected, existingChartSheet).References))
                If move Then
                    Using document = SpreadsheetDocument.Open(sourcePath, False)
                        Dim names = document.WorkbookPart.Workbook.DefinedNames
                        Assert.That(names?.Elements(Of DefinedName)().Any(Function(item) item.Name.Value.StartsWith("_xlchart", StringComparison.OrdinalIgnoreCase)),
                                    [Is].Not.True)
                    End Using
                End If
                If group Then ResetChartTransferExcelProcess()
                source = Me.CreateInstance(sourcePath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                target = Me.CreateInstance(targetPath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                Dim reopened = If(host = ChartViewSheet, DirectCast(target.Workbook.Charts.Item(nativeHost), NativeExcel.Chart),
                                  GetFirstEmbeddedChart(target, nativeHost))
                Assert.That(CInt(reopened.ChartType), [Is].EqualTo(117))
            Finally
                If target IsNot Nothing AndAlso Not target.IsClosed Then target.Close()
                If source IsNot Nothing AndAlso Not source.IsClosed Then source.Close()
                Directory.Delete(caseDirectory, True)
            End Try
        End Sub

        Private Sub ResetChartTransferExcelProcess()
            ' Open each chart group in a fresh process so prior chart operations cannot affect the comparison.
            Dim application = MsExcelInstance
            MsExcelInstance = Nothing
            application?.Dispose()
        End Sub

        <TestCase(False)>
        <TestCase(True)>
        Public Sub WorksheetTransfer_OpenXmlPreservesChartExSourceFormulasWhenRequested(conflict As Boolean)
            Dim caseDirectory = CreateTransferTestDirectory()
            Dim sourcePath = Path.Combine(caseDirectory, TransferSourceFile)
            Dim targetPath = Path.Combine(caseDirectory, TransferTargetFile)
            Dim output = Path.Combine(caseDirectory, "preserved-chart.xlsx")
            Dim target As MsExcelDataOperations = Nothing
            Dim source As MsExcelDataOperations = Nothing
            Const dataName As String = "Data Set"
            Try
                source = CreateTransferSource()
                target = CreateTransferTarget(True)
                AddTransferTreemap(source.Workbook, dataName)
                AddTransferTreemap(target.Workbook, dataName)
                source.SaveAs(sourcePath, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                target.SaveAs(targetPath, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                target.Close()
                source.Close()
                If conflict Then
                    Using document = SpreadsheetDocument.Open(targetPath, True)
                        Dim changed = document.WorkbookPart.Workbook.DefinedNames.Elements(Of DefinedName)().
                            First(Function(item) item.Name.Value.StartsWith("_xlchart", StringComparison.OrdinalIgnoreCase) AndAlso item.Text.EndsWith("$5", StringComparison.Ordinal))
                        changed.Text = changed.Text.Substring(0, changed.Text.Length - 1) & "6"
                    End Using
                End If
                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
                Using origin As New OpenXmlExcelDataOperations(sourcePath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options),
                      destination As New OpenXmlExcelDataOperations(targetPath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    Dim mode = ExcelDataOperationsBase.CopyWorksheetFormulaMode.PreserveFormulas
                    If conflict Then
                        Assert.Throws(Of NotSupportedException)(Sub() origin.CopySheet(dataName, destination, 0, mode))
                    Else
                        Assert.That(origin.CopySheet(dataName, destination, 0, mode).TargetSheetName, [Is].EqualTo("Data Set (2)"))
                    End If
                    destination.SaveCopyAs(output, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                If conflict Then
                    Assert.That(File.ReadAllBytes(output), [Is].EqualTo(File.ReadAllBytes(targetPath)))
                Else
                    Assert.That(ChartExReferences(output, "Data Set (2)").References, [Is].EqualTo(ChartExReferences(sourcePath, dataName).References))
                    target = Me.CreateInstance(output, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    Assert.That(CInt(GetFirstEmbeddedChart(target, "Data Set (2)").ChartType), [Is].EqualTo(117))
                End If
            Finally
                If target IsNot Nothing AndAlso Not target.IsClosed Then target.Close()
                If source IsNot Nothing AndAlso Not source.IsClosed Then source.Close()
                Directory.Delete(caseDirectory, True)
            End Try
        End Sub

        <TestCase(False)>
        <TestCase(True)>
        Public Sub ChartReferences_OpenXmlSessionUpdatesExternalChartExSources(deleteData As Boolean)
            Dim caseDirectory = CreateTransferTestDirectory()
            Dim sourcePath = Path.Combine(caseDirectory, TransferSourceFile)
            Dim targetPath = Path.Combine(caseDirectory, TransferTargetFile)
            Dim expected = Path.Combine(caseDirectory, "excel-linked-chart.xlsx")
            Dim target As MsExcelDataOperations = Nothing
            Dim source As MsExcelDataOperations = Nothing
            Const dataName As String = "Data Set"
            Const chartHost As String = "Remain"
            Dim editSource As Action(Of ExcelDataOperationsBase) =
                Sub(engine)
                    If deleteData Then
                        engine.RemoveRows(dataName, 2, 3, True)
                    Else
                        engine.AddRow(dataName, 3, 1, True)
                    End If
                End Sub
            Try
                source = CreateTransferSource()
                target = CreateTransferTarget(True)
                AddTransferTreemap(target.Workbook, dataName)
                AddTransferTreemap(source.Workbook, dataName).Location(NativeExcel.XlChartLocation.xlLocationAsObject, chartHost)
                source.SaveAs(sourcePath, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                source.CopySheet(chartHost, target, 0)
                target.SaveAs(targetPath, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                editSource(source)
                target.SaveCopyAs(expected, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                target.Close()
                source.Close()

                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
                Using session As New OpenXmlWorkbookSession(),
                      origin As New OpenXmlExcelDataOperations(sourcePath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options),
                      dependent As New OpenXmlExcelDataOperations(targetPath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    session.Attach(origin)
                    session.Attach(dependent)
                    editSource(origin)
                    origin.Save()
                    dependent.Save()
                End Using
                Dim reference = ChartExReferences(expected, chartHost)
                Dim actual = ChartExReferences(targetPath, chartHost)
                Assert.That(reference.HasChartData, [Is].EqualTo(Not deleteData))
                Assert.That(actual.References, [Is].EqualTo(reference.References))
                Assert.That(actual.HasChartData, [Is].EqualTo(reference.HasChartData))
                Assert.That(actual.SeriesLayouts, [Is].EqualTo(reference.SeriesLayouts))
                Assert.That(actual.Anchors, [Is].EqualTo(reference.Anchors))
                Assert.That(ChartExReferences(targetPath, dataName).References, [Is].EqualTo(ChartExReferences(expected, dataName).References))
                source = Me.CreateInstance(sourcePath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                target = Me.CreateInstance(targetPath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                Dim owner = TransferSheet(target.Workbook, chartHost)
                Assert.That(DirectCast(owner.ChartObjects(), NativeExcel.ChartObjects).Count, [Is].EqualTo(1))
                If Not deleteData Then Assert.That(CInt(GetFirstEmbeddedChart(target, chartHost).ChartType), [Is].EqualTo(117))
            Finally
                If target IsNot Nothing AndAlso Not target.IsClosed Then target.Close()
                If source IsNot Nothing AndAlso Not source.IsClosed Then source.Close()
                Directory.Delete(caseDirectory, True)
            End Try
        End Sub

        Private Shared Function AddTransferTreemap(workbook As NativeExcel.Workbook, sheetName As String) As NativeExcel.Chart
            workbook.Activate()
            Dim sheet = TransferSheet(workbook, sheetName)
            sheet.Activate()
            sheet.Range("B2").Value2 = "Category"
            sheet.Range("C2").Value2 = "Revenue"
            For row = 3 To 5
                sheet.Range("B" & row).Value2 = "Item " & row
                sheet.Range("C" & row).Value2 = row * 10
            Next
            sheet.Range("B2:C5").Select()
            Return sheet.Shapes.AddChart2(-1, CType(117, NativeExcel.XlChartType), 240, 120, 220, 150).Chart
        End Function

        ' Unsupported chart references must fail before even unrelated cell or anchor edits are applied.
        <TestCase(False)>
        <TestCase(True)>
        Public Sub ChartReferences_OpenXmlRejectsUnsupportedChartEditsBeforeMutation(chartSheet As Boolean)
            Dim caseDirectory = CreateChartTestDirectory()
            Dim input = Path.Combine(caseDirectory, "source.xlsx")
            Dim output = Path.Combine(caseDirectory, "copy.xlsx")
            Dim workbook As MsExcelDataOperations = Nothing
            Try
                workbook = CreateChartWorkbook()
                Dim data = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                Dim chart = If(chartSheet, AddReferenceChartSheet(workbook.Workbook, data), AddEmbeddedReferenceChart(data).Chart)
                ConfigureReferenceChart(chart, NativeExcel.XlChartType.xlColumnClustered)
                workbook.SaveAs(input, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                workbook.Close()
                Using document = SpreadsheetDocument.Open(input, True)
                    Dim partName = If(chartSheet, ChartViewSheet, ChartDataSheet)
                    Dim host = FindChartSourcePart(document.WorkbookPart, partName)
                    Dim drawing = host.Parts.Select(Function(item) item.OpenXmlPart).OfType(Of DrawingsPart)().Single()
                    Dim chartSpace = drawing.ChartParts.Single().ChartSpace
                    chartSpace.Descendants(Of ChartXml.Formula)().First().Text = "UnsupportedNamedRange"
                    chartSpace.Save()
                End Using

                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
                Using editor As New OpenXmlExcelDataOperations(input, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    Assert.That(editor.ChartSheetNames(), [Is].EqualTo(If(chartSheet, {ChartViewSheet}, Array.Empty(Of String)())))
                    Assert.Throws(Of NotSupportedException)(Sub() editor.AddRow(ChartDataSheet, 3, 1, True))
                    editor.SaveCopyAs(output, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                Assert.That(File.ReadAllBytes(output), [Is].EqualTo(File.ReadAllBytes(input)))
            Finally
                If workbook IsNot Nothing AndAlso Not workbook.IsClosed Then workbook.Close()
                Directory.Delete(caseDirectory, True)
            End Try
        End Sub

        <TestCase(ExcelDataOperationsBase.CopyWorksheetFormulaMode.ExcelCompatible, 10)>
        <TestCase(ExcelDataOperationsBase.CopyWorksheetFormulaMode.PreserveFormulas, 70)>
        Public Sub WorksheetTransfer_ExcelReopensCopiedEmbeddedChartsAndChartSheets(mode As ExcelDataOperationsBase.CopyWorksheetFormulaMode,
                                                                                   expected As Double)
            Dim caseDirectory = CreateChartTestDirectory()
            Dim sourcePath = Path.Combine(caseDirectory, "source.xlsx")
            Dim targetPath = Path.Combine(caseDirectory, "target.xlsx")
            Dim output = Path.Combine(caseDirectory, "mixed-copy.xlsx")
            Dim workbook As MsExcelDataOperations = Nothing
            Try
                workbook = CreateChartWorkbook()
                Dim data = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                Dim embedded = AddEmbeddedReferenceChart(data)
                Dim sourceChart = AddReferenceChartSheet(workbook.Workbook, data)
                ConfigureReferenceChart(sourceChart, NativeExcel.XlChartType.xlColumnClustered)
                ConfigureReferenceChart(embedded.Chart, NativeExcel.XlChartType.xlColumnClustered)
                workbook.SaveAs(sourcePath, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                data.Range("C3").Value2 = 70
                workbook.SaveAs(targetPath, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                workbook.Close()

                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
                Using source As New OpenXmlExcelDataOperations(sourcePath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options),
                      target As New OpenXmlExcelDataOperations(targetPath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    Dim result = source.CopySheets({ChartDataSheet, ChartViewSheet}, target, 1, mode)
                    Assert.That(result.Select(Function(sheet) sheet.TargetSheetName), [Is].EqualTo({ChartViewSheet & " (2)", ChartDataSheet & " (2)"}))
                    Assert.That(result.Select(Function(sheet) sheet.TargetSheetIndex), [Is].EqualTo({1, 2}))
                    target.SaveCopyAs(output, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using

                workbook = Me.CreateInstance(output, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                Assert.That(workbook.SheetNames(), [Is].EqualTo({ChartViewSheet, ChartViewSheet & " (2)", ChartDataSheet & " (2)", ChartDataSheet}))
                workbook.RecalculateAll()
                Dim copiedData = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet & " (2)"), NativeExcel.Worksheet)
                Dim copiedEmbedded = DirectCast(copiedData.ChartObjects(1), NativeExcel.ChartObject)
                Dim copiedChartSheet = DirectCast(workbook.Workbook.Charts.Item(ChartViewSheet & " (2)"), NativeExcel.Chart)
                For Each chart In {copiedChartSheet, copiedEmbedded.Chart}
                    chart.Refresh()
                    Dim series = DirectCast(chart.SeriesCollection(1), NativeExcel.Series)
                    Dim points = DirectCast(series.Values, Array)
                    Assert.That(CDbl(points.GetValue(points.GetLowerBound(0))), [Is].EqualTo(expected))
                Next
            Finally
                If workbook IsNot Nothing AndAlso Not workbook.IsClosed Then workbook.Close()
                Directory.Delete(caseDirectory, True)
            End Try
        End Sub

        Private Function CreateChartWorkbook(Optional application As CompuMaster.Excel.MsExcelCom.MsExcelApplicationWrapper = Nothing) As MsExcelDataOperations
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.DefaultBehaviourOnCreateFile)
            Dim workbook = If(application Is Nothing, Me.CreateInstance(Nothing, ExcelDataOperationsBase.OpenMode.CreateFile, options),
                New MsExcelDataOperations(Nothing, ExcelDataOperationsBase.OpenMode.CreateFile, application, False, options))
            Dim data = DirectCast(workbook.Workbook.Worksheets.Item(1), NativeExcel.Worksheet)
            data.Name = ChartDataSheet
            data.Range("C2").Value2 = "Revenue"
            data.Range("F3").Value2 = "Report"
            For point = 1 To 3
                DirectCast(data.Cells(point + 2, 2), NativeExcel.Range).Value2 = point
                DirectCast(data.Cells(point + 2, 3), NativeExcel.Range).Value2 = point * 10
            Next
            Return workbook
        End Function

        Private Shared Function AddEmbeddedReferenceChart(sheet As NativeExcel.Worksheet) As NativeExcel.ChartObject
            Dim anchor = sheet.Range("H10")
            Dim objects = DirectCast(sheet.ChartObjects(), NativeExcel.ChartObjects)
            Dim chartObject = objects.Add(CDbl(anchor.Left), CDbl(anchor.Top), 240, 160)
            chartObject.Placement = NativeExcel.XlPlacement.xlMoveAndSize
            Return chartObject
        End Function

        Private Shared Function AddReferenceChartSheet(workbook As NativeExcel.Workbook, before As NativeExcel.Worksheet) As NativeExcel.Chart
            Dim chart = DirectCast(workbook.Charts.Add(Before:=before), NativeExcel.Chart)
            chart.Name = ChartViewSheet
            Return chart
        End Function

        Private Shared Sub ConfigureReferenceChart(chart As NativeExcel.Chart, chartType As NativeExcel.XlChartType)
            chart.ChartType = chartType
            Dim series = DirectCast(chart.SeriesCollection(), NativeExcel.SeriesCollection)
            While series.Count > 0
                series.Item(1).Delete()
            End While
            Dim qualifier = ChartSheetQualifier(ChartDataSheet)
            Dim entry = series.NewSeries()
            entry.Formula = "=SERIES(" & qualifier & "$C$2," & qualifier & "$B$3:$B$5," & qualifier & "$C$3:$C$5,1)"
            chart.HasTitle = True
            chart.ChartTitle.Formula = "=" & qualifier & "$F$3"
        End Sub

        Private Shared Sub ApplyChartDataEdit(workbook As ExcelDataOperationsBase, operation As String)
            Select Case operation
                Case "RowAbove"
                    workbook.AddRow(ChartDataSheet, 1, 1, True)
                Case "FirstRow"
                    workbook.AddRow(ChartDataSheet, 2, 1, True)
                Case "InsideRows"
                    workbook.AddRow(ChartDataSheet, 3, 1, True)
                Case "AfterRows"
                    workbook.AddRow(ChartDataSheet, 5, 1, True)
                Case "DeleteRow"
                    workbook.RemoveRows(ChartDataSheet, 3, 1, True)
                Case "DeleteDataRows"
                    workbook.RemoveRows(ChartDataSheet, 2, 3, True)
                Case "DeleteTitleRow"
                    workbook.RemoveRows(ChartDataSheet, 1, 1, True)
                Case "DeleteSeriesRow"
                    workbook.RemoveRows(ChartDataSheet, 3, 1, True)
                Case "DeleteSeriesFirstRow"
                    workbook.RemoveRows(ChartDataSheet, 2, 1, True)
                Case "DeleteSeriesThenLast"
                    workbook.RemoveRows(ChartDataSheet, 3, 1, True)
                    workbook.RemoveRows(ChartDataSheet, 2, 2, True)
                Case "InsertColumn"
                    workbook.AddColumn(ChartDataSheet, 1, 1, True)
                Case "DeleteCategories"
                    workbook.RemoveColumns(ChartDataSheet, 1, 1, True)
                Case "DeleteValues"
                    workbook.RemoveColumns(ChartDataSheet, 2, 1, True)
                Case "ShiftValueCells"
                    workbook.AddCells(ChartDataSheet, 3, 2, 1, 1, ExcelDataOperationsBase.CellInsertShiftDirection.ShiftCellsDown, True)
                Case "Rename"
                    workbook.RenameWorksheet(ChartDataSheet, RenamedChartDataSheet, True)
                Case Else
                    Throw New ArgumentOutOfRangeException(NameOf(operation))
            End Select
        End Sub

        Private Shared Sub AssertSavedChartReferences(part As ChartPart, qualifier As String, seriesName As String, categories As String,
                                                      values As String, title As String, valueCache As String)
            Dim chart = part.ChartSpace.GetFirstChild(Of ChartXml.Chart)()
            Dim series As OpenXmlElement = chart.Descendants(Of ChartXml.ScatterChartSeries)().SingleOrDefault()
            Dim scatter = series IsNot Nothing
            If Not scatter Then series = chart.Descendants(Of ChartXml.BarChartSeries)().Single()
            Dim categorySource = If(scatter, DirectCast(series.GetFirstChild(Of ChartXml.XValues)(), OpenXmlElement),
                                    series.GetFirstChild(Of ChartXml.CategoryAxisData)())
            Dim valueSource = If(scatter, DirectCast(series.GetFirstChild(Of ChartXml.YValues)(), OpenXmlElement),
                                 series.GetFirstChild(Of ChartXml.Values)())
            Dim expectedCategory = If(scatter AndAlso categories Is Nothing, "#REF!", categories)
            Dim location = part.Uri.ToString()
            Assert.That(ChartReference(chart.GetFirstChild(Of ChartXml.Title)()), [Is].EqualTo(qualifier & title), location & " title")
            Assert.That(ChartReference(series.GetFirstChild(Of ChartXml.SeriesText)()),
                        [Is].EqualTo(If(seriesName Is Nothing, Nothing, qualifier & seriesName)), location & " series name")
            Assert.That(ChartReference(categorySource),
                        [Is].EqualTo(If(expectedCategory Is Nothing, Nothing, qualifier & expectedCategory)), location & " categories or X values")
            Assert.That(ChartReference(valueSource), [Is].EqualTo(qualifier & values), location & " values")
            Dim points = valueSource.Descendants(Of ChartXml.NumericPoint)().Select(
                Function(point) point.Index.Value.ToString(CultureInfo.InvariantCulture) & "=" & point.NumericValue.Text)
            Assert.That(String.Join(",", points), [Is].EqualTo(valueCache), location & " cached points")
        End Sub

        Private Shared Function ChartReference(element As OpenXmlElement) As String
            Return element?.Descendants(Of ChartXml.Formula)().SingleOrDefault()?.Text
        End Function

        Private Shared Function FindChartSourcePart(workbook As WorkbookPart, name As String) As OpenXmlPart
            Dim sheet = workbook.Workbook.Sheets.Elements(Of Sheet)().Single(Function(item) item.Name.Value = name)
            Return workbook.GetPartById(sheet.Id.Value)
        End Function

        Private Shared Function ChartSheetQualifier(name As String) As String
            Return "'" & name.Replace("'", "''") & "'!"
        End Function

        Private Shared Function CreateChartTestDirectory() As String
            Return Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "ExcelOps-ChartReferences-" & Guid.NewGuid().ToString("N"))).FullName
        End Function

    End Class

End Namespace
