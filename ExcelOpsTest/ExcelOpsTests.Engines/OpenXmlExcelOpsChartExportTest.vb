Imports System.Threading
Imports System.Globalization
Imports System.IO
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest
    Private Shared ReadOnly SvgNs As XNamespace = "http://www.w3.org/2000/svg"

    <TestCase("clustered")>
    <TestCase("stacked")>
    <TestCase("percentStacked")>
    <TestCase("bar")>
    <TestCase("combo")>
    <TestCase("line")>
    <TestCase("area")>
    <TestCase("pie")>
    <TestCase("doughnut")>
    Public Sub OpenXmlChartExport_RendersSyntheticChartGroups(group As String)
        Using workbook = ChartExportWorkbook(group)
            Dim image = workbook.ExportWorksheetCharts("Data", New ChartExportOptions With {.Format = ".SVG"}).Single()
            Assert.That(image.MediaType, [Is].EqualTo("image/svg+xml"))
            Assert.That(image.FileExtension, [Is].EqualTo("svg"))
            Assert.That(image.Name, [Is].EqualTo("Example <chart> & totals"))
            Using stream = image.OpenRead()
                Dim svg = XDocument.Load(stream).Root
                Assert.That(CStr(svg.Attribute("viewBox")), [Is].EqualTo("0 0 480 320"))
                Assert.That(svg.Element(SvgNs + "title").Value, [Is].EqualTo(image.Name))
                Dim renderedNames = svg.Descendants(SvgNs + "text").Select(Function(node) node.Value).ToArray()
                Assert.That(renderedNames, Does.Contain("North & West"))
                Select Case group
                    Case "pie", "doughnut"
                        Assert.That(svg.Elements(SvgNs + "path").Count(), [Is].EqualTo(3))
                    Case "combo", "line", "area"
                        Assert.That(svg.Descendants(SvgNs + "path").Count(), [Is].GreaterThan(0))
                        If group = "combo" Then
                            Assert.That(renderedNames, Does.Contain("150"))
                            Assert.That(renderedNames, Does.Contain("Secondary"))
                        End If
                    Case Else
                        Dim marks = svg.Descendants(SvgNs + "g").Single(Function(node) node.Attribute("clip-path") IsNot Nothing).Elements(SvgNs + "rect").ToArray()
                        Assert.That(marks.Length, [Is].EqualTo(6))
                        Dim firstX = CDbl(marks(0).Attribute("x"))
                        Dim secondX = CDbl(marks(3).Attribute("x"))
                        If group = "stacked" OrElse group = "percentStacked" Then Assert.That(firstX, [Is].EqualTo(secondX))
                        If group = "clustered" Then Assert.That(secondX, [Is].GreaterThan(firstX))
                        If group = "percentStacked" Then Assert.That(renderedNames, Does.Contain("100%"))
                End Select
            End Using
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_DrawsTheEntireHoleOfASingleSliceDoughnut()
        Using workbook = ChartExportWorkbook("doughnut-single")
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim path = CStr(svg.Elements(SvgNs + "path").Single().Attribute("d"))
            Dim hole = path.Split("M"c).Last()
            Dim number = "[-0-9.]+"
            Dim arc = $"A{number} {number} 0 [01] 0 "
            Dim ring = Regex.Match(hole, $"^(?<start>{number} {number}) {arc}(?<mid>{number} {number}) {arc}(?<finish>{number} {number}) Z$")
            Assert.That(ring.Success, [Is].True)
            Assert.That(ring.Groups("mid").Value, [Is].Not.EqualTo(ring.Groups("start").Value))
            Assert.That(ring.Groups("finish").Value, [Is].EqualTo(ring.Groups("start").Value))
        End Using
    End Sub

    <TestCase("scatter", "marker")>
    <TestCase("scatter", "lineMarker")>
    <TestCase("scatter", "smoothMarker")>
    <TestCase("bubble", "area")>
    <TestCase("bubble", "w")>
    Public Sub OpenXmlChartExport_UsesNumericCoordinatesAndBubbleSize(group As String, style As String)
        Using workbook = ChartExportWorkbook(group & "-" & style)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim marks = svg.Descendants(SvgNs + "g").Single(Function(node) node.Attribute("clip-path") IsNot Nothing)
            Dim points = marks.Elements(SvgNs + "circle").ToArray()
            Assert.That(points.Length, [Is].EqualTo(3))
            Dim x = points.Select(Function(point) CDbl(point.Attribute("cx"))).ToArray()
            Assert.That((x(2) - x(1)) / (x(1) - x(0)), [Is].EqualTo(8).Within(0.01))
            If group = "bubble" Then
                Dim radius = points.Select(Function(point) CDbl(point.Attribute("r"))).ToArray()
                Assert.That(radius(1) / radius(0), [Is].EqualTo(If(style = "area", 2, 4)).Within(0.01))
                Assert.That(radius(2) / radius(0), [Is].EqualTo(If(style = "area", 3, 9)).Within(0.01))
            ElseIf style = "marker" Then
                Assert.That(marks.Elements(SvgNs + "path"), [Is].Empty)
            Else
                Dim path = CStr(marks.Elements(SvgNs + "path").Single().Attribute("d"))
                Assert.That(path, Does.Contain(If(style = "smoothMarker", "C", "L")))
            End If
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_UsesAnExplicitValueAxisCrossing()
        Using workbook = ChartExportWorkbook("crossing")
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim horizontal = svg.Elements(SvgNs + "line").Where(Function(line) CStr(line.Attribute("y1")) = CStr(line.Attribute("y2"))).ToArray()
            Dim categoryAxis = horizontal.Single(Function(line) CStr(line.Attribute("stroke")) = "#BFBFBF")
            Dim grid = horizontal.Where(Function(line) CStr(line.Attribute("stroke")) = "#D9D9D9").ToArray()
            Assert.That(CDbl(categoryAxis.Attribute("y1")), [Is].EqualTo(CDbl(grid(3).Attribute("y1"))).Within(0.01))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_UsesWorksheetCellsWhenNumericCacheIsMissing()
        Using workbook = ChartExportWorkbook("clustered", withoutCache:=True)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim marks = svg.Descendants(SvgNs + "g").Single(Function(node) node.Attribute("clip-path") IsNot Nothing).Elements(SvgNs + "rect").ToArray()
            Assert.That(CDbl(marks(0).Attribute("height")), [Is].GreaterThan(0))
            Assert.That(CDbl(marks(2).Attribute("height")), [Is].GreaterThan(CDbl(marks(0).Attribute("height"))))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_HtmlOptInRendersWorksheetAndChartSheet()
        Using workbook = ChartExportWorkbook("clustered")
            Dim image = workbook.ExportChartSheet("Chart tab")
            Dim chartSvg = XElement.Parse(Encoding.UTF8.GetString(image.ToArray()))
            Assert.That(CStr(chartSvg.Attribute("width")), [Is].EqualTo("576"))
            Dim legacy = workbook.ExportWorkbookToHtml(New HtmlWorkbookExportOptions()).ToString()
            Assert.That(legacy, Does.Not.Contain("data:image/svg+xml"))
            Dim options As New HtmlWorkbookExportOptions With {
                .ChartOutputMode = HtmlChartOutputMode.Embed,
                .ExportChartSheets = True,
                .ChartRendering = New ChartExportOptions With {.Backend = ChartRenderBackend.OpenXmlSvg, .Format = "svg"}
            }
            Dim html = workbook.ExportWorkbookToHtml(options).ToString()
            Assert.That(Regex.Matches(html, "data:image/svg\+xml;base64,").Count, [Is].EqualTo(2))
            Assert.That(html, Does.Contain("alt=""Example &lt;chart&gt; &amp; totals"""))
            Assert.That(html, Does.Contain("<table"))
            options.ChartOutputMode = HtmlChartOutputMode.Omit
            options.ChartRendering = Nothing
            Assert.That(workbook.ExportWorkbookToHtml(options).ToString(), Does.Not.Contain("<img"))
        End Using
    End Sub

    <TestCase(False)>
    <TestCase(True)>
    Public Sub OpenXmlChartExport_UsesOneSnapshotWhileAnHtmlHookRuns(emptySheetHook As Boolean)
        Dim timeout = TimeSpan.FromSeconds(10)
        Using workbook = ChartExportWorkbook("clustered", withoutCache:=True),
              hookEntered As New ManualResetEventSlim(), releaseHook As New ManualResetEventSlim()
            workbook.AddSheet("Empty")
            Dim options As New CoordinatedChartHtmlOptions With {
                .ChartOutputMode = HtmlChartOutputMode.Embed, .RunOnEmptySheet = emptySheetHook,
                .OnRender = Sub()
                                hookEntered.Set()
                                If Not releaseHook.Wait(timeout) Then Throw New TimeoutException("The export hook was not released.")
                            End Sub
            }
            Dim exporter = Task.Run(Function() workbook.ExportWorkbookToHtml(options).ToString())
            Try
                Assert.That(hookEntered.Wait(timeout), [Is].True)
                Dim edit = Task.Run(
                    Sub()
                        workbook.WriteCellValue("Data", 1, 1, 99)
                        Assert.That(workbook.ExportWorksheetCharts("Data").Count, [Is].EqualTo(1))
                        workbook.HideSheet("Data")
                    End Sub)
                Assert.That(edit.Wait(timeout), [Is].True, "Application HTML hooks must run outside the workbook monitor.")
                edit.GetAwaiter().GetResult()
            Finally
                releaseHook.Set()
            End Try
            Assert.That(exporter.Wait(timeout), [Is].True)
            Dim html = exporter.GetAwaiter().GetResult()
            Assert.That(html, Does.Contain("data:image/svg+xml;base64,"))
            Assert.That(html, Does.Not.Contain(">99</td>"))
            Assert.That(workbook.IsHiddenSheet("Data"), [Is].True)
        End Using
    End Sub

    Private NotInheritable Class CoordinatedChartHtmlOptions
        Inherits HtmlWorkbookExportOptions

        Friend OnRender As Action
        Friend RunOnEmptySheet As Boolean

        Public Overrides Function EffectiveHtmlDocumentHeaderAndBody() As String
            If Not RunOnEmptySheet Then OnRender()
            Return MyBase.EffectiveHtmlDocumentHeaderAndBody()
        End Function

        Public Overrides Function EffectiveHtmlForEmptySheet() As String
            If RunOnEmptySheet Then OnRender()
            Return MyBase.EffectiveHtmlForEmptySheet()
        End Function
    End Class

    <Test>
    Public Async Function OpenXmlChartExport_HtmlFilesUseRelativeLinks() As Task
        Using workbook = ChartExportWorkbook("pie")
            Dim options As New HtmlWorkbookExportOptions With {.ChartOutputMode = HtmlChartOutputMode.Files, .ExportChartSheets = True}
            Assert.Throws(Of ArgumentException)(Sub() workbook.ExportWorkbookToHtml(options))
            Dim target = Path.Combine(_directory, "charts report.html")
            File.WriteAllText(target, "old contents")
            Await workbook.ExportWorkbookToHtmlFileAsync(target, options)
            Dim html = File.ReadAllText(target)
            Dim assets = Regex.Matches(html, "src=""(charts-[a-f0-9]+/chart-[0-9]+\.svg)""").Cast(Of Match)().ToArray()
            Assert.That(assets.Length, [Is].EqualTo(2))
            For Each asset In assets
                Dim svg = XDocument.Load(Path.Combine(_directory, asset.Groups(1).Value))
                Assert.That(svg.Root.Name, [Is].EqualTo(SvgNs + "svg"))
            Next
            Assert.That(Directory.GetFiles(_directory, "*.tmp"), [Is].Empty)
        End Using
    End Function

    <TestCase("absoluteAnchor", 480)>
    <TestCase("oneCellAnchor", 480)>
    <TestCase("twoCellAnchor", 448)>
    Public Sub OpenXmlChartExport_HtmlPositionsAndClipsWorksheetAnchors(anchorKind As String, width As Integer)
        Using workbook = ChartExportWorkbook("clustered", anchorKind:=anchorKind)
            Dim options As New HtmlSheetExportOptions With {.ChartOutputMode = HtmlChartOutputMode.Embed}
            Dim html = workbook.ExportSheetToHtml("Data", options).ToString()
            Assert.That(html, Does.Contain($"position:absolute;left:64px;top:40px;width:{width}px;height:320px"))
            Assert.That(html, Does.Contain("<col style=""width:64px"">"))
            Assert.That(html, Does.Contain("<tr style=""height:20px"">"))

            options.FirstRowIndex = 3
            options.LastRowIndex = 6
            options.FirstColumnIndex = 2
            options.LastColumnIndex = 4
            html = workbook.ExportSheetToHtml("Data", options).ToString()
            Assert.That(html, Does.Contain($"position:absolute;left:-64px;top:-20px;width:{width}px;height:320px"))
            Assert.That(html, Does.Contain($"clip-path:inset(20px {width - 256}px 220px 64px)"))

            options.LastRowIndex = options.FirstRowIndex
            options.FirstColumnIndex = 0
            options.LastColumnIndex = 0
            html = workbook.ExportSheetToHtml("Data", options).ToString()
            Assert.That(html, Does.Not.Contain("data:image/svg+xml"))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_ExplicitlyRejectsUnsupportedRequests()
        Using workbook = ChartExportWorkbook("clustered")
            Dim unsupported As New ChartExportOptions With {.Format = "png"}
            Assert.That(Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportWorksheetCharts("Data", unsupported)).Message, Does.Contain("png"))
            unsupported.Format = Nothing
            unsupported.Backend = ChartRenderBackend.NativeExcel
            Assert.That(Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportChartSheet("Chart tab", unsupported)).Message, Does.Contain("NativeExcel"))
        End Using
        Using workbook = ChartExportWorkbook("bar3DChart")
            Dim options As New HtmlSheetExportOptions With {.ChartOutputMode = HtmlChartOutputMode.Files}
            Dim target = Path.Combine(_directory, "preserved.html")
            File.WriteAllText(target, "existing")
            Dim errorInfo = Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportSheetToHtml("Data", target, options))
            Assert.That(errorInfo.Message, Does.Contain("bar3DChart"))
            Assert.That(File.ReadAllText(target), [Is].EqualTo("existing"))
            Assert.That(Directory.GetDirectories(_directory, "charts-*"), [Is].Empty)
        End Using
    End Sub

    Private Shared Function ChartExportWorkbook(group As String, Optional withoutCache As Boolean = False,
                                                Optional anchorKind As String = "absoluteAnchor") As OpenXmlExcelDataOperations
        Using output As New MemoryStream()
            Using document = SpreadsheetDocument.Create(output, SpreadsheetDocumentType.Workbook)
                Dim book = document.AddWorkbookPart()
                Dim area = book.AddNewPart(Of WorksheetPart)()
                Dim tab = book.AddNewPart(Of ChartsheetPart)()
                Dim areaDrawing = area.AddNewPart(Of DrawingsPart)()
                Dim tabDrawing = tab.AddNewPart(Of DrawingsPart)()
                Dim data As New SheetData(
                    New Row(ValueCell("A1", 5)) With {.RowIndex = 1UI},
                    New Row(ValueCell("A2", -2)) With {.RowIndex = 2UI},
                    New Row(ValueCell("A3", 9)) With {.RowIndex = 3UI})
                area.Worksheet = New Worksheet(data, New Drawing() With {.Id = area.GetIdOfPart(areaDrawing)})
                tab.Chartsheet = New Chartsheet(New Drawing() With {.Id = tab.GetIdOfPart(tabDrawing)})
                book.Workbook = New Workbook(New Sheets(
                    New Sheet() With {.Name = "Data", .Id = book.GetIdOfPart(area), .SheetId = 1UI},
                    New Sheet() With {.Name = "Chart tab", .Id = book.GetIdOfPart(tab), .SheetId = 2UI}))
                AddChartFixturePart(areaDrawing, group, "4572000", "3048000", withoutCache, anchorKind)
                AddChartFixturePart(tabDrawing, group, "5486400", "3657600", withoutCache, "absoluteAnchor")
            End Using
            Return New OpenXmlExcelDataOperations(output.ToArray(), New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True})
        End Using
    End Function

    Private Shared Sub AddChartFixturePart(drawing As DrawingsPart, group As String, width As String, height As String,
                                           withoutCache As Boolean, anchorKind As String)
        Dim chart = drawing.AddNewPart(Of ChartPart)()
        Dim chartRelation = drawing.GetIdOfPart(chart)
        Dim extent = $"<xdr:ext cx='{width}' cy='{height}'/>"
        Dim start = "<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
        Dim anchor As String
        Select Case anchorKind
            Case "oneCellAnchor"
                anchor = start & extent
            Case "twoCellAnchor"
                anchor = start & "<xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>18</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
            Case Else
                anchor = "<xdr:pos x='609600' y='381000'/>" & extent
        End Select
        Dim drawingText =
            $"<xdr:wsDr xmlns:xdr='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing' xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' xmlns:c='http://schemas.openxmlformats.org/drawingml/2006/chart' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'>" &
            $"<xdr:{anchorKind}>{anchor}<xdr:graphicFrame macro=''>" &
            "<xdr:nvGraphicFramePr><xdr:cNvPr id='2' name='Chart 1'/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>" &
            $"<xdr:xfrm><a:off x='0' y='0'/><a:ext cx='{width}' cy='{height}'/></xdr:xfrm><a:graphic>" &
            $"<a:graphicData uri='http://schemas.openxmlformats.org/drawingml/2006/chart'><c:chart r:id='{chartRelation}'/></a:graphicData>" &
            $"</a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:{anchorKind}></xdr:wsDr>"
        Using input As New MemoryStream(Encoding.UTF8.GetBytes(drawingText))
            drawing.FeedData(input)
        End Using

        Dim primary As String
        Dim secondary As String = Nothing
        Dim axes = FixtureAxes(1, 2, If(group = "bar", "b", "l"), If(group = "bar", "l", "b"))
        Dim first = FixtureSeries("First", 0, {5, -2, 9}, withoutCache)
        Dim second = FixtureSeries("Second", 1, {3, -3, 20})
        Select Case group
            Case "scatter-marker", "scatter-lineMarker", "scatter-smoothMarker", "bubble-area", "bubble-w"
                Dim kindAndStyle = group.Split("-"c)
                Dim tag = kindAndStyle(0) & "Chart"
                Dim style = If(kindAndStyle(0) = "scatter", $"<c:scatterStyle val='{kindAndStyle(1)}'/>", "")
                Dim sizes = If(kindAndStyle(0) = "bubble", $"<c:bubbleSize>{NumericFixturePoints({1, 4, 9})}</c:bubbleSize>", "")
                Dim bubbleScale = If(kindAndStyle(0) = "bubble", $"<c:sizeRepresents val='{kindAndStyle(1)}'/>", "")
                Dim series = $"<c:ser><c:idx val='0'/><c:order val='0'/><c:xVal>{NumericFixturePoints({1, 2, 10})}</c:xVal>" &
                    $"<c:yVal>{NumericFixturePoints({4, 8, 5})}</c:yVal>{sizes}</c:ser>"
                primary = $"<c:{tag}>{style}{series}{bubbleScale}<c:axId val='1'/><c:axId val='2'/></c:{tag}>"
                axes = "<c:valAx><c:axId val='1'/><c:scaling><c:max val='12'/></c:scaling><c:axPos val='b'/><c:crossAx val='2'/></c:valAx>" &
                    "<c:valAx><c:axId val='2'/><c:scaling><c:max val='12'/></c:scaling><c:axPos val='l'/><c:crossAx val='1'/></c:valAx>"
            Case "pie", "doughnut"
                primary = $"<c:{group}Chart><c:varyColors val='1'/>{first}<c:dLbls><c:showPercent val='1'/></c:dLbls></c:{group}Chart>"
                axes = Nothing
            Case "doughnut-single"
                primary = $"<c:doughnutChart>{FixtureSeries("Only slice", 0, {0, 4, 0})}</c:doughnutChart>"
                axes = Nothing
            Case "line", "area"
                primary = $"<c:{group}Chart><c:grouping val='standard'/>{first}{second}<c:axId val='1'/><c:axId val='2'/></c:{group}Chart>"
            Case "bar3DChart"
                primary = "<c:bar3DChart/>"
            Case Else
                Dim grouping = If(group = "bar" OrElse group = "combo" OrElse group = "crossing", "clustered", group)
                If group = "crossing" Then
                    axes = axes.Replace("</c:valAx>", "<c:crossesAt val='10'/><c:majorUnit val='5'/></c:valAx>")
                End If
                primary = $"<c:barChart><c:barDir val='{If(group = "bar", "bar", "col")}'/><c:grouping val='{grouping}'/>{first}{second}<c:axId val='1'/><c:axId val='2'/></c:barChart>"
                If group = "combo" Then
                    secondary = $"<c:lineChart><c:grouping val='standard'/>{FixtureSeries("Secondary", 2, {60, 90, 144})}<c:axId val='3'/><c:axId val='4'/></c:lineChart>"
                    axes &= FixtureAxes(3, 4, "r", "t", 150)
                End If
        End Select
        Dim content = "<c:chartSpace xmlns:c='http://schemas.openxmlformats.org/drawingml/2006/chart' xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main'>" &
            "<c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Example &lt;chart&gt; &amp; totals</a:t></a:r></a:p></c:rich></c:tx></c:title>" &
            $"<c:plotArea>{primary}{secondary}{axes}</c:plotArea><c:legend><c:legendPos val='b'/></c:legend></c:chart></c:chartSpace>"
        Using input As New MemoryStream(Encoding.UTF8.GetBytes(content))
            chart.FeedData(input)
        End Using
    End Sub

    Private Shared Function FixtureSeries(name As String, index As Integer, values As Integer(), Optional withoutCache As Boolean = False) As String
        Dim seriesValues = If(withoutCache, "<c:numRef><c:f>Data!$A$1:$A$3</c:f></c:numRef>", NumericFixturePoints(values))
        Dim categories = "<c:strLit><c:ptCount val='3'/><c:pt idx='0'><c:v>North &amp; West</c:v></c:pt>" &
            "<c:pt idx='1'><c:v>Center</c:v></c:pt><c:pt idx='2'><c:v>South</c:v></c:pt></c:strLit>"
        Return $"<c:ser><c:idx val='{index}'/><c:order val='{index}'/><c:tx><c:v>{name}</c:v></c:tx><c:cat>{categories}</c:cat><c:val>{seriesValues}</c:val></c:ser>"
    End Function

    Private Shared Function NumericFixturePoints(values As Integer()) As String
        Dim numbers = String.Concat(values.Select(Function(value, i) $"<c:pt idx='{i}'><c:v>{value.ToString(CultureInfo.InvariantCulture)}</c:v></c:pt>"))
        Return $"<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val='{values.Length}'/>{numbers}</c:numLit>"
    End Function

    Private Shared Function FixtureAxes(categoryId As Integer, valueId As Integer, valuePosition As String, categoryPosition As String, Optional maximum As Integer = 0) As String
        Dim scale = If(maximum = 0, "<c:scaling/>", $"<c:scaling><c:max val='{maximum}'/></c:scaling>")
        Return $"<c:catAx><c:axId val='{categoryId}'/><c:scaling/><c:axPos val='{categoryPosition}'/><c:crossAx val='{valueId}'/></c:catAx>" &
               $"<c:valAx><c:axId val='{valueId}'/>{scale}<c:axPos val='{valuePosition}'/><c:majorGridlines/><c:crossAx val='{categoryId}'/></c:valAx>"
    End Function
End Class
