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
    Public Sub OpenXmlChartExport_UsesSavedAxisStrokesTicksAndBothGridLevels()
        Using workbook = ChartExportWorkbook("styled-column")
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim lines = svg.Elements(SvgNs + "line").ToArray()
            Dim axis = lines.Single(Function(line) CStr(line.Attribute("stroke")) = "#884422" AndAlso line.Attribute("stroke-dasharray") IsNot Nothing)
            Assert.That(CStr(axis.Attribute("stroke-width")), [Is].EqualTo("2"))
            Assert.That(CStr(axis.Attribute("stroke-dasharray")), [Is].EqualTo("6 4"))
            Dim marks = lines.Where(Function(line) CStr(line.Attribute("stroke")) = "#884422" AndAlso line.Attribute("stroke-dasharray") Is Nothing).ToArray()
            Assert.That(marks, Has.Length.EqualTo(13))
            Assert.That(marks.Count(Function(line) System.Math.Abs(System.Math.Abs(CDbl(line.Attribute("x2")) - CDbl(line.Attribute("x1"))) - 8) < 0.001), [Is].EqualTo(4))
            Assert.That(lines.Count(Function(line) CStr(line.Attribute("stroke")) = "#778899"), [Is].EqualTo(9))
            Assert.That(lines.Count(Function(line) CStr(line.Attribute("stroke")) = "#112233"), [Is].EqualTo(4))
        End Using
    End Sub

    <TestCase("styled-column")>
    <TestCase("styled-radar")>
    <TestCase("styled-spatial")>
    Public Sub OpenXmlChartExport_PreservesLabelFontsAndGridlineStroke(kind As String)
        Using workbook = ChartExportWorkbook(kind)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim label = svg.Descendants(SvgNs + "text").First(Function(item) item.Value = "12")
            Assert.That(CStr(label.Attribute("font-family")), Does.StartWith("Arial,"))
            Assert.That(CStr(label.Attribute("font-weight")), [Is].EqualTo("bold"))
            Dim legend = svg.Descendants(SvgNs + "text").Single(Function(item) item.Value = "First")
            Assert.That(CStr(legend.Attribute("font-family")), Does.StartWith("Courier New,"))
            Assert.That(CStr(legend.Attribute("font-style")), [Is].EqualTo("italic"))
            Assert.That(CStr(legend.Attribute("font-size")), [Is].EqualTo("20"))
            Assert.That(svg.Descendants().Any(Function(item) CStr(item.Attribute("stroke")) = "#778899" AndAlso
                CStr(item.Attribute("stroke-width")) = "1.5" AndAlso CStr(item.Attribute("stroke-dasharray")) = "4.5 3"), [Is].True)
        End Using
    End Sub

    <TestCase("builtInUnit", "millions")>
    <TestCase("custUnit", "1000000")>
    Public Sub OpenXmlChartExport_ScalesAxisLabelsAndPreservesTheSeriesFormat(unitElement As String, unitValue As String)
        Using workbook = ChartExportWorkbook("styled-units-" & unitElement & "-" & unitValue)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim labels = svg.Descendants(SvgNs + "text").ToArray()
            Dim title = labels.Single(Function(item) item.Value = "Amount")
            Assert.That(CStr(title.Attribute("font-family")), Does.StartWith("Times New Roman,"))
            Assert.That(CStr(title.Attribute("font-weight")), [Is].EqualTo("bold"))
            Assert.That(CStr(title.Attribute("font-size")), [Is].EqualTo("16"))
            Assert.That(labels.Select(Function(item) item.Value), Does.Contain("4.0").And.Contain("1,250,000"))
            Assert.That(svg.Elements(SvgNs + "line").Count(Function(item) CStr(item.Attribute("stroke")) = "#868686"), [Is].EqualTo(5))
        End Using
    End Sub

    <TestCase("default-frame-theme", "#FFFFFF")>
    <TestCase("explicit-frame-theme", "#C7EDCC")>
    Public Sub OpenXmlChartExport_UsesWhiteForAnImplicitChartFrame(kind As String, expectedFill As String)
        Using workbook = ChartExportWorkbook(kind)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Assert.That(CStr(svg.Element(SvgNs + "rect").Attribute("fill")), [Is].EqualTo(expectedFill))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_RendersDarkBubbleStyleAndScalesTheMaximumDiameter()
        Using workbook = ChartExportWorkbook("bubble-dark")
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Assert.That(svg.Elements(SvgNs + "rect").Take(2).Select(Function(item) CStr(item.Attribute("fill"))),
                        [Is].EqualTo({"#000000", "#3F3F3F"}))
            Dim plot = svg.Elements(SvgNs + "g").Single(Function(item) item.Attribute("clip-path") IsNot Nothing)
            Dim bubbles = plot.Elements(SvgNs + "circle").ToArray()
            Assert.That(bubbles, Has.Length.EqualTo(3))
            Assert.That(bubbles.Select(Function(item) CStr(item.Attribute("fill"))).Distinct(),
                        [Is].EqualTo({"url(#chart-bubble-1)"}))
            Assert.That(bubbles.Max(Function(item) CDbl(item.Attribute("r"))), [Is].EqualTo(320.0 / 9).Within(0.01))
            Assert.That(plot.Elements(SvgNs + "ellipse").Count(), [Is].EqualTo(3))
            Dim gradient = svg.Descendants(SvgNs + "linearGradient").Single()
            Assert.That(CStr(gradient.Attribute("color-interpolation")), [Is].EqualTo("sRGB"))
            Assert.That(gradient.Elements(SvgNs + "stop").Select(Function(item) CStr(item.Attribute("stop-color"))).Distinct().Count(),
                        [Is].GreaterThan(2))
        End Using
    End Sub

    <TestCase(1, "#FFFFFF", "none", "#616161")>
    <TestCase(4, "#FFFFFF", "none", "#C0504D")>
    <TestCase(18, "#FFFFFF", "none", "url(#chart-preset-bar-1)")>
    <TestCase(34, "#FFFFFF", "#E7E7E7", "#4F81BD")>
    <TestCase(42, "#000000", "#3F3F3F", "url(#chart-preset-bar-1)")>
    Public Sub OpenXmlChartExport_AppliesClassicPresetPaint(style As Integer, frame As String, plot As String, point As String)
        Using workbook = ChartExportWorkbook("preset-" & style.ToString(CultureInfo.InvariantCulture))
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Assert.That(svg.Elements(SvgNs + "rect").Take(2).Select(Function(item) CStr(item.Attribute("fill"))),
                        [Is].EqualTo({frame, plot}))
            Dim marks = svg.Elements(SvgNs + "g").Single(Function(item) item.Attribute("clip-path") IsNot Nothing)
            Assert.That(marks.Elements(SvgNs + "rect").Select(Function(item) CStr(item.Attribute("fill"))).Distinct(), [Is].EqualTo({point}))
        End Using
    End Sub

    <TestCase("scatter")>
    <TestCase("bubble")>
    Public Sub OpenXmlChartExport_OverlaysNumericGroupsOnCategoryCharts(kind As String)
        Using workbook = ChartExportWorkbook("column-" & kind)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim groups = svg.Elements(SvgNs + "g").Where(Function(item) item.Attribute("clip-path") IsNot Nothing).ToArray()
            Assert.That(groups, Has.Length.EqualTo(2))
            Assert.That(groups(0).Elements(SvgNs + "rect").Count(), [Is].EqualTo(3))
            Assert.That(groups(1).Elements(SvgNs + "circle").Count(), [Is].EqualTo(4))
            Assert.That(svg.Descendants(SvgNs + "clipPath").Count(), [Is].EqualTo(1))
            Assert.That(svg.Elements(SvgNs + "text").Select(Function(item) item.Value), Does.Contain("100"))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_AlignsSequentialScatterPointsWithColumnsWhenTheHorizontalAxisIsHidden()
        Using workbook = ChartExportWorkbook("column-scatter-category-centres")
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim groups = svg.Elements(SvgNs + "g").Where(Function(item) item.Attribute("clip-path") IsNot Nothing).ToArray()
            Dim centres = groups(0).Elements(SvgNs + "rect").Select(
                Function(item) CDbl(item.Attribute("x")) + CDbl(item.Attribute("width")) / 2)
            Dim numeric = groups(1).Elements(SvgNs + "circle").Select(Function(item) CDbl(item.Attribute("cx")))
            Assert.That(numeric, [Is].EqualTo(centres).Within(0.002))
            Dim plot = svg.Elements(SvgNs + "rect").ElementAt(1)
            Dim lastLabel = svg.Elements(SvgNs + "text").Single(Function(item) item.Value = "100")
            Assert.That(CDbl(lastLabel.Attribute("x")), [Is].GreaterThan(CDbl(plot.Attribute("x")) + CDbl(plot.Attribute("width"))))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_UsesAxisTitleAndLegendLayout()
        Using workbook = ChartExportWorkbook("manual-axis-annotations"),
              overlay = ChartExportWorkbook("manual-axis-overlay")
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim overlaySvg = XElement.Parse(Encoding.UTF8.GetString(overlay.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim labels = svg.Descendants(SvgNs + "text")
            Dim horizontal = labels.Single(Function(item) item.Value = "Category caption")
            Assert.That(CDbl(horizontal.Attribute("x")), [Is].EqualTo(195.333).Within(0.01))
            Assert.That(CDbl(horizontal.Attribute("y")), [Is].EqualTo(268).Within(0.01))
            Dim vertical = labels.Single(Function(item) item.Value = "Value caption")
            Assert.That(CDbl(vertical.Attribute("x")), [Is].EqualTo(32.533).Within(0.01))
            Assert.That(CDbl(vertical.Attribute("y")), [Is].EqualTo(51.333).Within(0.01))
            Assert.That(CStr(vertical.Attribute("transform")), Does.StartWith("rotate(-90 "))
            Assert.That(CStr(vertical.Attribute("text-anchor")), [Is].EqualTo("end"))
            Dim plotLeft = CDbl(svg.Elements(SvgNs + "rect").ElementAt(1).Attribute("x"))
            Dim overlayPlotLeft = CDbl(overlaySvg.Elements(SvgNs + "rect").ElementAt(1).Attribute("x"))
            Assert.That(plotLeft - overlayPlotLeft, [Is].GreaterThan(20))
            Dim box = svg.Elements(SvgNs + "rect").Single(Function(item) CStr(item.Attribute("stroke")) = "#123456")
            Assert.That(CDbl(box.Attribute("x")), [Is].EqualTo(258.667).Within(0.01))
            Assert.That(CDbl(box.Attribute("width")), [Is].EqualTo(144).Within(0.01))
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

    <TestCase("auto-scale-line")>
    <TestCase("auto-scale-column")>
    <TestCase("auto-scale-bar")>
    <TestCase("auto-scale-scatter")>
    Public Sub OpenXmlChartExport_AdaptsAutomaticValueTicksToPlotSize(kind As String)
        Dim widths = {320, 480, 720}
        Dim heights = {213, 320, 480}
        For index = 0 To widths.Length - 1
            Using workbook = ChartExportWorkbook(kind, widthPixels:=widths(index), heightPixels:=heights(index))
                Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
                Dim alignment = If(kind = "auto-scale-bar", "middle", "end")
                Dim ticks = svg.Elements(SvgNs + "text").Where(Function(node) CStr(node.Attribute("text-anchor")) = alignment AndAlso
                    Integer.TryParse(node.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, Nothing)).
                    Select(Function(node) Integer.Parse(node.Value, CultureInfo.InvariantCulture)).ToArray()
                Assert.That(ticks, [Is].EqualTo(If(index = 0, {0, 5, 10, 15}, {0, 2, 4, 6, 8, 10, 12, 14})))
            End Using
        Next
    End Sub

    <TestCase("trend-label-scatter", 14, 2, 16)>
    <TestCase("trend-label-scatter-forecast", 20, 5, 20)>
    Public Sub OpenXmlChartExport_ReservesHeadroomForScatterDataAndForecasts(kind As String, maximumX As Integer, majorX As Integer, maximumY As Integer)
        Using workbook = ChartExportWorkbook(kind)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim numeric = svg.Elements(SvgNs + "text").Where(Function(node)
                Return Integer.TryParse(node.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, Nothing)
            End Function).ToArray()
            Dim xLabels = numeric.Where(Function(node) CStr(node.Attribute("text-anchor")) = "middle").Select(Function(node) node.Value)
            Dim yLabels = numeric.Where(Function(node) CStr(node.Attribute("text-anchor")) = "end").Select(Function(node) node.Value)
            Assert.That(xLabels, [Is].EqualTo(Enumerable.Range(0, maximumX \ majorX + 1).Select(Function(index) (index * majorX).ToString(CultureInfo.InvariantCulture))))
            Assert.That(yLabels, [Is].EqualTo(Enumerable.Range(0, maximumY \ 2 + 1).Select(Function(index) (index * 2).ToString(CultureInfo.InvariantCulture))))
        End Using
    End Sub

    <TestCase("auto-fit-column-tight", "9,9.5,10,10.5,11,11.5,12,12.5")>
    <TestCase("auto-fit-scatter-tight", "9.5,10,10.5,11,11.5,12,12.5")>
    <TestCase("auto-fit-line-negative", "-12.5,-12,-11.5,-11,-10.5,-10,-9.5,-9")>
    <TestCase("auto-fit-column-broad", "0,5,10,15,20,25,30,35,40,45")>
    <TestCase("auto-fit-column-mixed", "-6,-4,-2,0,2,4,6,8,10,12")>
    <TestCase("auto-fit-column-decimal", "99.85,99.9,99.95,100,100.05,100.1,100.15,100.2,100.25,100.3,100.35")>
    Public Sub OpenXmlChartExport_FitsAutomaticLinearBoundsToTheData(kind As String, expected As String)
        Using workbook = ChartExportWorkbook(kind)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim ticks = svg.Elements(SvgNs + "text").Where(Function(node) CStr(node.Attribute("text-anchor")) = "end").Select(Function(node) node.Value)
            Assert.That(ticks, [Is].EqualTo(expected.Split(","c)))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_MovesBestFitLabelsOutsideNarrowPieSlices()
        Using workbook = ChartExportWorkbook("pie-best-fit")
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim labels = svg.Descendants(SvgNs + "text").ToArray()
            Dim large = labels.Single(Function(item) item.Value = "90")
            Dim small = labels.Single(Function(item) item.Value = "2")
            Assert.That(CStr(large.Attribute("text-anchor")), [Is].EqualTo("middle"))
            Assert.That(CStr(small.Attribute("text-anchor")), [Is].EqualTo("end"))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_KeepsCrowdedPieLabelsInSeparateRows()
        Using workbook = ChartExportWorkbook("pie-crowded-labels")
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim labels = svg.Elements(SvgNs + "text").Where(Function(item) CStr(item.Attribute("text-anchor")) = "end").
                OrderBy(Function(item) CDbl(item.Attribute("y"))).ToArray()
            Assert.That(labels, Has.Length.EqualTo(6))
            Assert.That(labels.Any(Function(item) item.Elements(SvgNs + "tspan").Count() >= 2), [Is].True)
            Assert.That(labels.Select(Function(item) CStr(item.Attribute("x"))).Distinct().Count(), [Is].EqualTo(1))
            For index = 1 To labels.Length - 1
                Dim previous = labels(index - 1)
                Dim lines = System.Math.Max(1, previous.Elements(SvgNs + "tspan").Count())
                Dim expectedStep = CDbl(previous.Attribute("font-size")) * lines * 1.16
                Assert.That(CDbl(labels(index).Attribute("y")) - CDbl(previous.Attribute("y")), [Is].GreaterThan(expectedStep))
            Next
            Assert.That(svg.Elements(SvgNs + "path").Count(Function(item) CStr(item.Attribute("stroke")) = "#808080"), [Is].EqualTo(6))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_PerspectiveColumnsNarrowAsTheCameraTurns()
        Using front = ChartExportWorkbook("perspective-column-0"), oblique = ChartExportWorkbook("perspective-column-60")
            Dim span = Function(book As OpenXmlExcelDataOperations)
                           Dim svg = XElement.Parse(Encoding.UTF8.GetString(book.ExportWorksheetCharts("Data").Single().ToArray()))
                           Dim coordinates = svg.Elements(SvgNs + "path").
                               SelectMany(Function(face) Regex.Matches(CStr(face.Attribute("d")), "[ML]([-0-9.]+) ").Cast(Of Match)()).
                               Select(Function(point) Double.Parse(point.Groups(1).Value, CultureInfo.InvariantCulture)).ToArray()
                           Return coordinates.Max() - coordinates.Min()
                       End Function
            Assert.That(span(oblique), [Is].LessThan(span(front) * 0.65))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_UsesAnExplicitValueAxisCrossing()
        Using workbook = ChartExportWorkbook("crossing")
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim horizontal = svg.Elements(SvgNs + "line").Where(Function(line) CStr(line.Attribute("y1")) = CStr(line.Attribute("y2"))).ToArray()
            Dim categoryAxis = horizontal.Single(Function(line) CStr(line.Attribute("stroke")) = "#BFBFBF")
            Dim grid = horizontal.Where(Function(line) line IsNot categoryAxis).ToArray()
            Assert.That(grid, Has.Length.GreaterThan(3))
            Assert.That(CDbl(categoryAxis.Attribute("y1")), [Is].EqualTo(CDbl(grid(3).Attribute("y1"))).Within(0.01))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_FormatsZeroOnAScientificAxis()
        Using workbook = ChartExportWorkbook("scatter-scientific")
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim labels = svg.Elements(SvgNs + "text").Select(Function(node) node.Value)
            Assert.That(labels, Does.Contain("0.00E+00"))
            Assert.That(labels, Does.Contain("1.20E+01"))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_AxisCoordinatesRespectDateGapsAndLogarithms()
        For Each kind In {"dated-line", "log-line"}
            Using workbook = ChartExportWorkbook(kind)
                Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
                Dim marks = svg.Descendants(SvgNs + "g").Single(Function(node) node.Attribute("clip-path") IsNot Nothing).Elements(SvgNs + "circle").ToArray()
                Assert.That(marks.Length, [Is].EqualTo(3))
                If kind = "dated-line" Then
                    Dim x = marks.Select(Function(mark) CDbl(mark.Attribute("cx"))).ToArray()
                    Assert.That((x(2) - x(1)) / (x(1) - x(0)), [Is].EqualTo(8).Within(0.01))
                    Assert.That(svg.Elements(SvgNs + "text").Select(Function(label) label.Value), Does.Contain("2024-01-01"))
                Else
                    Dim y = marks.Select(Function(mark) CDbl(mark.Attribute("cy"))).ToArray()
                    Assert.That(y(0) - y(1), [Is].EqualTo(y(1) - y(2)).Within(0.002))
                    Assert.That(svg.Elements(SvgNs + "text").Select(Function(label) label.Value), Does.Contain("100"))
                End If
            End Using
        Next
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_DateAxisPreservesSparseCategoryIndices()
        Using workbook = ChartExportWorkbook("dated-line-sparse")
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim plot = svg.Descendants(SvgNs + "g").Single(Function(node) node.Attribute("clip-path") IsNot Nothing)
            Dim markers = plot.Elements(SvgNs + "circle").ToArray()
            Assert.That(markers, Has.Length.EqualTo(3))
            Dim x = markers.Select(Function(marker) CDbl(marker.Attribute("cx"))).ToArray()
            Assert.That((x(2) - x(1)) / (x(1) - x(0)), [Is].EqualTo(8).Within(0.01))
            Dim ticks = svg.Elements(SvgNs + "text").Where(Function(node) CStr(node.Attribute("text-anchor")) = "end").
                Select(Function(node) Double.Parse(node.Value, CultureInfo.InvariantCulture))
            Assert.That(ticks.Max(), [Is].LessThan(10))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_BrokenMultilevelCategoryReferenceKeepsCachedBars()
        Using workbook = ChartExportWorkbook("broken-multilevel")
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim plot = svg.Descendants(SvgNs + "g").Single(Function(node) node.Attribute("clip-path") IsNot Nothing)
            Assert.That(plot.Elements(SvgNs + "rect").Count(), [Is].EqualTo(3))
            Dim labels = svg.Elements(SvgNs + "text").Where(Function(node) CStr(node.Attribute("text-anchor")) = "middle").
                Select(Function(node) node.Value)
            Assert.That(labels, Does.Not.Contain("1").And.Not.Contain("2").And.Not.Contain("3"))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_EmptyLineChartSheetRetainsItsFrame()
        Using workbook = ChartExportWorkbook("empty-line")
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportChartSheet("Chart tab").ToArray()))
            Assert.That(svg.Elements(SvgNs + "text").Select(Function(node) node.Value), Does.Contain("Example <chart> & totals"))
            Dim plot = svg.Descendants(SvgNs + "g").Single(Function(node) node.Attribute("clip-path") IsNot Nothing)
            Assert.That(plot.Elements(), [Is].Empty)
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_OverlaysScatterOnDoughnutUsingHiddenAxes()
        Using workbook = ChartExportWorkbook("doughnut-scatter")
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Assert.That(svg.Elements(SvgNs + "path").Count(), [Is].EqualTo(3))
            Dim clip = svg.Descendants(SvgNs + "clipPath").Single().Element(SvgNs + "rect")
            Dim plot = svg.Descendants(SvgNs + "g").Single(Function(node) node.Attribute("clip-path") IsNot Nothing)
            Dim markers = plot.Elements(SvgNs + "circle").ToArray()
            Assert.That(markers, Has.Length.EqualTo(2))
            Dim relativeX = markers.Select(Function(marker) (CDbl(marker.Attribute("cx")) - CDbl(clip.Attribute("x"))) / CDbl(clip.Attribute("width"))).ToArray()
            Assert.That(relativeX, [Is].EqualTo({0.2, 0.8}).Within(0.001))
        End Using
    End Sub

    <TestCase("column-3d", 12)>
    <TestCase("cylinder-3d", 36)>
    <TestCase("pyramid-3d", 10)>
    <TestCase("bar-3d", 12)>
    <TestCase("line-3d", 2)>
    <TestCase("area-3d", 6)>
    <TestCase("pie-3d", 4)>
    <TestCase("surface-3d", 2)>
    <TestCase("surface-top", 4)>
    Public Sub OpenXmlChartExport_ProjectsSpatialFaces(kind As String, minimumFaces As Integer)
        Using workbook = ChartExportWorkbook(kind)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim faces = svg.Descendants(SvgNs + "path").ToArray()
            Assert.That(faces.Length, [Is].GreaterThanOrEqualTo(minimumFaces))
            Assert.That(faces.All(Function(face) Not CStr(face.Attribute("d")).Contains("NaN") AndAlso Not CStr(face.Attribute("d")).Contains("Infinity")), [Is].True)
            Assert.That(faces.Select(Function(face) CStr(face.Attribute("d"))).Distinct().Count(), [Is].GreaterThanOrEqualTo(minimumFaces))
            If kind = "surface-top" Then Assert.That(faces.Select(Function(face) CStr(face.Attribute("fill"))).Distinct().Count(), [Is].GreaterThan(1))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_SpatialLineCentersCategoriesBetweenTicks()
        Using atEnd = ChartExportWorkbook("line-3d"), centered = ChartExportWorkbook("line-3d-between")
            Dim endSvg = XElement.Parse(Encoding.UTF8.GetString(atEnd.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim centeredSvg = XElement.Parse(Encoding.UTF8.GetString(centered.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim getCategoryX As Func(Of XElement, String, Double) =
                Function(svg, name) CDbl(svg.Elements(SvgNs + "text").Single(Function(label) label.Value = name).Attribute("x"))
            Assert.That(getCategoryX(centeredSvg, "North & West"), [Is].GreaterThan(getCategoryX(endSvg, "North & West")))
            Assert.That(getCategoryX(centeredSvg, "South"), [Is].LessThan(getCategoryX(endSvg, "South")))
        End Using
    End Sub

    <TestCase("surface-banded")>
    <TestCase("contour-banded")>
    Public Sub OpenXmlChartExport_SurfaceUsesValueAxisBandsAndBandFormats(kind As String)
        Using workbook = ChartExportWorkbook(kind)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim labels = svg.Elements(SvgNs + "text").Select(Function(node) node.Value).ToArray()
            Dim bandLabels = labels.Where(Function(label) label = "0-10" OrElse label = "10-20" OrElse label = "20-30")
            Assert.That(bandLabels, [Is].EqualTo({"20-30", "10-20", "0-10"}))
            Dim meshes = svg.Elements(SvgNs + "path").Where(Function(node) CStr(node.Attribute("fill")) = "#E01987")
            Assert.That(meshes.Count(), [Is].GreaterThan(1))
            Assert.That(svg.Elements(SvgNs + "rect").Count(Function(node) CStr(node.Attribute("fill")) = "#E01987"), [Is].EqualTo(1))
        End Using
    End Sub

    <TestCase("radar-standard", 0, 0)>
    <TestCase("radar-marker", 6, 0)>
    <TestCase("radar-filled", 0, 2)>
    <TestCase("stock-hlc", 0, 0)>
    <TestCase("stock-ohlc", 0, 3)>
    <TestCase("split-pie", 0, 4)>
    <TestCase("split-bar", 0, 2)>
    Public Sub OpenXmlChartExport_RendersSpecializedClassicCharts(kind As String, markers As Integer, filledMarks As Integer)
        Using workbook = ChartExportWorkbook(kind)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim plot = If(svg.Descendants(SvgNs + "g").FirstOrDefault(Function(node) node.Attribute("clip-path") IsNot Nothing), svg)
            If kind.StartsWith("radar", StringComparison.Ordinal) Then
                Assert.That(plot.Elements(SvgNs + "path").Count(), [Is].GreaterThanOrEqualTo(3))
                Assert.That(plot.Elements(SvgNs + "path").Count(Function(node) CStr(node.Attribute("fill")) <> "none"), [Is].EqualTo(filledMarks + markers))
            ElseIf kind.StartsWith("stock", StringComparison.Ordinal) Then
                Assert.That(plot.Elements(SvgNs + "line").Count(), [Is].GreaterThanOrEqualTo(3))
                Assert.That(plot.Elements(SvgNs + "rect").Count(), [Is].EqualTo(filledMarks))
            ElseIf kind = "split-pie" Then
                Assert.That(plot.Elements(SvgNs + "path").Count(), [Is].EqualTo(filledMarks))
            Else
                Assert.That(plot.Elements(SvgNs + "path").Count(), [Is].EqualTo(2))
                Assert.That(plot.Elements(SvgNs + "rect").Count(Function(node) CStr(node.Attribute("stroke")) = "#FFFFFF"), [Is].EqualTo(filledMarks))
            End If
        End Using
    End Sub

    <TestCase("linear")>
    <TestCase("log")>
    <TestCase("exp")>
    <TestCase("poly")>
    <TestCase("power")>
    <TestCase("movingAvg")>
    Public Sub OpenXmlChartExport_DrawsTrendlinesAndErrorBars(kind As String)
        Using workbook = ChartExportWorkbook("annotation-" & kind)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim plot = svg.Descendants(SvgNs + "g").Single(Function(node) node.Attribute("clip-path") IsNot Nothing)
            Dim trend = plot.Elements(SvgNs + "path").Single(Function(node) CStr(node.Attribute("stroke")) = "#514080")
            Dim trendPath = CStr(trend.Attribute("d"))
            Assert.That(trendPath, Does.StartWith("M").And.Contain("L"))
            Assert.That(trendPath, Does.Not.Contain("NaN").And.Not.Contain("Infinity"))
            Dim errors = plot.Elements(SvgNs + "line").Where(Function(node) CStr(node.Attribute("stroke")) = "#991100").ToArray()
            Assert.That(errors.Length, [Is].EqualTo(9))
            Assert.That(errors.Count(Function(node) CStr(node.Attribute("x1")) = CStr(node.Attribute("x2"))), [Is].EqualTo(3))
        End Using
    End Sub

    <TestCase("auto-title", "First", 50.8)>
    <TestCase("auto-title-deleted", Nothing, 10.0)>
    <TestCase("auto-title-absent", Nothing, 10.0)>
    <TestCase("auto-title-unnamed", Nothing, 10.0)>
    <TestCase("auto-title-multiple", Nothing, 10.0)>
    <TestCase("auto-title-empty-element", "First", 10.0)>
    <TestCase("auto-title-overlay", "First", 10.0)>
    Public Sub OpenXmlChartExport_ReservesSpaceForExcelAutomaticTitles(kind As String, title As String, top As Double)
        Using workbook = ChartExportWorkbook(kind)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim topEdge = CDbl(svg.Descendants(SvgNs + "clipPath").Single().Element(SvgNs + "rect").Attribute("y"))
            Assert.That(topEdge, [Is].EqualTo(top).Within(0.001))
            Dim firstLabel = svg.Elements(SvgNs + "text").FirstOrDefault(Function(label) CStr(label.Attribute("font-size")) = "24")
            Assert.That(firstLabel?.Value, [Is].EqualTo(title))
        End Using
    End Sub

    <TestCase("linear", "y = 2.0571x + 0.8000", "R² = 0.9257")>
    <TestCase("log", "y = 5.5116ln(x) + 1.9563", "R² = 0.8337")>
    <TestCase("poly", "y = 0.1071x² + 1.3071x + 1.8", "R² = 0.9311")>
    <TestCase("exp", "y = 2.6063e^(0.2857x)", "R² = 0.912")>
    <TestCase("power", "y = 2.9261x^(0.8063)", "R² = 0.9169")>
    <TestCase("fixed", "y = 2.2418x", "R² = 0.9856")>
    <TestCase("scatter", "y = 0.9248x + 2.2972", "R² = 0.971")>
    Public Sub OpenXmlChartExport_RendersTrendlineEquationAndRSquared(kind As String, equation As String, fit As String)
        Using workbook = ChartExportWorkbook("trend-label-" & kind)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim label = svg.Elements(SvgNs + "text").Single(Function(node) node.Value.StartsWith("y = ", StringComparison.Ordinal))
            Assert.That(label.Elements(SvgNs + "tspan").Select(Function(node) node.Value), [Is].EqualTo({equation, fit}))
            If kind = "linear" Then
                Assert.That(CDbl(label.Attribute("x")), [Is].EqualTo(144.267).Within(0.001))
                Assert.That(CDbl(label.Attribute("y")), [Is].EqualTo(77.6).Within(0.001))
            End If
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_RendersSavedTitleStyleAndTitleAndLegendPositions()
        Using workbook = ChartExportWorkbook("manual-title-and-legend")
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim title = svg.Elements(SvgNs + "text").Single(Function(item) item.Value = "Placed title")
            Assert.That(CStr(title.Attribute("fill")), [Is].EqualTo("#FF0000"))
            Assert.That(CDbl(title.Attribute("font-size")), [Is].EqualTo(21.333).Within(0.001))
            Assert.That(title.Attribute("font-weight"), [Is].Null)
            Assert.That(CStr(title.Attribute("font-style")), [Is].EqualTo("italic"))
            Assert.That(CStr(title.Attribute("font-family")), Does.StartWith("Arial, "))
            Assert.That(CDbl(title.Attribute("x")), [Is].EqualTo(126.4).Within(0.001))
            Assert.That(CDbl(title.Attribute("y")), [Is].EqualTo(81.493).Within(0.001))

            Dim legend = svg.Elements(SvgNs + "text").Single(Function(item) item.Value = "First")
            Assert.That(CDbl(legend.Attribute("x")), [Is].EqualTo(395).Within(0.002))
            Assert.That(CDbl(legend.Attribute("y")), [Is].EqualTo(198.4).Within(0.002))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_DefaultExcelStyleUsesBoldChartTitle()
        Using workbook = ChartExportWorkbook("styled-automatic-title")
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim title = svg.Elements(SvgNs + "text").Single(Function(item) item.Value = "First" AndAlso CStr(item.Attribute("font-size")) = "24")
            Assert.That(CStr(title.Attribute("font-weight")), [Is].EqualTo("bold"))
            Assert.That(CStr(title.Attribute("fill")), [Is].EqualTo("#000000"))
        End Using
    End Sub

    <TestCase("pie-data-label", 51.667, 202.267, True)>
    <TestCase("line-data-label", 50.917, 200.967, False)>
    <TestCase("scatter-data-label", 50.917, 200.967, False)>
    Public Sub OpenXmlChartExport_UsesSavedDataLabelPositionAndPieLeader(kind As String, x As Double, y As Double, hasLeader As Boolean)
        Using workbook = ChartExportWorkbook(kind)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim label = svg.Elements(SvgNs + "text").Single(Function(item) item.Value = "Pinned")
            Assert.That(CDbl(label.Attribute("x")), [Is].EqualTo(x).Within(0.001))
            Assert.That(CDbl(label.Attribute("y")), [Is].EqualTo(y).Within(0.001))
            Assert.That(CStr(label.Attribute("text-anchor")), [Is].EqualTo("start"))
            Dim leaders = svg.Elements(SvgNs + "path").Where(Function(path) CStr(path.Attribute("stroke")) = "#286496")
            Assert.That(leaders.Count(), [Is].EqualTo(If(hasLeader, 1, 0)))
        End Using
    End Sub

    <TestCase("scatter-picture", True)>
    <TestCase("scatter-linked-picture", False)>
    Public Sub OpenXmlChartExport_UsesOnlyEmbeddedPictureMarkers(kind As String, embedded As Boolean)
        Using workbook = ChartExportWorkbook(kind)
            Dim result = workbook.ExportWorksheetCharts("Data").Single()
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(result.ToArray()))
            Dim xlink As XNamespace = "http://www.w3.org/1999/xlink"
            If embedded Then
                Dim picture = svg.Descendants(SvgNs + "image").Single()
                Assert.That(CStr(picture.Attribute(xlink + "href")), Does.StartWith("data:image/png;base64,"))
                Assert.That(svg.Descendants(SvgNs + "use").Select(Function(node) CStr(node.Attribute(xlink + "href"))),
                            [Is].EqualTo(Enumerable.Repeat("#" & CStr(picture.Attribute("id")), 3)))
                Dim options As New ChartExportOptions With {.Format = "png", .RasterEncoder = New SkiaChartRasterEncoder()}
                Using stream = workbook.ExportWorksheetCharts("Data", options).Single().OpenRead(), bitmap = SkiaSharp.SKBitmap.Decode(stream)
                    Assert.That(bitmap.Pixels.Count(Function(pixel) pixel.Red > 180 AndAlso pixel.Green < 65 AndAlso pixel.Blue > 80 AndAlso pixel.Blue < 185),
                                [Is].GreaterThan(50))
                End Using
            Else
                Assert.That(svg.Descendants(SvgNs + "image"), [Is].Empty)
                Assert.That(svg.Descendants(SvgNs + "circle").Count(), [Is].EqualTo(3))
            End If
        End Using
    End Sub

    <TestCase("manual-inner-lengths")>
    <TestCase("manual-inner-edges")>
    Public Sub OpenXmlChartExport_ManualInnerPlotAcceptsLengthsAndEndEdges(kind As String)
        Dim plot = ReadChartFixturePlot(kind)
        Assert.That(plot.X, [Is].EqualTo(90.667).Within(0.002))
        Assert.That(plot.Y, [Is].EqualTo(74.667).Within(0.002))
        Assert.That(plot.Width, [Is].EqualTo(240).Within(0.002))
        Assert.That(plot.Height, [Is].EqualTo(144).Within(0.002))
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_ManualPlotUsesRelativeOffsetsAndReservesOuterAxisLabels()
        Dim inner = ReadChartFixturePlot("manual-inner-lengths")
        Dim outer = ReadChartFixturePlot("manual-outer-lengths")
        Assert.That(ReadChartFixturePlot("manual-outer-default"), [Is].EqualTo(outer))
        Assert.That(outer.X, [Is].GreaterThan(inner.X))
        Assert.That(outer.Y, [Is].GreaterThan(inner.Y))
        Assert.That(outer.Width, [Is].LessThan(inner.Width))
        Assert.That(outer.Height, [Is].LessThan(inner.Height))

        Dim centered = ReadChartFixturePlot("manual-centered")
        Dim offset = ReadChartFixturePlot("manual-offset")
        Assert.That(offset.X - centered.X, [Is].EqualTo(24).Within(0.002))
        Assert.That(offset.Y - centered.Y, [Is].EqualTo(-9.6).Within(0.002))
        Assert.That(offset.Width, [Is].EqualTo(inner.Width))
        Assert.That(offset.Height, [Is].EqualTo(inner.Height))
        Assert.That(ReadChartFixturePlot("manual-invalid"), [Is].EqualTo(ReadChartFixturePlot("clustered")))
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_UsesSavedGridlineStyleAndKeepsManualBarLabelsVisible()
        Using workbook = ChartExportWorkbook("manual-bar-grid")
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim grid = svg.Elements(SvgNs + "line").Where(Function(line) CStr(line.Attribute("stroke")) = "#D9D9D9").ToArray()
            Assert.That(grid, Has.Length.EqualTo(7))
            Assert.That(grid.All(Function(line) CStr(line.Attribute("x1")) = CStr(line.Attribute("x2")) AndAlso
                CStr(line.Attribute("stroke-width")) = "1" AndAlso CStr(line.Attribute("stroke-dasharray")) = "1 2" AndAlso
                CStr(line.Attribute("stroke-linecap")) = "square"), [Is].True)
            Dim firstTick = svg.Elements(SvgNs + "text").Single(Function(text) text.Value = "0%")
            Assert.That(CStr(firstTick.Attribute("font-size")), [Is].EqualTo("13.333"))
            Assert.That(CStr(firstTick.Attribute("fill")), [Is].EqualTo("#000000"))
            Assert.That(CDbl(firstTick.Attribute("x")), [Is].EqualTo(16.667).Within(0.002))
            Dim plot = svg.Descendants(SvgNs + "clipPath").Single().Element(SvgNs + "rect")
            Assert.That(CDbl(plot.Attribute("width")), [Is].EqualTo(360.0))
        End Using
    End Sub

    Private Shared Function ReadChartFixturePlot(kind As String) As (X As Double, Y As Double, Width As Double, Height As Double)
        Using workbook = ChartExportWorkbook(kind)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim plot = svg.Descendants(SvgNs + "clipPath").Single().Element(SvgNs + "rect")
            Return (CDbl(plot.Attribute("x")), CDbl(plot.Attribute("y")), CDbl(plot.Attribute("width")), CDbl(plot.Attribute("height")))
        End Using
    End Function

    <Test>
    Public Sub OpenXmlChartExport_ResolvesLinearGradientColorsAndOpacity()
        Using workbook = ChartExportWorkbook("column-gradient")
            Dim image = workbook.ExportWorksheetCharts("Data").Single()
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(image.ToArray()))
            Dim gradient = svg.Descendants(SvgNs + "linearGradient").Single()
            Dim reference = $"url(#{CStr(gradient.Attribute("id"))})"
            Assert.That(svg.Descendants(SvgNs + "rect").Any(Function(node) CStr(node.Attribute("fill")) = reference), [Is].True)
            Dim stops = gradient.Elements(SvgNs + "stop").ToArray()
            Assert.That(stops.Select(Function(node) CStr(node.Attribute("stop-color"))), [Is].EqualTo({"#F00020", "#2070E0"}))
            Assert.That(stops.Select(Function(node) CStr(node.Attribute("stop-opacity"))), [Is].EqualTo({"1", "0.5"}))
            Assert.That(CStr(gradient.Attribute("color-interpolation")), [Is].EqualTo("sRGB"))
        End Using
    End Sub

    <TestCase("column-pattern-pct50", 8, 32)>
    <TestCase("column-pattern-smGrid", 4, 7)>
    <TestCase("column-pattern-dnDiag", 8, 8)>
    <TestCase("column-pattern-horzBrick", 8, 22)>
    Public Sub OpenXmlChartExport_UsesDrawingMlPatternColorsAndTiles(kind As String, tileWidth As Integer, coveredPixels As Integer)
        Using workbook = ChartExportWorkbook(kind)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim pattern = svg.Descendants(SvgNs + "pattern").Single()
            Assert.That(CInt(pattern.Attribute("width")), [Is].EqualTo(tileWidth))
            Assert.That(CStr(pattern.Attribute("patternUnits")), [Is].EqualTo("userSpaceOnUse"))
            Assert.That(CStr(pattern.Element(SvgNs + "rect").Attribute("fill")), [Is].EqualTo("#0000FF"))
            Dim foreground = pattern.Element(SvgNs + "path")
            Assert.That(CStr(foreground.Attribute("fill")), [Is].EqualTo("#FF0000"))
            Assert.That(CStr(foreground.Attribute("d")).Count(Function(symbol) symbol = "M"c), [Is].EqualTo(coveredPixels))
            Assert.That(svg.Descendants(SvgNs + "rect").Any(Function(rect) CStr(rect.Attribute("fill")) = $"url(#{CStr(pattern.Attribute("id"))})"), [Is].True)
        End Using
    End Sub

    <TestCase("column-gradient-rect")>
    <TestCase("column-gradient-circle")>
    Public Sub OpenXmlChartExport_PathGradientsKeepTheFocalColorInRasterOutput(kind As String)
        Using workbook = ChartExportWorkbook(kind)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim paint = svg.Descendants().Single(Function(node) CStr(node.Attribute("id")) = "chart-gradient-1")
            If kind = "column-gradient-rect" Then
                Assert.That(paint.Name, [Is].EqualTo(SvgNs + "pattern"))
                Assert.That(paint.Elements(SvgNs + "path").Count(), [Is].EqualTo(4))
            Else
                Assert.That(paint.Name, [Is].EqualTo(SvgNs + "radialGradient"))
                Assert.That(CStr(paint.Attribute("cx")), [Is].EqualTo("0.5"))
            End If
            Dim bar = svg.Descendants(SvgNs + "rect").First(Function(node) CStr(node.Attribute("fill")) = "url(#chart-gradient-1)")
            Dim x = CInt(CDbl(bar.Attribute("x")) + CDbl(bar.Attribute("width")) / 2)
            Dim y = CInt(CDbl(bar.Attribute("y")) + CDbl(bar.Attribute("height")) / 2)
            Dim options As New ChartExportOptions With {.Format = "png", .RasterEncoder = New SkiaChartRasterEncoder()}
            Using stream = workbook.ExportWorksheetCharts("Data", options).Single().OpenRead(), bitmap = SkiaSharp.SKBitmap.Decode(stream)
                Dim center = bitmap.GetPixel(x, y)
                Assert.That(center.Red, [Is].GreaterThan(CInt(center.Blue) + 30))
            End Using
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
    Public Sub OpenXmlChartExport_UsesEditedAndRecalculatedWorksheetValuesOnRequest()
        Using workbook = ChartExportWorkbook("clustered", linkedCache:=True)
            Dim options As New ChartExportOptions With {.UseCurrentWorksheetValues = True}
            Dim saved = workbook.ExportWorksheetCharts("Data").Single().ToArray()
            workbook.WriteCellValue("Data", 3, 0, 40)
            workbook.WriteCellFormula("Data", 0, 0, "A4*2", immediatelyCalculateCellValue:=False)
            workbook.WriteCellValue("Data", 0, 1, "Updated label")
            Assert.Throws(Of MissingCalculatedCellValueException)(Sub() workbook.ExportWorksheetCharts("Data", options))
            workbook.RecalculateAll()
            Assert.That(workbook.LookupCellValue(Of Double)("Data", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(80))

            Dim current = workbook.ExportWorksheetCharts("Data", options).Single().ToArray()
            Dim savedSvg = XElement.Parse(Encoding.UTF8.GetString(saved))
            Dim currentSvg = XElement.Parse(Encoding.UTF8.GetString(current))
            Assert.That(currentSvg.Descendants(SvgNs + "text").Select(Function(item) item.Value), Does.Contain("Updated label"))
            Dim savedBars = ChartBarHeights(savedSvg)
            Dim currentBars = ChartBarHeights(currentSvg)
            Assert.That(savedBars(0), [Is].LessThan(savedBars(2)))
            Assert.That(currentBars(0), [Is].GreaterThan(currentBars(2)))
            Assert.That(workbook.ExportWorksheetCharts("Data").Single().ToArray(), [Is].EqualTo(saved))

            Dim sheetSvg = Encoding.UTF8.GetString(workbook.ExportChartSheet("Chart tab", options).ToArray())
            Assert.That(sheetSvg, Does.Contain("Updated label"))
            Dim htmlOptions As New HtmlSheetExportOptions With {.ChartOutputMode = HtmlChartOutputMode.Embed, .ChartRendering = options}
            Assert.That(workbook.ExportSheetToHtml("Data", htmlOptions).ToString(), Does.Contain(Convert.ToBase64String(current)))

            options.Format = "png"
            options.RasterEncoder = New SkiaChartRasterEncoder()
            Dim png = workbook.ExportWorksheetCharts("Data", options).Single()
            Assert.That(png.MediaType, [Is].EqualTo("image/png"))
            Using bitmap = SkiaSharp.SKBitmap.Decode(png.ToArray())
                Assert.That((bitmap.Width, bitmap.Height), [Is].EqualTo((480, 320)))
            End Using
        End Using
    End Sub

    Private Shared Function ChartBarHeights(svg As XElement) As Double()
        Return svg.Descendants(SvgNs + "g").Single(Function(node) node.Attribute("clip-path") IsNot Nothing).
            Elements(SvgNs + "rect").Select(Function(mark) CDbl(mark.Attribute("height"))).ToArray()
    End Function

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
            Assert.That(Regex.Matches(workbook.ExportWorkbookToHtml(options).ToString(), "data:image/svg\+xml;base64,").Count, [Is].EqualTo(1))
            options.ExportChartSheets = False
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
            Dim options As New HtmlWorkbookExportOptions With {
                .ChartOutputMode = HtmlChartOutputMode.Files, .ChartSheetOutputMode = HtmlChartOutputMode.Files, .ExportChartSheets = True
            }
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

    <TestCase(".PNG", "image/png", "png")>
    <TestCase("jpeg", "image/jpeg", "jpg")>
    <TestCase("WEBP", "image/webp", "webp")>
    Public Sub OpenXmlChartExport_OptionalRasterEncoderPreservesDimensions(format As String, mime As String, extension As String)
        Dim image As RenderedChart
        Using workbook = ChartExportWorkbook("clustered")
            Dim rendering As New ChartExportOptions With {.Backend = ChartRenderBackend.OpenXmlSvg, .Format = format,
                                                           .RasterEncoder = New SkiaChartRasterEncoder()}
            image = workbook.ExportWorksheetCharts("Data", rendering).Single()
            Assert.That(image.MediaType, [Is].EqualTo(mime))
            Assert.That(image.FileExtension, [Is].EqualTo(extension))
            Dim html As New HtmlSheetExportOptions With {.ChartOutputMode = HtmlChartOutputMode.Embed, .ChartRendering = rendering}
            Assert.That(workbook.ExportSheetToHtml("Data", html).ToString(), Does.Contain("data:" & mime & ";base64,"))
        End Using

        Using decoded = image.ToSkiaBitmap()
            Assert.That(decoded.Width, [Is].EqualTo(480))
            Assert.That(decoded.Height, [Is].EqualTo(320))
            Assert.That(decoded.GetPixel(0, 0).Alpha, [Is].GreaterThan(0))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_ToSkiaBitmapReportsVectorAndInvalidInput()
        Using workbook = ChartExportWorkbook("clustered")
            Dim svg = workbook.ExportChartSheet("Chart tab")
            Assert.That(Assert.Throws(Of NotSupportedException)(Sub() svg.ToSkiaBitmap()).Message, Does.Contain("raster format"))
        End Using
        Dim invalid = New RenderedChart(New Byte() {1, 2, 3}, "image/png", "png", "Invalid")
        Assert.Throws(Of InvalidDataException)(Sub() invalid.ToSkiaBitmap())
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
        Using workbook = ChartExportWorkbook("futureChart")
            Dim options As New HtmlSheetExportOptions With {.ChartOutputMode = HtmlChartOutputMode.Files}
            Dim target = Path.Combine(_directory, "preserved.html")
            File.WriteAllText(target, "existing")
            Dim errorInfo = Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportSheetToHtml("Data", target, options))
            Assert.That(errorInfo.Message, Does.Contain("futureChart"))
            Assert.That(File.ReadAllText(target), [Is].EqualTo("existing"))
            Assert.That(Directory.GetDirectories(_directory, "charts-*"), [Is].Empty)
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_SkipsChartsCollapsedByHiddenRows()
        Using workbook = ChartExportWorkbook("clustered", collapsedCompanion:=True)
            Assert.That(workbook.ExportWorksheetCharts("Data"), Has.Count.EqualTo(1))
            Dim options As New HtmlSheetExportOptions With {.ChartOutputMode = HtmlChartOutputMode.Embed}
            Dim html = workbook.ExportSheetToHtml("Data", options).ToString()
            Assert.That(Regex.Matches(html, "data:image/svg\+xml").Count, [Is].EqualTo(1))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_UsesDefaultHeightForExplicitVisibleRows()
        Using workbook = ChartExportWorkbook("clustered", anchorKind:="twoCellAnchor", defaultRowsHidden:=True)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Assert.That(CDbl(svg.Attribute("height")), [Is].EqualTo(20))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_UsesNestedGroupCoordinatesInDrawingOrder()
        Using workbook = ChartExportWorkbook("clustered", groupedDrawing:=True)
            Dim charts = workbook.ExportWorksheetCharts("Data").Select(Function(chart) XElement.Parse(Encoding.UTF8.GetString(chart.ToArray()))).ToArray()
            Assert.That(charts.Select(Function(chart) CDbl(chart.Attribute("width"))), [Is].EqualTo({120.0, 240.0}))
            Assert.That(charts.Select(Function(chart) CDbl(chart.Attribute("height"))), [Is].EqualTo({80.0, 160.0}))
            Dim options As New HtmlSheetExportOptions With {.ChartOutputMode = HtmlChartOutputMode.Embed}
            Dim html = workbook.ExportSheetToHtml("Data", options).ToString()
            Assert.That(html, Does.Contain("left:64px;top:40px;width:120px;height:80px"))
            Assert.That(html, Does.Contain("left:304px;top:120px;width:240px;height:160px"))
        End Using
    End Sub

    <TestCase("rot='5400000'", "0 0 80 120", "matrix(0 1 -1 0 80 0)", "left:384px;top:-40px;width:80px;height:120px", 80, 120)>
    <TestCase("flipH='1'", "0 0 120 80", "matrix(-1 0 0 1 120 0)", "left:424px;top:40px;width:120px;height:80px", 120, 80)>
    Public Sub OpenXmlChartExport_TransformsChartGroupsInSvgRasterAndHtml(transform As String, viewBox As String, matrix As String,
                                                                          position As String, width As Integer, height As Integer)
        Using workbook = ChartExportWorkbook("clustered", groupedDrawing:=True, groupTransform:=transform)
            Dim images = workbook.ExportWorksheetCharts("Data")
            Assert.That(images.Count, [Is].EqualTo(2))
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(images.First().ToArray()))
            Assert.That(CStr(svg.Attribute("viewBox")), [Is].EqualTo(viewBox))
            Assert.That(CStr(svg.Element(SvgNs + "g").Attribute("transform")), [Is].EqualTo(matrix))
            Dim nested = XElement.Parse(Encoding.UTF8.GetString(images.Last().ToArray()))
            Assert.That(CDbl(nested.Attribute("width")), [Is].EqualTo(2 * width))
            Assert.That(CDbl(nested.Attribute("height")), [Is].EqualTo(2 * height))
            Dim rendering As New ChartExportOptions With {.Format = "png", .RasterEncoder = New SkiaChartRasterEncoder()}
            Using bitmap = SkiaSharp.SKBitmap.Decode(workbook.ExportWorksheetCharts("Data", rendering).First().ToArray())
                Assert.That(bitmap.Width, [Is].EqualTo(width))
                Assert.That(bitmap.Height, [Is].EqualTo(height))
                Assert.That(bitmap.GetPixel(width \ 2, height \ 2).Alpha, [Is].EqualTo(255))
            End Using
            Dim html = workbook.ExportSheetToHtml("Data", New HtmlSheetExportOptions With {.ChartOutputMode = HtmlChartOutputMode.Embed}).ToString()
            Assert.That(html, Does.Contain(position))
        End Using
    End Sub

    <Test>
    <Platform("Win")>
    Public Sub OpenXmlChartExport_LegacyImagesPreserveOrderAndOutliveTheWorkbook()
        Dim worksheetImages As System.Drawing.Image() = Array.Empty(Of System.Drawing.Image)()
        Dim chartSheetImage As System.Drawing.Image = Nothing
        Try
            Using workbook = ChartExportWorkbook("clustered", groupedDrawing:=True, legacyRasterEncoder:=New SkiaChartRasterEncoder())
                worksheetImages = workbook.ExportChartImage("Data")
                chartSheetImage = workbook.ExportChartSheetImage("Chart tab")
            End Using

            ' Raster encoders round each extent up to a whole pixel.
            Assert.That(worksheetImages.Select(Function(image) image.Width).ToArray(), [Is].EqualTo({120, 240}).Within(1))
            Assert.That(worksheetImages.Select(Function(image) image.Height).ToArray(), [Is].EqualTo({80, 160}).Within(1))
            Assert.That(chartSheetImage.Width, [Is].EqualTo(576))
            Assert.That(chartSheetImage.Height, [Is].EqualTo(384))

            For Each image In worksheetImages.Append(chartSheetImage)
                Using buffer As New MemoryStream()
                    image.Save(buffer, System.Drawing.Imaging.ImageFormat.Png)
                    Assert.That(buffer.Length, [Is].GreaterThan(100))
                End Using
            Next
        Finally
            For Each image In worksheetImages
                image.Dispose()
            Next
            chartSheetImage?.Dispose()
        End Try
    End Sub

    <Test>
    <Platform("Win")>
    Public Sub OpenXmlChartExport_LegacyImagesReturnEmptyWithoutAnEncoderWhenThereAreNoCharts()
        Using workbook = ChartExportWorkbook("clustered")
            workbook.AddSheet("Empty")
            Assert.That(workbook.ExportChartImage("Empty"), [Is].Empty)
            Assert.That(Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportChartImage("Data")).Message, Does.Contain("png"))
            Assert.That(Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportChartSheetImage("Chart tab")).Message, Does.Contain("png"))
        End Using
    End Sub

    <Test>
    <Platform(Exclude:="Win")>
    Public Sub OpenXmlChartExport_LegacyImagesRequireWindowsAndEncodedExportRemainsAvailable()
        Using workbook = ChartExportWorkbook("clustered", legacyRasterEncoder:=New SkiaChartRasterEncoder())
            Assert.That(Assert.Throws(Of PlatformNotSupportedException)(Sub() workbook.ExportChartImage("Data")).Message,
                        Does.Contain("ExportWorksheetCharts"))
            Assert.That(Assert.Throws(Of PlatformNotSupportedException)(Sub() workbook.ExportChartSheetImage("Chart tab")).Message,
                        Does.Contain("ExportChartSheet"))
            Assert.That(workbook.ExportWorksheetCharts("Data"), Has.Count.EqualTo(1))
            Assert.That(workbook.ExportChartSheet("Chart tab").MediaType, [Is].EqualTo("image/svg+xml"))
        End Using
    End Sub

    Private Shared Function ChartExportWorkbook(group As String, Optional withoutCache As Boolean = False,
                                                Optional anchorKind As String = "absoluteAnchor", Optional widthPixels As Integer = 480,
                                                Optional heightPixels As Integer = 320,
                                                Optional collapsedCompanion As Boolean = False,
                                                Optional defaultRowsHidden As Boolean = False,
                                                Optional groupedDrawing As Boolean = False,
                                                Optional linkedCache As Boolean = False,
                                                Optional groupTransform As String = Nothing,
                                                Optional legacyRasterEncoder As IChartRasterEncoder = Nothing) As OpenXmlExcelDataOperations
        Using output As New MemoryStream()
            Using document = SpreadsheetDocument.Create(output, SpreadsheetDocumentType.Workbook)
                Dim book = document.AddWorkbookPart()
                If group.EndsWith("-frame-theme", StringComparison.Ordinal) Then
                    Dim theme = book.AddNewPart(Of ThemePart)()
                    Dim slots = {"dk1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"}
                    Dim remainingColors = String.Concat(slots.Select(Function(slot) $"<a:{slot}><a:srgbClr val='000000'/></a:{slot}>"))
                    Dim themeXml = "<a:theme xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' name='Test theme'>" &
                        "<a:themeElements><a:clrScheme name='Colors'><a:lt1><a:sysClr val='window' lastClr='C7EDCC'/></a:lt1>" &
                        remainingColors & "</a:clrScheme></a:themeElements></a:theme>"
                    Using input As New MemoryStream(Encoding.UTF8.GetBytes(themeXml))
                        theme.FeedData(input)
                    End Using
                End If
                Dim area = book.AddNewPart(Of WorksheetPart)()
                Dim tab = book.AddNewPart(Of ChartsheetPart)()
                Dim areaDrawing = area.AddNewPart(Of DrawingsPart)()
                Dim tabDrawing = tab.AddNewPart(Of DrawingsPart)()
                Dim data As New SheetData(
                    New Row(ValueCell("A1", 5)) With {.RowIndex = 1UI},
                    New Row(ValueCell("A2", -2)) With {.RowIndex = 2UI},
                    New Row(ValueCell("A3", 9)) With {.RowIndex = 3UI, .Hidden = collapsedCompanion})

                If linkedCache Then
                    For index = 0 To 2
                        data.Elements(Of Row)().ElementAt(index).Append(New Cell(
                            New InlineString(New Text({"North & West", "Center", "South"}(index)))) With {
                                .CellReference = "B" & (index + 1).ToString(CultureInfo.InvariantCulture), .DataType = CellValues.InlineString})
                    Next
                End If
                area.Worksheet = New Worksheet(data, New Drawing() With {.Id = area.GetIdOfPart(areaDrawing)})
                If defaultRowsHidden Then area.Worksheet.PrependChild(New SheetFormatProperties With {.DefaultRowHeight = 15, .ZeroHeight = True})
                tab.Chartsheet = New Chartsheet(New Drawing() With {.Id = tab.GetIdOfPart(tabDrawing)})
                book.Workbook = New Workbook(New Sheets(
                    New Sheet() With {.Name = "Data", .Id = book.GetIdOfPart(area), .SheetId = 1UI},
                    New Sheet() With {.Name = "Chart tab", .Id = book.GetIdOfPart(tab), .SheetId = 2UI}))
                AddChartFixturePart(areaDrawing, group, (widthPixels * 9525L).ToString(CultureInfo.InvariantCulture),
                                    (heightPixels * 9525L).ToString(CultureInfo.InvariantCulture), withoutCache, anchorKind,
                                    collapsedCompanion, groupedDrawing, linkedCache, groupTransform)
                AddChartFixturePart(tabDrawing, group, "5486400", "3657600", withoutCache, "absoluteAnchor", linkedCache:=linkedCache)
            End Using
            Return New OpenXmlExcelDataOperations(output.ToArray(), New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {
                                                  .DisableInitialCalculation = True, .DisableCalculationEngine = Not linkedCache,
                                                  .LegacyChartRasterEncoder = legacyRasterEncoder})
        End Using
    End Function

    Private Shared Sub AddChartFixturePart(drawing As DrawingsPart, group As String, width As String, height As String,
                                           withoutCache As Boolean, anchorKind As String, Optional collapsedCompanion As Boolean = False,
                                           Optional groupedDrawing As Boolean = False, Optional linkedCache As Boolean = False,
                                           Optional groupTransform As String = Nothing)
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
        Dim frame = "<xdr:graphicFrame macro=''>" &
            "<xdr:nvGraphicFramePr><xdr:cNvPr id='2' name='Chart 1'/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>" &
            $"<xdr:xfrm><a:off x='0' y='0'/><a:ext cx='{width}' cy='{height}'/></xdr:xfrm><a:graphic>" &
            $"<a:graphicData uri='http://schemas.openxmlformats.org/drawingml/2006/chart'><c:chart r:id='{chartRelation}'/></a:graphicData>" &
            "</a:graphic></xdr:graphicFrame>"
        Dim drawingText =
            "<xdr:wsDr xmlns:xdr='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing' xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' xmlns:c='http://schemas.openxmlformats.org/drawingml/2006/chart' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'>"
        If collapsedCompanion Then
            Dim finish = "<xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
            Dim hiddenStart = start.Replace("<xdr:rowOff>0", "<xdr:rowOff>85725")
            drawingText &= $"<xdr:twoCellAnchor>{hiddenStart}{finish}{frame.Replace("id='2' name='Chart 1'", "id='3' name='Collapsed chart'")}<xdr:clientData/></xdr:twoCellAnchor>"
        End If
        If groupedDrawing Then
            Dim direct = frame.Replace($"<a:off x='0' y='0'/><a:ext cx='{width}' cy='{height}'/>", "<a:off x='100' y='200'/><a:ext cx='1200' cy='800'/>")
            Dim nested = frame.Replace($"<a:off x='0' y='0'/><a:ext cx='{width}' cy='{height}'/>", "<a:off x='10' y='20'/><a:ext cx='100' cy='100'/>").
                Replace("id='2' name='Chart 1'", "id='3' name='Nested chart'")
            frame = FixtureChartGroup(4, "Outer group", "<a:off x='0' y='0'/><a:ext cx='4800' cy='3200'/><a:chOff x='100' y='200'/><a:chExt cx='4800' cy='3200'/>",
                direct & FixtureChartGroup(5, "Nested group", "<a:off x='2500' y='1000'/><a:ext cx='2400' cy='1600'/><a:chOff x='10' y='20'/><a:chExt cx='100' cy='100'/>", nested),
                groupTransform)
        End If
        drawingText &= $"<xdr:{anchorKind}>{anchor}{frame}<xdr:clientData/></xdr:{anchorKind}></xdr:wsDr>"
        Using input As New MemoryStream(Encoding.UTF8.GetBytes(drawingText))
            drawing.FeedData(input)
        End Using

        Dim primary As String
        Dim secondary As String = Nothing
        Dim axes = FixtureAxes(1, 2, If(group = "bar", "b", "l"), If(group = "bar", "l", "b"))
        Dim first = FixtureSeries("First", 0, {5, -2, 9}, withoutCache, linkedCache)
        Dim second = FixtureSeries("Second", 1, {3, -3, 20})
        Dim plotLayout = ""
        Dim chartStyle = ""
        Dim chartView = "<c:view3D><c:rotX val='20'/><c:rotY val='30'/></c:view3D>"
        Dim chartFrame = If(group = "explicit-frame-theme",
            "<c:spPr><a:solidFill><a:schemeClr val='bg1'/></a:solidFill></c:spPr>", "")
        Dim legend = "<c:legend><c:legendPos val='b'/></c:legend>"
        Dim chartFlags = ""
        Dim title = "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Example &lt;chart&gt; &amp; totals</a:t></a:r></a:p></c:rich></c:tx></c:title>"
        Dim groupParts = group.Split("-"c)
        If group.StartsWith("styled-units-", StringComparison.Ordinal) Then group = "styled-units"
        If group.StartsWith("preset-", StringComparison.Ordinal) Then group = "preset-column"
        Select Case group
            Case "preset-column"
                chartStyle = $"<c:style val='{groupParts(1)}'/>"
                primary = $"<c:barChart><c:barDir val='col'/><c:grouping val='clustered'/>{first}<c:axId val='1'/><c:axId val='2'/></c:barChart>"
            Case "column-scatter", "column-bubble", "column-scatter-category-centres"
                primary = $"<c:barChart><c:barDir val='col'/><c:grouping val='clustered'/>{first}<c:axId val='1'/><c:axId val='2'/></c:barChart>"
                Dim numericKind = groupParts(1)
                Dim categoryCentres = group = "column-scatter-category-centres"
                Dim size = If(numericKind = "bubble", $"<c:bubbleSize>{NumericFixturePoints({1, 2, 3, 4})}</c:bubbleSize>", "")
                Dim numericX = NumericFixturePoints(If(categoryCentres, {1, 2, 3}, {20, 40, 50, 80}))
                Dim numericY = NumericFixturePoints(If(categoryCentres, {10, 50, 80}, {10, 50, 70, 80}))
                secondary = $"<c:{numericKind}Chart><c:ser><c:idx val='1'/><c:order val='1'/><c:tx><c:v>Secondary</c:v></c:tx>" &
                    $"<c:xVal>{numericX}</c:xVal><c:yVal>{numericY}</c:yVal>{size}" &
                    $"</c:ser><c:axId val='3'/><c:axId val='4'/></c:{numericKind}Chart>"
                axes &= "<c:valAx><c:axId val='3'/>" &
                    If(categoryCentres, "<c:scaling/><c:delete val='1'/><c:axPos val='b'/><c:crossAx val='4'/>",
                       "<c:scaling><c:max val='100'/><c:min val='0'/></c:scaling><c:axPos val='t'/><c:crossAx val='4'/><c:crosses val='max'/><c:majorUnit val='50'/>") &
                    "</c:valAx>" &
                    "<c:valAx><c:axId val='4'/><c:scaling><c:max val='100'/><c:min val='0'/></c:scaling><c:axPos val='r'/>" &
                    "<c:crossAx val='3'/><c:crosses val='max'/><c:majorUnit val='50'/></c:valAx>"
            Case "default-frame-theme", "explicit-frame-theme"
                primary = $"<c:barChart><c:barDir val='col'/><c:grouping val='clustered'/>{first}<c:axId val='1'/><c:axId val='2'/></c:barChart>"
            Case "manual-axis-annotations", "manual-axis-overlay"
                Dim isOverlay = group = "manual-axis-overlay"
                Dim categoryTitle = FixtureAxisCaption("Category caption", "0.4", "0.8", isOverlay)
                Dim valueTitle = FixtureAxisCaption("Value caption", "0.04", "0.15", isOverlay)
                axes = axes.Replace("<c:catAx>", "<c:catAx>" & categoryTitle).Replace("<c:valAx>", "<c:valAx>" & valueTitle)
                legend = "<c:legend><c:legendPos val='r'/><c:layout><c:manualLayout>" &
                    "<c:xMode val='edge'/><c:yMode val='edge'/><c:x val='0.55'/><c:y val='0.15'/><c:w val='0.3'/><c:h val='0.15'/>" &
                    "</c:manualLayout></c:layout><c:overlay val='1'/><c:spPr><a:solidFill><a:srgbClr val='ABCDEF'/></a:solidFill>" &
                    "<a:ln><a:solidFill><a:srgbClr val='123456'/></a:solidFill></a:ln></c:spPr></c:legend>"
                primary = $"<c:barChart><c:barDir val='col'/><c:grouping val='clustered'/>{first}{second}<c:axId val='1'/><c:axId val='2'/></c:barChart>"
            Case "styled-units"
                first = FixtureSeries("First", 0, {1250000, 2500000, 3750000}).Replace(">General<", ">#,##0<")
                primary = "<c:barChart><c:barDir val='col'/><c:grouping val='clustered'/>" & first &
                    "<c:dLbls><c:showVal val='1'/></c:dLbls><c:axId val='1'/><c:axId val='2'/></c:barChart>"
                axes = "<c:catAx><c:axId val='1'/><c:scaling/><c:axPos val='b'/><c:crossAx val='2'/></c:catAx>" &
                    "<c:valAx><c:axId val='2'/><c:scaling><c:max val='4000000'/><c:min val='0'/></c:scaling><c:axPos val='l'/>" &
                    "<c:majorGridlines/><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>" &
                    "<a:pPr><a:defRPr sz='1200'><a:latin typeface='Times New Roman'/></a:defRPr></a:pPr>" &
                    "<a:r><a:rPr b='1'/><a:t>Amount</a:t></a:r></a:p></c:rich></c:tx></c:title>" &
                    "<c:numFmt formatCode='0.0' sourceLinked='0'/><c:crossAx val='1'/><c:majorUnit val='1000000'/>" &
                    $"<c:dispUnits><c:{groupParts(2)} val='{groupParts(3)}'/></c:dispUnits></c:valAx>"
            Case "styled-column", "styled-radar", "styled-spatial"
                Dim family = If(group = "styled-radar", "radarChart", If(group = "styled-spatial", "bar3DChart", "barChart"))
                Dim options = If(group = "styled-radar", "<c:radarStyle val='standard'/>", "<c:barDir val='col'/><c:grouping val='clustered'/>")
                first = FixtureSeries("First", 0, {1, 5, 9})
                primary = $"<c:{family}>{options}{first}<c:axId val='1'/><c:axId val='2'/></c:{family}>"
                legend = "<c:legend><c:legendPos val='b'/>" &
                    "<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz='1500' i='1'><a:latin typeface='Courier New'/></a:defRPr></a:pPr></a:p></c:txPr></c:legend>"
                axes = "<c:catAx><c:axId val='1'/><c:scaling/><c:axPos val='b'/>" &
                    "<c:majorGridlines><c:spPr><a:ln><a:solidFill><a:srgbClr val='112233'/></a:solidFill></a:ln></c:spPr></c:majorGridlines>" &
                    "<c:crossAx val='2'/></c:catAx>" &
                    "<c:valAx><c:axId val='2'/><c:scaling><c:max val='12'/><c:min val='0'/></c:scaling><c:axPos val='l'/>" &
                    "<c:minorGridlines><c:spPr><a:ln w='14288'><a:solidFill><a:srgbClr val='778899'/></a:solidFill><a:prstDash val='dash'/></a:ln></c:spPr></c:minorGridlines>" &
                    "<c:majorTickMark val='cross'/><c:minorTickMark val='in'/>" &
                    "<c:spPr><a:ln w='19050'><a:solidFill><a:srgbClr val='884422'/></a:solidFill><a:prstDash val='dash'/></a:ln></c:spPr>" &
                    "<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz='1200' b='1'><a:latin typeface='Arial'/></a:defRPr></a:pPr></a:p></c:txPr>" &
                    "<c:crossAx val='1'/><c:majorUnit val='4'/><c:minorUnit val='1'/></c:valAx>"
            Case "manual-bar-grid"
                title = ""
                legend = ""
                plotLayout = "<c:layout><c:manualLayout><c:layoutTarget val='inner'/><c:xMode val='edge'/><c:x val='0.024'/><c:w val='0.75'/></c:manualLayout></c:layout>"
                primary = $"<c:barChart><c:barDir val='bar'/><c:grouping val='clustered'/>{first}<c:axId val='1'/><c:axId val='2'/></c:barChart>"
                axes = "<c:catAx><c:axId val='1'/><c:scaling/><c:delete val='1'/><c:axPos val='l'/><c:crossAx val='2'/></c:catAx>" &
                    "<c:valAx><c:axId val='2'/><c:scaling><c:max val='12'/><c:min val='0'/></c:scaling><c:axPos val='b'/>" &
                    "<c:majorGridlines><c:spPr><a:ln w='3175'><a:solidFill><a:schemeClr val='bg1'><a:lumMod val='85000'/></a:schemeClr></a:solidFill>" &
                    "<a:prstDash val='sysDot'/></a:ln></c:spPr></c:majorGridlines>" &
                    "<c:numFmt formatCode='0&quot;%&quot;' sourceLinked='0'/><c:crossAx val='1'/><c:majorUnit val='2'/></c:valAx>"
            Case "empty-line"
                primary = "<c:lineChart><c:grouping val='standard'/><c:marker val='1'/><c:axId val='1'/><c:axId val='2'/></c:lineChart>"
            Case "doughnut-scatter"
                primary = $"<c:doughnutChart>{FixtureSeries("Ring", 0, {2, 3, 5})}<c:holeSize val='60'/></c:doughnutChart>"
                Dim points = $"<c:ser><c:idx val='1'/><c:order val='1'/><c:xVal>{NumericFixturePoints({2, 8})}</c:xVal>" &
                    $"<c:yVal>{NumericFixturePoints({4, 6})}</c:yVal></c:ser>"
                secondary = $"<c:scatterChart><c:scatterStyle val='marker'/>{points}<c:axId val='1'/><c:axId val='2'/></c:scatterChart>"
                axes = "<c:valAx><c:axId val='1'/><c:scaling><c:max val='10'/><c:min val='0'/></c:scaling><c:delete val='1'/><c:axPos val='b'/><c:crossAx val='2'/></c:valAx>" &
                    "<c:valAx><c:axId val='2'/><c:scaling><c:max val='10'/><c:min val='0'/></c:scaling><c:delete val='1'/><c:axPos val='l'/><c:crossAx val='1'/></c:valAx>"
            Case "broken-multilevel"
                first = Regex.Replace(first, "<c:cat>.*?</c:cat>", "<c:cat><c:multiLvlStrRef><c:f>#REF!</c:f></c:multiLvlStrRef></c:cat>")
                primary = $"<c:barChart><c:barDir val='col'/><c:grouping val='clustered'/>{first}<c:axId val='1'/><c:axId val='2'/></c:barChart>"
            Case "auto-title", "auto-title-deleted", "auto-title-absent", "auto-title-unnamed", "auto-title-multiple",
                 "auto-title-empty-element", "auto-title-overlay"
                If group = "auto-title-unnamed" Then first = first.Replace("<c:tx><c:v>First</c:v></c:tx>", "")
                primary = $"<c:lineChart>{first}{If(group = "auto-title-multiple", second, "")}<c:axId val='1'/><c:axId val='2'/></c:lineChart>"
                Select Case group
                    Case "auto-title-absent" : title = ""
                    Case "auto-title-deleted" : title = "<c:autoTitleDeleted val='1'/>"
                    Case "auto-title-empty-element" : title = "<c:title/>"
                    Case "auto-title-overlay" : title = "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>First</a:t></a:r></a:p></c:rich></c:tx><c:overlay val='1'/></c:title>"
                    Case Else : title = "<c:autoTitleDeleted val='0'/>"
                End Select
            Case "manual-title-and-legend", "styled-automatic-title"
                chartStyle = "<c:style val='2'/>"
                primary = $"<c:lineChart>{first}<c:axId val='1'/><c:axId val='2'/></c:lineChart>"
                title = "<c:autoTitleDeleted val='0'/>"
                If group = "manual-title-and-legend" Then
                    title = "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz='1600' b='0' i='1'>" &
                        "<a:solidFill><a:srgbClr val='FF0000'/></a:solidFill><a:latin typeface='Arial'/></a:defRPr></a:pPr>" &
                        "<a:r><a:t>Placed title</a:t></a:r></a:p></c:rich></c:tx>" &
                        "<c:layout><c:manualLayout><c:xMode val='edge'/><c:yMode val='edge'/><c:x val='0.25'/><c:y val='0.18'/></c:manualLayout></c:layout>" &
                        "<c:overlay val='1'/></c:title>"
                    legend = "<c:legend><c:legendPos val='r'/><c:layout><c:manualLayout><c:xMode val='edge'/><c:yMode val='edge'/>" &
                        "<c:x val='0.75'/><c:y val='0.57'/></c:manualLayout></c:layout><c:overlay val='1'/></c:legend>"
                End If
            Case "auto-scale-line", "auto-scale-column", "auto-scale-bar", "auto-scale-scatter",
                 "auto-fit-column-tight", "auto-fit-scatter-tight", "auto-fit-line-negative", "auto-fit-column-broad", "auto-fit-column-mixed",
                 "auto-fit-column-decimal"
                legend = ""
                If group = "auto-fit-column-decimal" Then title = "<c:autoTitleDeleted val='1'/>"
                Dim values As Integer()
                Select Case group
                    Case "auto-fit-column-tight", "auto-fit-scatter-tight" : values = {10, 11, 12}
                    Case "auto-fit-line-negative" : values = {-10, -11, -12}
                    Case "auto-fit-column-broad" : values = {20, 30, 40}
                    Case "auto-fit-column-mixed" : values = {-5, 5, 10}
                    Case "auto-fit-column-decimal" : values = {100, 101, 102}
                    Case Else : values = {3, 6, 5, 9, 12, 13}
                End Select
                Dim numbers = NumericFixturePoints(Enumerable.Range(1, values.Length).ToArray())
                Dim series = Regex.Replace(FixtureSeries("Example", 0, values), "<c:cat>.*?</c:cat>", $"<c:cat>{numbers}</c:cat>")
                If group = "auto-fit-column-decimal" Then
                    series = series.Replace("<c:v>101</c:v>", "<c:v>100.2</c:v>").Replace("<c:v>102</c:v>", "<c:v>100.3</c:v>")
                End If
                Dim opening As String
                Dim tag As String
                If group = "auto-scale-scatter" OrElse group = "auto-fit-scatter-tight" Then
                    tag = "scatterChart"
                    opening = "<c:scatterStyle val='marker'/>"
                    series = $"<c:ser><c:idx val='0'/><c:order val='0'/><c:xVal>{numbers}</c:xVal><c:yVal>{NumericFixturePoints(values)}</c:yVal></c:ser>"
                    axes = "<c:valAx><c:axId val='1'/><c:scaling/><c:axPos val='b'/><c:crossAx val='2'/></c:valAx>" &
                           "<c:valAx><c:axId val='2'/><c:scaling/><c:axPos val='l'/><c:crossAx val='1'/></c:valAx>"
                ElseIf group = "auto-scale-line" OrElse group = "auto-fit-line-negative" Then
                    tag = "lineChart"
                    opening = ""
                Else
                    tag = "barChart"
                    Dim horizontal = group = "auto-scale-bar"
                    opening = $"<c:barDir val='{If(horizontal, "bar", "col")}'/><c:grouping val='clustered'/>"
                    If horizontal Then axes = FixtureAxes(1, 2, "b", "l")
                End If
                primary = $"<c:{tag}>{opening}{series}<c:axId val='1'/><c:axId val='2'/></c:{tag}>"
            Case "scatter-picture", "scatter-linked-picture"
                Dim relationship As String
                If group = "scatter-picture" Then
                    Dim picture = chart.AddImagePart(ImagePartType.Png)
                    Using bitmap As New SkiaSharp.SKBitmap(16, 12)
                        bitmap.Erase(New SkiaSharp.SKColor(237, 18, 141))
                        Using payload = bitmap.Encode(SkiaSharp.SKEncodedImageFormat.Png, 100), data As New MemoryStream(payload.ToArray())
                            picture.FeedData(data)
                        End Using
                    End Using
                    relationship = $"r:embed='{chart.GetIdOfPart(picture)}'"
                Else
                    relationship = "r:link='externalPicture'"
                End If
                Dim marker = $"<c:marker><c:symbol val='picture'/><c:size val='12'/><c:spPr><a:blipFill><a:blip xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' {relationship}/>" &
                    "<a:stretch><a:fillRect/></a:stretch></a:blipFill></c:spPr></c:marker>"
                Dim series = $"<c:ser><c:idx val='0'/><c:order val='0'/>{marker}<c:xVal>{NumericFixturePoints({1, 2, 10})}</c:xVal><c:yVal>{NumericFixturePoints({4, 8, 5})}</c:yVal></c:ser>"
                primary = $"<c:scatterChart><c:scatterStyle val='marker'/>{series}<c:axId val='1'/><c:axId val='2'/></c:scatterChart>"
                axes = "<c:valAx><c:axId val='1'/><c:scaling/><c:axPos val='b'/><c:crossAx val='2'/></c:valAx>" &
                       "<c:valAx><c:axId val='2'/><c:scaling/><c:axPos val='l'/><c:crossAx val='1'/></c:valAx>"
            Case "pie-data-label", "line-data-label", "scatter-data-label"
                Dim label = "<c:dLbl><c:idx val='0'/><c:layout><c:manualLayout><c:xMode val='edge'/><c:yMode val='edge'/>" &
                    "<c:x val='0.1'/><c:y val='0.6'/></c:manualLayout></c:layout>" &
                    "<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Pinned</a:t></a:r></a:p></c:rich></c:tx><c:dLblPos val='bestFit'/></c:dLbl>"
                Dim labels = $"<c:dLbls>{label}<c:dLblPos val='outEnd'/><c:showLeaderLines val='1'/>" &
                    "<c:leaderLines><c:spPr><a:ln w='19050'><a:solidFill><a:srgbClr val='286496'/></a:solidFill></a:ln></c:spPr></c:leaderLines></c:dLbls>"
                If group = "pie-data-label" Then
                    primary = $"<c:pieChart>{first}{labels}</c:pieChart>"
                    axes = ""
                ElseIf group = "line-data-label" Then
                    primary = $"<c:lineChart>{first}{labels}<c:axId val='1'/><c:axId val='2'/></c:lineChart>"
                Else
                    Dim series = $"<c:ser><c:idx val='0'/><c:order val='0'/><c:xVal>{NumericFixturePoints({1, 2, 10})}</c:xVal><c:yVal>{NumericFixturePoints({4, 8, 5})}</c:yVal></c:ser>"
                    primary = $"<c:scatterChart><c:scatterStyle val='marker'/>{series}{labels}<c:axId val='1'/><c:axId val='2'/></c:scatterChart>"
                    axes = "<c:valAx><c:axId val='1'/><c:scaling/><c:axPos val='b'/><c:crossAx val='2'/></c:valAx>" &
                           "<c:valAx><c:axId val='2'/><c:scaling/><c:axPos val='l'/><c:crossAx val='1'/></c:valAx>"
                End If
            Case "manual-inner-lengths", "manual-inner-edges", "manual-centered", "manual-offset", "manual-outer-lengths",
                 "manual-outer-default", "manual-invalid"
                Dim relative = group = "manual-centered" OrElse group = "manual-offset"
                Dim positionMode = If(relative, "factor", "edge")
                Dim sizeMode = If(group = "manual-inner-edges", "edge", "factor")
                Dim x = If(relative, If(group = "manual-offset", "0.05", "0"), "0.2")
                Dim y = If(relative, If(group = "manual-offset", "-0.03", "0"), "0.25")
                Dim w = If(group = "manual-invalid", "2", If(sizeMode = "edge", "0.7", "0.5"))
                Dim h = If(sizeMode = "edge", "0.7", "0.45")
                Dim target = If(group = "manual-outer-default", "", $"<c:layoutTarget val='{If(group = "manual-outer-lengths", "outer", "inner")}'/>")
                plotLayout = $"<c:layout><c:manualLayout>{target}<c:xMode val='{positionMode}'/><c:yMode val='{positionMode}'/>" &
                    $"<c:wMode val='{sizeMode}'/><c:hMode val='{sizeMode}'/><c:x val='{x}'/><c:y val='{y}'/><c:w val='{w}'/><c:h val='{h}'/></c:manualLayout></c:layout>"
                primary = $"<c:barChart><c:barDir val='col'/><c:grouping val='clustered'/>{first}{second}<c:axId val='1'/><c:axId val='2'/></c:barChart>"
            Case "scatter-marker", "scatter-lineMarker", "scatter-smoothMarker", "scatter-scientific", "bubble-area", "bubble-w", "bubble-dark"
                Dim kindAndStyle = group.Split("-"c)
                Dim tag = kindAndStyle(0) & "Chart"
                Dim scatterStyle = If(group = "scatter-scientific", "marker", kindAndStyle(1))
                Dim style = If(kindAndStyle(0) = "scatter", $"<c:scatterStyle val='{scatterStyle}'/>", "")
                Dim sizes = If(kindAndStyle(0) = "bubble", $"<c:bubbleSize>{NumericFixturePoints({1, 4, 9})}</c:bubbleSize>", "")
                Dim bubbleScale = If(kindAndStyle(0) = "bubble", $"<c:sizeRepresents val='{If(group = "bubble-dark", "area", kindAndStyle(1))}'/>", "")
                If group = "bubble-dark" Then chartStyle = "<c:style val='42'/>"
                Dim series = $"<c:ser><c:idx val='0'/><c:order val='0'/><c:xVal>{NumericFixturePoints({1, 2, 10})}</c:xVal>" &
                    $"<c:yVal>{NumericFixturePoints({4, 8, 5})}</c:yVal>{sizes}</c:ser>"
                primary = $"<c:{tag}>{style}{series}{bubbleScale}<c:axId val='1'/><c:axId val='2'/></c:{tag}>"
                Dim numberFormat = If(group = "scatter-scientific", "<c:numFmt formatCode='0.00E+00' sourceLinked='0'/>", "")
                axes = $"<c:valAx><c:axId val='1'/><c:scaling><c:max val='12'/></c:scaling><c:axPos val='b'/>{numberFormat}<c:crossAx val='2'/></c:valAx>" &
                    "<c:valAx><c:axId val='2'/><c:scaling><c:max val='12'/></c:scaling><c:axPos val='l'/><c:crossAx val='1'/></c:valAx>"
            Case "dated-line", "dated-line-sparse", "log-line"
                Dim dataSeries = FixtureSeries("Trend", 0, {1, 10, 100})
                If group <> "log-line" Then
                    Dim dates = NumericFixturePoints({45292, 45293, 45301})
                    If group = "dated-line-sparse" Then
                        dataSeries = FixtureSeries("Trend", 0, {1, 900, 3, 800, 5, 700})
                        dates = "<c:numLit><c:ptCount val='5'/><c:pt idx='0'><c:v>45292</c:v></c:pt>" &
                            "<c:pt idx='2'><c:v>45293</c:v></c:pt><c:pt idx='3'><c:v>-1</c:v></c:pt>" &
                            "<c:pt idx='4'><c:v>45301</c:v></c:pt></c:numLit>"
                        chartFlags = "<c:dispBlanksAs val='zero'/>"
                    End If
                    dataSeries = Regex.Replace(dataSeries, "<c:cat>.*?</c:cat>", $"<c:cat>{dates}</c:cat>")
                    axes = "<c:dateAx><c:axId val='1'/><c:scaling/><c:axPos val='b'/><c:crossAx val='2'/><c:majorUnit val='1'/><c:majorTimeUnit val='days'/></c:dateAx>" &
                           "<c:valAx><c:axId val='2'/><c:scaling/><c:axPos val='l'/><c:crossAx val='1'/></c:valAx>"
                Else
                    Dim invalid = FixtureSeries("Hidden on log scale", 1, {0, -1, -2})
                    dataSeries &= invalid
                    Dim valueAxisStart = axes.IndexOf("<c:valAx>", StringComparison.Ordinal)
                    axes = axes.Substring(0, valueAxisStart) & axes.Substring(valueAxisStart).Replace("<c:scaling/>", "<c:scaling><c:logBase val='10'/></c:scaling>")
                End If
                primary = $"<c:lineChart><c:grouping val='standard'/>{dataSeries}<c:marker val='1'/><c:axId val='1'/><c:axId val='2'/></c:lineChart>"
            Case "radar-standard", "radar-marker", "radar-filled"
                Dim style = group.Substring("radar-".Length)
                primary = $"<c:radarChart><c:radarStyle val='{style}'/>{first}{second}<c:axId val='1'/><c:axId val='2'/></c:radarChart>"
            Case "stock-hlc", "stock-ohlc"
                Dim opening = If(group = "stock-ohlc", FixtureSeries("Open", 0, {7, 5, 16}), "")
                Dim high = FixtureSeries("High", 1, {12, 15, 20})
                Dim low = FixtureSeries("Low", 2, {4, 2, 9})
                Dim closing = FixtureSeries("Close", 3, {9, 3, 14})
                primary = $"<c:stockChart>{opening}{high}{low}{closing}<c:hiLowLines/><c:axId val='1'/><c:axId val='2'/></c:stockChart>"
            Case "split-pie", "split-bar"
                Dim type = group.Substring("split-".Length)
                primary = $"<c:ofPieChart><c:ofPieType val='{type}'/>{first}<c:splitType val='pos'/><c:splitPos val='2'/></c:ofPieChart>"
                axes = Nothing
            Case "pie", "doughnut"
                primary = $"<c:{group}Chart><c:varyColors val='1'/>{first}<c:dLbls><c:showPercent val='1'/></c:dLbls></c:{group}Chart>"
                axes = Nothing
            Case "doughnut-single"
                primary = $"<c:doughnutChart>{FixtureSeries("Only slice", 0, {0, 4, 0})}</c:doughnutChart>"
                axes = Nothing
            Case "line", "area"
                primary = $"<c:{group}Chart><c:grouping val='standard'/>{first}{second}<c:axId val='1'/><c:axId val='2'/></c:{group}Chart>"
            Case "trend-label-linear", "trend-label-log", "trend-label-exp", "trend-label-poly", "trend-label-power",
                 "trend-label-fixed", "trend-label-scatter", "trend-label-scatter-forecast"
                legend = ""
                Dim labelType = group.Substring("trend-label-".Length)
                Dim scatter = labelType.StartsWith("scatter", StringComparison.Ordinal)
                Dim trendType = If(labelType = "fixed" OrElse scatter, "linear", labelType)
                Dim parameters = If(labelType = "fixed", "<c:intercept val='0'/>", If(labelType = "poly", "<c:order val='2'/>", ""))
                If labelType = "scatter-forecast" Then parameters &= "<c:forward val='6'/>"
                Dim layout = If(labelType = "linear", "<c:layout><c:manualLayout><c:xMode val='edge'/><c:yMode val='edge'/><c:x val='0.3'/><c:y val='0.2'/></c:manualLayout></c:layout>", "")
                Dim format = If(labelType = "linear", "0.0000", "General")
                Dim trend = $"<c:trendline><c:trendlineType val='{trendType}'/>{parameters}<c:dispRSqr val='1'/><c:dispEq val='1'/>" &
                    $"<c:trendlineLbl>{layout}<c:numFmt formatCode='{format}' sourceLinked='0'/></c:trendlineLbl></c:trendline>"
                Dim values = {3, 6, 5, 9, 12, 13}
                If scatter Then
                    Dim series = $"<c:ser><c:idx val='0'/><c:order val='0'/>{trend}<c:xVal>{NumericFixturePoints({1, 3, 4, 7, 10, 12})}</c:xVal><c:yVal>{NumericFixturePoints(values)}</c:yVal></c:ser>"
                    primary = $"<c:scatterChart><c:scatterStyle val='marker'/>{series}<c:axId val='1'/><c:axId val='2'/></c:scatterChart>"
                    axes = "<c:valAx><c:axId val='1'/><c:scaling/><c:axPos val='b'/><c:crossAx val='2'/></c:valAx>" &
                           "<c:valAx><c:axId val='2'/><c:scaling/><c:axPos val='l'/><c:crossAx val='1'/></c:valAx>"
                Else
                    first = FixtureSeries("First", 0, values).Replace("<c:cat>", trend & "<c:cat>")
                    primary = $"<c:lineChart>{first}<c:axId val='1'/><c:axId val='2'/></c:lineChart>"
                End If
            Case "annotation-linear", "annotation-log", "annotation-exp", "annotation-poly", "annotation-power", "annotation-movingAvg"
                Dim style = group.Substring("annotation-".Length)
                Dim series = FixtureSeries("Trend", 0, {2, 4, 6})
                Dim annotation = $"<c:trendline><c:spPr><a:ln><a:solidFill><a:srgbClr val='514080'/></a:solidFill></a:ln></c:spPr><c:trendlineType val='{style}'/></c:trendline>" &
                    "<c:errBars><c:errDir val='y'/><c:errBarType val='both'/><c:errValType val='fixedVal'/><c:val val='1'/>" &
                    "<c:spPr><a:ln><a:solidFill><a:srgbClr val='991100'/></a:solidFill></a:ln></c:spPr></c:errBars>"
                series = series.Replace("<c:cat>", annotation & "<c:cat>")
                axes = FixtureAxes(1, 2, "l", "b", 10)
                primary = $"<c:lineChart><c:grouping val='standard'/>{series}<c:axId val='1'/><c:axId val='2'/></c:lineChart>"
            Case "column-gradient", "column-gradient-rect", "column-gradient-circle",
                 "column-pattern-pct50", "column-pattern-smGrid", "column-pattern-dnDiag", "column-pattern-horzBrick"
                Dim style As String
                If group.StartsWith("column-pattern-", StringComparison.Ordinal) Then
                    Dim preset = group.Substring("column-pattern-".Length)
                    style = $"<a:pattFill prst='{preset}'><a:fgClr><a:srgbClr val='FF0000'/></a:fgClr><a:bgClr><a:srgbClr val='0000FF'/></a:bgClr></a:pattFill>"
                Else
                    Dim geometry = "<a:lin ang='5400000'/>"
                    If group <> "column-gradient" Then
                        first = FixtureSeries("First", 0, {10, 11, 12})
                        Dim path = If(group.EndsWith("-rect", StringComparison.Ordinal), "rect", "circle")
                        geometry = $"<a:path path='{path}'><a:fillToRect l='50000' t='50000' r='50000' b='50000'/></a:path>"
                    End If
                    style = "<a:gradFill><a:gsLst><a:gs pos='0'><a:srgbClr val='F00020'/></a:gs>" &
                        "<a:gs pos='100000'><a:srgbClr val='2070E0'><a:alpha val='50000'/></a:srgbClr></a:gs></a:gsLst>" & geometry & "</a:gradFill>"
                End If
                first = first.Replace("<c:cat>", "<c:spPr>" & style & "</c:spPr><c:cat>")
                primary = $"<c:barChart><c:barDir val='col'/><c:grouping val='clustered'/>{first}<c:axId val='1'/><c:axId val='2'/></c:barChart>"
            Case "perspective-column-0", "perspective-column-60"
                chartView = $"<c:view3D><c:rotX val='20'/><c:rotY val='{groupParts(2)}'/><c:rAngAx val='0'/><c:perspective val='30'/></c:view3D>"
                primary = $"<c:bar3DChart><c:barDir val='col'/><c:grouping val='clustered'/>{first}<c:axId val='1'/><c:axId val='2'/></c:bar3DChart>"
            Case "column-3d", "bar-3d", "cylinder-3d", "pyramid-3d"
                Dim direction = If(group = "bar-3d", "bar", "col")
                Dim shape = If(group = "cylinder-3d", "cylinder", If(group = "pyramid-3d", "pyramid", "box"))
                axes = FixtureAxes(1, 2, If(direction = "bar", "b", "l"), If(direction = "bar", "l", "b"))
                primary = $"<c:bar3DChart><c:barDir val='{direction}'/><c:grouping val='clustered'/>{first}{second}<c:shape val='{shape}'/><c:axId val='1'/><c:axId val='2'/></c:bar3DChart>"
            Case "line-3d", "line-3d-between", "area-3d"
                Dim tag = If(group = "area-3d", "area3DChart", "line3DChart")
                If group = "line-3d-between" Then axes = axes.Replace("</c:valAx>", "<c:crossBetween val='between'/></c:valAx>")
                primary = $"<c:{tag}>{first}{second}<c:axId val='1'/><c:axId val='2'/><c:axId val='3'/></c:{tag}>"
                axes &= "<c:serAx><c:axId val='3'/><c:scaling/><c:axPos val='b'/><c:crossAx val='2'/></c:serAx>"
            Case "pie-crowded-labels"
                title = ""
                legend = ""
                Dim values = NumericFixturePoints({90, 4, 2, 1, 1, 1, 1})
                Dim captions = {"Main segment", "Long international sales contract", "Infrastructure projects under review",
                    "Regional recurring service", "Field operations", "Renewal partners", "Channel leads in qualification"}
                Dim points = String.Concat(captions.Select(Function(caption, index) $"<c:pt idx='{index}'><c:v>{caption}</c:v></c:pt>"))
                primary = $"<c:pieChart><c:varyColors val='1'/><c:ser><c:idx val='0'/><c:order val='0'/>" &
                    $"<c:cat><c:strLit><c:ptCount val='7'/>{points}</c:strLit></c:cat><c:val>{values}</c:val></c:ser>" &
                    "<c:dLbls><c:dLblPos val='bestFit'/><c:showCatName val='1'/><c:showLeaderLines val='1'/></c:dLbls></c:pieChart>"
                axes = Nothing
            Case "pie-best-fit"
                title = ""
                legend = ""
                primary = $"<c:pieChart>{FixtureSeries("First", 0, {90, 8, 2})}" &
                    "<c:dLbls><c:dLblPos val='bestFit'/><c:showVal val='1'/></c:dLbls></c:pieChart>"
                axes = Nothing
            Case "pie-3d"
                primary = $"<c:pie3DChart><c:varyColors val='1'/>{first}</c:pie3DChart>"
                axes = Nothing
            Case "surface-3d", "surface-top", "surface-banded", "contour-banded"
                Dim tag = If(group = "surface-3d" OrElse group = "surface-banded", "surface3DChart", "surfaceChart")
                Dim bandFormats = ""
                If group.EndsWith("-banded", StringComparison.Ordinal) Then
                    first = FixtureSeries("Series A", 0, {0, 14, 29})
                    second = FixtureSeries("Series B", 1, {4, 10, 22})
                    axes = FixtureAxes(1, 2, "l", "b", 30).Replace("</c:valAx>", "<c:majorUnit val='10'/></c:valAx>")
                    bandFormats = "<c:bandFmts><c:bandFmt><c:idx val='1'/><c:spPr><a:solidFill><a:srgbClr val='E01987'/></a:solidFill></c:spPr></c:bandFmt></c:bandFmts>"
                End If
                primary = $"<c:{tag}>{first}{second}{bandFormats}<c:axId val='1'/><c:axId val='2'/><c:axId val='3'/></c:{tag}>"
                axes &= "<c:serAx><c:axId val='3'/><c:scaling/><c:axPos val='b'/><c:crossAx val='2'/></c:serAx>"
            Case "futureChart"
                primary = "<c:futureChart/>"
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
            chartStyle & "<c:chart>" & title &
            $"{chartView}<c:plotArea>{plotLayout}{primary}{secondary}{axes}</c:plotArea>{legend}{chartFlags}</c:chart>{chartFrame}</c:chartSpace>"
        Using input As New MemoryStream(Encoding.UTF8.GetBytes(content))
            chart.FeedData(input)
        End Using
    End Sub

    Private Shared Function FixtureAxisCaption(text As String, x As String, y As String, overlay As Boolean) As String
        Return $"<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></c:rich></c:tx>" &
            $"<c:layout><c:manualLayout><c:xMode val='edge'/><c:yMode val='edge'/><c:x val='{x}'/><c:y val='{y}'/></c:manualLayout></c:layout>" &
            $"<c:overlay val='{If(overlay, 1, 0)}'/></c:title>"
    End Function

    Private Shared Function FixtureChartGroup(id As Integer, name As String, transform As String, children As String,
                                              Optional attributes As String = Nothing) As String
        Return $"<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id='{id}' name='{name}'/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>" &
            $"<xdr:grpSpPr><a:xfrm {attributes}>{transform}</a:xfrm></xdr:grpSpPr>{children}</xdr:grpSp>"
    End Function

    Private Shared Function FixtureSeries(name As String, index As Integer, values As Integer(), Optional withoutCache As Boolean = False,
                                          Optional linkedCache As Boolean = False) As String
        Dim seriesValues = If(withoutCache, "<c:numRef><c:f>Data!$A$1:$A$3</c:f></c:numRef>", NumericFixturePoints(values))
        Dim categories = "<c:strLit><c:ptCount val='3'/><c:pt idx='0'><c:v>North &amp; West</c:v></c:pt>" &
            "<c:pt idx='1'><c:v>Center</c:v></c:pt><c:pt idx='2'><c:v>South</c:v></c:pt></c:strLit>"
        If linkedCache Then
            seriesValues = "<c:numRef><c:f>Data!$A$1:$A$3</c:f>" & seriesValues.Replace("numLit", "numCache") & "</c:numRef>"
            categories = "<c:strRef><c:f>Data!$B$1:$B$3</c:f>" & categories.Replace("strLit", "strCache") & "</c:strRef>"
        End If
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
