Imports System.IO
Imports System.Text
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest
    Private Shared ReadOnly ChartExNs As XNamespace = "http://schemas.microsoft.com/office/drawing/2014/chartex"

    <TestCase("funnel", "rect", 5)>
    <TestCase("waterfall", "rect", 5)>
    <TestCase("clusteredColumn", "rect", 3)>
    <TestCase("paretoLine", "polyline", 1)>
    <TestCase("boxWhisker", "rect", 3)>
    <TestCase("treemap", "rect", 7)>
    <TestCase("sunburst", "path", 6)>
    Public Sub OpenXmlChartExport_RendersExtendedLayouts(kind As String, element As String, count As Integer)
        Using workbook = ExtendedChartWorkbook(kind, savedCache:=True)
            Dim image = workbook.ExportWorksheetCharts("Data").Single()
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(image.ToArray()))
            Assert.That(image.Name, [Is].EqualTo("Synthetic extended chart"))
            Assert.That(CStr(svg.Attribute("viewBox")), [Is].EqualTo("0 0 480 320"))
            Assert.That(svg.Elements(SvgNs + element).Count(), [Is].EqualTo(count))
            If kind = "paretoLine" Then
                Dim marks = CStr(svg.Elements(SvgNs + "polyline").Single().Attribute("points")).Split(" "c)
                Assert.That(marks.Length, [Is].EqualTo(2))
                Assert.That(svg.Elements(SvgNs + "text").Select(Function(label) label.Value), Does.Contain("100%"))
            End If
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_FilledMapsUseLocalRegions()
        Using workbook = ExtendedChartWorkbook("regionMap", savedCache:=True)
            Assert.That(Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportWorksheetCharts("Data")).Message, Does.Contain("boundary source"))
            Dim maps As New SyntheticMapBoundaries()
            Dim rendering As New ChartExportOptions With {.MapRegionSource = maps}
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data", rendering).Single().ToArray()))
            Dim regions = svg.Elements(SvgNs + "path").ToArray()
            Assert.That(regions.Length, [Is].EqualTo(4))
            Assert.That(regions.Select(Function(region) CStr(region.Attribute("fill-rule"))).Distinct().Single(), [Is].EqualTo("evenodd"))
            Assert.That(regions.Select(Function(region) CStr(region.Attribute("fill"))).Distinct().Count(), [Is].EqualTo(4))
            Assert.That(regions.Select(Function(region) region.Element(SvgNs + "title").Value), Does.Contain("Leaf 4 8"))
            Assert.That(maps.RegionNames, [Is].EqualTo({"Leaf 1", "Leaf 2", "Leaf 3", "Leaf 4"}))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_RendersKnownCountriesWithoutAProvider()
        Using workbook = ExtendedChartWorkbook("regionMap", savedCache:=True, countryNames:=True)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim paths = svg.Elements(SvgNs + "path").ToArray()
            Assert.That(paths, Has.Length.EqualTo(4))
            Assert.That(paths.Select(Function(path) path.Element(SvgNs + "title").Value),
                        [Is].EqualTo({"Deutschland 1", "FRA 2", "ITA 4", "Austria 8"}))
            Assert.That(paths.All(Function(path) CStr(path.Attribute("d")).Length > 200), [Is].True)
        End Using
    End Sub

    Private NotInheritable Class SyntheticMapBoundaries
        Implements IChartMapRegionSource

        Friend ReadOnly RegionNames As New List(Of String)

        Public Function GetBoundaries(regionHierarchy As IReadOnlyList(Of String)) As IEnumerable(Of IReadOnlyList(Of (X As Double, Y As Double))) Implements IChartMapRegionSource.GetBoundaries
            RegionNames.Add(regionHierarchy.Last())
            Dim x = (RegionNames.Count - 1) * 2.0
            Dim ring As (X As Double, Y As Double)() = {(x, 0.0), (x, 1.0), (x + 1, 1.0), (x + 1, 0.0)}
            Return {DirectCast(ring, IReadOnlyList(Of (X As Double, Y As Double)))}
        End Function
    End Class

    <Test>
    Public Sub OpenXmlChartExport_ExtendedHierarchiesUseDefinedRectangleReferences()
        Using workbook = ExtendedChartWorkbook("sunburst", savedCache:=False)
            Dim image = workbook.ExportWorksheetCharts("Data").Single()
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(image.ToArray()))
            Assert.That(svg.Elements(SvgNs + "path").Count(), [Is].EqualTo(6))
            Assert.That(svg.Elements(SvgNs + "text").Select(Function(label) label.Value), Does.Contain("Parent A"))
            Assert.That(svg.Elements(SvgNs + "text").Select(Function(label) label.Value), Does.Contain("Leaf 1"))
            Dim options As New HtmlSheetExportOptions With {.ChartOutputMode = HtmlChartOutputMode.Embed}
            Assert.That(workbook.ExportSheetToHtml("Data", options).ToString(), Does.Contain("data:image/svg+xml;base64,"))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_ExtendedChartsUseCurrentValuesForCachedReferencesOnRequest()
        Using workbook = ExtendedChartWorkbook("sunburst", savedCache:=True, linkedCache:=True)
            workbook.WriteCellValue("Data", 0, 1, "A changed leaf")
            workbook.WriteCellValue("Data", 0, 2, 12)
            Dim options As New ChartExportOptions With {.UseCurrentWorksheetValues = True}
            Dim current = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data", options).Single().ToArray()))
            Dim saved = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Assert.That(current.Elements(SvgNs + "text").Select(Function(item) item.Value), Does.Contain("A changed leaf"))
            Assert.That(saved.Elements(SvgNs + "text").Select(Function(item) item.Value), Does.Not.Contain("A changed leaf"))
            Assert.That(CStr(current.Elements(SvgNs + "path").First().Attribute("d")),
                        [Is].Not.EqualTo(CStr(saved.Elements(SvgNs + "path").First().Attribute("d"))))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlChartExport_FitsFunnelLabelsToTheirColumns()
        Using workbook = ExtendedChartWorkbook("funnel", savedCache:=True, longFunnelLabels:=True)
            Dim svg = XElement.Parse(Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Data").Single().ToArray()))
            Dim bars = svg.Elements(SvgNs + "rect").Skip(1).ToArray()
            Assert.That(bars.Select(Function(bar) CStr(bar.Attribute("fill"))).Distinct().Count(), [Is].EqualTo(1))
            Dim labels = svg.Elements(SvgNs + "text").ToArray()
            Dim category = labels.Single(Function(item) CStr(item.Attribute("aria-label")) = "Infrastructure projects with long delivery contracts")
            Assert.That(category.Value, Does.EndWith("…"))
            Assert.That(CStr(category.Attribute("text-anchor")), [Is].EqualTo("end"))
            Assert.That(CDbl(category.Attribute("x")), [Is].LessThan(CDbl(bars(0).Attribute("x"))))
            Assert.That(labels.Select(Function(item) item.Value), Does.Contain("2").And.Not.Contain("1"))
        End Using
    End Sub

    Private Shared Function ExtendedChartWorkbook(kind As String, savedCache As Boolean, Optional linkedCache As Boolean = False,
                                                   Optional countryNames As Boolean = False, Optional longFunnelLabels As Boolean = False) As OpenXmlExcelDataOperations
        Dim categorical = kind <> "clusteredColumn" AndAlso kind <> "paretoLine"
        Dim hierarchy = kind = "sunburst" OrElse kind = "treemap"
        Dim layout = If(kind = "paretoLine", "clusteredColumn", kind)
        Dim values = {"1", "2", "4", "8"}
        Dim parents = {"Parent A", "Parent A", "Parent B", "Parent B"}
        Dim labels = If(kind = "boxWhisker", {"East", "East", "West", "West"}, {"Leaf 1", "Leaf 2", "Leaf 3", "Leaf 4"})
        If countryNames Then labels = {"Deutschland", "FRA", "ITA", "Austria"}
        If longFunnelLabels Then
            labels = {"Core sales", "International wholesale contracts", "Infrastructure projects with long delivery contracts", "New leads"}
            values = {"90", "4", "2", "1"}
        End If
        Dim valueReference = "_xlchart.v1.1"
        Dim categoryReference = "_xlchart.v1.2"
        Dim numeric = New XElement(ChartExNs + "numDim", New XAttribute("type", If(hierarchy, "size", If(kind = "regionMap", "colorVal", "val"))))
        Dim text = New XElement(ChartExNs + "strDim", New XAttribute("type", "cat"))
        If Not savedCache OrElse linkedCache Then
            numeric.Add(New XElement(ChartExNs + "f", valueReference))
            text.Add(New XElement(ChartExNs + "f", categoryReference))
        End If
        If savedCache Then
            numeric.Add(ExtendedChartCache(values))
            text.Add(ExtendedChartCache(labels))
            If hierarchy Then text.Add(ExtendedChartCache(parents))
        End If
        Dim data = New XElement(ChartExNs + "data", New XAttribute("id", "0"), numeric)
        If categorical Then data.Add(text)
        Dim series = New XElement(ChartExNs + "series", New XAttribute("layoutId", layout), New XElement(ChartExNs + "dataId", New XAttribute("val", "0")))
        If layout = "clusteredColumn" Then
            series.Add(New XElement(ChartExNs + "layoutPr", New XElement(ChartExNs + "binning", New XElement(ChartExNs + "binCount", "2"))))
        End If
        Dim region = New XElement(ChartExNs + "plotAreaRegion", series)
        If kind = "paretoLine" Then region.Add(New XElement(ChartExNs + "series", New XAttribute("layoutId", "paretoLine"), New XAttribute("ownerIdx", "0")))
        Dim chartSpace = New XElement(ChartExNs + "chartSpace",
            New XElement(ChartExNs + "chartData", data),
            New XElement(ChartExNs + "chart",
                New XElement(ChartExNs + "title", New XElement(ChartExNs + "tx", New XElement(ChartExNs + "txData", New XElement(ChartExNs + "v", "Synthetic extended chart")))),
                New XElement(ChartExNs + "plotArea", region)))

        Using output As New MemoryStream()
            Using document = SpreadsheetDocument.Create(output, SpreadsheetDocumentType.Workbook)
                Dim book = document.AddWorkbookPart()
                Dim worksheet = book.AddNewPart(Of WorksheetPart)()
                Dim drawing = worksheet.AddNewPart(Of DrawingsPart)()
                Dim chart = drawing.AddNewPart(Of ExtendedChartPart)()
                Dim rows As New SheetData()
                For index = 0 To labels.Length - 1
                    Dim rowNumber = (index + 1).ToString(Globalization.CultureInfo.InvariantCulture)
                    rows.Append(New Row(
                        New Cell() With {.CellReference = "A" & rowNumber, .DataType = CellValues.InlineString, .InlineString = New InlineString(New Text(parents(index)))},
                        New Cell() With {.CellReference = "B" & rowNumber, .DataType = CellValues.InlineString, .InlineString = New InlineString(New Text(labels(index)))},
                        ValueCell("C" & rowNumber, CInt(values(index)))) With {.RowIndex = CUInt(index + 1)})
                Next
                worksheet.Worksheet = New Worksheet(rows, New Drawing() With {.Id = worksheet.GetIdOfPart(drawing)})
                book.Workbook = New Workbook(New Sheets(New Sheet() With {.Name = "Data", .Id = book.GetIdOfPart(worksheet), .SheetId = 1UI}))
                If Not savedCache OrElse linkedCache Then
                    book.Workbook.Append(New DefinedNames(New DefinedName("Data!$C$1:$C$4") With {.Name = valueReference, .Hidden = True},
                                                         New DefinedName("Data!$A$1:$B$4") With {.Name = categoryReference, .Hidden = True}))
                End If
                Dim relation = drawing.GetIdOfPart(chart)
                Dim drawingXml = "<xdr:wsDr xmlns:xdr='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing' xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' " &
                    "xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006' xmlns:cx='http://schemas.microsoft.com/office/drawing/2014/chartex'>" &
                    "<xdr:absoluteAnchor><xdr:pos x='0' y='0'/><xdr:ext cx='4572000' cy='3048000'/><mc:AlternateContent><mc:Choice Requires='cx'><xdr:graphicFrame>" &
                    "<xdr:nvGraphicFramePr><xdr:cNvPr id='2' name='Native extended chart'/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>" &
                    "<xdr:xfrm><a:off x='0' y='0'/><a:ext cx='4572000' cy='3048000'/></xdr:xfrm>" &
                    $"<a:graphic><a:graphicData uri='{ChartExNs}'><cx:chart r:id='{relation}'/></a:graphicData></a:graphic>" &
                    "</xdr:graphicFrame></mc:Choice><mc:Fallback/></mc:AlternateContent><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"
                Using input As New MemoryStream(Encoding.UTF8.GetBytes(drawingXml))
                    drawing.FeedData(input)
                End Using
                Using input As New MemoryStream(Encoding.UTF8.GetBytes(chartSpace.ToString(SaveOptions.DisableFormatting)))
                    chart.FeedData(input)
                End Using
            End Using
            Return New OpenXmlExcelDataOperations(output.ToArray(), New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True})
        End Using
    End Function

    Private Shared Function ExtendedChartCache(values As String()) As XElement
        Return New XElement(ChartExNs + "level", New XAttribute("ptCount", values.Length),
               values.Select(Function(text, index) New XElement(ChartExNs + "pt", New XAttribute("idx", index), text)))
    End Function
End Class
