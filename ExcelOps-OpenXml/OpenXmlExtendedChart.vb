Imports System.Globalization
Imports System.IO
Imports System.Text
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps
    Friend NotInheritable Partial Class OpenXmlExtendedChart
        Friend Shared ReadOnly ChartExNamespace As XNamespace = "http://schemas.microsoft.com/office/drawing/2014/chartex"
        Private Shared ReadOnly Svg As XNamespace = "http://www.w3.org/2000/svg"
        Private ReadOnly _chart As XElement
        Private ReadOnly _plot As XElement
        Private ReadOnly _series As SeriesData()
        Private ReadOnly _layout As String
        Private ReadOnly _pareto As Boolean
        Private ReadOnly _mapSource As IChartMapRegionSource
        Friend ReadOnly Title As String

        Friend Sub New(root As XElement, readReference As Func(Of String, Boolean, String()()), mapSource As IChartMapRegionSource)
            _mapSource = If(mapSource, NaturalEarthChartCountries.Instance)
            _chart = Node(root, "chart")
            _plot = Node(_chart, "plotArea")
            Dim records = Node(Node(_plot, "plotAreaRegion"), "series")?.Parent?.Elements(ChartExNamespace + "series").ToArray()
            If records Is Nothing OrElse records.Length = 0 Then Throw New InvalidDataException("The extended chart has no series.")
            Dim titleNode = Node(_chart, "title")
            Title = TextOf(titleNode)
            If titleNode IsNot Nothing AndAlso Title.Length = 0 Then
                Title = If(CultureInfo.CurrentUICulture.TwoLetterISOLanguageName = "de", "Diagrammtitel", "Chart Title")
            End If
            Dim data = Node(root, "chartData")?.Elements(ChartExNamespace + "data").ToDictionary(Function(item) CStr(item.Attribute("id")), StringComparer.Ordinal)
            _pareto = records.Any(Function(item) CStr(item.Attribute("layoutId")) = "paretoLine")
            records = records.Where(Function(item) CStr(item.Attribute("layoutId")) <> "paretoLine").ToArray()
            Dim layouts = records.Select(Function(item) CStr(item.Attribute("layoutId"))).Distinct().ToArray()
            If layouts.Length <> 1 Then Throw New NotSupportedException("The extended chart requires series with the same layout.")
            _layout = layouts(0)
            Select Case _layout
                Case "clusteredColumn", "waterfall", "funnel", "boxWhisker", "treemap", "sunburst", "regionMap"
                Case Else
                    Throw New NotSupportedException($"Extended chart layout '{_layout}' is not supported.")
            End Select
            If _layout <> "boxWhisker" AndAlso records.Length <> 1 Then Throw New NotSupportedException($"Extended chart layout '{_layout}' currently requires one data series.")
            _series = records.Select(Function(item, index) New SeriesData(item, data, readReference, index)).ToArray()
        End Sub

        Friend Function Render(name As String, width As Double, height As Double, font As String, palette As String()) As Byte()
            Dim root As New XElement(Svg + "svg", A("width", width), A("height", height), New XAttribute("viewBox", $"0 0 {N(width)} {N(height)}"),
                                     New XAttribute("role", "img"), New XAttribute("font-family", font & ", Arial, sans-serif"),
                                     New XElement(Svg + "title", If(String.IsNullOrEmpty(Title), name, Title)))
            Rectangle(root, New Box(0, 0, width, height), palette(0), "#D9D9D9")
            If Not String.IsNullOrEmpty(Title) Then WriteLabel(root, width / 2, 28, Title, "middle", 22)
            Dim top = If(String.IsNullOrEmpty(Title), 12.0, 47.0)
            Dim useFinancialMargins = _layout = "waterfall" OrElse _layout = "boxWhisker"
            Dim left = If(useFinancialMargins, 28.0, 42.0)
            Dim right = If(_pareto, 45.0, If(useFinancialMargins, 10.0, 20.0))
            If _layout = "waterfall" AndAlso Node(_chart, "legend") IsNot Nothing Then
                DrawWaterfallLegend(root, width, top, palette)
                top += 30
            End If
            Dim area As New Box(left, top, Math.Max(1, width - left - right), Math.Max(1, height - top - If(useFinancialMargins, 30, 44)))
            Select Case _layout
                Case "clusteredColumn"
                    DrawDistribution(root, area, palette)
                Case "waterfall"
                    DrawWaterfall(root, area, palette)
                Case "funnel"
                    Dim funnelTop = If(String.IsNullOrEmpty(Title), 8, top)
                    DrawFunnel(root, New Box(9, funnelTop, Math.Max(1, width - 18), Math.Max(1, height - funnelTop - 8)), palette)
                Case "boxWhisker"
                    DrawBoxes(root, area, palette)
                Case "regionMap"
                    DrawMap(root, New Box(12, top, Math.Max(1, width - 24), Math.Max(1, height - top - 17)), palette)
                Case "treemap", "sunburst"
                    Dim hierarchy = BuildHierarchy(_series(0))
                    Dim bounds As New Box(12, top, Math.Max(1, width - 24), Math.Max(1, height - top - 17))
                    If _layout = "treemap" Then
                        DrawTreemap(root, hierarchy, bounds, palette)
                    Else
                        DrawSunburst(root, hierarchy, bounds, palette)
                    End If
            End Select
            Return Encoding.UTF8.GetBytes(root.ToString(SaveOptions.DisableFormatting))
        End Function

        Private NotInheritable Class SeriesData
            Friend ReadOnly Node As XElement
            Friend ReadOnly Label As String
            Friend ReadOnly Values As Double?()
            Friend ReadOnly Levels As String()()
            Friend ReadOnly ColorCategories As String()

            Friend Sub New(source As XElement, data As Dictionary(Of String, XElement), readReference As Func(Of String, Boolean, String()()), index As Integer)
                Node = source
                Label = TextOf(OpenXmlExtendedChart.Node(source, "tx"))
                If String.IsNullOrEmpty(Label) Then Label = $"Series {index + 1}"
                Dim id = CStr(OpenXmlExtendedChart.Node(source, "dataId")?.Attribute("val"))
                Dim record As XElement = Nothing
                If id Is Nothing OrElse data Is Nothing OrElse Not data.TryGetValue(id, record) Then
                    Throw New InvalidDataException("The extended chart series references an unknown data ID.")
                End If
                Dim valueDimension = record.Elements(ChartExNamespace + "numDim").FirstOrDefault(
                    Function(item) {"val", "size", "colorVal"}.Contains(CStr(item.Attribute("type"))))
                Dim textColor = record.Elements(ChartExNamespace + "strDim").FirstOrDefault(Function(item) CStr(item.Attribute("type")) = "colorStr")
                If valueDimension Is Nothing AndAlso textColor Is Nothing Then Throw New NotSupportedException("The extended chart series has no value, size or color dimension.")
                Dim numeric = ReadDimension(valueDimension, readReference)
                If numeric.Length > 1 Then Throw New NotSupportedException("An extended chart value dimension must contain one level.")
                Values = If(numeric.FirstOrDefault(), Array.Empty(Of String)()).Select(AddressOf Number).ToArray()
                ColorCategories = If(ReadDimension(textColor, readReference).FirstOrDefault(), Array.Empty(Of String)())
                Dim categories = record.Elements().FirstOrDefault(Function(item) CStr(item.Attribute("type")) = "cat")
                Levels = ReadDimension(categories, readReference)
            End Sub

            Friend Function Category(index As Integer) As String
                If Levels.Length = 0 OrElse index >= Levels(Levels.Length - 1).Length Then Return (index + 1).ToString(CultureInfo.InvariantCulture)
                Return If(Levels(Levels.Length - 1)(index), String.Empty)
            End Function
        End Class

        Private Shared Function ReadDimension(dimension As XElement, readReference As Func(Of String, Boolean, String()())) As String()()
            If dimension Is Nothing Then Return Array.Empty(Of String())()
            Dim cached = dimension.Elements(ChartExNamespace + "level").ToArray()
            Dim formula = Node(dimension, "f")
            If cached.Length = 0 Then
                If String.IsNullOrWhiteSpace(formula?.Value) Then Return {Array.Empty(Of String)()}
                Return readReference(formula.Value, CStr(formula.Attribute("dir")) = "row")
            End If
            ' The ChartEx cache orders levels from the labels nearest to the axis towards the root.
            Return cached.Reverse().Select(AddressOf ReadCacheLevel).ToArray()
        End Function

        Private Shared Function ReadCacheLevel(level As XElement) As String()
            Dim points = level.Elements(ChartExNamespace + "pt").ToArray()
            Dim greatest = points.Select(Function(point) If(CType(point.Attribute("idx"), Integer?), -1)).DefaultIfEmpty(-1).Max()
            If greatest >= 1048576 Then Throw New InvalidDataException("The extended chart data index exceeds the worksheet row limit.")
            Dim count = If(CType(level.Attribute("ptCount"), Integer?), greatest + 1)
            If count < 0 OrElse count > 1048576 Then Throw New InvalidDataException("The extended chart data count exceeds the worksheet row limit.")
            Dim result(count - 1) As String
            For Each point In points
                Dim index = If(CType(point.Attribute("idx"), Integer?), -1)
                If index < 0 OrElse index >= count Then Throw New InvalidDataException("The extended chart cache contains an invalid point index.")
                result(index) = point.Value
            Next
            Return result
        End Function

        Private Shared Function Node(parent As XElement, name As String) As XElement
            Return parent?.Element(ChartExNamespace + name)
        End Function

        Private Shared Function TextOf(parent As XElement) As String
            If parent Is Nothing Then Return String.Empty
            Dim rich = String.Concat(parent.Descendants(Art + "t").Select(Function(item) item.Value))
            Return If(rich.Length > 0, rich, If(parent.Descendants(ChartExNamespace + "v").FirstOrDefault()?.Value, String.Empty))
        End Function

        Private Shared Function Accent(palette As String(), index As Integer) As String
            Return OpenXmlExcelDataOperations.ApplyChartTint(palette(4 + index Mod 6), If(index < 6, 0, If((index \ 6) Mod 2 = 0, -0.2, 0.32)))
        End Function

        Private Shared Function A(name As String, value As Double) As XAttribute
            Return New XAttribute(name, N(value))
        End Function

        Private Shared Function N(value As Double) As String
            Return value.ToString("0.###", CultureInfo.InvariantCulture)
        End Function

        Private Shared Sub Rectangle(target As XElement, bounds As Box, fill As String, Optional stroke As String = "none")
            target.Add(New XElement(Svg + "rect", A("x", bounds.Left), A("y", bounds.Top), A("width", Math.Max(0, bounds.Width)), A("height", Math.Max(0, bounds.Height)),
                                    New XAttribute("fill", fill), New XAttribute("stroke", stroke)))
        End Sub

        Private Shared Sub Segment(target As XElement, x1 As Double, y1 As Double, x2 As Double, y2 As Double, stroke As String)
            target.Add(New XElement(Svg + "line", A("x1", x1), A("y1", y1), A("x2", x2), A("y2", y2), New XAttribute("stroke", stroke)))
        End Sub

        Private Shared Sub WriteLabel(target As XElement, x As Double, y As Double, value As String, Optional align As String = "middle",
                                      Optional size As Double = 12, Optional color As String = "#595959", Optional fullLabel As String = Nothing)
            If String.IsNullOrEmpty(value) Then Return
            Dim label As New XElement(Svg + "text", A("x", x), A("y", y), A("font-size", size), New XAttribute("fill", color),
                                     New XAttribute("text-anchor", align), value)
            If fullLabel IsNot Nothing AndAlso fullLabel <> value Then label.Add(New XAttribute("aria-label", fullLabel))
            target.Add(label)
        End Sub

        Private Structure Box
            Friend ReadOnly Left As Double
            Friend ReadOnly Top As Double
            Friend ReadOnly Width As Double
            Friend ReadOnly Height As Double

            Friend Sub New(left As Double, top As Double, width As Double, height As Double)
                Me.Left = left
                Me.Top = top
                Me.Width = width
                Me.Height = height
            End Sub

            Friend ReadOnly Property Bottom As Double
                Get
                    Return Top + Height
                End Get
            End Property
        End Structure
    End Class
End Namespace
