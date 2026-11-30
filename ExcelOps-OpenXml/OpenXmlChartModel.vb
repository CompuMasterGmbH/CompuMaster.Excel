Imports System.Globalization
Imports System.IO
Imports System.Xml.Linq

Namespace ExcelOps

    Friend NotInheritable Class OpenXmlChartModel
        Friend Shared ReadOnly ChartNamespace As XNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart"
        Friend Shared ReadOnly Art As XNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main"
        Friend NotInheritable Class PreferLinkedValues
            Friend Shared ReadOnly Instance As New PreferLinkedValues()
            Private Sub New()
            End Sub
        End Class
        Private Shared ReadOnly ThemeSlots As String() = {"lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"}

        Friend ReadOnly ReadReference As Func(Of String, String())
        Friend ReadOnly ReadPicture As Func(Of String, String)
        Friend ReadOnly ChartSpace As XElement
        Friend ReadOnly Chart As XElement
        Friend ReadOnly Plot As XElement
        Friend ReadOnly Palette As String()
        Friend ReadOnly Groups As Group()
        Friend ReadOnly PrimaryGroup As Group
        Friend ReadOnly ScatterOverlay As Group
        Friend ReadOnly NumericOverlay As Group
        Friend ReadOnly Axes As XElement()
        Friend ReadOnly Title As String
        Friend ReadOnly Categories As String()()
        Friend ReadOnly Count As Integer

        Friend Sub New(chartSpace As XElement, palette As String(), readReference As Func(Of String, String()), readPicture As Func(Of String, String))
            Me.ReadReference = readReference
            Me.ReadPicture = readPicture
            Me.ChartSpace = chartSpace
            Me.Palette = palette
            Chart = Child(chartSpace, "chart")
            Plot = Child(Chart, "plotArea")
            If Plot Is Nothing Then Throw New InvalidDataException("The chart has no plot area.")
            Groups = Plot.Elements().Where(Function(node) node.Name.Namespace = ChartNamespace AndAlso node.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal)).
                Select(Function(node) New Group(node, readReference)).ToArray()
            If Groups.Length = 0 Then Throw New NotSupportedException("The plot area contains no recognized chart group.")
            PrimaryGroup = If(Groups.FirstOrDefault(Function(group) Not group.HasNumericCoordinates), Groups(0))
            If Groups.Length = 2 AndAlso PrimaryGroup.Kind = "doughnutChart" Then
                ScatterOverlay = Groups.FirstOrDefault(Function(group) group.Kind = "scatterChart")
            End If
            If ScatterOverlay Is Nothing AndAlso Groups.Length <> 1 AndAlso Groups.Any(Function(g) g.IsCircular OrElse g.Kind = "radarChart") Then
                Throw New NotSupportedException("A pie, doughnut or radar group cannot be combined with other groups.")
            End If
            If Groups.Length <> 1 AndAlso Groups.Any(Function(group) group.IsSpatial) Then
                Throw New NotSupportedException("Three-dimensional and surface charts require a single chart group.")
            End If
            If Groups.Any(Function(g) g.Horizontal) AndAlso Groups.Any(Function(g) Not g.Horizontal) Then
                Throw New NotSupportedException("Mixed horizontal and vertical chart groups are not supported.")
            End If
            If ScatterOverlay Is Nothing AndAlso Groups.Length <> 1 AndAlso Groups.Any(Function(group) group.HasNumericCoordinates) Then
                Dim numeric = Groups.Where(Function(group) group.HasNumericCoordinates).ToArray()
                If numeric.Length <> 1 OrElse numeric.Length = Groups.Length OrElse PrimaryGroup.Horizontal Then
                    Throw New NotSupportedException("A scatter or bubble overlay requires vertical category groups and a single numeric group.")
                End If
                NumericOverlay = numeric(0)
            End If
            Axes = Plot.Elements().Where(Function(node) node.Name.Namespace = ChartNamespace AndAlso node.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal)).ToArray()
            If Axes.Any(Function(axis) axis.Name.LocalName <> "catAx" AndAlso axis.Name.LocalName <> "dateAx" AndAlso axis.Name.LocalName <> "valAx" AndAlso
                            (axis.Name.LocalName <> "serAx" OrElse Not Groups(0).IsSpatial)) Then
                Throw New NotSupportedException("Only category, date and value axes are supported.")
            End If
            If ScatterOverlay IsNot Nothing Then
                Dim xAxis = NumericAxis(True, ScatterOverlay)
                Dim yAxis = NumericAxis(False, ScatterOverlay)
                If Not Enabled(xAxis, "delete") OrElse Not Enabled(yAxis, "delete") Then
                    Throw New NotSupportedException("A scatter overlay on a doughnut chart requires hidden value axes.")
                End If
            End If
            If NumericOverlay IsNot Nothing Then
                Dim xAxis = NumericAxis(True, NumericOverlay)
                Dim yAxis = NumericAxis(False, NumericOverlay)
                Dim categoryAxisIds = Groups.Where(Function(group) group IsNot NumericOverlay).SelectMany(Function(group) group.AxisIds)
                If xAxis Is Nothing OrElse yAxis Is Nothing OrElse xAxis Is yAxis OrElse NumericOverlay.AxisIds.Intersect(categoryAxisIds).Any() Then
                    Throw New NotSupportedException("A scatter or bubble overlay requires separate numeric X and Y axes.")
                End If
            End If
            Dim series = Groups.SelectMany(Function(g) g.Series).ToArray()
            Dim titleElement = Child(Chart, "title")
            Dim seriesTitle = If(series.Length = 1, series(0).SourceName, Nothing)
            If titleElement IsNot Nothing Then
                Title = If(Child(titleElement, "tx") Is Nothing, If(seriesTitle, "Chart Title"), ReadText(titleElement, readReference))
            ElseIf Child(Chart, "autoTitleDeleted") IsNot Nothing AndAlso Not Enabled(Chart, "autoTitleDeleted") Then
                Title = seriesTitle
            End If
            Dim overlayGroup = If(NumericOverlay, ScatterOverlay)
            Dim categoryGroupSeries = If(overlayGroup Is Nothing, series,
                Groups.Where(Function(group) group IsNot overlayGroup).SelectMany(Function(group) group.Series).ToArray())
            Count = categoryGroupSeries.Select(Function(s) Math.Max(s.Values.Length, If(s.Categories.Length = 0, 0, s.Categories(0).Length))).DefaultIfEmpty().Max()
            Dim categorySeries = categoryGroupSeries.OrderByDescending(Function(s) s.Categories.Length).
                ThenByDescending(Function(s) If(s.Categories.Length = 0, 0, s.Categories(0).Length)).FirstOrDefault()
            Categories = If(categorySeries?.Categories, Array.Empty(Of String())())
        End Sub

        Friend NotInheritable Class Group
            Friend ReadOnly Xml As XElement
            Friend ReadOnly Kind As String
            Friend ReadOnly Grouping As String
            Friend ReadOnly Horizontal As Boolean
            Friend ReadOnly Series As SeriesData()
            Friend ReadOnly AxisIds As String()

            Friend Sub New(xml As XElement, readReference As Func(Of String, String()))
                Me.Xml = xml
                Kind = xml.Name.LocalName
                Select Case Kind
                    Case "barChart", "lineChart", "areaChart", "pieChart", "doughnutChart", "scatterChart", "bubbleChart",
                         "radarChart", "stockChart", "ofPieChart",
                         "bar3DChart", "line3DChart", "area3DChart", "pie3DChart", "surfaceChart", "surface3DChart"
                    Case Else
                        Throw New NotSupportedException($"Chart type '{Kind}' is not supported by the SVG renderer.")
                End Select
                Grouping = Value(xml, "grouping", If(Kind = "barChart", "clustered", "standard"))
                Select Case Grouping
                    Case "standard", "clustered", "stacked", "percentStacked"
                    Case Else
                        Throw New NotSupportedException($"Chart grouping '{Grouping}' is not supported.")
                End Select
                Horizontal = (Kind = "barChart" OrElse Kind = "bar3DChart") AndAlso Value(xml, "barDir", "col") = "bar"
                AxisIds = xml.Elements(ChartNamespace + "axId").Select(Function(id) CStr(id.Attribute("val"))).ToArray()
                Series = xml.Elements(ChartNamespace + "ser").OrderBy(Function(node) IntValue(node, "order", Integer.MaxValue)).
                    Select(Function(node, index) New SeriesData(node, index, readReference)).ToArray()
                If Series.Length = 0 AndAlso Kind <> "lineChart" Then Throw New NotSupportedException("The chart group contains no series.")
                If IsCircular AndAlso Kind <> "doughnutChart" AndAlso Series.Length <> 1 Then Throw New NotSupportedException("A pie chart must contain one series.")
                If Kind = "stockChart" AndAlso Series.Length <> 3 AndAlso Series.Length <> 4 Then
                    Throw New NotSupportedException("A stock group must contain high, low and close series, with an optional opening series.")
                End If
            End Sub

            Friend ReadOnly Property IsCircular As Boolean
                Get
                    Return Kind = "pieChart" OrElse Kind = "doughnutChart" OrElse Kind = "ofPieChart" OrElse Kind = "pie3DChart"
                End Get
            End Property

            Friend ReadOnly Property IsSpatial As Boolean
                Get
                    Return Kind.EndsWith("3DChart", StringComparison.Ordinal) OrElse Kind = "surfaceChart"
                End Get
            End Property

            Friend ReadOnly Property IsSurface As Boolean
                Get
                    Return Kind = "surfaceChart" OrElse Kind = "surface3DChart"
                End Get
            End Property

            Friend ReadOnly Property HasNumericCoordinates As Boolean
                Get
                    Return Kind = "scatterChart" OrElse Kind = "bubbleChart"
                End Get
            End Property

            Friend ReadOnly Property Stacked As Boolean
                Get
                    Return Grouping = "stacked" OrElse Grouping = "percentStacked"
                End Get
            End Property
        End Class

        Friend NotInheritable Class SeriesData
            Friend ReadOnly Xml As XElement
            Friend ReadOnly Name As String
            Friend ReadOnly SourceName As String
            Friend ReadOnly Values As Double?()
            Friend ReadOnly ValueFormat As String
            Friend ReadOnly XValues As Double?()
            Friend ReadOnly Sizes As Double?()
            Friend ReadOnly Categories As String()()
            Friend ReadOnly PointStyles As Dictionary(Of Integer, XElement)

            Friend Sub New(xml As XElement, order As Integer, readReference As Func(Of String, String()))
                Me.Xml = xml
                Dim savedName = ReadText(Child(xml, "tx"), readReference)
                SourceName = If(String.IsNullOrEmpty(savedName), Nothing, savedName)
                Name = If(SourceName, $"Series {order + 1}")
                Dim valueData = If(Child(xml, "val"), Child(xml, "yVal"))
                Values = ReadData(valueData, readReference).Select(AddressOf Number).ToArray()
                Dim valueCache = If(Child(valueData, "numLit"), Child(Child(valueData, "numRef"), "numCache"))
                ValueFormat = Child(valueCache, "formatCode")?.Value
                XValues = ReadData(Child(xml, "xVal"), readReference).Select(AddressOf Number).ToArray()
                Sizes = ReadData(Child(xml, "bubbleSize"), readReference).Select(AddressOf Number).ToArray()
                Dim cat = Child(xml, "cat")
                Dim multiLevel = Child(cat, "multiLvlStrRef")
                If multiLevel Is Nothing Then
                    Dim categories = ReadData(cat, readReference)
                    Me.Categories = If(categories.Length = 0, Array.Empty(Of String())(), {categories})
                Else
                    Dim cache = Child(multiLevel, "multiLvlStrCache")
                    If cache IsNot Nothing Then
                        Dim count = ReadPointCount(cache)
                        Me.Categories = cache.Elements(ChartNamespace + "lvl").Select(Function(level) ReadPoints(level, count)).ToArray()
                    ElseIf String.Equals(Child(multiLevel, "f")?.Value.Trim(), "#REF!", StringComparison.OrdinalIgnoreCase) Then
                        ' Excel keeps the cached series values and leaves the broken category labels blank.
                        Me.Categories = {New String(Values.Length - 1) {}}
                    Else
                        Throw New NotSupportedException("Multi-level categories require a saved chart cache.")
                    End If
                End If
                PointStyles = xml.Elements(ChartNamespace + "dPt").ToDictionary(Function(point) IntValue(point, "idx", -1))
            End Sub

            Friend Function ValueAt(index As Integer) As Double?
                Return If(index < Values.Length, Values(index), Nothing)
            End Function
        End Class

        Friend Shared Function ReadData(data As XElement, readReference As Func(Of String, String())) As String()
            If data Is Nothing Then Return Array.Empty(Of String)()
            For Each tag In {"num", "str"}
                Dim literal = Child(data, tag & "Lit")
                If literal IsNot Nothing Then Return ReadPoints(literal, ReadPointCount(literal))
                Dim reference = Child(data, tag & "Ref")
                If reference IsNot Nothing Then
                    Dim cache = Child(reference, tag & "Cache")
                    If cache IsNot Nothing AndAlso cache.Annotation(Of PreferLinkedValues)() Is Nothing Then
                        Return ReadPoints(cache, ReadPointCount(cache))
                    End If
                    Dim formula = Child(reference, "f")?.Value
                    If Not String.IsNullOrEmpty(formula) Then Return readReference(formula)
                End If
            Next
            Return Array.Empty(Of String)()
        End Function

        Private Shared Function ReadPointCount(cache As XElement) As Integer
            Dim count = IntValue(cache, "ptCount", -1)
            If count < 0 Then
                Dim maximum = cache.Elements(ChartNamespace + "pt").Select(Function(point) If(CType(point.Attribute("idx"), Integer?), -1)).DefaultIfEmpty(-1).Max()
                If maximum >= 1048576 Then Throw New InvalidDataException("The chart point index exceeds the worksheet row limit.")
                count = maximum + 1
            End If
            ' An Excel worksheet cannot supply more points in one contiguous range.
            If count > 1048576 Then Throw New InvalidDataException("The chart point count exceeds the worksheet row limit.")
            Return count
        End Function

        Private Shared Function ReadPoints(parent As XElement, count As Integer) As String()
            Dim points(count - 1) As String
            For Each point In parent.Elements(ChartNamespace + "pt")
                Dim index = CType(point.Attribute("idx"), Integer?)
                If Not index.HasValue OrElse index.Value < 0 OrElse index.Value >= count Then
                    Throw New InvalidDataException("The chart cache contains an invalid point index.")
                End If
                points(index.Value) = Child(point, "v")?.Value
            Next
            Return points
        End Function

        Friend Shared Function ReadText(node As XElement, readReference As Func(Of String, String())) As String
            If node Is Nothing Then Return Nothing
            Dim paragraphs = node.Descendants(Art + "p").Select(Function(p) String.Concat(p.Descendants(Art + "t").Select(Function(t) t.Value))).ToArray()
            If paragraphs.Length > 0 Then Return String.Join(vbLf, paragraphs)
            Dim literal = Child(node, "v")
            If literal IsNot Nothing Then Return literal.Value
            Return ReadData(If(Child(node, "tx"), node), readReference).FirstOrDefault()
        End Function

        Friend Function Axis(group As Group, kind As String) As XElement
            Return Axes.FirstOrDefault(Function(a) a.Name.LocalName = kind AndAlso group.AxisIds.Contains(Value(a, "axId")))
        End Function

        Friend Function CategoryAxis(group As Group) As XElement
            Return If(Axis(group, "catAx"), Axis(group, "dateAx"))
        End Function

        Friend Function NumericAxis(horizontal As Boolean, group As Group) As XElement
            Dim referenceIds = group.AxisIds
            Dim axesById = referenceIds.Select(Function(id) Axes.FirstOrDefault(Function(item) Value(item, "axId") = id)).
                Where(Function(item) item IsNot Nothing AndAlso item.Name = ChartNamespace + "valAx").ToArray()
            Dim known = axesById.FirstOrDefault(Function(axis) If(horizontal, Value(axis, "axPos") = "b" OrElse Value(axis, "axPos") = "t",
                                                                  Value(axis, "axPos") = "l" OrElse Value(axis, "axPos") = "r"))
            Return If(known, axesById.ElementAtOrDefault(If(horizontal, 0, 1)))
        End Function

        Friend Function Accent(index As Integer) As String
            Dim accentColor = Palette(4 + (index Mod 6))
            Dim cycle = index \ 6
            If cycle = 0 Then Return accentColor
            Return OpenXmlExcelDataOperations.ApplyChartTint(accentColor, If(cycle Mod 2 = 1, 0.4, -0.25))
        End Function

        Friend Function Fill(shape As XElement, fallback As String) As String
            If shape?.Element(Art + "noFill") IsNot Nothing Then Return "none"
            Return ResolveColor(shape?.Element(Art + "solidFill")?.Elements().FirstOrDefault(), fallback)
        End Function

        Friend Function ResolveColor(color As XElement, fallback As String) As String
            If color Is Nothing Then Return fallback
            Dim rgb = CStr(color.Attribute("val"))
            Select Case color.Name.LocalName
                Case "schemeClr"
                    Dim mapping = ChartSpace.Element(ChartNamespace + "clrMapOvr")
                    rgb = If(CStr(mapping?.Attribute(rgb)), rgb)
                    Select Case rgb
                        Case "tx1" : rgb = "dk1"
                        Case "bg1" : rgb = "lt1"
                        Case "tx2" : rgb = "dk2"
                        Case "bg2" : rgb = "lt2"
                    End Select
                    Dim index = Array.IndexOf(ThemeSlots, rgb)
                    If index < 0 Then Return fallback
                    rgb = Palette(index).Substring(1)
                Case "sysClr"
                    rgb = CStr(color.Attribute("lastClr"))
                Case "srgbClr"
                Case Else
                    Return fallback
            End Select
            Dim encoded As Integer
            If rgb Is Nothing OrElse rgb.Length <> 6 OrElse Not Integer.TryParse(rgb, NumberStyles.HexNumber, CultureInfo.InvariantCulture, encoded) Then Return fallback
            Dim tint = Number(CStr(color.Element(Art + "tint")?.Attribute("val")))
            Dim shade = Number(CStr(color.Element(Art + "shade")?.Attribute("val")))
            Dim result = OpenXmlExcelDataOperations.ApplyChartTint("#" & rgb, If(tint.HasValue, 1 - tint.Value / 100000, If(shade.HasValue, shade.Value / 100000 - 1, 0)))
            Dim modulation = Number(CStr(color.Element(Art + "lumMod")?.Attribute("val"))).GetValueOrDefault(100000) / 100000
            Dim offset = Number(CStr(color.Element(Art + "lumOff")?.Attribute("val"))).GetValueOrDefault() / 100000
            Return ExcelDataOperationsBase.ApplyLuminance(result, modulation, offset)
        End Function

        Friend Shared Function Child(node As XElement, name As String) As XElement
            Return node?.Element(ChartNamespace + name)
        End Function

        Friend Shared Function Value(node As XElement, name As String, Optional fallback As String = Nothing) As String
            Return If(CStr(Child(node, name)?.Attribute("val")), fallback)
        End Function

        Friend Shared Function IntValue(node As XElement, name As String, fallback As Integer) As Integer
            Dim value As Integer
            Return If(Integer.TryParse(OpenXmlChartModel.Value(node, name), NumberStyles.Integer, CultureInfo.InvariantCulture, value), value, fallback)
        End Function

        Friend Shared Function Number(value As String) As Double?
            Dim result As Double
            If Double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, result) AndAlso
                Not Double.IsNaN(result) AndAlso Not Double.IsInfinity(result) Then Return result
            Return Nothing
        End Function

        Friend Shared Function Enabled(node As XElement, name As String) As Boolean
            Dim flag = Child(node, name)
            Return flag IsNot Nothing AndAlso Value(node, name, "1") <> "0" AndAlso Value(node, name) <> "false"
        End Function
    End Class

End Namespace
