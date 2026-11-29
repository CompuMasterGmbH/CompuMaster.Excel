Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps

    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private Function NumericScales(width As Double, height As Double) As (XAxis As XElement, XScale As AxisScale, YAxis As XElement, YScale As AxisScale)
            Dim group = _chart.Groups(0)
            Dim xAxis = _chart.NumericAxis(True)
            Dim yAxis = _chart.NumericAxis(False)
            Dim xValues = group.Series.SelectMany(Function(series) Enumerable.Range(0, series.Values.Length).
                Select(Function(index) If(series.Values(index).HasValue, NumericX(series, index), Nothing)))
            Dim yValues = group.Series.SelectMany(Function(series) series.Values.
                Select(Function(value, index) If(NumericX(series, index).HasValue, value, Nothing)))
            Return (xAxis, New AxisScale(xAxis, xValues, width,
                                        automaticFit:=AutoValueAxisFit.Numeric, horizontalFit:=True),
                    yAxis, New AxisScale(yAxis, yValues, height, tickSpacing:=VerticalValueTickSpacing, automaticFit:=AutoValueAxisFit.Numeric))
        End Function

        Private Shared Function NumericX(series As SeriesData, index As Integer) As Double?
            If series.XValues.Length = 0 Then Return index + 1.0
            Return If(index < series.XValues.Length, series.XValues(index), Nothing)
        End Function

        Private Sub DrawNumeric()
            Dim group = _chart.Groups(0)
            Dim axes = NumericScales(_plot.Width, _plot.Height)
            DrawValueAxis(axes.XAxis, axes.XScale, True, False, ValuePosition(axes.YScale.CrossingValue(axes.YAxis), axes.YScale, False))
            DrawValueAxis(axes.YAxis, axes.YScale, False, True, ValuePosition(axes.XScale.CrossingValue(axes.XAxis), axes.XScale, True))
            StartPlotClip()
            If group.Kind = "bubbleChart" Then
                DrawBubbles(group, axes.XScale, axes.YScale)
            Else
                DrawScatter(group, axes.XScale, axes.YScale)
            End If
            DrawNumericAnnotations(group, axes.XScale, axes.YScale)
            _writer.WriteEndElement()

            For Each series In group.Series
                If Child(series.Xml, "dLbls") Is Nothing AndAlso Child(group.Xml, "dLbls") Is Nothing Then Continue For
                For index = 0 To series.Values.Length - 1
                    Dim x = NumericX(series, index)
                    Dim y = series.Values(index)
                    If Not x.HasValue OrElse Not y.HasValue OrElse Not axes.XScale.Contains(x.Value) OrElse Not axes.YScale.Contains(y.Value) Then Continue For
                    Dim label = DataLabel(group, series, index, y.Value, Nothing, FormatNumber(x.Value, AxisFormat(axes.XAxis, axes.XScale)),
                                          If(index < series.Sizes.Length, series.Sizes(index), Nothing))
                    If label.Text.Length > 0 Then DrawPointDataLabel(label, ValuePosition(x.Value, axes.XScale, True), ValuePosition(y.Value, axes.YScale, False))
                Next
            Next
        End Sub

        Private Shared Function ScatterLines(group As Group) As Boolean
            Dim style = Value(group.Xml, "scatterStyle", "marker")
            Return style = "line" OrElse style = "lineMarker" OrElse style = "smooth" OrElse style = "smoothMarker"
        End Function

        Private Sub DrawScatter(group As Group, xScale As AxisScale, yScale As AxisScale)
            Dim style = Value(group.Xml, "scatterStyle", "marker")
            Dim defaultMarkers = style = "marker" OrElse style = "lineMarker" OrElse style = "smoothMarker"
            Dim defaultSmooth = style = "smooth" OrElse style = "smoothMarker"
            Dim span = Value(_chart.Chart, "dispBlanksAs", "gap") = "span"
            For index = 0 To group.Series.Length - 1
                Dim series = group.Series(index)
                Dim color = SeriesColor(group, series, index)
                Dim marker = Child(series.Xml, "marker")
                Dim markerStyle = Value(marker, "symbol", If(defaultMarkers, "circle", "none"))
                Dim lineStyle = Child(series.Xml, "spPr")?.Element(Art + "ln")
                Dim showLine = ScatterLines(group) AndAlso lineStyle?.Element(Art + "noFill") Is Nothing
                Dim smooth = If(Child(series.Xml, "smooth") Is Nothing, defaultSmooth, Enabled(series.Xml, "smooth"))
                Dim stroke = If(Number(CStr(lineStyle?.Attribute("w"))), 28575) / 9525
                Dim segment As New List(Of (X As Double, Y As Double, Baseline As Double))
                Dim markers As New List(Of (Index As Integer, X As Double, Y As Double))
                For point = 0 To series.Values.Length - 1
                    Dim x = NumericX(series, point)
                    Dim y = series.Values(point)
                    If Not x.HasValue OrElse Not y.HasValue OrElse Not xScale.CanPlot(x.Value) OrElse Not yScale.CanPlot(y.Value) Then
                        If showLine AndAlso Not span Then
                            DrawSegment(segment, color, False, stroke, lineStyle, smooth)
                            segment.Clear()
                        End If
                        Continue For
                    End If
                    Dim xPosition = ValuePosition(x.Value, xScale, True)
                    Dim yPosition = ValuePosition(y.Value, yScale, False)
                    If showLine Then segment.Add((xPosition, yPosition, 0))
                    If markerStyle <> "none" Then markers.Add((point, xPosition, yPosition))
                Next
                If showLine Then DrawSegment(segment, color, False, stroke, lineStyle, smooth)
                For Each point In markers
                    DrawMarker(marker, markerStyle, point.X, point.Y, PointColor(series, point.Index, color))
                Next
            Next
        End Sub

        Private Sub DrawBubbles(group As Group, xScale As AxisScale, yScale As AxisScale)
            Dim allowNegative = Enabled(group.Xml, "showNegBubbles")
            Dim positiveSizes = group.Series.SelectMany(Function(series) series.Sizes).
                Select(Function(size) BubbleMagnitude(size, allowNegative))
            Dim largest = positiveSizes.DefaultIfEmpty().Max()
            If largest <= 0 Then Return
            Dim scaleFactor = Math.Max(0, Math.Min(300, IntValue(group.Xml, "bubbleScale", 100))) / 100.0
            Dim maxRadius = Math.Min(_plot.Width, _plot.Height) * 0.125 * scaleFactor
            If maxRadius <= 0 Then Return
            Dim scaleArea = Value(group.Xml, "sizeRepresents", "area") <> "w"
            For index = 0 To group.Series.Length - 1
                Dim series = group.Series(index)
                Dim style = Child(series.Xml, "spPr")
                Dim border = _chart.Fill(style?.Element(Art + "ln"), "none")
                Dim color = SeriesColor(group, series, index)
                For point = 0 To Math.Min(series.Values.Length, series.Sizes.Length) - 1
                    Dim x = NumericX(series, point)
                    Dim y = series.Values(point)
                    Dim magnitude = BubbleMagnitude(series.Sizes(point), allowNegative)
                    If Not x.HasValue OrElse Not y.HasValue OrElse magnitude <= 0 OrElse Not xScale.CanPlot(x.Value) OrElse Not yScale.CanPlot(y.Value) Then Continue For
                    Dim ratio = magnitude / largest
                    Dim radius = maxRadius * If(scaleArea, Math.Sqrt(ratio), ratio)
                    Dim fallback = If(Enabled(group.Xml, "varyColors"), _chart.Accent(point), color)
                    Start("circle", "cx", N(ValuePosition(x.Value, xScale, True)), "cy", N(ValuePosition(y.Value, yScale, False)),
                        "r", N(radius), "fill", PointColor(series, point, fallback), "stroke", border)
                    _writer.WriteEndElement()
                Next
            Next
        End Sub

        Private Shared Function BubbleMagnitude(size As Double?, allowNegative As Boolean) As Double
            Dim value = size.GetValueOrDefault()
            Return If(allowNegative, Math.Abs(value), Math.Max(0, value))
        End Function
    End Class

End Namespace
