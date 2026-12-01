Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps

    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private Function NumericScales(group As Group, width As Double, height As Double) As (XAxis As XElement, XScale As AxisScale, YAxis As XElement, YScale As AxisScale)
            Dim xAxis = _chart.NumericAxis(True, group)
            Dim yAxis = _chart.NumericAxis(False, group)
            Dim xValues = group.Series.SelectMany(Function(series) Enumerable.Range(0, series.Values.Length).
                Select(Function(index) If(series.Values(index).HasValue, NumericX(series, index), Nothing)))
            Dim xScaleAxis = NumericCategoryOverlayScale(group, xAxis, xValues)
            Dim yValues = group.Series.SelectMany(Function(series) series.Values.
                Select(Function(value, index) If(NumericX(series, index).HasValue, value, Nothing)))
            Dim forecast = NumericTrendExtent(group, xAxis, yAxis)
            Dim valueMajorUnit As Double? = Nothing
            If forecast.Count > 0 Then
                ' Forecasts can broaden the value scale while Excel keeps the observed data's major unit.
                valueMajorUnit = New AxisScale(yAxis, yValues, height, tickSpacing:=VerticalValueTickSpacing,
                                               automaticFit:=AutoValueAxisFit.Numeric).MajorUnit
                xValues = xValues.Concat(forecast.Select(Function(point) CType(point.X, Double?)))
                Dim observed = yValues.Where(Function(value) value.HasValue).Select(Function(value) value.Value).ToArray()
                Dim allY = observed.Concat(forecast.Select(Function(point) point.Y)).ToArray()
                Dim observedMin = observed.Min()
                Dim observedMax = observed.Max()
                Dim lower = allY.Min()
                Dim upper = allY.Max()
                ' Include the fitted extrema in the value range and retain breathing room beyond them.
                If lower >= 0 AndAlso upper > observedMax AndAlso upper - lower > upper / 6 Then
                    allY = allY.Concat({0.0}).ToArray()
                ElseIf upper <= 0 AndAlso lower < observedMin AndAlso upper - lower > -lower / 6 Then
                    allY = allY.Concat({0.0}).ToArray()
                End If
                yValues = allY.Select(Function(value) CType(value, Double?))
            End If
            Return (xAxis, New AxisScale(xScaleAxis, xValues, width,
                                        automaticFit:=AutoValueAxisFit.Numeric, horizontalFit:=True),
                    yAxis, New AxisScale(yAxis, yValues, height, tickSpacing:=VerticalValueTickSpacing,
                                        automaticFit:=AutoValueAxisFit.Numeric, preferredMajorUnit:=valueMajorUnit))
        End Function

        Private Function NumericCategoryOverlayScale(group As Group, xAxis As XElement, xValues As IEnumerable(Of Double?)) As XElement
            If group IsNot _chart.NumericOverlay OrElse group.Kind <> "scatterChart" OrElse
               Not Enabled(xAxis, "delete") OrElse _chart.Count < 2 Then Return xAxis
            Dim scaling = Child(xAxis, "scaling")
            If Child(scaling, "min") IsNot Nothing OrElse Child(scaling, "max") IsNot Nothing OrElse
               Child(scaling, "logBase") IsNot Nothing Then Return xAxis
            If Not xValues.All(Function(value) Not value.HasValue OrElse
                (value.Value >= 1 AndAlso value.Value <= _chart.Count AndAlso value.Value = Math.Truncate(value.Value))) Then Return xAxis

            ' Excel aligns sequential numeric X values with the category centres when it hides the secondary X axis.
            Dim copy As New XElement(xAxis)
            Dim copyScaling = Child(copy, "scaling")
            If copyScaling Is Nothing Then
                copyScaling = New XElement(ChartNamespace + "scaling")
                copy.Add(copyScaling)
            End If
            Dim primaryValueAxis = _chart.Axis(_chart.PrimaryGroup, "valAx")
            Dim between = _cartesianBands.Any(Function(band) band.Group.Kind = "barChart") OrElse
                Value(primaryValueAxis, "crossBetween", "midCat") = "between"
            Dim margin = If(between, 0.5, 0)
            copyScaling.Add(New XElement(ChartNamespace + "min", New XAttribute("val", N(1 - margin))),
                            New XElement(ChartNamespace + "max", New XAttribute("val", N(_chart.Count + margin))))
            Return copy
        End Function

        Private Shared Function NumericTrendExtent(group As Group, xAxis As XElement, yAxis As XElement) As List(Of (X As Double, Y As Double))
            Dim result As New List(Of (X As Double, Y As Double))
            Dim positiveX = Child(Child(xAxis, "scaling"), "logBase") IsNot Nothing
            Dim positiveY = Child(Child(yAxis, "scaling"), "logBase") IsNot Nothing
            For Each series In group.Series
                If Child(series.Xml, "trendline") Is Nothing Then Continue For
                Dim samples As New List(Of ChartSample)
                For index = 0 To series.Values.Length - 1
                    Dim x = NumericX(series, index)
                    Dim y = series.Values(index)
                    If Not x.HasValue OrElse Not y.HasValue OrElse (positiveX AndAlso x.Value <= 0) OrElse (positiveY AndAlso y.Value <= 0) Then Continue For
                    samples.Add(New ChartSample(index, x.Value, y.Value, 0))
                Next
                For Each trend In series.Xml.Elements(ChartNamespace + "trendline")
                    Dim kind = Value(trend, "trendlineType", "linear")
                    If Not IsRegressionTrend(kind) Then Continue For
                    Dim fit = FitRegression(samples, trend, kind)
                    If fit Is Nothing Then Continue For
                    For Each point In RegressionCurve(fit, trend, kind)
                        If Double.IsNaN(point.X) OrElse Double.IsInfinity(point.X) OrElse Double.IsNaN(point.Y) OrElse Double.IsInfinity(point.Y) Then Continue For
                        If (positiveX AndAlso point.X <= 0) OrElse (positiveY AndAlso point.Y <= 0) Then Continue For
                        result.Add(point)
                    Next
                Next
            Next
            Return result
        End Function

        Private Shared Function NumericX(series As SeriesData, index As Integer) As Double?
            If series.XValues.Length = 0 Then Return index + 1.0
            Return If(index < series.XValues.Length, series.XValues(index), Nothing)
        End Function

        Private Sub DrawNumericAxes(axes As (XAxis As XElement, XScale As AxisScale, YAxis As XElement, YScale As AxisScale))
            Dim xCrossing = If(Value(axes.XAxis, "axPos") = "t" AndAlso Not HasCrossing(axes.YAxis), CType(Nothing, Double?),
                               ValuePosition(axes.YScale.CrossingValue(axes.YAxis), axes.YScale, False))
            Dim yCrossing = If(Value(axes.YAxis, "axPos") = "r" AndAlso Not HasCrossing(axes.XAxis), CType(Nothing, Double?),
                               ValuePosition(axes.XScale.CrossingValue(axes.XAxis), axes.XScale, True))
            DrawValueAxis(axes.XAxis, axes.XScale, True, False, xCrossing)
            DrawValueAxis(axes.YAxis, axes.YScale, False, True, yCrossing)
        End Sub

        Private Shared Function HasCrossing(axis As XElement) As Boolean
            Return Child(axis, "crosses") IsNot Nothing OrElse Child(axis, "crossesAt") IsNot Nothing
        End Function

        Private Sub DrawNumeric(group As Group, Optional drawAxes As Boolean = True)
            Dim axes = NumericScales(group, _plot.Width, _plot.Height)
            If drawAxes Then DrawNumericAxes(axes)
            Dim seriesOffset = _chart.Groups.TakeWhile(Function(item) item IsNot group).Sum(Function(item) item.Series.Length)
            StartPlotClip()
            If group.Kind = "bubbleChart" Then
                DrawBubbles(group, axes.XScale, axes.YScale, seriesOffset)
            Else
                DrawScatter(group, axes.XScale, axes.YScale, seriesOffset)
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

        Private Sub DrawScatter(group As Group, xScale As AxisScale, yScale As AxisScale, seriesOffset As Integer)
            Dim style = Value(group.Xml, "scatterStyle", "marker")
            Dim defaultMarkers = style = "marker" OrElse style = "lineMarker" OrElse style = "smoothMarker"
            Dim defaultSmooth = style = "smooth" OrElse style = "smoothMarker"
            Dim span = Value(_chart.Chart, "dispBlanksAs", "gap") = "span"
            For index = 0 To group.Series.Length - 1
                Dim series = group.Series(index)
                Dim color = SeriesColor(group, series, seriesOffset + index)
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

        Private Sub DrawBubbles(group As Group, xScale As AxisScale, yScale As AxisScale, seriesOffset As Integer)
            Dim allowNegative = Enabled(group.Xml, "showNegBubbles")
            Dim positiveSizes = group.Series.SelectMany(Function(series) series.Sizes).
                Select(Function(size) BubbleMagnitude(size, allowNegative))
            Dim largest = positiveSizes.DefaultIfEmpty().Max()
            If largest <= 0 Then Return
            Dim scaleFactor = Math.Max(0, Math.Min(300, IntValue(group.Xml, "bubbleScale", 100))) / 100.0
            ' Excel scales the maximum diameter from the smaller chart dimension, independent of the plot margins.
            Dim maxRadius = Math.Min(_width, _height) / 9 * (4.1 * scaleFactor / (3.1 + scaleFactor))
            If maxRadius <= 0 Then Return
            Dim scaleArea = Value(group.Xml, "sizeRepresents", "area") <> "w"
            For index = 0 To group.Series.Length - 1
                Dim series = group.Series(index)
                Dim style = Child(series.Xml, "spPr")
                Dim line = style?.Element(Art + "ln")
                Dim border = _chart.Fill(line, "none")
                Dim borderWidth = ReadStrokeWidth(line)
                Dim shaded = _darkBubblePreset OrElse Enabled(series.Xml, "bubble3D") OrElse Enabled(group.Xml, "bubble3D")
                Dim color = SeriesColor(group, series, seriesOffset + index)
                For point = 0 To Math.Min(series.Values.Length, series.Sizes.Length) - 1
                    Dim x = NumericX(series, point)
                    Dim y = series.Values(point)
                    Dim magnitude = BubbleMagnitude(series.Sizes(point), allowNegative)
                    If Not x.HasValue OrElse Not y.HasValue OrElse magnitude <= 0 OrElse Not xScale.CanPlot(x.Value) OrElse Not yScale.CanPlot(y.Value) Then Continue For
                    Dim ratio = magnitude / largest
                    Dim radius = maxRadius * If(scaleArea, Math.Sqrt(ratio), ratio)
                    Dim fallback = If(Enabled(group.Xml, "varyColors"), PresetAccent(point), color)
                    Dim pointX = ValuePosition(x.Value, xScale, True)
                    Dim pointY = ValuePosition(y.Value, yScale, False)
                    Dim fill = PointColor(series, point, fallback)
                    If shaded AndAlso fill.StartsWith("#", StringComparison.Ordinal) Then
                        Start("ellipse", "cx", N(pointX + radius * 0.04), "cy", N(pointY + radius * 0.06),
                              "rx", N(radius * 1.04), "ry", N(radius * 1.04), "fill", BubbleShadow())
                        _writer.WriteEndElement()
                        fill = ShadedBubblePaint(fill)
                    End If
                    Start("circle", "cx", N(pointX), "cy", N(pointY),
                        "r", N(radius), "fill", fill, "stroke", border, "stroke-width", N(borderWidth))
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
