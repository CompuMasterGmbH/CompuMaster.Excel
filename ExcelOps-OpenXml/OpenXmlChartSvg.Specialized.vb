Imports System.Text
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps

    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private Sub DrawRadar()
            If _chart.Count = 0 Then Return
            Dim group = _chart.PrimaryGroup
            Dim valueAxis = _chart.Axis(group, "valAx")
            Dim categoryAxis = _chart.Axis(group, "catAx")
            Dim scale = New AxisScale(valueAxis, group.Series.SelectMany(Function(series) series.Values), Math.Max(260, Math.Min(_plot.Width, _plot.Height)))
            Dim centerX = _plot.Left + _plot.Width / 2
            Dim centerY = _plot.Top + _plot.Height / 2
            Dim categoryText = ReadAxisTextStyle(categoryAxis)
            Dim fontSize = categoryText.Size
            Dim labelWidth = Enumerable.Range(0, _chart.Count).Max(Function(index) Measure(Category(index), categoryText))
            Dim radius = Math.Max(2, Math.Min(_plot.Width / 2 - Math.Min(labelWidth + 7, _plot.Width * 0.28), _plot.Height / 2 - fontSize - 8))
            Dim categoryGrid = Child(categoryAxis, "majorGridlines")
            Dim categoryStroke = If(categoryGrid Is Nothing, ReadAxisStroke(categoryAxis, "#D9D9D9"), ReadGridStroke(categoryGrid, "#D9D9D9"))
            Dim majorGrid = Child(valueAxis, "majorGridlines")
            Dim majorStroke = ReadGridStroke(majorGrid, "#D9D9D9")
            Dim minorGrid = Child(valueAxis, "minorGridlines")
            Dim valueStroke = ReadAxisStroke(valueAxis, "#BFBFBF")
            Dim valueText = ReadAxisTextStyle(valueAxis)
            Dim valueHidden = Enabled(valueAxis, "delete")
            Dim positions = Enumerable.Range(0, _chart.Count).Select(Function(index) 2 * Math.PI * index / _chart.Count - Math.PI / 2).ToArray()

            Dim minorMark = Value(valueAxis, "minorTickMark")
            If minorGrid IsNot Nothing OrElse (Not valueHidden AndAlso HasTickMarks(minorMark)) Then
                Dim minorStroke = ReadGridStroke(minorGrid, "#E7E7E7")
                For Each tick In scale.MinorTicks(valueAxis)
                    Dim distance = radius * scale.Ratio(tick)
                    If minorGrid IsNot Nothing Then DrawRadarGrid(centerX, centerY, positions, distance, minorStroke)
                    If Not valueHidden Then DrawAxisTick(centerY - distance, centerX, False, -1, minorMark, 2, valueStroke)
                Next
            End If
            If Not valueHidden OrElse majorGrid IsNot Nothing Then
                Dim format = AxisFormat(valueAxis, scale)
                Dim displayUnit = AxisDisplayUnit(valueAxis)
                For Each tick In scale.Ticks()
                    Dim distance = radius * scale.Ratio(tick)
                    DrawRadarGrid(centerX, centerY, positions, distance, majorStroke)
                    If valueHidden Then Continue For
                    DrawAxisTick(centerY - distance, centerX, False, -1, Value(valueAxis, "majorTickMark"), 4, valueStroke)
                    If Value(valueAxis, "tickLblPos") <> "none" Then
                        StyledLabel(centerX - 4, centerY - distance + 4, FormatNumber(tick / displayUnit, format), "end", valueText)
                    End If
                Next
            End If
            Dim categoryHidden = Enabled(categoryAxis, "delete")
            If Not categoryHidden OrElse categoryGrid IsNot Nothing Then
                For index = 0 To _chart.Count - 1
                    Dim angle = positions(index)
                    Dim dx = Math.Cos(angle)
                    Dim dy = Math.Sin(angle)
                    StrokeAxisLine(centerX, centerY, centerX + dx * radius, centerY + dy * radius, categoryStroke)
                    If categoryHidden OrElse Value(categoryAxis, "tickLblPos") = "none" Then Continue For
                    Dim align = If(dx < -0.15, "end", If(dx > 0.15, "start", "middle"))
                    StyledLabel(centerX + dx * (radius + 7), centerY + dy * (radius + 7) + fontSize * 0.35, Category(index), align, categoryText)
                Next
            End If

            Dim style = Value(group.Xml, "radarStyle", "standard")
            Dim blanks = Value(_chart.Chart, "dispBlanksAs", "gap")
            For seriesIndex = 0 To group.Series.Length - 1
                Dim series = group.Series(seriesIndex)
                Dim color = SeriesColor(group, series, seriesIndex)
                Dim points As New List(Of (Index As Integer, X As Double, Y As Double))
                For index = 0 To _chart.Count - 1
                    Dim raw = series.ValueAt(index)
                    If (Not raw.HasValue AndAlso blanks <> "zero") OrElse Not scale.CanPlot(raw.GetValueOrDefault()) Then Continue For
                    Dim distance = radius * Math.Max(0, Math.Min(1, scale.Ratio(raw.GetValueOrDefault())))
                    points.Add((index, centerX + Math.Cos(positions(index)) * distance, centerY + Math.Sin(positions(index)) * distance))
                Next
                If points.Count = 0 Then Continue For
                Dim lineStyle = Child(series.Xml, "spPr")?.Element(Art + "ln")
                Dim lineColor = _chart.Fill(lineStyle, color)
                Dim filled = style = "filled" AndAlso (points.Count = _chart.Count OrElse blanks = "span")
                Dim pathData As New StringBuilder
                For index = 0 To points.Count - 1
                    Dim point = points(index)
                    Dim starts = index = 0 OrElse (blanks = "gap" AndAlso point.Index <> points(index - 1).Index + 1)
                    pathData.Append(If(starts, "M"c, "L"c)).Append(N(point.X)).Append(" "c).Append(N(point.Y)).Append(" "c)
                Next
                If points.Count = _chart.Count OrElse blanks = "span" Then
                    pathData.Append("Z"c)
                ElseIf points(0).Index = 0 AndAlso points(points.Count - 1).Index = _chart.Count - 1 Then
                    pathData.Append("L"c).Append(N(points(0).X)).Append(" "c).Append(N(points(0).Y))
                End If
                Dim width = Number(CStr(lineStyle?.Attribute("w"))).GetValueOrDefault(28575) / 9525
                Path(pathData.ToString(), If(filled, color, "none"), lineColor, width)
                Dim marker = Child(series.Xml, "marker")
                Dim symbol = Value(marker, "symbol", If(style = "marker", "diamond", "none"))
                For Each point In points
                    If symbol <> "none" Then DrawMarker(marker, symbol, point.X, point.Y, PointColor(series, point.Index, color))
                    Dim info = DataLabel(group, series, point.Index, series.ValueAt(point.Index).GetValueOrDefault(), Nothing)
                    StyledLabel(point.X + 4, point.Y - 4, info.Text, "start", info.Style)
                Next
            Next
        End Sub

        Private Sub DrawRadarGrid(centerX As Double, centerY As Double, positions As Double(), distance As Double,
                                  stroke As (Color As String, Width As Double, Dash As String, Cap As String))
            If distance <= 0 OrElse stroke.Color = "none" OrElse stroke.Width <= 0 Then Return
            Dim data = "M" & String.Join(" L", positions.Select(Function(angle) OnCircle(centerX, centerY, distance, angle))) & " Z"
            Path(data, "none", stroke.Color, stroke.Width, stroke.Dash, stroke.Cap)
        End Sub

        Private Sub DrawStock(group As Group, scale As AxisScale, seriesOffset As Integer, reversed As Boolean, onTicks As Boolean)
            Dim opening = If(group.Series.Length = 4, group.Series(0), Nothing)
            Dim high = group.Series(group.Series.Length - 3)
            Dim low = group.Series(group.Series.Length - 2)
            Dim closing = group.Series(group.Series.Length - 1)
            Dim highLow = Child(group.Xml, "hiLowLines")
            Dim lineStyle = Child(highLow, "spPr")?.Element(Art + "ln")
            Dim lineColor = _chart.Fill(lineStyle, "#595959")
            Dim upDown = Child(group.Xml, "upDownBars")
            Dim gap = Math.Max(0, IntValue(upDown, "gapWidth", 150)) / 100.0
            Dim bodyWidth = _plot.Width / Math.Max(1, _chart.Count - If(onTicks, 1, 0)) / (1 + gap)
            Dim closeMarker = Child(closing.Xml, "marker")
            Dim markerStyle = Value(closeMarker, "symbol", "dash")
            For index = 0 To _chart.Count - 1
                If _dateScale IsNot Nothing AndAlso Not _dateScale.HasDate(index) Then Continue For
                Dim x = CategoryPosition(index, False, reversed, onTicks)
                Dim hi = high.ValueAt(index)
                Dim lo = low.ValueAt(index)
                If hi.HasValue AndAlso lo.HasValue AndAlso scale.CanPlot(hi.Value) AndAlso scale.CanPlot(lo.Value) AndAlso lineColor <> "none" Then
                    Line(x, ValuePosition(hi.Value, scale, False), x, ValuePosition(lo.Value, scale, False), lineColor, 1)
                End If
                Dim finish = closing.ValueAt(index)
                If Not finish.HasValue OrElse Not scale.CanPlot(finish.Value) Then Continue For
                Dim closeY = ValuePosition(finish.Value, scale, False)
                Dim start = opening?.ValueAt(index)
                If start.HasValue AndAlso scale.CanPlot(start.Value) Then
                    Dim openY = ValuePosition(start.Value, scale, False)
                    Dim rising = finish.Value >= start.Value
                    Dim appearance = Child(Child(upDown, If(rising, "upBars", "downBars")), "spPr")
                    Dim fill = _chart.Fill(appearance, If(rising, "#FFFFFF", "#606060"))
                    Dim stroke = _chart.Fill(appearance?.Element(Art + "ln"), lineColor)
                    Rect(x - bodyWidth / 2, Math.Min(openY, closeY), bodyWidth, Math.Max(1, Math.Abs(openY - closeY)), fill, stroke, 1)
                ElseIf markerStyle = "dash" Then
                    Line(x - bodyWidth / 4, closeY, x + bodyWidth / 4, closeY, lineColor, 1)
                ElseIf markerStyle <> "none" Then
                    DrawMarker(closeMarker, markerStyle, x, closeY, SeriesColor(group, closing, seriesOffset + group.Series.Length - 1))
                End If
            Next
        End Sub

        Private Sub DrawSplitPie()
            Dim group = _chart.PrimaryGroup
            Dim series = group.Series(0)
            Dim points = series.Values.Select(Function(value) Math.Abs(value.GetValueOrDefault())).ToArray()
            Dim largest = points.DefaultIfEmpty().Max()
            If largest = 0 Then Return
            For index = 0 To points.Length - 1
                points(index) /= largest
            Next
            Dim total = points.Sum()
            Dim split = SplitPiePoints(group.Xml, points, total, largest)
            Dim secondary = Enumerable.Range(0, points.Length).Where(Function(index) split(index) AndAlso points(index) > 0).ToArray()
            Dim secondaryTotal = secondary.Sum(Function(index) points(index))
            Dim bar = Value(group.Xml, "ofPieType", "pie") = "bar"
            Dim centerY = _plot.Top + _plot.Height / 2
            Dim mainRadius As Double = Math.Min(_plot.Height * 0.45, _plot.Width * If(secondaryTotal > 0, 0.23, 0.47))
            Dim secondRadius = mainRadius * Math.Max(0.05, Math.Min(2.0, IntValue(group.Xml, "secondPieSize", 75) / 100.0))
            Dim gap = mainRadius * Math.Max(0.1, IntValue(group.Xml, "gapWidth", 100) / 100.0)
            If secondaryTotal > 0 Then
                Dim fit = Math.Min(1, _plot.Width * 0.97 / (2 * (mainRadius + secondRadius) + gap))
                mainRadius *= fit
                secondRadius *= fit
                gap *= fit
            End If
            Dim mainX = _plot.Left + _plot.Width / 2
            If secondaryTotal > 0 Then mainX -= secondRadius + gap / 2
            Dim secondX = mainX + mainRadius + gap + secondRadius
            Dim primaryAngle = -secondaryTotal / total * Math.PI
            Dim angle = primaryAngle + secondaryTotal / total * 2 * Math.PI
            For index = 0 To points.Length - 1
                If split(index) OrElse points(index) = 0 Then Continue For
                Dim finish = angle + points(index) / total * 2 * Math.PI
                DrawSector(mainX, centerY, 0, mainRadius, angle, finish, PointColor(series, index, PresetAccent(index)), "#FFFFFF")
                DrawSplitPieLabel(group, series, index, (angle + finish) / 2, mainX, centerY, mainRadius, points(index) / total)
                angle = finish
            Next
            If secondaryTotal = 0 Then Return
            DrawSector(mainX, centerY, 0, mainRadius, primaryAngle, primaryAngle + secondaryTotal / total * 2 * Math.PI, PresetAccent(points.Length), "#FFFFFF")
            Dim connections = Child(group.Xml, "serLines")
            Dim connectionColor = _chart.Fill(Child(connections, "spPr")?.Element(Art + "ln"), "#A6A6A6")
            Dim secondLeft = secondX - If(bar, secondRadius * 0.35, 0)
            Dim sourceX = mainX + Math.Cos(primaryAngle) * mainRadius
            Dim sourceY = Math.Abs(Math.Sin(primaryAngle)) * mainRadius
            Line(sourceX, centerY - sourceY, secondLeft, centerY - secondRadius, connectionColor, 1)
            Line(sourceX, centerY + sourceY, secondLeft, centerY + secondRadius, connectionColor, 1)
            angle = -Math.PI / 2
            Dim bottom = centerY + secondRadius
            For Each index In secondary
                Dim share = points(index) / secondaryTotal
                Dim color = PointColor(series, index, PresetAccent(index))
                If bar Then
                    Dim height = 2 * secondRadius * share
                    Rect(secondLeft, bottom - height, secondRadius * 0.7, height, color, "#FFFFFF", 1)
                    Dim info = DataLabel(group, series, index, series.ValueAt(index).GetValueOrDefault(), points(index) / total)
                    StyledLabel(secondX, bottom - height / 2 + info.Size * 0.33, info.Text, "middle", info.Style)
                    bottom -= height
                Else
                    Dim finish = angle + share * 2 * Math.PI
                    DrawSector(secondX, centerY, 0, secondRadius, angle, finish, color, "#FFFFFF")
                    DrawSplitPieLabel(group, series, index, (angle + finish) / 2, secondX, centerY, secondRadius, points(index) / total)
                    angle = finish
                End If
            Next
        End Sub

        Private Shared Function SplitPiePoints(group As XElement, points As Double(), total As Double, largest As Double) As Boolean()
            Dim result(points.Length - 1) As Boolean
            If points.Count(Function(point) point > 0) <= 1 Then Return result
            Dim mode = Value(group, "splitType", "auto")
            Dim splitPosition = Number(Value(group, "splitPos"))
            Select Case mode
                Case "cust"
                    Dim custom = Child(group, "custSplit")
                    If custom IsNot Nothing Then
                        For Each accepted In custom.Elements(ChartNamespace + "secondPiePt")
                            Dim index = CType(accepted.Attribute("val"), Integer?)
                            If index.HasValue AndAlso index.Value >= 0 AndAlso index.Value < result.Length Then result(index.Value) = True
                        Next
                    End If
                Case "val", "percent"
                    If Not splitPosition.HasValue Then Throw New NotSupportedException("The split pie requires a saved split threshold.")
                    Dim threshold = If(mode = "val", splitPosition.Value / largest, splitPosition.Value / 100 * total)
                    For index = 0 To points.Length - 1
                        result(index) = points(index) < threshold
                    Next
                Case "pos", "auto"
                    Dim count = CInt(Math.Min(points.Length - 1, Math.Max(0, Math.Truncate(If(splitPosition, 2)))))
                    For index = points.Length - count To points.Length - 1
                        result(index) = True
                    Next
                Case Else
                    Throw New NotSupportedException($"Split pie mode '{mode}' is not supported.")
            End Select
            If Not Enumerable.Range(0, points.Length).Any(Function(index) Not result(index) AndAlso points(index) > 0) Then
                Dim first = Array.FindIndex(points, Function(point) point > 0)
                result(first) = False
            End If
            Return result
        End Function

        Private Sub DrawSplitPieLabel(group As Group, series As SeriesData, index As Integer, angle As Double,
                                      x As Double, y As Double, radius As Double, share As Double)
            Dim info = DataLabel(group, series, index, series.ValueAt(index).GetValueOrDefault(), share)
            Dim distance = If(info.Position = "outEnd", radius + 10, If(info.Position = "inEnd", radius - 7, radius * 0.65))
            Dim align = If(info.Position = "outEnd", If(Math.Cos(angle) < 0, "end", "start"), "middle")
            StyledLabel(x + Math.Cos(angle) * distance, y + Math.Sin(angle) * distance + info.Size * 0.33, info.Text, align, info.Style)
        End Sub
    End Class

End Namespace
