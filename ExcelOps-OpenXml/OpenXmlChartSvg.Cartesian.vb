Imports System.Text
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps

    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private _plotClipDefined As Boolean

        Private Sub DrawCartesian()
            Dim horizontal = _chart.PrimaryGroup.Horizontal
            Dim bands = _cartesianBands
            Dim axisGroups = bands.GroupBy(Function(band) _chart.Axis(band.Group, "valAx")).ToArray()
            Dim primaryCategory = _chart.CategoryAxis(_chart.PrimaryGroup)
            Dim categoryReversed = Value(Child(primaryCategory, "scaling"), "orientation") = "maxMin"
            Dim dimension = If(horizontal, _plot.Width, _plot.Height)
            Dim tickSpacing = If(horizontal, HorizontalValueTickSpacing, VerticalValueTickSpacing)
            Dim valueScales = axisGroups.Select(Function(group) New AxisScale(group.Key, group.ToArray(), dimension, tickSpacing,
                                                                             AutoValueAxisFit.Category, horizontal)).ToArray()
            Dim onTicks = Not bands.Any(Function(band) band.Group.Kind = "barChart") AndAlso
                Value(axisGroups(0).Key, "crossBetween", "midCat") = "midCat"
            For axisIndex = 0 To axisGroups.Length - 1
                Dim categoryAxis = _chart.CategoryAxis(axisGroups(axisIndex).First().Group)
                Dim reverse = Value(Child(categoryAxis, "scaling"), "orientation") = "maxMin"
                DrawValueAxis(axisGroups(axisIndex).Key, valueScales(axisIndex), horizontal, axisIndex = 0,
                              CategoryCrossing(categoryAxis, horizontal, reverse, onTicks))
            Next
            DrawCategories(primaryCategory, axisGroups(0).Key, valueScales(0), horizontal, categoryReversed, onTicks)
            Dim drawnCategories As New HashSet(Of XElement) From {primaryCategory}
            For axisIndex = 1 To axisGroups.Length - 1
                Dim categoryAxis = _chart.CategoryAxis(axisGroups(axisIndex).First().Group)
                If categoryAxis Is Nothing OrElse Not drawnCategories.Add(categoryAxis) Then Continue For
                Dim reverse = Value(Child(categoryAxis, "scaling"), "orientation") = "maxMin"
                DrawCategories(categoryAxis, axisGroups(axisIndex).Key, valueScales(axisIndex), horizontal, reverse, onTicks)
            Next

            Dim overlay = _chart.NumericOverlay
            If overlay IsNot Nothing Then DrawNumericAxes(NumericScales(overlay, _plot.Width, _plot.Height))
            StartPlotClip()
            For Each band In bands
                Dim seriesOffset = _chart.Groups.TakeWhile(Function(group) group IsNot band.Group).Sum(Function(group) group.Series.Length)
                Dim scale = valueScales(Array.FindIndex(axisGroups, Function(group) group.Key Is _chart.Axis(band.Group, "valAx")))
                Select Case band.Group.Kind
                    Case "barChart"
                        DrawBars(band, scale, seriesOffset, horizontal, categoryReversed)
                    Case "lineChart", "areaChart"
                        DrawLines(band, scale, seriesOffset, categoryReversed, onTicks)
                    Case "stockChart"
                        DrawStock(band.Group, scale, seriesOffset, categoryReversed, onTicks)
                End Select
                If band.Group.Kind <> "stockChart" Then DrawCartesianAnnotations(band, scale, horizontal, categoryReversed, onTicks)
            Next
            _writer.WriteEndElement()

            For Each band In bands
                Dim scale = valueScales(Array.FindIndex(axisGroups, Function(group) group.Key Is _chart.Axis(band.Group, "valAx")))
                DrawCartesianLabels(band, scale, horizontal, categoryReversed, onTicks)
            Next
            If overlay IsNot Nothing Then DrawNumeric(overlay, drawAxes:=False)
        End Sub

        Private Sub StartPlotClip()
            If Not _plotClipDefined Then
                Start("defs")
                Start("clipPath", "id", "plot")
                Rect(_plot.Left, _plot.Top, _plot.Width, _plot.Height, "white")
                _writer.WriteEndElement()
                _writer.WriteEndElement()
                _plotClipDefined = True
            End If
            Start("g", "clip-path", "url(#plot)")
        End Sub

        Private Sub DrawValueAxis(axis As XElement, scale As AxisScale, horizontal As Boolean, primary As Boolean, Optional crossing As Double? = Nothing)
            Dim hidden = Enabled(axis, "delete")
            Dim position = Value(axis, "axPos", If(horizontal, "b", If(primary, "l", "r")))
            Dim far = position = "r" OrElse position = "t"
            Dim coordinate = If(crossing, If(horizontal, If(far, _plot.Top, _plot.Bottom), If(far, _plot.Right, _plot.Left)))
            Dim axisStroke = ReadAxisStroke(axis, If(_darkPreset, "#868686", "#BFBFBF"))
            Dim majorGrid = ReadGridStroke(Child(axis, "majorGridlines"), If(_darkPreset, "#868686", "#D9D9D9"))
            Dim minorGrid = Child(axis, "minorGridlines")
            Dim minorStroke = ReadGridStroke(minorGrid, If(_darkPreset, "#696969", "#E7E7E7"))
            Dim majorMark = Value(axis, "majorTickMark")
            Dim minorMark = Value(axis, "minorTickMark")
            Dim side = If(horizontal Xor far, 1.0, -1.0)
            Dim renderGrid = If(axis Is Nothing, primary, Child(axis, "majorGridlines") IsNot Nothing)
            If hidden AndAlso Not renderGrid AndAlso minorGrid Is Nothing Then Return
            Dim labelPosition = Value(axis, "tickLblPos", "nextTo")
            Dim labelFar = labelPosition = "high" OrElse (labelPosition = "nextTo" AndAlso far)
            Dim labelBase = If(labelPosition = "nextTo", coordinate,
                               If(horizontal, If(labelFar, _plot.Top, _plot.Bottom), If(labelFar, _plot.Right, _plot.Left)))
            Dim format = AxisFormat(axis, scale)
            Dim displayUnit = AxisDisplayUnit(axis)
            Dim textStyle = ReadAxisTextStyle(axis)
            Dim clearance = If(labelPosition = "nextTo", TickLabelClearance(axis), 0)
            Dim labelCoordinate = labelBase + If(horizontal, If(labelFar, -5 - clearance, textStyle.Size + 2.0 / 3 + clearance),
                                                  If(labelFar, 5 + clearance, -5 - clearance))
            If minorGrid IsNot Nothing OrElse (Not hidden AndAlso HasTickMarks(minorMark)) Then
                For Each tick In scale.MinorTicks(axis)
                    Dim point = ValuePosition(tick, scale, horizontal)
                    If minorGrid IsNot Nothing Then DrawGridLine(point, horizontal, minorStroke)
                    If Not hidden Then DrawAxisTick(point, coordinate, horizontal, side, minorMark, 2, axisStroke)
                Next
            End If
            For Each tick In scale.Ticks()
                Dim point = ValuePosition(tick, scale, horizontal)
                If renderGrid Then DrawGridLine(point, horizontal, majorGrid)
                If hidden Then Continue For
                DrawAxisTick(point, coordinate, horizontal, side, majorMark, 4, axisStroke)
                If labelPosition = "none" Then Continue For
                Dim text = FormatNumber(tick / displayUnit, format)
                If horizontal Then
                    StyledLabel(point, labelCoordinate, text, "middle", textStyle)
                Else
                    StyledLabel(labelCoordinate, point + textStyle.Size * 0.33, text, If(labelFar, "start", "end"), textStyle)
                End If
            Next
            If hidden Then Return
            If horizontal Then
                StrokeAxisLine(_plot.Left, coordinate, _plot.Right, coordinate, axisStroke)
            Else
                StrokeAxisLine(coordinate, _plot.Top, coordinate, _plot.Bottom, axisStroke)
            End If
            DrawAxisTitle(axis, horizontal, far)
        End Sub

        Private Sub DrawCategories(axis As XElement, valueAxis As XElement, scale As AxisScale,
                                   horizontal As Boolean, reversed As Boolean, onTicks As Boolean)
            Dim hidden = Enabled(axis, "delete")
            Dim labelPosition = Value(axis, "tickLblPos", "nextTo")
            Dim far = AxisLabelsAtFarSide(axis)
            Dim crossing = ValuePosition(scale.CrossingValue(valueAxis), scale, horizontal)
            Dim coordinate = If(labelPosition = "nextTo", crossing, If(horizontal, If(far, _plot.Right, _plot.Left), If(far, _plot.Top, _plot.Bottom)))
            Dim axisStroke = ReadAxisStroke(axis, "#BFBFBF")
            Dim textStyle = ReadAxisTextStyle(axis)
            Dim available = If(horizontal, _plot.Height, _plot.Width)
            Dim isHorizontalAxis = Not horizontal
            Dim axisSide = Value(axis, "axPos", If(horizontal, "l", "b"))
            Dim side = If(axisSide = "l" OrElse axisSide = "t", -1.0, 1.0)
            Dim majorGrid = Child(axis, "majorGridlines")
            Dim minorGrid = Child(axis, "minorGridlines")
            Dim majorMark = Value(axis, "majorTickMark")
            Dim minorMark = Value(axis, "minorTickMark")
            If majorGrid IsNot Nothing OrElse minorGrid IsNot Nothing OrElse
               (Not hidden AndAlso (HasTickMarks(majorMark) OrElse HasTickMarks(minorMark))) Then
                Dim fractions = CategoryTickFractions(axis, onTicks, available).ToArray()
                Dim majorStroke = ReadGridStroke(majorGrid, "#D9D9D9")
                Dim minorStroke = ReadGridStroke(minorGrid, "#E7E7E7")
                If minorGrid IsNot Nothing OrElse (Not hidden AndAlso HasTickMarks(minorMark)) Then
                    For Each fraction In MinorCategoryFractions(fractions, available)
                        Dim point = CategoryCoordinate(fraction, horizontal, reversed)
                        If minorGrid IsNot Nothing Then DrawGridLine(point, isHorizontalAxis, minorStroke)
                        If Not hidden Then DrawAxisTick(point, crossing, isHorizontalAxis, side, minorMark, 2, axisStroke)
                    Next
                End If
                For Each fraction In fractions
                    Dim point = CategoryCoordinate(fraction, horizontal, reversed)
                    If majorGrid IsNot Nothing Then DrawGridLine(point, isHorizontalAxis, majorStroke)
                    If Not hidden Then DrawAxisTick(point, crossing, isHorizontalAxis, side, majorMark, 4, axisStroke)
                Next
            End If
            If hidden Then Return
            If horizontal Then
                StrokeAxisLine(crossing, _plot.Top, crossing, _plot.Bottom, axisStroke)
            Else
                StrokeAxisLine(_plot.Left, crossing, _plot.Right, crossing, axisStroke)
            End If
            If labelPosition <> "none" Then
                If labelPosition = "nextTo" Then coordinate += TickLabelClearance(axis) * If(horizontal Xor far, -1, 1)
                Dim angle = If(horizontal OrElse axis Is _chart.CategoryAxis(_chart.PrimaryGroup), _categoryLabelAngle,
                               CategoryLabelAngle(axis, CategoryLabelWidth(textStyle), available / Math.Max(1, _chart.Count)))
                If _dateScale Is Nothing Then
                    Dim stepSize = Math.Max(1, IntValue(axis, "tickLblSkip", CInt(Math.Ceiling((textStyle.Size + 2) / Math.Max(0.01, available) * _chart.Count))))
                    For index = 0 To _chart.Count - 1 Step stepSize
                        DrawCategoryLabel(CategoryPosition(index, horizontal, reversed, onTicks), coordinate, Category(index), horizontal, far, textStyle, angle)
                    Next
                    If Not horizontal AndAlso Not Enabled(axis, "noMultiLvlLbl") Then DrawCategoryLevels(coordinate, reversed, onTicks, textStyle, far)
                Else
                    For Each tick In _dateScale.Ticks(available)
                        Dim point = CategoryCoordinate(_dateScale.Ratio(tick), horizontal, reversed)
                        DrawCategoryLabel(point, coordinate, FormatNumber(tick, DateAxisFormat()), horizontal, far, textStyle, angle)
                    Next
                End If
            End If
            DrawAxisTitle(axis, Not horizontal, far)
        End Sub

        Private Sub DrawCategoryLabel(point As Double, coordinate As Double, text As String, horizontal As Boolean, far As Boolean, style As ChartTextStyle, angle As Double)
            If horizontal Then
                StyledLabel(coordinate + If(far, 5, -5), point + style.Size * 0.33, text, If(far, "start", "end"), style)
            Else
                Dim align = If(angle = 0, "middle", If((angle < 0) Xor far, "end", "start"))
                StyledLabel(point, coordinate + If(far, -5, style.Size + 4), text, align, style, angle)
            End If
        End Sub

        Private Sub DrawCategoryLevels(coordinate As Double, reversed As Boolean, onTicks As Boolean, style As ChartTextStyle, far As Boolean)
            For level = 1 To _chart.Categories.Length - 1
                Dim start = 0
                While start < _chart.Count
                    Dim finish = start + 1
                    While finish < _chart.Count AndAlso String.IsNullOrEmpty(Category(finish, level))
                        finish += 1
                    End While
                    Dim middle = (CategoryPosition(start, False, reversed, onTicks) + CategoryPosition(finish - 1, False, reversed, onTicks)) / 2
                    StyledLabel(middle, coordinate + If(far, -1, 1) * (style.Size + 4 + level * Math.Max(15, style.Size + 1)), Category(start, level), "middle", style)
                    start = finish
                End While
            Next
        End Sub

        Private Sub DrawBars(band As CartesianGroup, scale As AxisScale, seriesOffset As Integer, horizontal As Boolean, reversed As Boolean)
            For i = 0 To band.Group.Series.Length - 1
                Dim series = band.Group.Series(i)
                Dim color = SeriesColor(band.Group, series, seriesOffset + i)
                Dim strokeStyle = Child(series.Xml, "spPr")?.Element(Art + "ln")
                Dim stroke = Paint(strokeStyle, "none")
                Dim strokeWidth = If(Number(CStr(strokeStyle?.Attribute("w"))), 9525) / 9525
                For index = 0 To _chart.Count - 1
                    If Not band.Upper(i)(index).HasValue OrElse Not scale.CanPlot(band.Upper(i)(index).Value) Then Continue For
                    Dim category = BarCenter(band.Group, i, index, horizontal, reversed)
                    Dim extent = BarWidth(band.Group, horizontal)
                    Dim origin = ValuePosition(band.Lower(i)(index), scale, horizontal)
                    Dim peak = ValuePosition(band.Upper(i)(index).Value, scale, horizontal)
                    Dim fill = PointColor(series, index, If(Enabled(band.Group.Xml, "varyColors"), PresetAccent(index), color))
                    Dim styledPoint As XElement = Nothing
                    series.PointStyles.TryGetValue(index, styledPoint)
                    fill = PresetBarPaint(fill, Child(series.Xml, "spPr"), Child(styledPoint, "spPr"), horizontal)
                    If fill.StartsWith("url(#chart-gradient-", StringComparison.Ordinal) Then
                        ' Excel fits the gradient to the bar within the visible value range.
                        Dim near = If(horizontal, _plot.Left, _plot.Top)
                        Dim far = If(horizontal, _plot.Right, _plot.Bottom)
                        origin = Math.Max(near, Math.Min(far, origin))
                        peak = Math.Max(near, Math.Min(far, peak))
                    End If
                    If horizontal Then
                        Rect(Math.Min(origin, peak), category - extent / 2, Math.Abs(origin - peak), extent, fill, stroke, strokeWidth)
                    Else
                        Rect(category - extent / 2, Math.Min(origin, peak), extent, Math.Abs(origin - peak), fill, stroke, strokeWidth)
                    End If
                Next
            Next
        End Sub

        Private Function BarWidth(group As Group, horizontal As Boolean) As Double
            Dim gap = Math.Max(0, Math.Min(500, IntValue(group.Xml, "gapWidth", 150))) / 100.0
            Dim slot = If(_dateScale Is Nothing, 1.0 / Math.Max(1, _chart.Count), _dateScale.Slot)
            Return If(horizontal, _plot.Height, _plot.Width) * slot /
                (1 + If(group.Stacked, 0, (group.Series.Length - 1) * (1 - BarOverlap(group))) + gap)
        End Function

        Private Shared Function BarOverlap(group As Group) As Double
            Return Math.Max(-100, Math.Min(100, IntValue(group.Xml, "overlap", 0))) / 100.0
        End Function

        Private Function BarCenter(group As Group, series As Integer, index As Integer, horizontal As Boolean, reversed As Boolean) As Double
            Dim center = CategoryPosition(index, horizontal, reversed, False)
            If group.Stacked Then Return center
            Return center + (series - (group.Series.Length - 1) / 2) * BarWidth(group, horizontal) * (1 - BarOverlap(group))
        End Function

        Private Sub DrawLines(band As CartesianGroup, scale As AxisScale, seriesOffset As Integer, reversed As Boolean, onTicks As Boolean)
            Dim blanks = Value(_chart.Chart, "dispBlanksAs", "gap")
            For i = 0 To band.Group.Series.Length - 1
                Dim series = band.Group.Series(i)
                Dim color = SeriesColor(band.Group, series, seriesOffset + i)
                Dim area = band.Group.Kind = "areaChart"
                Dim lineStyle = Child(series.Xml, "spPr")?.Element(Art + "ln")
                Dim strokeWidth = If(Number(CStr(lineStyle?.Attribute("w"))), 28575) / 9525
                Dim segment As New List(Of (X As Double, Y As Double, Baseline As Double))
                For index = 0 To _chart.Count - 1
                    Dim point = band.Upper(i)(index)
                    If (_dateScale IsNot Nothing AndAlso Not _dateScale.HasDate(index)) OrElse
                       Not scale.CanPlot(If(point, band.Lower(i)(index))) OrElse (Not point.HasValue AndAlso blanks <> "zero") Then
                        If blanks <> "span" Then
                            DrawSegment(segment, color, area, strokeWidth, lineStyle, Enabled(series.Xml, "smooth"))
                            segment.Clear()
                        End If
                        Continue For
                    End If
                    Dim x = CategoryPosition(index, False, reversed, onTicks)
                    Dim baseline = band.Lower(i)(index)
                    segment.Add((x, ValuePosition(If(point, baseline), scale, False), ValuePosition(baseline, scale, False)))
                Next
                DrawSegment(segment, color, area, strokeWidth, lineStyle, Enabled(series.Xml, "smooth"))
                If area Then Continue For
                Dim marker = Child(series.Xml, "marker")
                Dim markerStyle = Value(marker, "symbol", If(Enabled(band.Group.Xml, "marker"), "circle", "none"))
                If markerStyle = "none" Then Continue For
                For index = 0 To _chart.Count - 1
                    Dim point = band.Upper(i)(index)
                    If (_dateScale IsNot Nothing AndAlso Not _dateScale.HasDate(index)) OrElse
                       Not scale.CanPlot(If(point, band.Lower(i)(index))) OrElse (Not point.HasValue AndAlso blanks <> "zero") Then Continue For
                    DrawMarker(marker, markerStyle, CategoryPosition(index, False, reversed, onTicks),
                               ValuePosition(If(point, band.Lower(i)(index)), scale, False), color)
                Next
            Next
        End Sub

        Private Sub DrawSegment(segment As List(Of (X As Double, Y As Double, Baseline As Double)), color As String,
                                area As Boolean, width As Double, style As XElement, Optional smooth As Boolean = False)
            If segment.Count = 0 Then Return
            Dim data As New StringBuilder()
            data.Append("M"c).Append(N(segment(0).X)).Append(" "c).Append(N(segment(0).Y)).Append(" "c)
            For index = 1 To segment.Count - 1
                Dim point = segment(index)
                If smooth AndAlso segment.Count > 2 Then
                    Dim start = segment(index - 1)
                    Dim previous = segment(Math.Max(0, index - 2))
                    Dim following = segment(Math.Min(segment.Count - 1, index + 1))
                    data.Append($"C{N(start.X + (point.X - previous.X) / 6)} {N(start.Y + (point.Y - previous.Y) / 6)} ").
                        Append($"{N(point.X - (following.X - start.X) / 6)} {N(point.Y - (following.Y - start.Y) / 6)} ")
                Else
                    data.Append("L"c)
                End If
                data.Append(N(point.X)).Append(" "c).Append(N(point.Y)).Append(" "c)
            Next
            If area Then
                For index = segment.Count - 1 To 0 Step -1
                    data.Append("L"c).Append(N(segment(index).X)).Append(" "c).Append(N(segment(index).Baseline)).Append(" "c)
                Next
                data.Append("Z"c)
            End If
            Path(data.ToString(), If(area, color, "none"), If(area, "none", color), width, LineDash(style, width))
        End Sub

        Private Shared Function LineDash(style As XElement, width As Double) As String
            Dim custom = style?.Element(Art + "custDash")
            If custom IsNot Nothing Then
                Dim lengths = custom.Elements(Art + "ds").SelectMany(Function(stepElement) {
                    Number(CStr(stepElement.Attribute("d"))).GetValueOrDefault() * width / 100000,
                    Number(CStr(stepElement.Attribute("sp"))).GetValueOrDefault() * width / 100000
                }).ToArray()
                If lengths.Length > 0 AndAlso lengths.All(Function(length) length > 0) Then Return String.Join(" ", lengths.Select(AddressOf N))
            End If
            Select Case CStr(style?.Element(Art + "prstDash")?.Attribute("val"))
                Case "dash", "sysDash" : Return N(width * 3) & " " & N(width * 2)
                Case "lgDash" : Return N(width * 8) & " " & N(width * 3)
                Case "dot", "sysDot" : Return N(width) & " " & N(width * 2)
                Case "dashDot", "sysDashDot" : Return N(width * 3) & " " & N(width * 2) & " " & N(width) & " " & N(width * 2)
                Case "lgDashDot" : Return String.Join(" ", {8, 3, 1, 3}.Select(Function(length) N(length * width)))
                Case "lgDashDotDot" : Return String.Join(" ", {8, 3, 1, 3, 1, 3}.Select(Function(length) N(length * width)))
                Case "sysDashDotDot" : Return String.Join(" ", {3, 2, 1, 2, 1, 2}.Select(Function(length) N(length * width)))
                Case Else : Return Nothing
            End Select
        End Function

        Private Sub DrawMarker(marker As XElement, symbol As String, x As Double, y As Double, fallback As String)
            Dim radius = Math.Max(1, Math.Min(72, IntValue(marker, "size", 5))) / 1.5
            Dim style = Child(marker, "spPr")
            If symbol = "picture" AndAlso DrawPictureMarker(style, x, y, radius) Then Return
            Dim fill = Paint(style, fallback)
            Dim stroke = Paint(style?.Element(Art + "ln"), fallback)
            Select Case symbol
                Case "square"
                    Rect(x - radius, y - radius, radius * 2, radius * 2, fill, stroke, 1)
                Case "diamond"
                    Path($"M{N(x)} {N(y - radius)} L{N(x + radius)} {N(y)} {N(x)} {N(y + radius)} {N(x - radius)} {N(y)} Z", fill, stroke, 1)
                Case "triangle"
                    Path($"M{N(x)} {N(y - radius)} L{N(x + radius)} {N(y + radius)} {N(x - radius)} {N(y + radius)} Z", fill, stroke, 1)
                Case "x"
                    Line(x - radius, y - radius, x + radius, y + radius, stroke, 1)
                    Line(x + radius, y - radius, x - radius, y + radius, stroke, 1)
                Case "plus", "star"
                    Line(x - radius, y, x + radius, y, stroke, 1)
                    Line(x, y - radius, x, y + radius, stroke, 1)
                    If symbol = "star" Then
                        Line(x - radius, y - radius, x + radius, y + radius, stroke, 1)
                        Line(x + radius, y - radius, x - radius, y + radius, stroke, 1)
                    End If
                Case Else
                    Start("circle", "cx", N(x), "cy", N(y), "r", N(radius), "fill", fill, "stroke", stroke)
                    _writer.WriteEndElement()
            End Select
        End Sub

        Private Function CategoryCrossing(axis As XElement, horizontal As Boolean, reversed As Boolean, onTicks As Boolean) As Double?
            Dim position = Number(Value(axis, "crossesAt"))
            If position.HasValue AndAlso _chart.Count > 0 Then
                If _dateScale IsNot Nothing Then Return CategoryCoordinate(Math.Max(0, Math.Min(1, _dateScale.Ratio(position.Value))), horizontal, reversed)
                Dim index = CInt(Math.Max(1.0, Math.Min(_chart.Count, position.Value))) - 1
                Return CategoryPosition(index, horizontal, reversed, onTicks)
            End If
            Dim mode = Value(axis, "crosses")
            If mode <> "min" AndAlso mode <> "max" Then Return Nothing
            Dim high = (mode = "max") Xor reversed
            Return If(horizontal, If(high, _plot.Top, _plot.Bottom), If(high, _plot.Right, _plot.Left))
        End Function

        Private Function CategoryPosition(index As Integer, horizontal As Boolean, reversed As Boolean, onTicks As Boolean) As Double
            Dim ratio = If(onTicks AndAlso _chart.Count > 1, index / (_chart.Count - 1.0), (index + 0.5) / Math.Max(1, _chart.Count))
            If _dateScale IsNot Nothing Then ratio = _dateScale.Ratio(_dateScale.Serial(index))
            Return CategoryCoordinate(ratio, horizontal, reversed)
        End Function

        Private Function CategoryCoordinate(ratio As Double, horizontal As Boolean, reversed As Boolean) As Double
            If reversed Then ratio = 1 - ratio
            Return If(horizontal, _plot.Bottom - _plot.Height * ratio, _plot.Left + _plot.Width * ratio)
        End Function

        Private Function ValuePosition(value As Double, scale As AxisScale, horizontal As Boolean) As Double
            Dim ratio = scale.Ratio(value)
            Return If(horizontal, _plot.Left + _plot.Width * ratio, _plot.Bottom - _plot.Height * ratio)
        End Function

        Private NotInheritable Class CartesianGroup
            Friend ReadOnly Group As Group
            Friend ReadOnly Lower As Double()()
            Friend ReadOnly Upper As Double?()()

            Friend Sub New(group As Group, count As Integer, dateScale As DateCategoryScale)
                Me.Group = group
                ReDim Lower(group.Series.Length - 1)
                ReDim Upper(group.Series.Length - 1)
                Dim positive(count - 1) As Double
                Dim negative(count - 1) As Double
                Dim positiveTotals(count - 1) As Double
                Dim negativeTotals(count - 1) As Double
                If group.Grouping = "percentStacked" Then
                    For Each series In group.Series
                        For index = 0 To count - 1
                            Dim raw = series.ValueAt(index).GetValueOrDefault()
                            If raw >= 0 Then
                                positiveTotals(index) += raw
                            Else
                                negativeTotals(index) -= raw
                            End If
                        Next
                    Next
                End If
                For i = 0 To group.Series.Length - 1
                    ReDim Lower(i)(count - 1)
                    ReDim Upper(i)(count - 1)
                    For index = 0 To count - 1
                        If dateScale IsNot Nothing AndAlso Not dateScale.HasDate(index) Then Continue For
                        Dim point = group.Series(i).ValueAt(index)
                        If group.Stacked Then Lower(i)(index) = If(point.GetValueOrDefault() >= 0, positive(index), negative(index))
                        If Not point.HasValue Then Continue For
                        Dim raw = point.Value
                        If group.Grouping = "percentStacked" Then
                            Dim total = If(raw >= 0, positiveTotals(index), negativeTotals(index))
                            raw = If(total = 0, 0, raw / total)
                        End If
                        Upper(i)(index) = Lower(i)(index) + raw
                        If Not group.Stacked Then Continue For
                        If raw >= 0 Then
                            positive(index) = Upper(i)(index).Value
                        Else
                            negative(index) = Upper(i)(index).Value
                        End If
                    Next
                Next
            End Sub
        End Class

        Private Enum AutoValueAxisFit
            None
            Category
            Numeric
        End Enum

        Private NotInheritable Class AxisScale
            Private ReadOnly _minimum As Double
            Private ReadOnly _maximum As Double
            Private ReadOnly _unit As Double
            Private ReadOnly _reversed As Boolean
            Private ReadOnly _logBase As Double
            Friend ReadOnly Percent As Boolean

            Friend ReadOnly Property MajorUnit As Double
                Get
                    Return _unit
                End Get
            End Property

            Friend Sub New(axis As XElement, bands As CartesianGroup(), dimension As Double, Optional tickSpacing As Double = 43,
                           Optional automaticFit As AutoValueAxisFit = AutoValueAxisFit.None, Optional horizontalFit As Boolean = False)
                Me.New(axis, bands.SelectMany(Function(band) band.Upper).SelectMany(Function(series) series),
                       dimension, bands.All(Function(band) band.Group.Grouping = "percentStacked"), tickSpacing, automaticFit, horizontalFit)
            End Sub

            Friend Sub New(axis As XElement, values As IEnumerable(Of Double?), dimension As Double, Optional normalized As Boolean = False,
                           Optional tickSpacing As Double = 43, Optional automaticFit As AutoValueAxisFit = AutoValueAxisFit.None,
                           Optional horizontalFit As Boolean = False, Optional preferredMajorUnit As Double? = Nothing)
                Dim scaling = Child(axis, "scaling")
                _logBase = Number(Value(scaling, "logBase")).GetValueOrDefault()
                If Child(scaling, "logBase") IsNot Nothing AndAlso (_logBase < 2 OrElse _logBase > 1000) Then
                    Throw New NotSupportedException("The logarithmic axis base must be between 2 and 1000.")
                End If
                If _logBase > 0 AndAlso normalized Then Throw New NotSupportedException("A percentage-stacked chart cannot use a logarithmic value axis.")
                _reversed = Value(scaling, "orientation") = "maxMin"
                Dim minimum = Double.PositiveInfinity
                Dim maximum = Double.NegativeInfinity
                For Each point In values
                    If Not point.HasValue OrElse Not CanPlot(point.Value) Then Continue For
                    Dim transformed = ToAxisUnits(point.Value)
                    minimum = Math.Min(minimum, transformed)
                    maximum = Math.Max(maximum, transformed)
                Next
                Percent = normalized
                If Percent Then
                    minimum = If(minimum < 0, -1, 0)
                    maximum = If(maximum > 0 OrElse minimum = 0, 1, 0)
                End If
                Dim explicitMin = ReadBound(scaling, "min")
                Dim explicitMax = ReadBound(scaling, "max")
                Dim explicitUnit = Number(Value(axis, "majorUnit"))
                Dim target = Math.Max(2, Math.Min(10, Math.Floor(dimension / tickSpacing)))
                Dim automaticUnit As Double? = Nothing
                If _logBase = 0 AndAlso Not Percent Then
                    If automaticFit <> AutoValueAxisFit.None AndAlso Not Double.IsInfinity(minimum) AndAlso
                       Not explicitMin.HasValue AndAlso Not explicitMax.HasValue AndAlso Not explicitUnit.HasValue Then
                        Dim automaticSpacing = If(horizontalFit, HorizontalValueTickSpacing, AutomaticVerticalTickSpacing)
                        Dim automaticTarget = Math.Max(2, Math.Min(10, Math.Floor(dimension / automaticSpacing)))
                        If automaticFit = AutoValueAxisFit.Category AndAlso Not horizontalFit Then
                            ' Compact vertical charts can fit four intervals at nearly one label height per interval.
                            automaticTarget = Math.Max(automaticTarget, Math.Min(4, Math.Floor(dimension / (AxisFontSize + 2))))
                        End If
                        Dim fit = FitLinearAxis(minimum, maximum, automaticTarget, automaticFit, horizontalFit)
                        minimum = fit.Minimum
                        maximum = fit.Maximum
                        automaticUnit = fit.Unit
                    Else
                        minimum = Math.Min(0, minimum)
                        maximum = Math.Max(0, maximum)
                    End If
                End If
                If _logBase > 0 Then
                    If Double.IsPositiveInfinity(minimum) Then minimum = If(explicitMax, 1) - 1
                    If Double.IsNegativeInfinity(maximum) Then maximum = If(explicitMin, minimum) + 1
                    minimum = Math.Floor(minimum)
                    maximum = Math.Ceiling(maximum)
                End If
                minimum = If(explicitMin, minimum)
                maximum = If(explicitMax, maximum)
                If maximum <= minimum AndAlso _logBase > 0 AndAlso Not (explicitMin.HasValue AndAlso explicitMax.HasValue) Then
                    If explicitMax.HasValue Then
                        minimum = maximum - 1
                    Else
                        maximum = minimum + 1
                    End If
                End If
                If maximum <= minimum Then
                    If explicitMin.HasValue AndAlso explicitMax.HasValue Then Throw New NotSupportedException("The value axis minimum must be less than its maximum.")
                    If explicitMax.HasValue Then
                        minimum = maximum - Math.Max(1, Math.Abs(maximum) * 0.2)
                    Else
                        maximum = minimum + Math.Max(1, Math.Abs(minimum) * 0.2)
                    End If
                End If
                If preferredMajorUnit.HasValue AndAlso (maximum - minimum) / preferredMajorUnit.Value > 10 Then preferredMajorUnit = Nothing
                _unit = If(_logBase > 0, 1, If(explicitUnit, If(preferredMajorUnit, If(automaticUnit, NiceUnit((maximum - minimum) / target)))))
                If _unit <= 0 OrElse Double.IsInfinity(_unit) OrElse Double.IsNaN(_unit) Then Throw New NotSupportedException("The value axis scale exceeds the SVG renderer's numeric range.")
                _minimum = If(explicitMin.HasValue OrElse Percent, minimum, Math.Floor(Math.Round(minimum / _unit, 10)) * _unit)
                _maximum = If(explicitMax.HasValue OrElse Percent, maximum, Math.Ceiling(Math.Round(maximum / _unit, 10)) * _unit)
                If Double.IsInfinity(_maximum - _minimum) Then Throw New NotSupportedException("The value axis scale exceeds the SVG renderer's numeric range.")
                If _logBase > 0 AndAlso (Math.Pow(_logBase, _minimum) <= 0 OrElse Double.IsInfinity(Math.Pow(_logBase, _maximum))) Then
                    Throw New NotSupportedException("The logarithmic value axis bounds exceed the SVG renderer's numeric range.")
                End If
            End Sub

            Private Function ReadBound(scaling As XElement, name As String) As Double?
                Dim raw = Number(Value(scaling, name))
                If Not raw.HasValue Then Return Nothing
                If Not CanPlot(raw.Value) Then Throw New NotSupportedException("Logarithmic axis bounds must be positive.")
                Return ToAxisUnits(raw.Value)
            End Function

            Friend Function CanPlot(value As Double) As Boolean
                Return _logBase = 0 OrElse value > 0
            End Function

            Private Function ToAxisUnits(value As Double) As Double
                Return If(_logBase = 0, value, Math.Log(value, _logBase))
            End Function

            Friend Function CrossingValue(axis As XElement) As Double
                Dim explicitValue = Number(Value(axis, "crossesAt"))
                Dim mode = Value(axis, "crosses")
                Dim position = If(explicitValue.HasValue AndAlso CanPlot(explicitValue.GetValueOrDefault()), ToAxisUnits(explicitValue.GetValueOrDefault()),
                                  If(mode = "max", _maximum, If(mode = "min" OrElse _logBase > 0, _minimum, 0)))
                position = Math.Min(_maximum, Math.Max(_minimum, position))
                Return If(_logBase = 0, position, Math.Pow(_logBase, position))
            End Function

            Friend Function Contains(value As Double) As Boolean
                If Not CanPlot(value) Then Return False
                Dim position = ToAxisUnits(value)
                Return position >= _minimum AndAlso position <= _maximum
            End Function

            Friend Function Ratio(value As Double) As Double
                Dim position = If(CanPlot(value), (ToAxisUnits(value) - _minimum) / (_maximum - _minimum), 0)
                ' Keep clipped elements within representable SVG coordinates for explicit axis limits.
                position = Math.Max(-2, Math.Min(3, position))
                Return If(_reversed, 1 - position, position)
            End Function

            Friend Function BandBoundaries() As Double()
                Dim first = If(_logBase = 0, _minimum, Math.Pow(_logBase, _minimum))
                Dim last = If(_logBase = 0, _maximum, Math.Pow(_logBase, _maximum))
                Return ({first}).Concat(Ticks().Where(Function(value) value > first AndAlso value < last)).Concat({last}).ToArray()
            End Function

            Friend Iterator Function Ticks() As IEnumerable(Of Double)
                If _logBase > 0 Then
                    Dim first = CInt(Math.Ceiling(_minimum - 0.000000001))
                    Dim last = CInt(Math.Floor(_maximum + 0.000000001))
                    For exponent = first To last
                        Yield Math.Pow(_logBase, exponent)
                    Next
                    Return
                End If
                Dim count = (_maximum - _minimum) / _unit
                If count > 1000 Then Throw New NotSupportedException("The value axis has more than 1,000 major tick intervals.")
                For index = 0 To CInt(Math.Floor(count + 0.0000001))
                    Dim tick = _minimum + index * _unit
                    Yield If(Math.Abs(tick) < _unit * 0.0000001, 0, tick)
                Next
            End Function

            Friend Iterator Function MinorTicks(axis As XElement) As IEnumerable(Of Double)
                If _logBase > 0 Then
                    Dim first = CInt(Math.Floor(_minimum))
                    Dim last = CInt(Math.Ceiling(_maximum)) - 1
                    Dim factors = CInt(Math.Ceiling(_logBase)) - 2
                    Dim stride = Math.Max(1, CInt(Math.Ceiling(CDbl(last - first + 1) * factors / 1000)))
                    For exponent = first To last
                        For factor = 2 To factors + 1 Step stride
                            Dim value = Math.Pow(_logBase, exponent) * factor
                            If value > 0 AndAlso Not Double.IsInfinity(value) AndAlso Contains(value) Then Yield value
                        Next
                    Next
                    Return
                End If
                Dim interval = Number(Value(axis, "minorUnit")).GetValueOrDefault(_unit / 5)
                If interval <= 0 Then Return
                Dim count = Math.Floor((_maximum - _minimum) / interval)
                If Double.IsInfinity(count) Then Return
                Dim stepSize = Math.Max(1, Math.Ceiling(count / 1000)) * interval
                For index = 1 To CInt(Math.Floor((_maximum - _minimum) / stepSize + 0.0000001))
                    Dim offset = index * stepSize
                    Dim majorIndex = offset / _unit
                    If Math.Abs(majorIndex - Math.Round(majorIndex)) > 0.0000001 Then Yield _minimum + offset
                Next
            End Function

            Private Shared Function FitLinearAxis(minimum As Double, maximum As Double, target As Double,
                                                   layout As AutoValueAxisFit, horizontal As Boolean) As (Minimum As Double, Maximum As Double, Unit As Double)
                If minimum = 0 AndAlso maximum = 0 Then Return (0, 1, If(target >= 8, 0.1, 0.2))
                If maximum <= 0 Then
                    Dim mirrored = FitLinearAxis(-maximum, -minimum, target, layout, horizontal)
                    Return (-mirrored.Maximum, -mirrored.Minimum, mirrored.Unit)
                End If
                Dim spread = maximum - minimum
                Dim headroom = If(spread > 0, spread, maximum) * 0.05
                If minimum < 0 Then
                    Dim lowerBound = minimum - headroom
                    Dim upperBound = maximum + headroom
                    Return (lowerBound, upperBound, FitMajorUnit(spread, lowerBound, upperBound, target, horizontal))
                End If
                ' Excel resets the nearer bound to zero for broad positive ranges.
                Dim tight = spread > 0 AndAlso spread <= maximum / 6
                Dim lower = 0.0
                If tight Then
                    lower = minimum - spread * If(layout = AutoValueAxisFit.Numeric, 0.05, 0.5)
                    If Not horizontal OrElse layout = AutoValueAxisFit.Category Then target = Math.Max(9, target)
                End If
                Dim upper = maximum + headroom
                Return (lower, upper, FitMajorUnit(maximum - lower, lower, upper, target, horizontal AndAlso Not tight))
            End Function

            Private Shared Function FitMajorUnit(spread As Double, lower As Double, upper As Double, target As Double,
                                                 horizontal As Boolean) As Double
                If horizontal AndAlso target < 10 Then
                    ' An extra interval can fit if rounding both padded bounds leaves enough room.
                    Dim candidate = NiceUnit(spread / (target + 1), False)
                    Dim intervals = Math.Ceiling(upper / candidate) - Math.Floor(lower / candidate)
                    If intervals <= target + 1 Then Return candidate
                End If
                Return NiceUnit(spread / target, False)
            End Function

            Private Shared Function NiceUnit(value As Double, Optional allowTwoAndHalf As Boolean = True) As Double
                Dim power = Math.Pow(10, Math.Floor(Math.Log10(value)))
                If power = 0 Then Return value
                ' Binary rounding in a narrow decimal range can place an exact step just above its threshold.
                Dim factor = Math.Round(value / power, 10)
                Return If(factor <= 1, 1, If(factor <= 2, 2, If(allowTwoAndHalf AndAlso factor <= 2.5, 2.5, If(factor <= 5, 5, 10)))) * power
            End Function
        End Class
    End Class

End Namespace
