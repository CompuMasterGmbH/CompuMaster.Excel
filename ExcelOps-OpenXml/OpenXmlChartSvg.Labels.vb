Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps

    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private Shared ReadOnly DefaultPieLeader As New XElement(ChartNamespace + "leaderLines")

        Private Sub DrawCircular()
            Dim chartGroup = _chart.PrimaryGroup
            Dim hole = If(chartGroup.Kind = "pieChart", 0.0, Math.Max(0.1, Math.Min(0.9, IntValue(chartGroup.Xml, "holeSize", 50) / 100.0)))
            Dim outsideLabels = chartGroup.Xml.Descendants(ChartNamespace + "dLblPos").
                Any(Function(position) CStr(position.Attribute("val")) = "outEnd" OrElse
                    (CStr(position.Attribute("val")) = "bestFit" AndAlso Child(position.Parent, "layout") Is Nothing))
            Dim topClearance = If(outsideLabels, Math.Min(24, _plot.Height * 0.2), 0)
            Dim bottomClearance = If(outsideLabels, Math.Min(12, _plot.Height * 0.1), 0)
            Dim sideClearance = If(outsideLabels, Math.Min(80, _plot.Width * 0.15), 0)
            Dim availableHeight = _plot.Height - topClearance - bottomClearance
            Dim radius = Math.Min(_plot.Width - 2 * sideClearance, availableHeight) / 2
            Dim ringWidth = radius * (1 - hole) / chartGroup.Series.Length
            Dim centerX = _plot.Left + _plot.Width / 2
            Dim centerY = _plot.Top + topClearance + availableHeight / 2
            Dim labels As New List(Of PieLabelPlacement)
            For seriesIndex = 0 To chartGroup.Series.Length - 1
                Dim series = chartGroup.Series(seriesIndex)
                Dim maxValue = series.Values.Select(Function(val) Math.Abs(val.GetValueOrDefault())).DefaultIfEmpty().Max()
                If maxValue = 0 Then Continue For
                Dim total = series.Values.Sum(Function(val) Math.Abs(val.GetValueOrDefault()) / maxValue)
                Dim angle = (IntValue(chartGroup.Xml, "firstSliceAng", 0) - 90) * Math.PI / 180
                Dim outside = radius * hole + (seriesIndex + 1) * ringWidth
                Dim inside = outside - ringWidth
                For index = 0 To series.Values.Length - 1
                    Dim raw = series.Values(index).GetValueOrDefault()
                    If raw = 0 Then Continue For
                    Dim share = Math.Abs(raw) / maxValue / total
                    Dim finish = angle + share * 2 * Math.PI
                    Dim middle = (angle + finish) / 2
                    Dim point As XElement = Nothing
                    series.PointStyles.TryGetValue(index, point)
                    Dim explosion = IntValue(point, "explosion", IntValue(series.Xml, "explosion", 0)) / 100.0
                    Dim x = centerX + Math.Cos(middle) * outside * explosion
                    Dim y = centerY + Math.Sin(middle) * outside * explosion
                    Dim fill = PointColor(series, index, If(Value(chartGroup.Xml, "varyColors", "1") = "0", PresetAccent(seriesIndex), PresetAccent(index)))
                    Dim stroke = _chart.Fill(Child(point, "spPr")?.Element(Art + "ln"), "#FFFFFF")
                    DrawSector(x, y, inside, outside, angle, finish, fill, stroke)
                    Dim dataLabelInfo = DataLabel(chartGroup, series, index, raw, share)
                    If dataLabelInfo.Text.Length > 0 Then
                        Dim external = dataLabelInfo.Position = "outEnd" OrElse
                            (dataLabelInfo.Position = "bestFit" AndAlso dataLabelInfo.ManualLayout Is Nothing AndAlso
                             Not FitsPieSliceLabel(dataLabelInfo, inside, outside, angle, finish))
                        Dim labelRadius = If(external, outside + 10, If(dataLabelInfo.Position = "inEnd", outside - 7, (inside + outside) / 2))
                        Dim cosine = Math.Cos(middle)
                        Dim sine = Math.Sin(middle)
                        Dim align = If(Not external, "middle", If(cosine < 0, "end", "start"))
                        Dim baseline = y + sine * labelRadius + dataLabelInfo.Size / 3
                        If external AndAlso sine < 0 Then baseline -= dataLabelInfo.Size * Math.Abs(sine) / 2
                        labels.Add(New PieLabelPlacement(dataLabelInfo, x + cosine * labelRadius, baseline, align,
                                                        x + cosine * outside, y + sine * outside, external))
                    End If
                    angle = finish
                Next
            Next
            ArrangePieLabels(labels, centerX, radius)
            For Each item In labels
                Dim position = PositionDataLabel(item.Info, item.X, item.Y, item.Align)
                If item.Info.LeaderStyle IsNot Nothing AndAlso (item.External OrElse item.Info.ManualLayout IsNot Nothing) Then
                    DrawDataLabelLeader(item.Info, position, item.EdgeX, item.EdgeY)
                End If
                StyledLabel(position.X, position.Y, item.Text, position.Align, item.Info.Style)
            Next
        End Sub

        Private Sub ArrangePieLabels(labels As IEnumerable(Of PieLabelPlacement), center As Double, radius As Double)
            Const edgePadding As Double = 4
            Const rowGap As Double = 2
            For Each side In labels.Where(Function(item) item.External AndAlso item.Info.ManualLayout Is Nothing).
                                    GroupBy(Function(item) item.Align)
                Dim ordered = side.OrderBy(Function(item) item.Y).ToArray()
                Dim top = _plot.Top
                Dim bottom = _plot.Bottom
                Dim leftSide = side.Key = "end"
                Dim crowded = ordered.Zip(ordered.Skip(1), Function(first, second)
                    Return second.Y - second.Info.Size < first.Y - first.Info.Size + first.Height + rowGap
                End Function).Any(Function(overlap) overlap)
                Dim gutterX = center + If(leftSide, -(radius + edgePadding), radius + edgePadding)
                Dim gutterWidth = If(leftSide, gutterX, _width - gutterX) - edgePadding
                Dim wrapped As String() = Nothing
                If crowded AndAlso gutterWidth >= 48 Then
                    wrapped = ordered.Select(Function(item) WrapText(item.Text, gutterWidth, item.Info.Size)).ToArray()
                    Dim gutterHeight =
                        ordered.Select(Function(item, index) item.Info.Size * 1.16 * wrapped(index).Split(ChrW(10)).Length).Sum() +
                        rowGap * (ordered.Length - 1)
                    If gutterHeight > bottom - top Then wrapped = Nothing
                End If
                For index = 0 To ordered.Length - 1
                    Dim item = ordered(index)
                    If wrapped IsNot Nothing Then
                        item.Text = wrapped(index)
                        item.X = gutterX
                        Continue For
                    End If
                    Dim preferredWidth = item.Text.Split(ChrW(10)).Max(Function(line) Measure(line, item.Info.Style))
                    If leftSide Then
                        item.X = Math.Max(item.X, Math.Min(center - edgePadding, preferredWidth + edgePadding))
                    Else
                        item.X = Math.Min(item.X, Math.Max(center + edgePadding, _width - preferredWidth - edgePadding))
                    End If
                    Dim available = If(leftSide, item.X, _width - item.X) - edgePadding
                    If preferredWidth > available AndAlso available > 0 Then item.Text = WrapText(item.Text, available, item.Info.Size)
                Next
                Dim required = ordered.Sum(Function(item) item.Height) + rowGap * (ordered.Length - 1)
                If required > bottom - top Then Continue For

                ' Pack from the preferred baselines and shift upward only if the last label would overflow.
                Dim previousBottom = top - rowGap
                For Each item In ordered
                    item.Y = Math.Max(item.Y, previousBottom + rowGap + item.Info.Size)
                    previousBottom = item.Y - item.Info.Size + item.Height
                Next
                Dim nextTop = bottom + rowGap
                For index = ordered.Length - 1 To 0 Step -1
                    Dim item = ordered(index)
                    item.Y = Math.Min(item.Y, nextTop - rowGap + item.Info.Size - item.Height)
                    nextTop = item.Y - item.Info.Size
                Next
            Next
        End Sub

        Private NotInheritable Class PieLabelPlacement
            Friend ReadOnly Info As ChartDataLabel
            Friend ReadOnly Align As String
            Friend ReadOnly EdgeX, EdgeY As Double
            Friend ReadOnly External As Boolean
            Friend X, Y As Double
            Friend Text As String

            Friend Sub New(info As ChartDataLabel, x As Double, y As Double, align As String, edgeX As Double, edgeY As Double, external As Boolean)
                Me.Info = info
                Me.X = x
                Me.Y = y
                Me.Align = align
                Me.EdgeX = edgeX
                Me.EdgeY = edgeY
                Me.External = external
                Text = info.Text
            End Sub

            Friend ReadOnly Property Height As Double
                Get
                    Return Info.Size * 1.16 * Text.Split(ChrW(10)).Length
                End Get
            End Property
        End Class

        Private Shared Function FitsPieSliceLabel(info As ChartDataLabel, inner As Double, outer As Double,
                                                   startAngle As Double, endAngle As Double) As Boolean
            Const turn As Double = 2 * Math.PI
            Dim lines = info.Text.Split(ChrW(10))
            Dim halfWidth = lines.Max(Function(lineText) Measure(lineText, info.Style)) / 2 + 2
            Dim halfHeight = lines.Length * info.Size * 0.58 + 2
            Dim radius = (inner + outer) / 2
            Dim middle = (startAngle + endAngle) / 2
            Dim x = radius * Math.Cos(middle)
            Dim y = radius * Math.Sin(middle)
            For Each dx In {-halfWidth, halfWidth}
                For Each dy In {-halfHeight, halfHeight}
                    Dim distance = Math.Sqrt((x + dx) ^ 2 + (y + dy) ^ 2)
                    If distance > outer OrElse distance < inner Then Return False
                    Dim angle = (Math.Atan2(y + dy, x + dx) - startAngle) Mod turn
                    If angle < 0 Then angle += turn
                    If angle > endAngle - startAngle Then Return False
                Next
            Next
            Return True
        End Function

        Private Sub DrawSector(x As Double, y As Double, inner As Double, outer As Double,
                               startAngle As Double, finish As Double, fill As String, stroke As String)
            If finish - startAngle >= 2 * Math.PI - 0.0000001 Then
                If inner <= 0.000001 Then
                    Start("circle", "cx", N(x), "cy", N(y), "r", N(outer), "fill", fill, "stroke", stroke)
                    _writer.WriteEndElement()
                    Return
                End If
                Dim middle = startAngle + Math.PI
                Dim data = $"M{OnCircle(x, y, outer, startAngle)} {Arc(x, y, outer, startAngle, middle, True)} {Arc(x, y, outer, middle, finish, True)} Z " &
                    $"M{OnCircle(x, y, inner, startAngle)} {Arc(x, y, inner, startAngle, middle, False)} {Arc(x, y, inner, middle, finish, False)} Z"
                Path(data, fill, stroke, 1)
                Return
            End If
            Dim pathData = $"M{OnCircle(x, y, outer, startAngle)} {Arc(x, y, outer, startAngle, finish, True)}"
            If inner > 0.000001 Then
                pathData &= $" L{OnCircle(x, y, inner, finish)} {Arc(x, y, inner, finish, startAngle, False)} Z"
            Else
                pathData &= $" L{N(x)} {N(y)} Z"
            End If
            Path(pathData, fill, stroke, 1)
        End Sub

        Private Shared Function Arc(x As Double, y As Double, radius As Double, start As Double, finish As Double, clockwise As Boolean) As String
            Return $"A{N(radius)} {N(radius)} 0 {If(Math.Abs(finish - start) > Math.PI, 1, 0)} {If(clockwise, 1, 0)} {OnCircle(x, y, radius, finish)}"
        End Function

        Private Shared Function OnCircle(x As Double, y As Double, radius As Double, angle As Double) As String
            Return N(x + radius * Math.Cos(angle)) & " " & N(y + radius * Math.Sin(angle))
        End Function

        Private Sub DrawCartesianLabels(band As CartesianGroup, scale As AxisScale,
                                        horizontal As Boolean, reversed As Boolean, onTicks As Boolean)
            For i = 0 To band.Group.Series.Length - 1
                Dim series = band.Group.Series(i)
                If Child(series.Xml, "dLbls") Is Nothing AndAlso Child(band.Group.Xml, "dLbls") Is Nothing Then Continue For
                For index = 0 To _chart.Count - 1
                    Dim raw = series.ValueAt(index)
                    If Not raw.HasValue Then Continue For
                    Dim share As Double? = Nothing
                    If band.Group.Grouping = "percentStacked" Then share = band.Upper(i)(index).Value - band.Lower(i)(index)
                    Dim dataLabelInfo = DataLabel(band.Group, series, index, raw.Value, share)
                    If dataLabelInfo.Text.Length = 0 OrElse Not scale.Contains(band.Upper(i)(index).Value) Then Continue For
                    Dim category = If(band.Group.Kind = "barChart", BarCenter(band.Group, i, index, horizontal, reversed),
                                      CategoryPosition(index, horizontal, reversed, onTicks))
                    Dim start = ValuePosition(band.Lower(i)(index), scale, horizontal)
                    Dim finish = ValuePosition(band.Upper(i)(index).Value, scale, horizontal)
                    If band.Group.Kind <> "barChart" Then
                        DrawPointDataLabel(dataLabelInfo, category, finish)
                        Continue For
                    End If
                    Dim direction = Math.Sign(finish - start)
                    Dim labelPoint = finish + direction * 5
                    Select Case dataLabelInfo.Position
                        Case "ctr" : labelPoint = (start + finish) / 2
                        Case "inEnd" : labelPoint = finish - direction * (dataLabelInfo.Size + 3)
                        Case "inBase" : labelPoint = start + direction * (dataLabelInfo.Size + 3)
                    End Select
                    If horizontal Then
                        DrawDataLabel(dataLabelInfo, labelPoint, category + dataLabelInfo.Size / 3,
                                      If(dataLabelInfo.Position = "outEnd", If(direction > 0, "start", "end"), "middle"))
                    Else
                        DrawDataLabel(dataLabelInfo, category, labelPoint + If(dataLabelInfo.Position = "ctr", dataLabelInfo.Size / 3, 0), "middle")
                    End If
                Next
            Next
        End Sub

        Private Function DataLabel(group As Group, series As SeriesData, index As Integer, raw As Double, share As Double?,
                                   Optional numericCategory As String = Nothing, Optional bubbleSize As Double? = Nothing) As ChartDataLabel
            Dim groupLabels = Child(group.Xml, "dLbls")
            Dim seriesLabels = Child(series.Xml, "dLbls")
            If groupLabels Is Nothing AndAlso seriesLabels Is Nothing Then Return New ChartDataLabel(String.Empty, Nothing, Nothing, Nothing, Nothing)
            Dim individual = If(seriesLabels?.Elements(ChartNamespace + "dLbl").FirstOrDefault(Function(node) IntValue(node, "idx", -1) = index),
                                groupLabels?.Elements(ChartNamespace + "dLbl").FirstOrDefault(Function(node) IntValue(node, "idx", -1) = index))
            Dim options = {individual, seriesLabels, groupLabels}
            If LabelOption(options, "delete", "0") = "1" Then Return New ChartDataLabel(String.Empty, Nothing, Nothing, Nothing, Nothing)
            Dim style = options.FirstOrDefault(Function(node) Child(node, "txPr") IsNot Nothing)
            Dim format = options.Select(Function(node) CStr(Child(node, "numFmt")?.Attribute("formatCode"))).FirstOrDefault(Function(code) code IsNot Nothing)
            Dim valueList As New List(Of String)
            If Child(individual, "tx") IsNot Nothing Then
                valueList.Add(ReadText(individual, _chart.ReadReference))
            Else
                If LabelOption(options, "showSerName", "0") = "1" Then valueList.Add(series.Name)
                If LabelOption(options, "showCatName", "0") = "1" Then valueList.Add(If(numericCategory, Category(index)))
                If LabelOption(options, "showVal", "0") = "1" Then valueList.Add(FormatNumber(raw, If(format, series.ValueFormat)))
                If bubbleSize.HasValue AndAlso LabelOption(options, "showBubbleSize", "0") = "1" Then valueList.Add(FormatNumber(bubbleSize.Value, format))
                If share.HasValue AndAlso LabelOption(options, "showPercent", "0") = "1" Then valueList.Add(FormatNumber(share.Value, If(format, "0%")))
            End If
            Dim separator = options.Select(Function(node) Child(node, "separator")?.Value).FirstOrDefault(Function(value) value IsNot Nothing)
            Dim position = LabelOption(options, "dLblPos", If(IsCircular OrElse group.Stacked, "ctr", "outEnd"))
            Dim manualLayout = Child(Child(individual, "layout"), "manualLayout")
            If manualLayout IsNot Nothing AndAlso position = "bestFit" Then position = LabelOption({seriesLabels, groupLabels}, "dLblPos", position)
            Dim leader = If(LabelOption(options, "showLeaderLines", "0") = "1",
                            If(options.Select(Function(node) Child(node, "leaderLines")).FirstOrDefault(Function(item) item IsNot Nothing), DefaultPieLeader), Nothing)
            Return New ChartDataLabel(String.Join(If(separator, ", "), valueList), position,
                                      ReadTextStyle(style, If(IsCircular, 12, 11), If(_darkPreset, "#FFFFFF", "#404040")), manualLayout, leader)
        End Function

        Private Sub DrawPointDataLabel(info As ChartDataLabel, x As Double, y As Double)
            Select Case info.Position
                Case "l" : DrawDataLabel(info, x - 5, y + info.Size / 3, "end")
                Case "r" : DrawDataLabel(info, x + 5, y + info.Size / 3, "start")
                Case "b" : DrawDataLabel(info, x, y + info.Size + 5, "middle")
                Case "ctr" : DrawDataLabel(info, x, y + info.Size / 3, "middle")
                Case Else : DrawDataLabel(info, x, y - 5, "middle")
            End Select
        End Sub

        Private Sub DrawDataLabel(info As ChartDataLabel, x As Double, y As Double, align As String)
            Dim placement = PositionDataLabel(info, x, y, align)
            StyledLabel(placement.X, placement.Y, info.Text, placement.Align, info.Style)
        End Sub

        Private Function PositionDataLabel(info As ChartDataLabel, x As Double, y As Double, align As String) As (X As Double, Y As Double, Align As String)
            If info.ManualLayout Is Nothing Then Return (x, y, align)
            Dim textWidth = info.Text.Split(ChrW(10)).Max(Function(line) Measure(line, info.Style))
            Dim padding = info.Size * 0.75
            Dim textLeft = x - If(align = "end", textWidth, If(align = "middle", textWidth / 2, 0))
            Dim saved = ReadManualAnnotationPosition(info.ManualLayout, textLeft - padding, y - info.Size * 1.3)
            Return (If(saved.X.HasValue, saved.X.GetValueOrDefault() + padding, x),
                    If(saved.Y.HasValue, saved.Y.GetValueOrDefault() + info.Size * 1.3, y),
                    If(saved.X.HasValue, "start", align))
        End Function

        Private Sub DrawDataLabelLeader(info As ChartDataLabel, position As (X As Double, Y As Double, Align As String), edgeX As Double, edgeY As Double)
            Dim style = Child(info.LeaderStyle, "spPr")?.Element(Art + "ln")
            Dim color = _chart.Fill(style, "#808080")
            If color = "none" Then Return
            Dim endX = position.X + If(position.Align = "end", 3, -3)
            Dim endY = position.Y - info.Size / 3
            Dim elbow = endX + If(edgeX < endX, -5, 5)
            Dim width = Number(CStr(style?.Attribute("w"))).GetValueOrDefault(9525) / 9525
            Path($"M{N(edgeX)} {N(edgeY)} L{N(elbow)} {N(endY)} H{N(endX)}", "none", color, width)
        End Sub

        Private Structure ChartDataLabel
            Friend ReadOnly Text As String
            Friend ReadOnly Position As String
            Friend ReadOnly Style As ChartTextStyle
            Friend ReadOnly ManualLayout As XElement
            Friend ReadOnly LeaderStyle As XElement

            Friend ReadOnly Property Size As Double
                Get
                    Return Style.Size
                End Get
            End Property

            Friend Sub New(text As String, position As String, style As ChartTextStyle, manualLayout As XElement, leaderStyle As XElement)
                Me.Text = text
                Me.Position = position
                Me.Style = style
                Me.ManualLayout = manualLayout
                Me.LeaderStyle = leaderStyle
            End Sub
        End Structure

        Private Shared Function LabelOption(options As XElement(), name As String, fallback As String) As String
            For Each optionNode In options
                If Child(optionNode, name) Is Nothing Then Continue For
                Dim optionValue = Value(optionNode, name, "1")
                Return If(optionValue = "true", "1", If(optionValue = "false", "0", optionValue))
            Next
            Return fallback
        End Function
    End Class

End Namespace
