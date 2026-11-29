Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps

    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private Sub DrawCircular()
            Dim chartGroup = _chart.Groups(0)
            Dim hole = If(chartGroup.Kind = "pieChart", 0.0, Math.Max(0.1, Math.Min(0.9, IntValue(chartGroup.Xml, "holeSize", 50) / 100.0)))
            Dim radius = Math.Min(_plot.Width, _plot.Height) / 2
            Dim ringWidth = radius * (1 - hole) / chartGroup.Series.Length
            Dim centerX = _plot.Left + _plot.Width / 2
            Dim centerY = _plot.Top + _plot.Height / 2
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
                    Dim fill = PointColor(series, index, If(Value(chartGroup.Xml, "varyColors", "1") = "0", _chart.Accent(seriesIndex), _chart.Accent(index)))
                    Dim stroke = _chart.Fill(Child(point, "spPr")?.Element(Art + "ln"), "#FFFFFF")
                    DrawSector(x, y, inside, outside, angle, finish, fill, stroke)
                    Dim dataLabelInfo = DataLabel(chartGroup, series, index, raw, share)
                    If dataLabelInfo.Text.Length > 0 Then
                        Dim labelRadius = If(dataLabelInfo.Position = "outEnd", outside + 10, If(dataLabelInfo.Position = "inEnd", outside - 7, (inside + outside) / 2))
                        Dim align = If(dataLabelInfo.Position <> "outEnd", "middle", If(Math.Cos(middle) < 0, "end", "start"))
                        Label(x + Math.Cos(middle) * labelRadius, y + Math.Sin(middle) * labelRadius + dataLabelInfo.Size / 3,
                              dataLabelInfo.Text, align, dataLabelInfo.Size, dataLabelInfo.Color)
                    End If
                    angle = finish
                Next
            Next
        End Sub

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
                    $"M{OnCircle(x, y, inner, startAngle)} {Arc(x, y, inner, middle, startAngle, False)} {Arc(x, y, inner, finish, middle, False)} Z"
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
                    Dim color = dataLabelInfo.Color
                    Dim category = If(band.Group.Kind = "barChart", BarCenter(band.Group, i, index, horizontal, reversed),
                                      CategoryPosition(index, horizontal, reversed, onTicks))
                    Dim start = ValuePosition(band.Lower(i)(index), scale, horizontal)
                    Dim finish = ValuePosition(band.Upper(i)(index).Value, scale, horizontal)
                    Dim direction = Math.Sign(finish - start)
                    Dim labelPoint = finish + direction * 5
                    Select Case dataLabelInfo.Position
                        Case "ctr" : labelPoint = (start + finish) / 2
                        Case "inEnd" : labelPoint = finish - direction * (dataLabelInfo.Size + 3)
                        Case "inBase" : labelPoint = start + direction * (dataLabelInfo.Size + 3)
                    End Select
                    If horizontal Then
                        Label(labelPoint, category + dataLabelInfo.Size / 3, dataLabelInfo.Text, If(dataLabelInfo.Position = "outEnd", If(direction > 0, "start", "end"), "middle"), dataLabelInfo.Size, color)
                    Else
                        Label(category, labelPoint + If(dataLabelInfo.Position = "ctr", dataLabelInfo.Size / 3, 0), dataLabelInfo.Text, "middle", dataLabelInfo.Size, color)
                    End If
                Next
            Next
        End Sub

        Private Function DataLabel(group As Group, series As SeriesData, index As Integer, raw As Double, share As Double?,
                                   Optional numericCategory As String = Nothing, Optional bubbleSize As Double? = Nothing) As (Text As String, Position As String, Size As Double, Color As String)
            Dim groupLabels = Child(group.Xml, "dLbls")
            Dim seriesLabels = Child(series.Xml, "dLbls")
            If groupLabels Is Nothing AndAlso seriesLabels Is Nothing Then Return (String.Empty, Nothing, 0, Nothing)
            Dim individual = If(seriesLabels, groupLabels).Elements(ChartNamespace + "dLbl").FirstOrDefault(Function(node) IntValue(node, "idx", -1) = index)
            Dim options = {individual, seriesLabels, groupLabels}
            If LabelOption(options, "delete", "0") = "1" Then Return (String.Empty, Nothing, 0, Nothing)
            Dim style = options.FirstOrDefault(Function(node) Child(node, "txPr") IsNot Nothing)
            Dim format = options.Select(Function(node) CStr(Child(node, "numFmt")?.Attribute("formatCode"))).FirstOrDefault(Function(code) code IsNot Nothing)
            Dim valueList As New List(Of String)
            If Child(individual, "tx") IsNot Nothing Then
                valueList.Add(ReadText(individual, _chart.ReadReference))
            Else
                If LabelOption(options, "showSerName", "0") = "1" Then valueList.Add(series.Name)
                If LabelOption(options, "showCatName", "0") = "1" Then valueList.Add(If(numericCategory, Category(index)))
                If LabelOption(options, "showVal", "0") = "1" Then valueList.Add(FormatNumber(raw, format))
                If bubbleSize.HasValue AndAlso LabelOption(options, "showBubbleSize", "0") = "1" Then valueList.Add(FormatNumber(bubbleSize.Value, format))
                If share.HasValue AndAlso LabelOption(options, "showPercent", "0") = "1" Then valueList.Add(FormatNumber(share.Value, If(format, "0%")))
            End If
            Dim separator = options.Select(Function(node) Child(node, "separator")?.Value).FirstOrDefault(Function(value) value IsNot Nothing)
            Dim position = LabelOption(options, "dLblPos", If(IsCircular OrElse group.Stacked, "ctr", "outEnd"))
            Return (String.Join(If(separator, ", "), valueList), position, TextSize(style, 11), TextColor(style, "#404040"))
        End Function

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
