Imports System.Globalization
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps
    Friend NotInheritable Partial Class OpenXmlExtendedChart
        Private Sub DrawDistribution(root As XElement, area As Box, palette As String())
            Dim series = _series(0)
            Dim options = Node(Node(series.Node, "layoutPr"), "binning")
            Dim entries As List(Of (Label As String, Value As Double))
            If series.Levels.Length > 0 AndAlso options Is Nothing Then
                entries = Enumerable.Range(0, series.Values.Length).Where(Function(index) series.Values(index).HasValue).
                    GroupBy(Function(index) series.Category(index), StringComparer.Ordinal).
                    Select(Function(items) (items.Key, items.Sum(Function(index) series.Values(index).Value))).ToList()
            Else
                entries = BinDistribution(series.Values.Where(Function(value) value.HasValue).Select(Function(value) value.Value).ToArray(), options)
            End If
            If entries.Count = 0 Then Return
            If _pareto Then entries = entries.OrderByDescending(Function(item) item.Value).ToList()
            Dim scale = ValueScale(area, entries.Select(Function(item) item.Value))
            DrawGrid(root, area, scale)
            Dim slot = area.Width / entries.Count
            Dim width = slot * If(options Is Nothing, 0.78, 1)
            Dim total = entries.Sum(Function(item) Math.Max(0, item.Value))
            Dim cumulative = 0.0
            Dim points As New List(Of String)
            For index = 0 To entries.Count - 1
                Dim entry = entries(index)
                Dim center = area.Left + slot * (index + 0.5)
                DrawBar(root, center - width / 2, width, 0, entry.Value, scale, Accent(palette, 0), If(options Is Nothing, "none", palette(0)))
                DrawCategory(root, area, center, entry.Label, index, entries.Count)
                cumulative += Math.Max(0, entry.Value)
                If _pareto AndAlso total > 0 Then points.Add(N(center) & "," & N(area.Bottom - area.Height * cumulative / total))
            Next
            If _pareto AndAlso points.Count > 0 Then
                root.Add(New XElement(Svg + "polyline", New XAttribute("points", String.Join(" ", points)), New XAttribute("fill", "none"),
                                      New XAttribute("stroke", Accent(palette, 1)), A("stroke-width", 2)))
                For percent = 0 To 100 Step 25
                    WriteLabel(root, area.Left + area.Width + 5, area.Bottom - area.Height * percent / 100 + 4, percent.ToString(CultureInfo.InvariantCulture) & "%", "start")
                Next
            End If
        End Sub

        Private Shared Function BinDistribution(values As Double(), options As XElement) As List(Of (Label As String, Value As Double))
            Dim result As New List(Of (Label As String, Value As Double))
            If values.Length = 0 Then Return result
            Dim minimum = values.Min()
            Dim maximum = values.Max()
            Dim under = Number(CStr(options?.Attribute("underflow")))
            Dim over = Number(CStr(options?.Attribute("overflow")))
            If under.HasValue AndAlso over.HasValue AndAlso under.Value >= over.Value Then Throw New NotSupportedException("Histogram overflow must exceed underflow.")
            Dim first = If(under, minimum)
            Dim last = If(over, maximum)
            If last < first Then
                result.Add((If(under.HasValue, "≤ " & N(first), "> " & N(last)), values.Length))
                Return result
            End If
            Dim span = last - first
            Dim requested = Number(Node(options, "binCount")?.Value)
            Dim width = Number(Node(options, "binSize")?.Value)
            If Not width.HasValue Then
                If requested.HasValue Then
                    If requested.Value < 1 OrElse requested.Value > 10000 Then Throw New NotSupportedException("The histogram bin count is outside the supported range.")
                    width = If(span > 0, span / requested.Value, 1)
                Else
                    Dim center = values.Average()
                    Dim sd = Math.Sqrt(values.Sum(Function(value) Math.Pow(value - center, 2)) / Math.Max(1, values.Length - 1))
                    Dim estimate = 3.5 * sd / Math.Pow(values.Length, 1.0 / 3.0)
                    width = If(estimate > 0, estimate, If(span > 0, span, 1))
                End If
            End If
            If width.Value <= 0 OrElse Double.IsInfinity(width.Value) OrElse Double.IsNaN(width.Value) Then Throw New NotSupportedException("The histogram bin width is invalid.")
            Dim rawCount = Math.Ceiling(span / width.Value - 0.000000001)
            If rawCount > 10000 Then Throw New NotSupportedException("The histogram has more than 10,000 bins.")
            Dim count = Math.Max(1, CInt(rawCount))
            Dim counts(count - 1) As Integer
            Dim rightClosed = CStr(options?.Attribute("intervalClosed")) <> "l"
            Dim below = 0
            Dim above = 0
            For Each sample In values
                If under.HasValue AndAlso (sample < first OrElse (rightClosed AndAlso sample = first)) Then
                    below += 1
                ElseIf over.HasValue AndAlso (sample > last OrElse (Not rightClosed AndAlso sample = last)) Then
                    above += 1
                Else
                    Dim position = (sample - first) / width.Value
                    Dim bin = If(rightClosed, Math.Ceiling(position) - 1, Math.Floor(position))
                    counts(CInt(Math.Max(0, Math.Min(count - 1, bin)))) += 1
                End If
            Next
            If under.HasValue Then result.Add((If(rightClosed, "≤ ", "< ") & N(first), below))
            For bin = 0 To count - 1
                Dim low = first + width.Value * bin
                Dim high = If(over.HasValue, Math.Min(last, low + width.Value), low + width.Value)
                Dim opening = If(rightClosed AndAlso (bin > 0 OrElse under.HasValue), "(", "[")
                Dim closing = If(rightClosed OrElse (bin = count - 1 AndAlso Not over.HasValue), "]", ")")
                result.Add(($"{opening}{N(low)}, {N(high)}{closing}", counts(bin)))
            Next
            If over.HasValue Then result.Add((If(rightClosed, "> ", "≥ ") & N(last), above))
            Return result
        End Function

        Private Shared Sub DrawWaterfallLegend(root As XElement, width As Double, y As Double, palette As String())
            Dim labels = If(CultureInfo.CurrentUICulture.TwoLetterISOLanguageName = "de", {"Anstieg", "Abfall", "Summe"}, {"Increase", "Decrease", "Total"})
            Dim total = labels.Sum(Function(label) label.Length * 5.5 + 20)
            Dim x = Math.Max(0, (width - total) / 2)
            For index = 0 To labels.Length - 1
                Rectangle(root, New Box(x, y, 8, 8), Accent(palette, index))
                WriteLabel(root, x + 11, y + 8, labels(index), "start", 10)
                x += labels(index).Length * 5.5 + 20
            Next
        End Sub

        Private Sub DrawWaterfall(root As XElement, area As Box, palette As String())
            Dim series = _series(0)
            If series.Values.Length = 0 Then Return
            Dim subtotal = Node(Node(series.Node, "layoutPr"), "subtotals")
            Dim totals As New HashSet(Of Integer)(If(subtotal?.Elements(ChartExNamespace + "idx").Select(Function(item) If(CType(item.Attribute("val"), Integer?), Integer.Parse(item.Value, CultureInfo.InvariantCulture))), Enumerable.Empty(Of Integer)()))
            Dim marks As New List(Of (Low As Double, High As Double, Color As String))
            Dim running = 0.0
            For index = 0 To series.Values.Length - 1
                Dim value = series.Values(index).GetValueOrDefault()
                Dim start = If(totals.Contains(index), 0, running)
                running = If(totals.Contains(index), value, running + value)
                marks.Add((start, running, Accent(palette, If(totals.Contains(index), 2, If(value >= 0, 0, 1)))))
            Next
            Dim scale = ValueScale(area, marks.SelectMany(Function(mark) {mark.Low, mark.High}))
            DrawGrid(root, area, scale)
            Dim slot = area.Width / marks.Count
            Dim width = slot * 0.67
            For index = 0 To marks.Count - 1
                Dim mark = marks(index)
                Dim center = area.Left + slot * (index + 0.5)
                DrawBar(root, center - width / 2, width, mark.Low, mark.High, scale, mark.Color)
                DrawCategory(root, area, center, series.Category(index), index, marks.Count)
                If index = marks.Count - 1 Then Continue For
                Dim y = scale.Y(mark.High)
                Segment(root, center + width / 2, y, center + slot - width / 2, y, "#8C8C8C")
            Next
        End Sub

        Private Sub DrawFunnel(root As XElement, area As Box, palette As String())
            Dim series = _series(0)
            If series.Values.Length = 0 Then Return
            Dim maximum = series.Values.Max(Function(value) value.GetValueOrDefault())
            If maximum <= 0 Then Return
            Const textSize As Double = 11
            Dim categories = Enumerable.Range(0, series.Values.Length).Select(Function(index) series.Category(index)).ToArray()
            Dim labelWidth = Math.Min(area.Width * 0.35, categories.Max(Function(caption) OpenXmlChartSvg.Measure(caption, textSize)) + 9)
            Dim axisX = area.Left + labelWidth
            Dim plotWidth = area.Width - labelWidth
            Dim center = axisX + plotWidth / 2
            Dim slot = area.Height / series.Values.Length
            Dim axis = _plot.Elements(ChartExNamespace + "axis").FirstOrDefault()
            Dim gap = Number(CStr(Node(axis, "catScaling")?.Attribute("gapWidth"))).GetValueOrDefault(0.06)
            Dim height = slot / (1 + Math.Max(0, gap))
            Dim valueVisibility = CStr(Node(Node(series.Node, "dataLabels"), "visibility")?.Attribute("value"))
            Dim showValue = valueVisibility <> "0" AndAlso valueVisibility <> "false"
            Segment(root, axisX, area.Top, axisX, area.Bottom, "#D9D9D9")
            For index = 0 To series.Values.Length - 1
                Dim value = series.Values(index).GetValueOrDefault()
                Dim y = area.Top + index * slot + (slot - height) / 2
                Dim width = plotWidth * Math.Max(0, value) / maximum
                Dim baseline = y + height / 2 + textSize * 0.35
                Rectangle(root, New Box(center - width / 2, y, width, height), Accent(palette, 0))
                If height >= textSize Then
                    Dim category = categories(index)
                    WriteLabel(root, axisX - 8, baseline, ShortenLabel(category, labelWidth - 11, textSize), "end", textSize, fullLabel:=category)
                    Dim valueText = N(value)
                    If showValue AndAlso width >= OpenXmlChartSvg.Measure(valueText, textSize) + 0.5 Then
                        WriteLabel(root, center, baseline, valueText, size:=textSize, color:="#FFFFFF")
                    End If
                End If
            Next
        End Sub

        Private Sub DrawBoxes(root As XElement, area As Box, palette As String())
            Dim groups = _series.SelectMany(Function(series, seriesIndex)
                                               Dim byCategory = Enumerable.Range(0, series.Values.Length).Where(Function(index) series.Values(index).HasValue).
                                                   GroupBy(Function(index) If(series.Levels.Length = 0, series.Label, series.Category(index)))
                                               Return byCategory.Select(Function(items) (Label:=items.Key, Series:=series, Color:=Accent(palette, seriesIndex),
                                                   Values:=items.Select(Function(index) series.Values(index).Value).OrderBy(Function(value) value).ToArray()))
                                           End Function).ToArray()
            If groups.Length = 0 Then Return
            Dim scale = ValueScale(area, groups.SelectMany(Function(group) group.Values))
            DrawGrid(root, area, scale)
            Dim categories = groups.GroupBy(Function(group) group.Label, StringComparer.Ordinal).ToArray()
            Dim slot = area.Width / categories.Length
            Dim maxSeriesCount = categories.Max(Function(group) group.Count())
            Dim width = slot * 0.58 / maxSeriesCount
            For index = 0 To categories.Length - 1
                Dim location = area.Left + slot * (index + 0.5)
                Dim items = categories(index).ToArray()
                For offset = 0 To items.Length - 1
                    Dim group = items(offset)
                    Dim center = location + (offset - (items.Length - 1) / 2.0) * width
                    DrawBox(root, group.Series, group.Values, group.Color, center, width, scale)
                Next
                DrawCategory(root, area, location, categories(index).Key, index, categories.Length)
            Next
        End Sub

        Private Sub DrawBox(root As XElement, series As SeriesData, values As Double(), color As String,
                            center As Double, width As Double, scale As ChartScale)
            Dim properties = Node(series.Node, "layoutPr")
            Dim exclusive = CStr(Node(properties, "statistics")?.Attribute("quartileMethod")) = "exclusive"
            Dim q1 = Quantile(values, 0.25, exclusive)
            Dim q2 = Quantile(values, 0.5, exclusive)
            Dim q3 = Quantile(values, 0.75, exclusive)
            Dim spread = (q3 - q1) * 1.5
            Dim lower = values.First(Function(value) value >= q1 - spread)
            Dim upper = values.Last(Function(value) value <= q3 + spread)
            Segment(root, center, scale.Y(lower), center, scale.Y(upper), color)
            Segment(root, center - width / 4, scale.Y(lower), center + width / 4, scale.Y(lower), color)
            Segment(root, center - width / 4, scale.Y(upper), center + width / 4, scale.Y(upper), color)
            DrawBar(root, center - width / 2, width, q1, q3, scale, OpenXmlExcelDataOperations.ApplyChartTint(color, 0.35), color)
            Segment(root, center - width / 2, scale.Y(q2), center + width / 2, scale.Y(q2), color)
            Dim visibility = Node(properties, "visibility")
            If CStr(visibility?.Attribute("outliers")) <> "0" Then
                For Each sample In values.Where(Function(point) point < lower OrElse point > upper)
                    root.Add(New XElement(Svg + "circle", A("cx", center), A("cy", scale.Y(sample)), A("r", 2.25), New XAttribute("fill", color)))
                Next
            End If
            If CStr(visibility?.Attribute("meanMarker")) <> "0" Then
                Dim y = scale.Y(values.Average())
                Segment(root, center - 4, y - 4, center + 4, y + 4, color)
                Segment(root, center - 4, y + 4, center + 4, y - 4, color)
            End If
        End Sub

        Private Shared Function Quantile(values As Double(), fraction As Double, exclusive As Boolean) As Double
            Dim rank = If(exclusive, (values.Length + 1) * fraction - 1, (values.Length - 1) * fraction)
            rank = Math.Min(values.Length - 1, Math.Max(0, rank))
            Dim lower = CInt(Math.Floor(rank))
            Dim upper = CInt(Math.Ceiling(rank))
            Return values(lower) + (values(upper) - values(lower)) * (rank - lower)
        End Function

        Private Function ValueScale(area As Box, values As IEnumerable(Of Double)) As ChartScale
            Dim axis = _plot.Elements(ChartExNamespace + "axis").Select(Function(item) Node(item, "valScaling")).FirstOrDefault(Function(item) item IsNot Nothing)
            Dim savedMin = Number(CStr(axis?.Attribute("min")))
            Dim savedMax = Number(CStr(axis?.Attribute("max")))
            Dim minimum = If(savedMin, Math.Min(0, values.Min()))
            Dim maximum = If(savedMax, Math.Max(0, values.Max()))
            If maximum = minimum Then maximum = minimum + 1
            If maximum <= minimum OrElse Double.IsInfinity(maximum - minimum) Then Throw New NotSupportedException("The extended chart value scale is invalid.")
            Dim interval = (maximum - minimum) / 5.0
            If _layout = "waterfall" OrElse _layout = "boxWhisker" Then
                If _layout = "boxWhisker" AndAlso Not savedMax.HasValue Then maximum += (maximum - minimum) * 0.1
                Dim desired = Math.Min(10, Math.Max(2, Math.Floor(area.Height / If(_layout = "boxWhisker", 38, 22))))
                Dim raw = (maximum - minimum) / desired
                Dim order = Math.Pow(10, Math.Floor(Math.Log10(raw)))
                If order > 0 AndAlso Not Double.IsInfinity(order) Then
                    Dim first = raw / order
                    interval = If(first <= 1, 1, If(first <= 2, 2, If(first <= 2.5, 2.5, If(first <= 5, 5, 10)))) * order
                    If Not savedMin.HasValue Then minimum = Math.Floor(minimum / interval) * interval
                    If Not savedMax.HasValue Then maximum = Math.Ceiling(maximum / interval) * interval
                End If
            End If
            Return New ChartScale(area, minimum, maximum, interval)
        End Function

        Private Shared Sub DrawGrid(root As XElement, area As Box, scale As ChartScale)
            For index = 0 To CInt(Math.Min(20, Math.Floor((scale.Maximum - scale.Minimum) / scale.Interval + 0.000001)))
                Dim value = scale.Minimum + scale.Interval * index
                Dim y = scale.Y(value)
                Segment(root, area.Left, y, area.Left + area.Width, y, "#D9D9D9")
                WriteLabel(root, area.Left - 5, y + 4, N(value), "end")
            Next
        End Sub

        Private Shared Sub DrawBar(root As XElement, x As Double, width As Double, baseline As Double, value As Double,
                                   scale As ChartScale, fill As String, Optional stroke As String = "none")
            Dim a = scale.Y(baseline)
            Dim b = scale.Y(value)
            Rectangle(root, New Box(x, Math.Min(a, b), width, Math.Abs(a - b)), fill, stroke)
        End Sub

        Private Shared Sub DrawCategory(root As XElement, area As Box, x As Double, text As String, index As Integer, count As Integer)
            Dim skip = Math.Max(1, CInt(Math.Ceiling(count * 36 / area.Width)))
            If index Mod skip <> 0 Then Return
            Dim width = Math.Min(area.Width / count * skip - 5, 2 * Math.Min(x, area.Left + area.Width - x) - 2)
            WriteLabel(root, x, area.Bottom + 16, ShortenLabel(text, width, 12), fullLabel:=text)
        End Sub

        Private Shared Function ShortenLabel(text As String, width As Double, size As Double) As String
            If OpenXmlChartSvg.Measure(text, size) <= width Then Return text
            Const ellipsis As String = "…"
            Dim budget = width - OpenXmlChartSvg.Measure(ellipsis, size)
            If budget < 0 Then Return String.Empty
            Dim starts = StringInfo.ParseCombiningCharacters(text)
            Dim low = 0
            Dim high = starts.Length - 1
            While low < high
                Dim middle = (low + high + 1) \ 2
                If OpenXmlChartSvg.Measure(text.Substring(0, starts(middle)), size) <= budget Then
                    low = middle
                Else
                    high = middle - 1
                End If
            End While
            Dim prefix = text.Substring(0, starts(low)).TrimEnd()
            Dim word = prefix.LastIndexOf(" "c)
            If word >= prefix.Length * 0.65 AndAlso word < text.Length - 1 Then prefix = prefix.Substring(0, word)
            Return prefix & ellipsis
        End Function

        Private Structure ChartScale
            Friend ReadOnly Minimum As Double
            Friend ReadOnly Maximum As Double
            Friend ReadOnly Interval As Double
            Private ReadOnly _area As Box

            Friend Sub New(area As Box, minimum As Double, maximum As Double, interval As Double)
                _area = area
                Me.Minimum = minimum
                Me.Maximum = maximum
                Me.Interval = interval
            End Sub

            Friend Function Y(value As Double) As Double
                Return _area.Bottom - _area.Height * Math.Max(0, Math.Min(1, (value - Minimum) / (Maximum - Minimum)))
            End Function
        End Structure
    End Class
End Namespace
