Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps
    Friend NotInheritable Partial Class OpenXmlExtendedChart
        Private Sub DrawMap(target As XElement, area As Box, palette As String())
            Dim series = _series(0)
            Dim count = Math.Max(series.Values.Length, series.ColorCategories.Length)
            Dim regions As New List(Of (Name As String, Rings As (X As Double, Y As Double)()(), Weight As Double?, ColorCategory As String))
            Dim categories As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
            For index = 0 To count - 1
                Dim pointIndex = index
                Dim levels = series.Levels.Where(Function(level) pointIndex < level.Length AndAlso Not String.IsNullOrWhiteSpace(level(pointIndex))).
                    Select(Function(level) level(pointIndex).Trim()).ToArray()
                If levels.Length = 0 Then Continue For
                Dim bounds = _mapSource.GetBoundaries(levels)
                Dim name = String.Join(" / ", levels)
                If bounds Is Nothing Then Throw New NotSupportedException($"The geographical boundary source returned no data for '{name}'.")
                Dim rings = bounds.Select(Function(ring) If(ring?.ToArray(), Array.Empty(Of (X As Double, Y As Double))())).ToArray()
                If rings.Length = 0 Then Throw New NotSupportedException($"The geographical boundary source cannot resolve '{name}'.")
                If rings.Any(Function(ring) ring.Length < 3 OrElse ring.Any(Function(point) Not IsFinite(point.X) OrElse Not IsFinite(point.Y))) Then
                    Throw New NotSupportedException($"The geographical boundary source supplied an invalid polygon for '{name}'.")
                End If
                Dim number = If(index < series.Values.Length, series.Values(index), Nothing)
                Dim category = If(index < series.ColorCategories.Length, series.ColorCategories(index), Nothing)
                regions.Add((name, rings, number, category))
                If Not String.IsNullOrEmpty(category) AndAlso Not categories.ContainsKey(category) Then categories.Add(category, categories.Count)
            Next
            If regions.Count = 0 Then Return
            Dim points = regions.SelectMany(Function(region) region.Rings).SelectMany(Function(ring) ring)
            Dim minX = points.Min(Function(point) point.X)
            Dim maxX = points.Max(Function(point) point.X)
            Dim minY = points.Min(Function(point) point.Y)
            Dim maxY = points.Max(Function(point) point.Y)
            If maxX <= minX OrElse maxY <= minY OrElse Not IsFinite(maxX - minX) OrElse Not IsFinite(maxY - minY) Then
                Throw New NotSupportedException("The geographical boundary source has an invalid map extent.")
            End If
            Dim width = maxX - minX
            Dim height = maxY - minY
            Dim plotHeight = Math.Max(1, area.Height - 19)
            Dim scale = Math.Min(area.Width / width, plotHeight / height)
            Dim x0 = area.Left + (area.Width - width * scale) * 0.5
            Dim y0 = area.Top + (plotHeight - height * scale) * 0.5
            Dim values = regions.Where(Function(region) region.Weight.HasValue).Select(Function(region) region.Weight.Value).ToArray()
            Dim minimum = values.DefaultIfEmpty().Min()
            Dim maximum = values.DefaultIfEmpty().Max()
            Dim distance = maximum - minimum
            If Not IsFinite(distance) Then Throw New NotSupportedException("The geographical value range is too large.")
            For Each region In regions
                Dim fill As String
                If region.Weight.HasValue Then
                    Dim ratio = If(distance = 0, 1, (region.Weight.Value - minimum) / distance)
                    fill = OpenXmlExcelDataOperations.ApplyChartTint(Accent(palette, 0), (1 - ratio) * 0.7)
                ElseIf Not String.IsNullOrEmpty(region.ColorCategory) Then
                    fill = Accent(palette, categories(region.ColorCategory))
                Else
                    fill = "#D9D9D9"
                End If
                Dim pathData = String.Join(" ", region.Rings.Select(Function(ring)
                                                                      Return "M" & String.Join(" L", ring.Select(Function(point)
                                                                                                                                  Return N(x0 + (point.X - minX) * scale) & " " & N(y0 + (maxY - point.Y) * scale)
                                                                                                                              End Function)) & " Z"
                                                                  End Function))
                Dim caption = region.Name
                If region.Weight.HasValue Then
                    caption &= " " & N(region.Weight.Value)
                ElseIf Not String.IsNullOrEmpty(region.ColorCategory) Then
                    caption &= " " & region.ColorCategory
                End If
                target.Add(New XElement(Svg + "path", New XAttribute("d", pathData), New XAttribute("fill", fill),
                                         New XAttribute("fill-rule", "evenodd"), New XAttribute("stroke", "#FFFFFF"),
                                         New XElement(Svg + "title", caption)))
            Next
            If values.Length > 0 Then
                WriteLabel(target, area.Left, area.Bottom - 2, N(minimum), "start")
                WriteLabel(target, area.Left + area.Width, area.Bottom - 2, N(maximum), "end")
            Else
                Dim x = area.Left
                For Each color In categories
                    WriteLabel(target, x, area.Bottom - 2, color.Key, "start", color:=Accent(palette, color.Value))
                    x += 7 * color.Key.Length + 10
                Next
            End If
        End Sub

        Private Shared Function IsFinite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
    End Class
End Namespace
