Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps
    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private Sub DrawSpatial()
            Dim group = _chart.Groups(0)
            Dim view = Child(_chart.Chart, "view3D")
            If group.Kind = "pie3DChart" Then
                DrawSpatialPie(group, view)
                Return
            End If
            Dim isSurface = group.Kind = "surfaceChart" OrElse group.Kind = "surface3DChart"
            Dim topDown = group.Kind = "surfaceChart"
            Dim valueAxis = _chart.Axis(group, "valAx")
            Dim categoryAxis = _chart.CategoryAxis(group)
            Dim band = New CartesianGroup(group, _chart.Count)
            Dim scale = New AxisScale(valueAxis, {band}, _plot.Height)
            Dim scene As New Projection(New Bounds(_plot.Left + 28, _plot.Top + 9, Math.Max(1, _plot.Width - 56), Math.Max(1, _plot.Height - 43)),
                                        view, topDown, group.Horizontal)
            Dim faces As New List(Of ProjectedFace)
            If group.Kind = "bar3DChart" Then
                ProjectColumns(scene, faces, group, band, scale)
            ElseIf isSurface Then
                ProjectSurface(scene, faces, group, scale, topDown)
            Else
                ProjectRibbon(scene, faces, group, band, scale)
            End If
            If Not topDown Then DrawSpatialAxes(scene, group, scale, valueAxis, categoryAxis)
            For Each face In faces.OrderBy(Function(item) item.Depth)
                Path(face.Data, face.Fill, face.Stroke, 1)
            Next
            If topDown AndAlso Not Enabled(categoryAxis, "delete") Then
                For index = 0 To _chart.Count - 1
                    Dim point = scene.Project(New SpatialPoint(index / Math.Max(1.0, _chart.Count - 1), 0, 1))
                    Label(point.X, point.Y + 17, Category(index), "middle", 11, "#595959")
                Next
            End If
        End Sub

        Private Sub DrawSpatialAxes(scene As Projection, group As Group, scale As AxisScale, valueAxis As XElement, categoryAxis As XElement)
            If Not Enabled(valueAxis, "delete") Then
                For Each tick In scale.Ticks()
                    Dim fraction = scale.Ratio(tick)
                    Dim edge = If(group.Horizontal, New SpatialPoint(fraction, 0, 0), New SpatialPoint(0, fraction, 0))
                    Dim frontEdge = If(group.Horizontal, New SpatialPoint(fraction, 0, 1), New SpatialPoint(0, fraction, 1))
                    Dim opposite = If(group.Horizontal, New SpatialPoint(fraction, 1, 0), New SpatialPoint(1, fraction, 0))
                    Dim back = scene.Project(edge)
                    Dim front = scene.Project(frontEdge)
                    Dim oppositeBack = scene.Project(opposite)
                    Line(front.X, front.Y, back.X, back.Y, "#BFBFBF", 1)
                    Line(back.X, back.Y, oppositeBack.X, oppositeBack.Y, "#BFBFBF", 1)
                    If Value(valueAxis, "tickLblPos") <> "none" Then
                        Label(front.X - 4, front.Y + If(group.Horizontal, 10, 4), FormatNumber(tick, AxisFormat(valueAxis, scale)), "end", 11, "#595959")
                    End If
                Next
            End If
            Dim frontLeft = scene.Project(New SpatialPoint(0, 0, 1))
            Dim frontRight = scene.Project(New SpatialPoint(1, 0, 1))
            Dim backRight = scene.Project(New SpatialPoint(1, 0, 0))
            Line(frontLeft.X, frontLeft.Y, frontRight.X, frontRight.Y, "#A6A6A6", 1)
            Line(frontRight.X, frontRight.Y, backRight.X, backRight.Y, "#A6A6A6", 1)
            Dim depthAxis = _chart.Axis(group, "serAx")
            If depthAxis IsNot Nothing AndAlso Not Enabled(depthAxis, "delete") AndAlso Value(depthAxis, "tickLblPos") <> "none" Then
                For index = 0 To group.Series.Length - 1
                    Dim depth = SeriesTrack(group, index)
                    Dim point = scene.Project(New SpatialPoint(1, 0, (depth + 0.5) / group.Series.Length))
                    Label(point.X + 5, point.Y + 5, group.Series(index).Name, "start", 10, "#595959")
                Next
            End If
            If Enabled(categoryAxis, "delete") OrElse Value(categoryAxis, "tickLblPos") = "none" Then Return
            Dim stepSize = Math.Max(1, IntValue(categoryAxis, "tickLblSkip", CInt(Math.Ceiling(_chart.Count * 23 / _plot.Width))))
            For index = 0 To _chart.Count - 1 Step stepSize
                Dim fraction = SpatialCategory(index, group.Kind = "bar3DChart")
                If Value(Child(categoryAxis, "scaling"), "orientation") = "maxMin" Then fraction = 1 - fraction
                Dim point = scene.Project(If(group.Horizontal, New SpatialPoint(0, fraction, 0), New SpatialPoint(fraction, 0, 1)))
                Label(point.X + If(group.Horizontal, -6, 0), point.Y + If(group.Horizontal, 4, 15), Category(index),
                      If(group.Horizontal, "end", "middle"), 11, "#595959")
            Next
        End Sub

        Private Sub ProjectColumns(scene As Projection, faces As List(Of ProjectedFace), group As Group, band As CartesianGroup, scale As AxisScale)
            Dim trackCount = group.Series.Length
            Dim depthSeries = Not group.Stacked AndAlso (group.Grouping = "standard" OrElse _chart.Axis(group, "serAx") IsNot Nothing)
            Dim categoryWidth = 1.0 / Math.Max(1, _chart.Count)
            Dim gap = Math.Max(0, Math.Min(500, IntValue(group.Xml, "gapWidth", 150))) / 100.0
            Dim depthGap = Math.Max(0, Math.Min(500, IntValue(group.Xml, "gapDepth", 150))) / 100.0
            Dim clustered = If(depthSeries OrElse group.Stacked, 1, trackCount)
            Dim width = categoryWidth / (clustered + gap)
            Dim lane = If(depthSeries, 1.0 / trackCount, 1)
            Dim depthWidth = lane / (1 + depthGap)
            Dim reversed = Value(Child(_chart.CategoryAxis(group), "scaling"), "orientation") = "maxMin"
            For seriesIndex = 0 To trackCount - 1
                Dim series = group.Series(seriesIndex)
                Dim fill = SeriesColor(group, series, seriesIndex)
                Dim shape = Value(series.Xml, "shape", Value(group.Xml, "shape", "box"))
                Dim z = If(depthSeries, (SeriesTrack(group, seriesIndex) + 0.5) * lane, 0.5)
                For index = 0 To _chart.Count - 1
                    Dim raw = band.Upper(seriesIndex)(index)
                    If Not raw.HasValue OrElse Not scale.CanPlot(raw.Value) Then Continue For
                    Dim baseline = SpatialRatio(scale, band.Lower(seriesIndex)(index))
                    Dim tip = SpatialRatio(scale, raw.Value)
                    If Math.Abs(tip - baseline) < 0.000001 Then Continue For
                    Dim center = SpatialCategory(index, True)
                    If reversed Then center = 1 - center
                    If clustered > 1 Then center += width * (seriesIndex - (clustered - 1) / 2.0)
                    Dim fallback = If(Enabled(group.Xml, "varyColors"), _chart.Accent(index), fill)
                    Dim shrink = 1.0
                    Select Case shape
                        Case "box", "cylinder"
                        Case "cone", "pyramid"
                            shrink = 0
                        Case "coneToMax", "pyramidToMax"
                            Dim distance = If(tip > baseline, 1 - baseline, baseline)
                            shrink = If(distance <= 0, 0, Math.Max(0, 1 - Math.Abs(tip - baseline) / distance))
                        Case Else
                            Throw New NotSupportedException($"Three-dimensional column shape '{shape}' is not supported.")
                    End Select
                    Dim round = shape.StartsWith("cone", StringComparison.Ordinal) OrElse shape = "cylinder"
                    AddColumnFaces(scene, faces, center, width, z, depthWidth, baseline, tip, shrink, round, group.Horizontal, PointColor(series, index, fallback))
                Next
            Next
        End Sub

        Private Sub AddColumnFaces(scene As Projection, faces As List(Of ProjectedFace), center As Double, width As Double, depth As Double,
                                   depthWidth As Double, baseline As Double, tip As Double, shrink As Double, round As Boolean, horizontal As Boolean, fill As String)
            If fill = "none" Then Return
            Dim corners = If(round, 16, 4)
            Dim bottom(corners - 1) As SpatialPoint
            Dim top(corners - 1) As SpatialPoint
            For index = 0 To corners - 1
                Dim angle = 2 * index * Math.PI / corners + If(round, 0, Math.PI / 4)
                Dim factor = If(round, 1, Math.Sqrt(2))
                Dim offset = Math.Cos(angle) * width * factor / 2
                Dim depthOffset = Math.Sin(angle) * depthWidth * factor / 2
                bottom(index) = ColumnPoint(center + offset, baseline, depth + depthOffset, horizontal)
                top(index) = ColumnPoint(center + offset * shrink, tip, depth + depthOffset * shrink, horizontal)
            Next
            For index = 0 To corners - 1
                Dim following = (index + 1) Mod corners
                Dim brightness = -0.19 + 0.19 * Math.Cos(2 * index * Math.PI / corners)
                AddFace(scene, faces, {bottom(index), bottom(following), top(following), top(index)}, OpenXmlExcelDataOperations.ApplyChartTint(fill, brightness), "none")
            Next
            AddFace(scene, faces, bottom, OpenXmlExcelDataOperations.ApplyChartTint(fill, -0.26), "none")
            If shrink > 0 Then AddFace(scene, faces, top, OpenXmlExcelDataOperations.ApplyChartTint(fill, 0.27), "none")
        End Sub

        Private Shared Function ColumnPoint(category As Double, value As Double, depth As Double, horizontal As Boolean) As SpatialPoint
            Return If(horizontal, New SpatialPoint(value, category, depth), New SpatialPoint(category, value, depth))
        End Function

        Private Function SeriesTrack(group As Group, index As Integer) As Integer
            Dim reversed = Value(Child(_chart.Axis(group, "serAx"), "scaling"), "orientation") = "maxMin"
            Return If(reversed, index, group.Series.Length - index - 1)
        End Function

        Private Sub ProjectRibbon(scene As Projection, faces As List(Of ProjectedFace), group As Group, band As CartesianGroup, scale As AxisScale)
            Dim area = group.Kind = "area3DChart"
            Dim reversed = Value(Child(_chart.CategoryAxis(group), "scaling"), "orientation") = "maxMin"
            Dim slice = 1.0 / group.Series.Length
            For seriesIndex = 0 To group.Series.Length - 1
                Dim series = group.Series(seriesIndex)
                Dim fill = SeriesColor(group, series, seriesIndex)
                If fill = "none" Then Continue For
                Dim light = OpenXmlExcelDataOperations.ApplyChartTint(fill, 0.22)
                Dim z0 = slice * SeriesTrack(group, seriesIndex) + slice * 0.15
                Dim z1 = z0 + slice * If(area, 0.67, 0.44)
                For index = 0 To _chart.Count - 2
                    Dim left = band.Upper(seriesIndex)(index)
                    Dim right = band.Upper(seriesIndex)(index + 1)
                    If Not left.HasValue OrElse Not right.HasValue OrElse Not scale.CanPlot(left.Value) OrElse Not scale.CanPlot(right.Value) Then Continue For
                    Dim x0 = SpatialCategory(index, False)
                    Dim x1 = SpatialCategory(index + 1, False)
                    If reversed Then
                        x0 = 1 - x0
                        x1 = 1 - x1
                    End If
                    Dim y0 = SpatialRatio(scale, left.Value)
                    Dim y1 = SpatialRatio(scale, right.Value)
                    Dim front0 As New SpatialPoint(x0, y0, z1)
                    Dim front1 As New SpatialPoint(x1, y1, z1)
                    Dim back0 As New SpatialPoint(x0, y0, z0)
                    Dim back1 As New SpatialPoint(x1, y1, z0)
                    AddFace(scene, faces, {front0, front1, back1, back0}, If(area, light, fill), "none")
                    If area Then
                        Dim lower0 = SpatialRatio(scale, band.Lower(seriesIndex)(index))
                        Dim lower1 = SpatialRatio(scale, band.Lower(seriesIndex)(index + 1))
                        AddFace(scene, faces, {front0, front1, New SpatialPoint(x1, lower1, z1), New SpatialPoint(x0, lower0, z1)}, fill, "none")
                        If index = 0 Then AddFace(scene, faces, {front0, back0, New SpatialPoint(x0, lower0, z0), New SpatialPoint(x0, lower0, z1)}, light, "none")
                        If index = _chart.Count - 2 Then AddFace(scene, faces, {front1, back1, New SpatialPoint(x1, lower1, z0), New SpatialPoint(x1, lower1, z1)}, light, "none")
                    End If
                Next
            Next
        End Sub

        Private Sub ProjectSurface(scene As Projection, faces As List(Of ProjectedFace), group As Group, scale As AxisScale, topDown As Boolean)
            If group.Series.Length < 2 OrElse _chart.Count < 2 Then Throw New NotSupportedException("Surface charts require at least two series and two categories.")
            Dim wireframe = Enabled(group.Xml, "wireframe")
            For depth = 0 To group.Series.Length - 2
                For index = 0 To _chart.Count - 2
                    Dim values = {group.Series(depth).ValueAt(index), group.Series(depth).ValueAt(index + 1),
                                  group.Series(depth + 1).ValueAt(index + 1), group.Series(depth + 1).ValueAt(index)}
                    If values.Any(Function(point) Not point.HasValue OrElse Not scale.CanPlot(point.Value)) Then Continue For
                    Dim x0 = SpatialCategory(index, False)
                    Dim x1 = SpatialCategory(index + 1, False)
                    Dim z0 = depth / (group.Series.Length - 1.0)
                    Dim z1 = (depth + 1) / (group.Series.Length - 1.0)
                    Dim elevations = values.Select(Function(point) SpatialRatio(scale, point.Value)).ToArray()
                    Dim vertices = {New SpatialPoint(x0, elevations(0), z0), New SpatialPoint(x1, elevations(1), z0),
                                    New SpatialPoint(x1, elevations(2), z1), New SpatialPoint(x0, elevations(3), z1)}
                    If topDown AndAlso Not wireframe Then
                        AddContourTriangle(scene, faces, {vertices(0), vertices(1), vertices(2)})
                        AddContourTriangle(scene, faces, {vertices(0), vertices(2), vertices(3)})
                    Else
                        Dim color = _chart.Accent(Math.Min(5, CInt(Math.Floor(elevations.Average() * 6))))
                        AddFace(scene, faces, vertices, If(wireframe, "none", color), If(wireframe, color, OpenXmlExcelDataOperations.ApplyChartTint(color, -0.2)))
                    End If
                Next
            Next
        End Sub

        Private Sub AddContourTriangle(scene As Projection, faces As List(Of ProjectedFace), triangle As SpatialPoint())
            Dim firstBand = Math.Min(5, CInt(Math.Floor(triangle.Min(Function(point) point.Y) * 6)))
            Dim lastBand = Math.Min(5, CInt(Math.Floor(triangle.Max(Function(point) point.Y) * 6)))
            For band = firstBand To lastBand
                Dim lower = ClipElevation(triangle, band / 6.0, True)
                Dim region = ClipElevation(lower, (band + 1) / 6.0, False)
                If region.Length >= 3 Then AddFace(scene, faces, region, _chart.Accent(band), "none")
            Next
        End Sub

        Private Shared Function ClipElevation(points As SpatialPoint(), level As Double, above As Boolean) As SpatialPoint()
            If points.Length = 0 Then Return points
            Dim result As New List(Of SpatialPoint)
            Dim previous = points(points.Length - 1)
            For Each point In points
                Dim inside = If(above, point.Y >= level, point.Y <= level)
                Dim previousInside = If(above, previous.Y >= level, previous.Y <= level)
                If inside <> previousInside Then
                    Dim ratio = (level - previous.Y) / (point.Y - previous.Y)
                    result.Add(New SpatialPoint(previous.X + ratio * (point.X - previous.X), level, previous.Z + ratio * (point.Z - previous.Z)))
                End If
                If inside Then result.Add(point)
                previous = point
            Next
            Return result.ToArray()
        End Function

        Private Sub DrawSpatialPie(group As Group, view As XElement)
            Dim series = group.Series(0)
            Dim largest = series.Values.Select(Function(point) Math.Abs(point.GetValueOrDefault())).DefaultIfEmpty().Max()
            If largest = 0 Then Return
            Dim shares = series.Values.Select(Function(point) Math.Abs(point.GetValueOrDefault()) / largest).ToArray()
            Dim sum = shares.Sum()
            Dim x = _plot.Left + _plot.Width / 2
            Dim y = _plot.Top + _plot.Height / 2
            Dim tilt = Math.Max(0.24, Math.Min(1, Math.Sin((Math.Abs(IntValue(view, "rotX", 15)) + 15) * Math.PI / 180)))
            Dim depth = Math.Min(_plot.Height * 0.2, _plot.Height * 0.11 * Math.Max(0, IntValue(view, "depthPercent", 100)) / 100)
            Dim radius = Math.Min(_plot.Width / 2, Math.Max(1, (_plot.Height - depth) / (2 * tilt)))
            Dim sectors As New List(Of (Index As Integer, Start As Double, Finish As Double, Fill As String, X As Double, Y As Double))
            Dim angle = (IntValue(view, "rotY", 0) + IntValue(group.Xml, "firstSliceAng", 0) - 90) * Math.PI / 180
            For index = 0 To shares.Length - 1
                If shares(index) <= 0 Then Continue For
                Dim finish = angle + shares(index) / sum * 2 * Math.PI
                Dim midpoint = (angle + finish) / 2
                Dim point As XElement = Nothing
                series.PointStyles.TryGetValue(index, point)
                Dim offset = radius * IntValue(point, "explosion", IntValue(series.Xml, "explosion", 0)) / 100.0
                Dim fill = PointColor(series, index, _chart.Accent(index))
                sectors.Add((index, angle, finish, fill, x + Math.Cos(midpoint) * offset, y - depth / 2 + Math.Sin(midpoint) * offset * tilt))
                angle = finish
            Next

            For Each sector In sectors
                If depth = 0 OrElse sector.Fill = "none" Then Continue For
                Dim dark = OpenXmlExcelDataOperations.ApplyChartTint(sector.Fill, -0.28)
                Dim turn = 2 * Math.PI
                For cycle = CInt(Math.Floor(sector.Start / turn)) To CInt(Math.Ceiling(sector.Finish / turn))
                    Dim beginning = Math.Max(sector.Start, cycle * turn)
                    Dim ending = Math.Min(sector.Finish, cycle * turn + Math.PI)
                    If ending <= beginning Then Continue For
                    Dim p1 = EllipsePoint(sector.X, sector.Y, radius, tilt, beginning)
                    Dim p2 = EllipsePoint(sector.X, sector.Y, radius, tilt, ending)
                    Dim lowerStart = EllipsePoint(sector.X, sector.Y + depth, radius, tilt, beginning)
                    Dim lowerEnd = EllipsePoint(sector.X, sector.Y + depth, radius, tilt, ending)
                    Path($"M{p1} A{N(radius)} {N(radius * tilt)} 0 0 1 {p2} L{lowerEnd} A{N(radius)} {N(radius * tilt)} 0 0 0 {lowerStart} Z", dark)
                Next
            Next
            For Each sector In sectors
                Start("g", "transform", $"translate({N(sector.X)} {N(sector.Y)}) scale(1 {N(tilt)})")
                DrawSector(0, 0, 0, radius, sector.Start, sector.Finish, sector.Fill, "#FFFFFF")
                _writer.WriteEndElement()
                Dim data = DataLabel(group, series, sector.Index, series.Values(sector.Index).Value, shares(sector.Index) / sum)
                Dim midpoint = (sector.Start + sector.Finish) / 2
                Label(sector.X + Math.Cos(midpoint) * radius * 0.64, sector.Y + Math.Sin(midpoint) * radius * 0.64 * tilt, data.Text, "middle", data.Size, data.Color)
            Next
        End Sub

        Private Shared Function EllipsePoint(x As Double, y As Double, radius As Double, tilt As Double, angle As Double) As String
            Return N(x + Math.Cos(angle) * radius) & " " & N(y + Math.Sin(angle) * radius * tilt)
        End Function

        Private Shared Function SpatialRatio(scale As AxisScale, value As Double) As Double
            Return Math.Max(0, Math.Min(1, scale.Ratio(value)))
        End Function

        Private Function SpatialCategory(index As Integer, centered As Boolean) As Double
            If _dateScale IsNot Nothing Then Return Math.Max(0, Math.Min(1, _dateScale.Ratio(_dateScale.Serial(index))))
            Return If(centered OrElse _chart.Count <= 1, (index + 0.5) / Math.Max(1, _chart.Count), index / (_chart.Count - 1.0))
        End Function

        Private Shared Sub AddFace(scene As Projection, faces As List(Of ProjectedFace), vertices As SpatialPoint(), fill As String, stroke As String)
            Dim points = vertices.Select(AddressOf scene.Project).ToArray()
            Dim area = 0.0
            For index = 0 To points.Length - 1
                Dim nextPoint = points((index + 1) Mod points.Length)
                area += points(index).X * nextPoint.Y - nextPoint.X * points(index).Y
            Next
            If Math.Abs(area) < 0.02 Then Return
            Dim data = "M" & String.Join(" L", points.Select(Function(point) N(point.X) & " " & N(point.Y))) & " Z"
            faces.Add(New ProjectedFace With {.Data = data, .Fill = fill, .Stroke = stroke, .Depth = points.Average(Function(point) point.Z)})
        End Sub

        Private Structure ProjectedFace
            Friend Data As String
            Friend Fill As String
            Friend Stroke As String
            Friend Depth As Double
        End Structure

        Private Structure SpatialPoint
            Friend ReadOnly X As Double
            Friend ReadOnly Y As Double
            Friend ReadOnly Z As Double

            Friend Sub New(x As Double, y As Double, z As Double)
                Me.X = x
                Me.Y = y
                Me.Z = z
            End Sub
        End Structure

        Private NotInheritable Class Projection
            Private ReadOnly _width As Double
            Private ReadOnly _height As Double
            Private ReadOnly _depth As Double
            Private ReadOnly _sinX As Double
            Private ReadOnly _cosX As Double
            Private ReadOnly _sinY As Double
            Private ReadOnly _cosY As Double
            Private ReadOnly _camera As Double
            Private ReadOnly _scale As Double
            Private ReadOnly _left As Double
            Private ReadOnly _top As Double

            Friend Sub New(bounds As Bounds, view As XElement, topDown As Boolean, horizontal As Boolean)
                _width = bounds.Width
                _height = bounds.Height * Math.Max(0.3, Math.Min(5, IntValue(view, "hPercent", 100) / 100.0))
                _depth = Math.Min(_width, bounds.Height) * Math.Max(0.1, Math.Min(5, IntValue(view, "depthPercent", 100) / 100.0)) * 0.44
                Dim pitch = If(topDown, 90, IntValue(view, "rotX", 15)) * Math.PI / 180
                Dim yaw = -If(topDown, 0, IntValue(view, "rotY", If(horizontal, 25, 20))) * Math.PI / 180
                _sinX = Math.Sin(pitch)
                _cosX = Math.Cos(pitch)
                _sinY = Math.Sin(yaw)
                _cosY = Math.Cos(yaw)
                Dim sceneSize = Math.Sqrt(_width ^ 2 + _height ^ 2 + _depth ^ 2)
                Dim perspective = Math.Max(0, Math.Min(240, IntValue(view, "perspective", 30)))
                _camera = If(topDown OrElse Enabled(view, "rAngAx") OrElse perspective = 0, 0, sceneSize * (1 + 120 / perspective))
                Dim corners As New List(Of SpatialPoint)
                For x = 0 To 1
                    For y = 0 To 1
                        For z = 0 To 1
                            corners.Add(Rotate(New SpatialPoint(x, y, z)))
                        Next
                    Next
                Next
                Dim minX = corners.Min(Function(point) point.X)
                Dim minY = corners.Min(Function(point) point.Y)
                Dim spanX = Math.Max(0.01, corners.Max(Function(point) point.X) - minX)
                Dim spanY = Math.Max(0.01, corners.Max(Function(point) point.Y) - minY)
                _scale = Math.Min(bounds.Width / spanX, bounds.Height / spanY)
                _left = bounds.Left + (bounds.Width - spanX * _scale) / 2 - minX * _scale
                _top = bounds.Top + (bounds.Height - spanY * _scale) / 2 - minY * _scale
            End Sub

            Friend Function Project(point As SpatialPoint) As SpatialPoint
                Dim rotated = Rotate(point)
                Return New SpatialPoint(_left + rotated.X * _scale, _top + rotated.Y * _scale, rotated.Z)
            End Function

            Private Function Rotate(point As SpatialPoint) As SpatialPoint
                Dim x0 = (point.X - 0.5) * _width
                Dim y0 = (point.Y - 0.5) * _height
                Dim z0 = (point.Z - 0.5) * _depth
                Dim x = x0 * _cosY + z0 * _sinY
                Dim depth = z0 * _cosY - x0 * _sinY
                Dim y = -y0 * _cosX + depth * _sinX
                Dim z = depth * _cosX + y0 * _sinX
                Dim ratio = If(_camera = 0, 1, _camera / (_camera - z))
                Return New SpatialPoint(x * ratio, y * ratio, z)
            End Function
        End Class
    End Class
End Namespace
