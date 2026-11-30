Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps
    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private Sub DrawSpatial()
            Dim group = _chart.PrimaryGroup
            Dim view = Child(_chart.Chart, "view3D")
            If group.Kind = "pie3DChart" Then
                DrawSpatialPie(group, view)
                Return
            End If
            Dim topDown = group.Kind = "surfaceChart"
            Dim valueAxis = _chart.Axis(group, "valAx")
            Dim categoryAxis = _chart.CategoryAxis(group)
            Dim scale = _spatialScale
            Dim centered = group.Kind = "bar3DChart" OrElse Value(valueAxis, "crossBetween") = "between"
            Dim reversed = Value(Child(categoryAxis, "scaling"), "orientation") = "maxMin"
            Dim depthAxis = _chart.Axis(group, "serAx")
            Dim bounds = SpatialPlotBounds(group)
            Dim scene As New Projection(bounds, view, topDown, group.Horizontal, If(depthAxis Is Nothing, 0.34, 0.62),
                                        fitPerspectiveColumns:=group.Kind = "bar3DChart" AndAlso Not group.Horizontal)
            Dim faces As New List(Of ProjectedFace)
            If group.Kind = "bar3DChart" Then
                ProjectColumns(scene, faces, group, _cartesianBands(0), scale)
            ElseIf group.IsSurface Then
                ProjectSurface(scene, faces, group, scale, centered, reversed, Not topDown)
            Else
                ProjectRibbon(scene, faces, group, _cartesianBands(0), scale, centered, reversed)
            End If
            If Not topDown Then DrawSpatialAxes(scene, group, scale, valueAxis, categoryAxis, depthAxis, centered, reversed)
            For Each face In faces.OrderBy(Function(item) item.Depth)
                ' A thin matching edge covers antialiasing seams between adjacent filled mesh faces.
                Dim joinFaces = (group.IsSurface OrElse group.Kind = "area3DChart") AndAlso face.Stroke = "none" AndAlso face.Fill <> "none"
                Path(face.Data, face.Fill, If(joinFaces, face.Fill, face.Stroke), If(joinFaces, 0.4, 1))
            Next
            If topDown AndAlso Not Enabled(categoryAxis, "delete") Then
                Dim style = ReadAxisTextStyle(categoryAxis, 11)
                For index = 0 To _chart.Count - 1
                    Dim x = SpatialCategory(index, centered)
                    Dim point = scene.Project(New SpatialPoint(If(reversed, 1 - x, x), 0, 1))
                    StyledLabel(point.X, point.Y + 17, Category(index), "middle", style)
                Next
            End If
        End Sub

        Private Function SpatialPlotBounds(group As Group) As Bounds
            Dim leftMargin = Math.Min(30, _plot.Width * 0.2)
            Dim rightMargin = Math.Min(26, _plot.Width * 0.2)
            Dim topMargin = 24.0
            Dim bottomMargin = 42.0
            Select Case group.Kind
                Case "surface3DChart"
                    topMargin = 41
                    bottomMargin = 65
                Case "line3DChart"
                    bottomMargin = 50
                Case "bar3DChart"
                    topMargin = 12
                    bottomMargin = 32
                Case "surfaceChart"
                    topMargin = 10
                    bottomMargin = 28
            End Select
            topMargin = Math.Min(topMargin, _plot.Height * 0.25)
            bottomMargin = Math.Min(bottomMargin, _plot.Height * 0.3)
            Return New Bounds(_plot.Left + leftMargin, _plot.Top + topMargin,
                              _plot.Width - leftMargin - rightMargin, _plot.Height - topMargin - bottomMargin)
        End Function

        Private Sub DrawSpatialAxes(scene As Projection, group As Group, scale As AxisScale, valueAxis As XElement,
                                    categoryAxis As XElement, depthAxis As XElement, centered As Boolean, reversed As Boolean)
            Dim valueStroke = ReadAxisStroke(valueAxis, "#898989")
            Dim categoryStroke = ReadAxisStroke(categoryAxis, "#898989")
            Dim valueHidden = Enabled(valueAxis, "delete")
            Dim grid = Child(valueAxis, "majorGridlines")
            Dim minorGrid = Child(valueAxis, "minorGridlines")
            Dim minorMark = Value(valueAxis, "minorTickMark")
            If minorGrid IsNot Nothing OrElse (Not valueHidden AndAlso HasTickMarks(minorMark)) Then
                Dim minorStroke = ReadGridStroke(minorGrid, "#E7E7E7")
                For Each tick In scale.MinorTicks(valueAxis)
                    DrawSpatialValueTick(scene, group.Horizontal, scale.Ratio(tick), minorGrid IsNot Nothing, minorStroke,
                                         If(valueHidden, Nothing, minorMark), 2, valueStroke)
                Next
            End If
            If Not valueHidden OrElse grid IsNot Nothing Then
                Dim gridStroke = ReadGridStroke(grid, "#8C8C8C")
                Dim format = AxisFormat(valueAxis, scale)
                Dim displayUnit = AxisDisplayUnit(valueAxis)
                Dim valueText = ReadAxisTextStyle(valueAxis, 11)
                For Each tick In scale.Ticks()
                    Dim fraction = scale.Ratio(tick)
                    DrawSpatialValueTick(scene, group.Horizontal, fraction, grid IsNot Nothing OrElse valueAxis Is Nothing, gridStroke,
                                         If(valueHidden, Nothing, Value(valueAxis, "majorTickMark")), 4, valueStroke)
                    If Not valueHidden AndAlso Value(valueAxis, "tickLblPos") <> "none" Then
                        Dim front = scene.Project(If(group.Horizontal, New SpatialPoint(fraction, 0, 1), New SpatialPoint(0, fraction, 1)))
                        StyledLabel(front.X - 5, front.Y + If(group.Horizontal, 10, 4), FormatNumber(tick / displayUnit, format), "end", valueText)
                    End If
                Next
                If Not valueHidden AndAlso Not group.Horizontal Then
                    Dim lower = scene.Project(New SpatialPoint(0, 0, 1))
                    Dim upper = scene.Project(New SpatialPoint(0, 1, 1))
                    StrokeAxisLine(lower.X, lower.Y, upper.X, upper.Y, valueStroke)
                End If
            End If
            Dim frontLeft = scene.Project(New SpatialPoint(0, 0, 1))
            Dim frontRight = scene.Project(New SpatialPoint(1, 0, 1))
            Dim backRight = scene.Project(New SpatialPoint(1, 0, 0))
            If Not Enabled(categoryAxis, "delete") Then StrokeAxisLine(frontLeft.X, frontLeft.Y, frontRight.X, frontRight.Y, categoryStroke)
            Line(frontRight.X, frontRight.Y, backRight.X, backRight.Y, "#898989", 1)
            If depthAxis IsNot Nothing AndAlso Not Enabled(depthAxis, "delete") AndAlso Value(depthAxis, "tickLblPos") <> "none" Then
                Dim depthText = ReadAxisTextStyle(depthAxis, 10)
                For index = 0 To group.Series.Length - 1
                    Dim depth = SeriesTrack(group, index)
                    Dim z = If(group.IsSurface, depth / Math.Max(1.0, group.Series.Length - 1), (depth + 0.5) / group.Series.Length)
                    Dim point = scene.Project(New SpatialPoint(1, 0, z))
                    StyledLabel(point.X + 5, point.Y + 5, group.Series(index).Name, "start", depthText)
                Next
            End If
            Dim categoryHidden = Enabled(categoryAxis, "delete")
            Dim categoryMajor = Child(categoryAxis, "majorGridlines")
            Dim categoryMinor = Child(categoryAxis, "minorGridlines")
            Dim categoryMark = If(categoryHidden, Nothing, Value(categoryAxis, "majorTickMark"))
            Dim categoryMinorMark = If(categoryHidden, Nothing, Value(categoryAxis, "minorTickMark"))
            If categoryMajor IsNot Nothing OrElse categoryMinor IsNot Nothing OrElse HasTickMarks(categoryMark) OrElse HasTickMarks(categoryMinorMark) Then
                Dim fractions = CategoryTickFractions(categoryAxis, Not centered, _plot.Width).ToArray()
                If categoryMinor IsNot Nothing OrElse HasTickMarks(categoryMinorMark) Then
                    Dim stroke = ReadGridStroke(categoryMinor, "#E7E7E7")
                    For Each fraction In MinorCategoryFractions(fractions, _plot.Width)
                        DrawSpatialCategoryTick(scene, group.Horizontal, If(reversed, 1 - fraction, fraction), categoryMinor IsNot Nothing,
                                                stroke, categoryMinorMark, 2, categoryStroke)
                    Next
                End If
                Dim majorStroke = ReadGridStroke(categoryMajor, "#D9D9D9")
                For Each fraction In fractions
                    DrawSpatialCategoryTick(scene, group.Horizontal, If(reversed, 1 - fraction, fraction), categoryMajor IsNot Nothing,
                                            majorStroke, categoryMark, 4, categoryStroke)
                Next
            End If
            If categoryHidden OrElse Value(categoryAxis, "tickLblPos") = "none" Then Return
            Dim categoryText = ReadAxisTextStyle(categoryAxis, 11)
            Dim stepSize = Math.Max(1, IntValue(categoryAxis, "tickLblSkip", CInt(Math.Ceiling(_chart.Count * 23 / _plot.Width))))
            For index = 0 To _chart.Count - 1 Step stepSize
                Dim fraction = SpatialCategory(index, centered)
                If reversed Then fraction = 1 - fraction
                Dim point = scene.Project(If(group.Horizontal, New SpatialPoint(0, fraction, 0), New SpatialPoint(fraction, 0, 1)))
                StyledLabel(point.X + If(group.Horizontal, -6, 0), point.Y + If(group.Horizontal, 4, 17), Category(index),
                            If(group.Horizontal, "end", "middle"), categoryText)
            Next
        End Sub

        Private Sub DrawSpatialValueTick(scene As Projection, horizontal As Boolean, fraction As Double, grid As Boolean,
                                         gridStroke As (Color As String, Width As Double, Dash As String, Cap As String), mark As String, length As Double,
                                         axisStroke As (Color As String, Width As Double, Dash As String, Cap As String))
            Dim back = scene.Project(If(horizontal, New SpatialPoint(fraction, 0, 0), New SpatialPoint(0, fraction, 0)))
            Dim front = scene.Project(If(horizontal, New SpatialPoint(fraction, 0, 1), New SpatialPoint(0, fraction, 1)))
            Dim opposite = scene.Project(If(horizontal, New SpatialPoint(fraction, 1, 0), New SpatialPoint(1, fraction, 0)))
            If grid Then
                StrokeAxisLine(front.X, front.Y, back.X, back.Y, gridStroke)
                StrokeAxisLine(back.X, back.Y, opposite.X, opposite.Y, gridStroke)
            End If
            DrawAxisTick(If(horizontal, front.X, front.Y), If(horizontal, front.Y, front.X), horizontal, If(horizontal, 1, -1), mark, length, axisStroke)
        End Sub

        Private Sub DrawSpatialCategoryTick(scene As Projection, horizontal As Boolean, fraction As Double, grid As Boolean,
                                            gridStroke As (Color As String, Width As Double, Dash As String, Cap As String), mark As String, length As Double,
                                            axisStroke As (Color As String, Width As Double, Dash As String, Cap As String))
            Dim start = scene.Project(If(horizontal, New SpatialPoint(0, fraction, 0), New SpatialPoint(fraction, 0, 1)))
            If grid Then
                Dim finish = scene.Project(If(horizontal, New SpatialPoint(1, fraction, 0), New SpatialPoint(fraction, 0, 0)))
                StrokeAxisLine(start.X, start.Y, finish.X, finish.Y, gridStroke)
            End If
            DrawAxisTick(If(horizontal, start.Y, start.X), If(horizontal, start.X, start.Y), Not horizontal, If(horizontal, -1, 1), mark, length, axisStroke)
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
                    Dim fallback = If(Enabled(group.Xml, "varyColors"), PresetAccent(index), fill)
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
                Dim darkness = If(round, 0.22 * (1 - Math.Sin((index + 0.5) * 2 * Math.PI / corners)),
                                  If(index = 0, 0, If(index = 2, 0.42, 0.36)))
                AddFace(scene, faces, {bottom(index), bottom(following), top(following), top(index)}, BlendSrgb(fill, "#000000", darkness), "none")
            Next
            AddFace(scene, faces, bottom, BlendSrgb(fill, "#000000", 0.5), "none")
            If shrink > 0 Then AddFace(scene, faces, top, BlendSrgb(fill, "#000000", 0.24), "none")
        End Sub

        Private Shared Function ColumnPoint(category As Double, value As Double, depth As Double, horizontal As Boolean) As SpatialPoint
            Return If(horizontal, New SpatialPoint(value, category, depth), New SpatialPoint(category, value, depth))
        End Function

        Private Function SeriesTrack(group As Group, index As Integer) As Integer
            Dim reversed = Value(Child(_chart.Axis(group, "serAx"), "scaling"), "orientation") = "maxMin"
            Return If(reversed, index, group.Series.Length - index - 1)
        End Function

        Private Sub ProjectRibbon(scene As Projection, faces As List(Of ProjectedFace), group As Group, band As CartesianGroup,
                                  scale As AxisScale, centered As Boolean, reversed As Boolean)
            Dim area = group.Kind = "area3DChart"
            Dim slice = 1.0 / group.Series.Length
            For seriesIndex = 0 To group.Series.Length - 1
                Dim series = group.Series(seriesIndex)
                Dim fill = SeriesColor(group, series, seriesIndex)
                If fill = "none" Then Continue For
                Dim light = OpenXmlExcelDataOperations.ApplyChartTint(fill, 0.22)
                Dim z0 = If(group.Stacked, 0.15, slice * (SeriesTrack(group, seriesIndex) + 0.15))
                Dim z1 = If(group.Stacked, 0.82, z0 + slice * If(area, 0.67, 0.44))
                For index = 0 To _chart.Count - 2
                    Dim left = band.Upper(seriesIndex)(index)
                    Dim right = band.Upper(seriesIndex)(index + 1)
                    If Not left.HasValue OrElse Not right.HasValue OrElse Not scale.CanPlot(left.Value) OrElse Not scale.CanPlot(right.Value) Then Continue For
                    Dim x0 = SpatialCategory(index, centered)
                    Dim x1 = SpatialCategory(index + 1, centered)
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

        Private Function CreateSurfaceBands(group As Group, axis As XElement, scale As AxisScale) As SurfaceBand()
            Dim boundaries = scale.BandBoundaries()
            Dim bandStyles As New Dictionary(Of Integer, XElement)
            Dim formats = Child(group.Xml, "bandFmts")
            If formats IsNot Nothing Then
                For Each bandFormat In formats.Elements(ChartNamespace + "bandFmt")
                    bandStyles(IntValue(bandFormat, "idx", -1)) = Child(bandFormat, "spPr")
                Next
            End If
            Dim numberFormat = AxisFormat(axis, scale)
            Dim bands(boundaries.Length - 2) As SurfaceBand
            For index = 0 To bands.Length - 1
                Dim first = SpatialRatio(scale, boundaries(index))
                Dim last = SpatialRatio(scale, boundaries(index + 1))
                Dim style As XElement = Nothing
                bandStyles.TryGetValue(index, style)
                Dim label = FormatNumber(boundaries(index), numberFormat) & "-" & FormatNumber(boundaries(index + 1), numberFormat)
                bands(index) = New SurfaceBand(Math.Min(first, last), Math.Max(first, last), label,
                                              _chart.Fill(style, PresetAccent(index)), _chart.Fill(style?.Element(Art + "ln"), "none"))
            Next
            Return bands
        End Function

        Private Sub ProjectSurface(scene As Projection, faces As List(Of ProjectedFace), group As Group, scale As AxisScale,
                                   centered As Boolean, reversed As Boolean, shadeBack As Boolean)
            If group.Series.Length < 2 OrElse _chart.Count < 2 Then Throw New NotSupportedException("Surface charts require at least two series and two categories.")
            Dim wireframe = Enabled(group.Xml, "wireframe")
            For depth = 0 To group.Series.Length - 2
                Dim z0 = SeriesTrack(group, depth) / (group.Series.Length - 1.0)
                Dim z1 = SeriesTrack(group, depth + 1) / (group.Series.Length - 1.0)
                For index = 0 To _chart.Count - 2
                    Dim values = {group.Series(depth).ValueAt(index), group.Series(depth).ValueAt(index + 1),
                                  group.Series(depth + 1).ValueAt(index + 1), group.Series(depth + 1).ValueAt(index)}
                    If values.Any(Function(point) Not point.HasValue OrElse Not scale.CanPlot(point.Value)) Then Continue For
                    Dim x0 = SpatialCategory(index, centered)
                    Dim x1 = SpatialCategory(index + 1, centered)
                    If reversed Then
                        x0 = 1 - x0
                        x1 = 1 - x1
                    End If
                    Dim elevations = values.Select(Function(point) SpatialRatio(scale, point.Value)).ToArray()
                    Dim vertices = {New SpatialPoint(x0, elevations(0), z0), New SpatialPoint(x1, elevations(1), z0),
                                    New SpatialPoint(x1, elevations(2), z1), New SpatialPoint(x0, elevations(3), z1)}
                    If wireframe Then
                        Dim elevation = elevations.Average()
                        Dim band = _surfaceBands.First(Function(item) item.Contains(elevation))
                        AddFace(scene, faces, vertices, "none", If(band.Outline = "none", band.Fill, band.Outline))
                    Else
                        AddSurfaceTriangle(scene, faces, {vertices(0), vertices(1), vertices(2)}, shadeBack)
                        AddSurfaceTriangle(scene, faces, {vertices(0), vertices(2), vertices(3)}, shadeBack)
                    End If
                Next
            Next
        End Sub

        Private Sub AddSurfaceTriangle(scene As Projection, faces As List(Of ProjectedFace), triangle As SpatialPoint(), shadeBack As Boolean)
            Dim minimum = triangle.Min(Function(point) point.Y)
            Dim maximum = triangle.Max(Function(point) point.Y)
            For Each band In _surfaceBands
                If minimum = maximum Then
                    If band.Contains(minimum) Then AddFace(scene, faces, triangle, band.Fill, band.Outline, shadeBack)
                ElseIf band.Upper > minimum AndAlso band.Lower < maximum Then
                    Dim lower = ClipElevation(triangle, band.Lower, True)
                    Dim region = ClipElevation(lower, band.Upper, False)
                    If region.Length >= 3 Then AddFace(scene, faces, region, band.Fill, band.Outline, shadeBack)
                End If
            Next
        End Sub

        Private Structure SurfaceBand
            Friend ReadOnly Lower As Double
            Friend ReadOnly Upper As Double
            Friend ReadOnly Label As String
            Friend ReadOnly Fill As String
            Friend ReadOnly Outline As String

            Friend Sub New(lower As Double, upper As Double, label As String, fill As String, outline As String)
                Me.Lower = lower
                Me.Upper = upper
                Me.Label = label
                Me.Fill = fill
                Me.Outline = outline
            End Sub

            Friend Function Contains(elevation As Double) As Boolean
                Return elevation >= Lower AndAlso (elevation < Upper OrElse (Upper = 1 AndAlso elevation = 1))
            End Function
        End Structure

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
                Dim fill = PointColor(series, index, PresetAccent(index))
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
                StyledLabel(sector.X + Math.Cos(midpoint) * radius * 0.64, sector.Y + Math.Sin(midpoint) * radius * 0.64 * tilt, data.Text, "middle", data.Style)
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

        Private Shared Sub AddFace(scene As Projection, faces As List(Of ProjectedFace), vertices As SpatialPoint(), fill As String, stroke As String,
                                   Optional shadeBack As Boolean = False)
            Dim points = vertices.Select(AddressOf scene.Project).ToArray()
            Dim area = 0.0
            For index = 0 To points.Length - 1
                Dim nextPoint = points((index + 1) Mod points.Length)
                area += points(index).X * nextPoint.Y - nextPoint.X * points(index).Y
            Next
            If Math.Abs(area) < 0.02 Then Return
            If shadeBack AndAlso area > 0 Then fill = OpenXmlExcelDataOperations.ApplyChartTint(fill, -0.55)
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
            Private ReadOnly _scaleX As Double
            Private ReadOnly _scaleY As Double
            Private ReadOnly _left As Double
            Private ReadOnly _top As Double

            Friend Sub New(bounds As Bounds, view As XElement, topDown As Boolean, horizontal As Boolean, depthRatio As Double,
                           fitPerspectiveColumns As Boolean)
                Dim heightPercent = Math.Max(0.3, Math.Min(5, IntValue(view, "hPercent", 100) / 100.0))
                _width = bounds.Width
                _height = bounds.Height * heightPercent
                _depth = Math.Min(_width, bounds.Height) * Math.Max(0.1, Math.Min(5, IntValue(view, "depthPercent", 100) / 100.0)) * depthRatio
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
                Dim fittedHeight = bounds.Height * If(topDown, 1, Math.Min(1, heightPercent))
                _scaleY = fittedHeight / spanY
                _scaleX = bounds.Width / spanX
                ' Perspective columns narrow as the camera turns. Fit their width without stretching the projected faces.
                If fitPerspectiveColumns AndAlso _camera > 0 Then _scaleX = Math.Min(_scaleX, _scaleY)
                _left = bounds.Left + (bounds.Width - spanX * _scaleX) / 2 - minX * _scaleX
                _top = bounds.Bottom - fittedHeight - minY * _scaleY
            End Sub

            Friend Function Project(point As SpatialPoint) As SpatialPoint
                Dim rotated = Rotate(point)
                Return New SpatialPoint(_left + rotated.X * _scaleX, _top + rotated.Y * _scaleY, rotated.Z)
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
