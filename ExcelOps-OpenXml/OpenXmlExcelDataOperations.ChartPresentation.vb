Imports System.Globalization
Imports System.Xml
Imports DocumentFormat.OpenXml
Imports Art = DocumentFormat.OpenXml.Drawing
Imports Chart = DocumentFormat.OpenXml.Drawing.Charts
Imports Color = System.Drawing.Color

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Reads the axes and their presentation settings in a classic worksheet chart.</summary>
        ''' <param name="sheetName">Worksheet containing the chart.</param>
        ''' <param name="id">Chart drawing identifier.</param>
        ''' <returns>Axes in chart order with their saved identifiers, kinds and settings.</returns>
        Public Function GetWorksheetChartAxes(sheetName As String, id As UInteger) As IReadOnlyList(Of (Id As UInteger, Kind As ExcelChartAxisKind, Options As ExcelChartAxisOptions))
            Using LockWorkbookOperation()
                Dim classic = FindClassicChartPart(GetWorksheetPart(sheetName).DrawingsPart, id)
                Return Array.AsReadOnly(ClassicChartAxes(classic.ChartSpace).Select(
                    Function(axis)
                        Dim title = axis.GetFirstChild(Of Chart.Title)()
                        Dim scale = axis.GetFirstChild(Of Chart.Scaling)()
                        Dim options As New ExcelChartAxisOptions With {
                            .Title = If(title Is Nothing, Nothing, String.Concat(title.Descendants(Of Art.Text)().Select(Function(item) item.Text))),
                            .Visible = Not If(axis.GetFirstChild(Of Chart.Delete)()?.Val?.Value, False),
                            .Minimum = scale?.MinAxisValue?.Val?.Value, .Maximum = scale?.MaxAxisValue?.Val?.Value,
                            .MajorUnit = axis.GetFirstChild(Of Chart.MajorUnit)()?.Val?.Value,
                            .NumberFormat = axis.GetFirstChild(Of Chart.NumberingFormat)()?.FormatCode?.Value
                        }
                        Return (axis.GetFirstChild(Of Chart.AxisId)().Val.Value, ClassicAxisKind(axis), options)
                    End Function).ToArray())
            End Using
        End Function

        ''' <summary>Changes title, visibility, formatting or scale of a classic chart axis.</summary>
        ''' <param name="sheetName">Worksheet containing the chart.</param>
        ''' <param name="id">Chart drawing identifier.</param>
        ''' <param name="axisId">Saved axis identifier from <see cref="GetWorksheetChartAxes"/>.</param>
        ''' <param name="options">Settings to apply to the existing axis.</param>
        Public Sub SetWorksheetChartAxis(sheetName As String, id As UInteger, axisId As UInteger, options As ExcelChartAxisOptions)
            If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
            If options.Title IsNot Nothing Then XmlConvert.VerifyXmlChars(options.Title)
            If options.NumberFormat IsNot Nothing Then XmlConvert.VerifyXmlChars(options.NumberFormat)
            If {options.Minimum, options.Maximum, options.MajorUnit}.Any(Function(value) value.HasValue AndAlso
                (Double.IsNaN(value.Value) OrElse Double.IsInfinity(value.Value))) OrElse options.MajorUnit.GetValueOrDefault(1.0) <= 0.0 Then
                Throw New ArgumentException("Expected finite scale settings and a positive major unit.", NameOf(options))
            End If
            EditClassicChartPresentation(sheetName, id,
                Sub(space)
                    Dim axis = ClassicChartAxes(space).SingleOrDefault(Function(item) If(item.GetFirstChild(Of Chart.AxisId)()?.Val?.Value, UInteger.MaxValue) = axisId)
                    If axis Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(axisId))
                    If options.Minimum.HasValue OrElse options.Maximum.HasValue OrElse options.MajorUnit.HasValue OrElse options.UseAutomaticScale Then
                        EditClassicAxisScale(axis, options)
                    End If
                    If options.Visible.HasValue Then SetChartChild(axis, New Chart.Delete With {.Val = Not options.Visible.Value})
                    If options.NumberFormat IsNot Nothing Then SetChartNumberFormat(axis, options.NumberFormat)
                    If options.Title IsNot Nothing Then
                        Dim title = axis.GetFirstChild(Of Chart.Title)()
                        If options.Title.Length = 0 Then
                            title?.Remove()
                        Else
                            If title Is Nothing Then
                                title = New Chart.Title()
                                axis.AddChild(title)
                            End If
                            title.ChartText = New Chart.ChartText(New Chart.RichText(New Art.BodyProperties(), New Art.ListStyle(),
                                New Art.Paragraph(New Art.Run(New Art.Text(options.Title)))))
                        End If
                    End If
                End Sub)
        End Sub

        ''' <summary>Reads the position of a classic chart legend.</summary>
        ''' <param name="sheetName">Worksheet containing the chart.</param>
        ''' <param name="id">Chart drawing identifier.</param>
        ''' <returns>Legend position and whether it overlays the plot area.</returns>
        Public Function GetWorksheetChartLegend(sheetName As String, id As UInteger) As (Position As ExcelChartLegendPosition, Overlay As Boolean)
            Using LockWorkbookOperation()
                Dim space = FindClassicChartPart(GetWorksheetPart(sheetName).DrawingsPart, id).ChartSpace
                Dim legend = space.GetFirstChild(Of Chart.Chart)().GetFirstChild(Of Chart.Legend)()
                If legend Is Nothing Then Return (ExcelChartLegendPosition.Hidden, False)
                Dim position = If(legend.LegendPosition?.Val?.Value, Chart.LegendPositionValues.Right)
                Dim value As ExcelChartLegendPosition
                If position = Chart.LegendPositionValues.Bottom Then
                    value = ExcelChartLegendPosition.Bottom
                ElseIf position = Chart.LegendPositionValues.Left Then
                    value = ExcelChartLegendPosition.Left
                ElseIf position = Chart.LegendPositionValues.Top Then
                    value = ExcelChartLegendPosition.Top
                ElseIf position = Chart.LegendPositionValues.TopRight Then
                    value = ExcelChartLegendPosition.TopRight
                Else
                    value = ExcelChartLegendPosition.Right
                End If
                Return (value, If(legend.GetFirstChild(Of Chart.Overlay)()?.Val?.Value, False))
            End Using
        End Function

        ''' <summary>Positions, shows or hides a classic chart legend.</summary>
        ''' <param name="sheetName">Worksheet containing the chart.</param>
        ''' <param name="id">Chart drawing identifier.</param>
        ''' <param name="position">New position, or Hidden to remove the legend.</param>
        ''' <param name="overlay">Whether the legend overlaps the plot, or null to retain the current setting.</param>
        Public Sub SetWorksheetChartLegend(sheetName As String, id As UInteger, position As ExcelChartLegendPosition, Optional overlay As Boolean? = Nothing)
            If Not [Enum].IsDefined(GetType(ExcelChartLegendPosition), position) Then Throw New ArgumentOutOfRangeException(NameOf(position))
            EditClassicChartPresentation(sheetName, id,
                Sub(space)
                    Dim chartNode = space.GetFirstChild(Of Chart.Chart)()
                    Dim legend = chartNode.GetFirstChild(Of Chart.Legend)()
                    If position = ExcelChartLegendPosition.Hidden Then
                        legend?.Remove()
                        Return
                    End If
                    If legend Is Nothing Then
                        legend = New Chart.Legend()
                        chartNode.AddChild(legend)
                    End If
                    Dim positions = {Chart.LegendPositionValues.Right, Chart.LegendPositionValues.Bottom, Chart.LegendPositionValues.TopRight,
                                     Chart.LegendPositionValues.Left, Chart.LegendPositionValues.Right, Chart.LegendPositionValues.Top}
                    legend.LegendPosition = New Chart.LegendPosition With {.Val = positions(CInt(position))}
                    If overlay.HasValue Then SetChartChild(legend, New Chart.Overlay With {.Val = overlay.Value})
                End Sub)
        End Sub

        ''' <summary>Reads the data labels stored on a classic plot or one of its series.</summary>
        ''' <param name="sheetName">Worksheet containing the chart.</param>
        ''' <param name="id">Chart drawing identifier.</param>
        ''' <param name="seriesIndex">Zero-based series index, or null for plot-level settings.</param>
        ''' <returns>Stored label settings, or null when the plot or series has no explicit labels.</returns>
        Public Function GetWorksheetChartDataLabels(sheetName As String, id As UInteger, Optional seriesIndex As Integer? = Nothing) As ExcelChartDataLabels
            Using LockWorkbookOperation()
                Dim space = FindClassicChartPart(GetWorksheetPart(sheetName).DrawingsPart, id).ChartSpace
                Dim labels = ClassicChartPlotOrSeries(space, seriesIndex).GetFirstChild(Of Chart.DataLabels)()
                If labels Is Nothing Then Return Nothing
                Return New ExcelChartDataLabels With {
                    .ShowValue = labels.GetFirstChild(Of Chart.ShowValue)()?.Val?.Value,
                    .ShowCategoryName = labels.GetFirstChild(Of Chart.ShowCategoryName)()?.Val?.Value,
                    .ShowSeriesName = labels.GetFirstChild(Of Chart.ShowSeriesName)()?.Val?.Value,
                    .ShowPercentage = labels.GetFirstChild(Of Chart.ShowPercent)()?.Val?.Value,
                    .NumberFormat = labels.GetFirstChild(Of Chart.NumberingFormat)()?.FormatCode?.Value
                }
            End Using
        End Function

        ''' <summary>Updates the values and names shown in classic chart data labels.</summary>
        ''' <param name="sheetName">Worksheet containing the chart.</param>
        ''' <param name="id">Chart drawing identifier.</param>
        ''' <param name="options">Settings to change, or null to remove explicit labels at this scope.</param>
        ''' <param name="seriesIndex">Zero-based series index, or null to edit labels for the plot.</param>
        Public Sub SetWorksheetChartDataLabels(sheetName As String, id As UInteger, options As ExcelChartDataLabels,
                                               Optional seriesIndex As Integer? = Nothing)
            If options?.NumberFormat IsNot Nothing Then XmlConvert.VerifyXmlChars(options.NumberFormat)
            EditClassicChartPresentation(sheetName, id,
                Sub(space)
                    Dim plot = ClassicChartPlotOrSeries(space, Nothing)
                    Dim owner = If(seriesIndex.HasValue, ClassicChartPlotOrSeries(space, seriesIndex), plot)
                    If If(options?.ShowPercentage, False) AndAlso Not (TypeOf plot Is Chart.PieChart OrElse TypeOf plot Is Chart.DoughnutChart) Then
                        Throw UnsupportedOperation("Showing percentage labels on a chart without pie slices")
                    End If
                    Dim labels = owner.GetFirstChild(Of Chart.DataLabels)()
                    If options Is Nothing Then
                        labels?.Remove()
                        Return
                    End If
                    If labels Is Nothing Then
                        labels = New Chart.DataLabels()
                        owner.AddChild(labels)
                    End If
                    If options.ShowValue.HasValue Then SetChartChild(labels, New Chart.ShowValue With {.Val = options.ShowValue.Value})
                    If options.ShowCategoryName.HasValue Then SetChartChild(labels, New Chart.ShowCategoryName With {.Val = options.ShowCategoryName.Value})
                    If options.ShowSeriesName.HasValue Then SetChartChild(labels, New Chart.ShowSeriesName With {.Val = options.ShowSeriesName.Value})
                    If options.ShowPercentage.HasValue Then SetChartChild(labels, New Chart.ShowPercent With {.Val = options.ShowPercentage.Value})
                    If options.NumberFormat IsNot Nothing Then SetChartNumberFormat(labels, options.NumberFormat)
                End Sub)
        End Sub

        ''' <summary>Sets the solid fill or outline of one classic chart series.</summary>
        ''' <param name="sheetName">Worksheet containing the chart.</param>
        ''' <param name="id">Chart drawing identifier.</param>
        ''' <param name="seriesIndex">Zero-based index of the series in its plot.</param>
        ''' <param name="style">Fill and outline settings to change, or null to restore the default series shape style.</param>
        Public Sub SetWorksheetChartSeriesStyle(sheetName As String, id As UInteger, seriesIndex As Integer, style As ExcelChartSeriesStyle)
            If style?.LineWidth IsNot Nothing AndAlso (Double.IsNaN(style.LineWidth.Value) OrElse Double.IsInfinity(style.LineWidth.Value) OrElse
                style.LineWidth.Value < 0.0 OrElse style.LineWidth.Value > 1584.0) Then Throw New ArgumentOutOfRangeException(NameOf(style))
            EditClassicChartPresentation(sheetName, id,
                Sub(space)
                    Dim series = ClassicChartPlotOrSeries(space, seriesIndex)
                    Dim shape = series.GetFirstChild(Of Chart.ChartShapeProperties)()
                    If style Is Nothing Then
                        shape?.Remove()
                        Return
                    End If
                    If shape Is Nothing Then
                        shape = New Chart.ChartShapeProperties()
                        series.AddChild(shape)
                    End If
                    If style.FillColor.HasValue Then SetChartSolidFill(shape, style.FillColor.Value)
                    If style.LineWidth.HasValue OrElse style.LineColor.HasValue Then
                        Dim outline = shape.GetFirstChild(Of Art.Outline)()
                        If outline Is Nothing Then
                            outline = New Art.Outline()
                            shape.AddChild(outline)
                        End If
                        If style.LineWidth.HasValue Then outline.Width = CInt(System.Math.Round(style.LineWidth.Value * 12700, MidpointRounding.AwayFromZero))
                        If style.LineColor.HasValue Then SetChartSolidFill(outline, style.LineColor.Value)
                    End If
                End Sub)
        End Sub

        Private Sub EditClassicChartPresentation(sheetName As String, id As UInteger, edit As Action(Of Chart.ChartSpace))
            EditWorksheetPackage(sheetName,
                Sub(part)
                    Dim classic = FindClassicChartPart(part.DrawingsPart, id)
                    If classic.ChartSpace.GetFirstChild(Of Chart.PivotSource)() IsNot Nothing Then
                        Throw UnsupportedOperation("Editing the presentation of a PivotChart with this worksheet chart API")
                    End If
                    edit(classic.ChartSpace)
                    classic.ChartSpace.Save()
                End Sub)
        End Sub

        Private Shared Function ClassicChartAxes(space As Chart.ChartSpace) As IEnumerable(Of OpenXmlCompositeElement)
            Return space.GetFirstChild(Of Chart.Chart)().PlotArea.ChildElements.OfType(Of OpenXmlCompositeElement)().
                Where(Function(item) TypeOf item Is Chart.CategoryAxis OrElse TypeOf item Is Chart.ValueAxis OrElse
                                     TypeOf item Is Chart.DateAxis OrElse TypeOf item Is Chart.SeriesAxis)
        End Function

        Private Shared Function ClassicAxisKind(axis As OpenXmlCompositeElement) As ExcelChartAxisKind
            If TypeOf axis Is Chart.CategoryAxis Then Return ExcelChartAxisKind.Category
            If TypeOf axis Is Chart.ValueAxis Then Return ExcelChartAxisKind.Value
            If TypeOf axis Is Chart.DateAxis Then Return ExcelChartAxisKind.Date
            Return ExcelChartAxisKind.Series
        End Function

        Private Sub EditClassicAxisScale(axis As OpenXmlCompositeElement, options As ExcelChartAxisOptions)
            If Not (TypeOf axis Is Chart.ValueAxis OrElse TypeOf axis Is Chart.DateAxis) Then
                Throw UnsupportedOperation("Setting a numerical scale on a category or series axis")
            End If
            Dim scale = axis.GetFirstChild(Of Chart.Scaling)()
            Dim minimum = If(options.Minimum, If(options.UseAutomaticScale, Nothing, scale?.MinAxisValue?.Val?.Value))
            Dim maximum = If(options.Maximum, If(options.UseAutomaticScale, Nothing, scale?.MaxAxisValue?.Val?.Value))
            If minimum.HasValue AndAlso maximum.HasValue AndAlso minimum.Value >= maximum.Value Then
                Throw New ArgumentException("The axis minimum must be lower than its maximum.", NameOf(options))
            End If
            If scale?.LogBase IsNot Nothing AndAlso (minimum.GetValueOrDefault(1.0) <= 0.0 OrElse maximum.GetValueOrDefault(1.0) <= 0.0) Then
                Throw New ArgumentException("Logarithmic axes require positive bounds.", NameOf(options))
            End If
            If scale Is Nothing Then
                scale = New Chart.Scaling()
                axis.AddChild(scale)
            End If
            scale.MinAxisValue = If(minimum.HasValue, New Chart.MinAxisValue With {.Val = minimum.Value}, Nothing)
            scale.MaxAxisValue = If(maximum.HasValue, New Chart.MaxAxisValue With {.Val = maximum.Value}, Nothing)
            If options.MajorUnit.HasValue Then
                SetChartChild(axis, New Chart.MajorUnit With {.Val = options.MajorUnit.Value})
            ElseIf options.UseAutomaticScale Then
                SetChartChild(Of Chart.MajorUnit)(axis, Nothing)
            End If
        End Sub

        Private Function ClassicChartPlotOrSeries(space As Chart.ChartSpace, index As Integer?) As OpenXmlCompositeElement
            Dim plots = space.GetFirstChild(Of Chart.Chart)().PlotArea.ChildElements.OfType(Of OpenXmlCompositeElement)().
                Where(Function(item) item.ChildElements.Any(Function(child) child.LocalName = "ser")).ToArray()
            If plots.Length <> 1 Then Throw UnsupportedOperation("Editing labels or series styles with multiple chart plot types")
            Dim plot = plots(0)
            If Not (TypeOf plot Is Chart.BarChart OrElse TypeOf plot Is Chart.LineChart OrElse TypeOf plot Is Chart.AreaChart OrElse
                    TypeOf plot Is Chart.PieChart OrElse TypeOf plot Is Chart.DoughnutChart) Then
                Throw UnsupportedOperation("Editing labels or series styles for this chart type")
            End If
            If Not index.HasValue Then Return plot
            Dim items = plot.ChildElements.OfType(Of OpenXmlCompositeElement)().Where(Function(child) child.LocalName = "ser").ToArray()
            If index.Value < 0 OrElse index.Value >= items.Length Then Throw New ArgumentOutOfRangeException(NameOf(index))
            Return items(index.Value)
        End Function

        Private Shared Sub SetChartNumberFormat(owner As OpenXmlCompositeElement, format As String)
            SetChartChild(owner, If(format.Length = 0, Nothing, New Chart.NumberingFormat With {.FormatCode = format, .SourceLinked = False}))
        End Sub

        Private Shared Sub SetChartSolidFill(owner As OpenXmlCompositeElement, color As Color)
            For Each existing In owner.ChildElements.Where(Function(item) TypeOf item Is Art.NoFill OrElse TypeOf item Is Art.SolidFill OrElse
                TypeOf item Is Art.GradientFill OrElse TypeOf item Is Art.BlipFill OrElse TypeOf item Is Art.PatternFill OrElse TypeOf item Is Art.GroupFill).ToArray()
                existing.Remove()
            Next
            Dim rgb As New Art.RgbColorModelHex With {.Val = New HexBinaryValue((color.ToArgb() And &HFFFFFF).ToString("X6", CultureInfo.InvariantCulture))}
            If color.A <> Byte.MaxValue Then rgb.AppendChild(New Art.Alpha With {.Val = CInt(System.Math.Round(color.A * 100000.0 / 255.0))})
            owner.AddChild(New Art.SolidFill(rgb))
        End Sub

        Private Shared Sub SetChartChild(Of T As OpenXmlElement)(owner As OpenXmlCompositeElement, replacement As T)
            Dim existing = owner.GetFirstChild(Of T)()
            If replacement Is Nothing Then
                existing?.Remove()
            ElseIf existing Is Nothing Then
                owner.AddChild(replacement)
            Else
                owner.ReplaceChild(replacement, existing)
            End If
        End Sub

    End Class

End Namespace
