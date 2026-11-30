Imports System.Globalization
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel
Imports NumberFormat = ExcelNumberFormat.NumberFormat

Namespace ExcelOps

    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private Const SvgNamespace As String = "http://www.w3.org/2000/svg"
        Private ReadOnly _chart As OpenXmlChartModel
        Private ReadOnly _writer As XmlWriter
        Private ReadOnly _width As Double
        Private ReadOnly _height As Double
        Private ReadOnly _plot As Bounds
        Private ReadOnly _legend As XElement
        Private ReadOnly _legendPosition As String
        Private ReadOnly _legendItems As List(Of (Name As String, Color As String, IsLine As Boolean))
        Private ReadOnly _font As String
        Private ReadOnly _majorFont As String
        Private ReadOnly _hasStylePreset As Boolean
        Private ReadOnly _darkBubblePreset As Boolean
        Private ReadOnly _legendText As ChartTextStyle
        Private ReadOnly _date1904 As Boolean
        Private ReadOnly _numberFormats As New Dictionary(Of String, NumberFormat)(StringComparer.Ordinal)
        Private ReadOnly _categoryLabelAngle As Double
        Private ReadOnly _titleText As String
        Private ReadOnly _titleStyle As (Size As Double, Color As String, Bold As Boolean, Italic As Boolean, Typeface As String, ExcelDefault As Boolean)
        Private ReadOnly _cartesianBands As CartesianGroup()
        Private ReadOnly _spatialScale As AxisScale
        Private ReadOnly _surfaceBands As SurfaceBand()
        Private ReadOnly _dateScale As DateCategoryScale
        Private Const AxisFontSize As Double = 40.0 / 3
        Private Const PlotSideInset As Double = 8
        Private Const VerticalValueTickSpacing As Double = 32
        Private Const AutomaticVerticalTickSpacing As Double = 25
        Private Const HorizontalValueTickSpacing As Double = 60
        Private ReadOnly Property LegendRowHeight As Double
            Get
                Return Math.Max(23, _legendText.Size + 8)
            End Get
        End Property

        Friend Shared Function Render(chart As OpenXmlChartModel, name As String, width As Double, height As Double,
                                      font As String, date1904 As Boolean, majorFont As String) As Byte()
            Using output As New MemoryStream()
                Using writer = XmlWriter.Create(output, New XmlWriterSettings With {.Encoding = New UTF8Encoding(False), .OmitXmlDeclaration = True})
                    Dim renderer As New OpenXmlChartSvg(chart, writer, width, height, font, date1904, majorFont)
                    renderer.Draw(name)
                End Using
                Return output.ToArray()
            End Using
        End Function

        Private Sub New(chart As OpenXmlChartModel, writer As XmlWriter, width As Double, height As Double, font As String, date1904 As Boolean, majorFont As String)
            _chart = chart
            _writer = writer
            _width = width
            _height = height
            _font = font
            _majorFont = majorFont
            Dim preset = chart.ChartSpace.Elements(ChartNamespace + "style").Concat(
                chart.ChartSpace.Elements(XName.Get("AlternateContent", "http://schemas.openxmlformats.org/markup-compatibility/2006")).
                    Descendants(ChartNamespace + "style")).FirstOrDefault()
            _hasStylePreset = preset IsNot Nothing
            Dim styleId = IntValue(preset?.Parent, "style", 0)
            _classicStyle = If(styleId >= 1 AndAlso styleId <= 48, styleId, 0)
            _darkPreset = _classicStyle >= 41
            _darkBubblePreset = chart.PrimaryGroup.Kind = "bubbleChart" AndAlso _darkPreset
            _date1904 = date1904
            Dim dateAxis = chart.CategoryAxis(chart.PrimaryGroup)
            If dateAxis?.Name = ChartNamespace + "dateAx" Then
                _dateScale = New DateCategoryScale(dateAxis, chart.Categories.FirstOrDefault(), chart.Count, date1904,
                                                  allowGaps:=Not chart.PrimaryGroup.IsSpatial)
            End If
            _legend = Child(chart.Chart, "legend")
            _legendText = ReadTextStyle(_legend, AxisFontSize, If(_darkPreset, "#FFFFFF", "#595959"))
            _legendPosition = Value(_legend, "legendPos", "r")
            If Not IsCircular AndAlso Not IsNumeric AndAlso Not IsRadar Then
                _cartesianBands = _chart.Groups.Where(Function(item) Not item.HasNumericCoordinates).
                    Select(Function(item) New CartesianGroup(item, _chart.Count, _dateScale)).ToArray()
                Dim group = _chart.PrimaryGroup
                If group.IsSpatial Then
                    Dim axis = _chart.Axis(group, "valAx")
                    Dim tickSpacing = If(group.IsSurface, 95.0, If(group.Kind = "bar3DChart", 32.0, 43.0))
                    _spatialScale = New AxisScale(axis, _cartesianBands, If(group.Horizontal, _width, _height), tickSpacing)
                    If group.IsSurface Then _surfaceBands = CreateSurfaceBands(group, axis, _spatialScale)
                End If
            End If
            _legendItems = GetLegendItems()
            _titleStyle = ReadTitleStyle(Child(_chart.Chart, "title"))
            _titleText = WrapText(_chart.Title, _width - 32, _titleStyle.Size)
            _plot = GetPlotBounds(_categoryLabelAngle)
        End Sub

        Private ReadOnly Property IsCircular As Boolean
            Get
                Return _chart.PrimaryGroup.IsCircular
            End Get
        End Property

        Private ReadOnly Property IsNumeric As Boolean
            Get
                Return _chart.PrimaryGroup.HasNumericCoordinates
            End Get
        End Property

        Private ReadOnly Property IsRadar As Boolean
            Get
                Return _chart.PrimaryGroup.Kind = "radarChart"
            End Get
        End Property

        Private Sub Draw(name As String)
            Start("svg", "width", N(_width), "height", N(_height), "viewBox", "0 0 " & N(_width) & " " & N(_height),
                "role", "img", "font-family", _font & ", Arial, sans-serif")
            Start("title")
            _writer.WriteString(If(String.IsNullOrEmpty(_chart.Title), name, _chart.Title))
            _writer.WriteEndElement()
            Dim frame = Child(_chart.ChartSpace, "spPr")
            Dim frameLine = frame?.Element(Art + "ln")
            Rect(0, 0, _width, _height, Paint(frame, If(_darkPreset, "#000000", "#FFFFFF")),
                 Paint(frameLine, If(_darkPreset, "none", If(_classicStyle > 0, "#898989", "#D9D9D9"))), ReadStrokeWidth(frameLine))
            Dim plotStyle = Child(_chart.Plot, "spPr")
            Dim plotLine = plotStyle?.Element(Art + "ln")
            Rect(_plot.Left, _plot.Top, _plot.Width, _plot.Height, Paint(plotStyle, PresetPlotFill()),
                 Paint(plotLine, If(_darkPreset AndAlso Not IsCircular, "#868686", "none")), ReadStrokeWidth(plotLine))

            If _chart.PrimaryGroup.IsSpatial Then
                DrawSpatial()
            ElseIf _chart.PrimaryGroup.Kind = "ofPieChart" Then
                DrawSplitPie()
            ElseIf IsCircular Then
                DrawCircular()
                If _chart.ScatterOverlay IsNot Nothing Then DrawNumeric(_chart.ScatterOverlay)
            ElseIf IsRadar Then
                DrawRadar()
            ElseIf IsNumeric Then
                DrawNumeric(_chart.PrimaryGroup)
            Else
                DrawCartesian()
            End If
            DrawTrendlineLabels()
            DrawTitle()
            DrawLegend()
            DrawGradientDefinitions()
            DrawPatternDefinitions()
            DrawPictureDefinitions()
            _writer.WriteEndElement()
        End Sub

        Private Function GetPlotBounds(ByRef categoryAngle As Double) As Bounds
            Dim left = PlotSideInset
            Dim circular2d = _chart.PrimaryGroup.Kind = "pieChart" OrElse _chart.PrimaryGroup.Kind = "doughnutChart"
            Dim right = _width - If(circular2d, 8, If(_darkBubblePreset, 17, 20))
            Dim title = Child(_chart.Chart, "title")
            Dim overlay = If(Child(title, "overlay") Is Nothing, title IsNot Nothing AndAlso Child(title, "tx") Is Nothing, Enabled(title, "overlay"))
            Dim top = If(String.IsNullOrEmpty(_titleText) OrElse overlay, 10,
                         22 + _titleStyle.Size * 1.2 * _titleText.Split(ChrW(10)).Length)
            Dim useClassicMargins = Not IsRadar AndAlso Not _chart.PrimaryGroup.IsSpatial
            Dim bottom = _height - If(IsCircular OrElse useClassicMargins, 20, 12)
            If _legendItems.Count > 0 AndAlso Not Enabled(_legend, "overlay") Then
                Select Case _legendPosition
                    Case "l" : left += LegendWidth()
                    Case "r", "tr" : right -= LegendWidth()
                    Case "t" : top += LegendRows().Count * LegendRowHeight
                    Case Else : bottom -= LegendRows().Count * LegendRowHeight
                End Select
            End If
            Dim outerPlot As New Bounds(left, top, right - left, bottom - top)
            If IsNumeric OrElse _chart.NumericOverlay IsNot Nothing Then
                Dim axes = NumericScales(If(_chart.NumericOverlay, _chart.PrimaryGroup), _width, _height)
                ReserveValueAxisMargins(axes.XAxis, axes.XScale, True, left, right, top, bottom)
                ReserveValueAxisMargins(axes.YAxis, axes.YScale, False, left, right, top, bottom)
            End If
            If Not IsNumeric AndAlso Not IsCircular AndAlso Not IsRadar AndAlso Not _chart.PrimaryGroup.IsSpatial Then
                Dim horizontal = _chart.PrimaryGroup.Horizontal
                Dim primaryCategory = _chart.CategoryAxis(_chart.PrimaryGroup)
                For Each band In _cartesianBands.GroupBy(Function(item) _chart.Axis(item.Group, "valAx"))
                    Dim axis = band.Key
                    Dim scale = New AxisScale(axis, band.ToArray(), If(horizontal, right - left, bottom - top),
                                              If(horizontal, HorizontalValueTickSpacing, VerticalValueTickSpacing), AutoValueAxisFit.Category, horizontal)
                    ReserveValueAxisMargins(axis, scale, horizontal, left, right, top, bottom)
                Next
                For Each categoryNode As XElement In _cartesianBands.Select(Function(band) _chart.CategoryAxis(band.Group)).
                    Where(Function(axis) axis IsNot Nothing OrElse primaryCategory Is Nothing).Distinct()
                    If Enabled(categoryNode, "delete") OrElse _chart.Count = 0 Then Continue For
                    Dim labelStyle = ReadAxisTextStyle(categoryNode)
                    Dim hasLabels = Value(categoryNode, "tickLblPos") <> "none"
                    Dim labelWidth = If(hasLabels, CategoryLabelWidth(labelStyle), 0)
                    Dim far = AxisLabelsAtFarSide(categoryNode)
                    Dim titleSpace = AxisTitleClearance(categoryNode, Not horizontal)
                    If horizontal Then
                        Dim reserve = If(hasLabels, Math.Min(_width * 0.38, labelWidth + 5), 0) + titleSpace + TickLabelClearance(categoryNode)
                        If far Then right -= reserve Else left += reserve
                    Else
                        Dim slot = Math.Max(1.0, right - left) / _chart.Count
                        Dim angle = CategoryLabelAngle(categoryNode, labelWidth, slot)
                        If categoryNode Is primaryCategory Then categoryAngle = angle
                        Dim radians = Math.Abs(angle) * Math.PI / 180
                        Dim reserve = If(hasLabels, labelStyle.Size + 5 + Math.Min(_height * 0.45, Math.Sin(radians) * labelWidth), 0) +
                            titleSpace + TickLabelClearance(categoryNode)
                        If hasLabels AndAlso Not Enabled(categoryNode, "noMultiLvlLbl") Then reserve += Math.Max(0, _chart.Categories.Length - 1) * Math.Max(15, labelStyle.Size + 1)
                        If far Then top += reserve Else bottom -= reserve
                    End If
                Next
            End If
            Dim manualPlot = GetManualPlotBounds(outerPlot, New Bounds(left, top, right - left, bottom - top))
            If manualPlot.HasValue Then Return manualPlot.Value
            left = Math.Max(0, Math.Min(_width * 0.75, left))
            top = Math.Max(0, Math.Min(_height * 0.75, top))
            Return New Bounds(left, top, Math.Max(_width * 0.05, Math.Min(_width, right) - left),
                              Math.Max(_height * 0.05, Math.Min(_height, bottom) - top))
        End Function

        Private Function CategoryLabelWidth(style As ChartTextStyle) As Double
            If _chart.Categories.Length = 0 Then Return Measure(_chart.Count.ToString(CultureInfo.InvariantCulture), style)
            Return _chart.Categories(0).Select(Function(labelText) Measure(labelText, style)).DefaultIfEmpty().Max()
        End Function

        Private Sub ReserveValueAxisMargins(axis As XElement, scale As AxisScale, horizontal As Boolean,
                                            ByRef left As Double, ByRef right As Double, ByRef top As Double, ByRef bottom As Double)
            If Enabled(axis, "delete") Then Return
            Dim labelStyle = ReadAxisTextStyle(axis)
            Dim reserve = AxisTitleClearance(axis, horizontal) + TickLabelClearance(axis)
            If Value(axis, "tickLblPos") <> "none" Then
                If horizontal Then
                    reserve += labelStyle.Size + 5
                Else
                    Dim format = AxisFormat(axis, scale)
                    Dim displayUnit = AxisDisplayUnit(axis)
                    reserve += scale.Ticks().Select(Function(tick) Measure(FormatNumber(tick / displayUnit, format), labelStyle)).DefaultIfEmpty().Max() + 7
                End If
            End If
            Dim far = AxisLabelsAtFarSide(axis)
            If horizontal Then
                If far Then top += reserve Else bottom -= reserve
            Else
                If far Then right -= reserve Else left += reserve
            End If
        End Sub

        Private Function GetLegendItems() As List(Of (Name As String, Color As String, IsLine As Boolean))
            Dim result As New List(Of (Name As String, Color As String, IsLine As Boolean))
            If _legend Is Nothing Then Return result
            If IsCircular Then
                For index = 0 To _chart.Count - 1
                    result.Add((Category(index), PointColor(_chart.PrimaryGroup.Series(0), index, PresetAccent(index)), False))
                Next
            ElseIf _surfaceBands IsNot Nothing Then
                result.AddRange(_surfaceBands.Select(Function(band) (band.Label, band.Fill, False)))
            Else
                Dim index = 0
                For Each chartGroup In _chart.Groups
                    For Each series In chartGroup.Series
                        result.Add((series.Name, SeriesColor(chartGroup, series, index), UsesLineColor(chartGroup, series)))
                        index += 1
                    Next
                Next
            End If
            Dim removed As New HashSet(Of Integer)(_legend.Elements(ChartNamespace + "legendEntry").Where(Function(entry) Enabled(entry, "delete")).
                Select(Function(entry) IntValue(entry, "idx", -1)))
            result = result.Where(Function(item, index) Not removed.Contains(index)).ToList()
            If _surfaceBands IsNot Nothing Then result.Reverse()
            Return result
        End Function

        Private Function LegendWidth() As Double
            Return Math.Min(_width * 0.45, 25 + _legendItems.Max(Function(item) Measure(item.Name, _legendText)))
        End Function

        Private Function LegendRows() As List(Of List(Of (Name As String, Color As String, IsLine As Boolean)))
            Dim manual = Child(Child(_legend, "layout"), "manualLayout")
            Dim manualWidth = Number(Value(manual, "w"))
            Dim available = If(manualWidth.HasValue AndAlso manualWidth.Value > 0 AndAlso manualWidth.Value <= 1 AndAlso Value(manual, "wMode") <> "edge",
                               manualWidth.GetValueOrDefault() * _width - 1.6 * _legendText.Size, _width - 12)
            Dim rows As New List(Of List(Of (Name As String, Color As String, IsLine As Boolean)))
            Dim occupied = 0.0
            For Each item In _legendItems
                Dim width = LegendItemWidth(item.Name)
                If rows.Count = 0 OrElse (occupied > 0 AndAlso occupied + width > available) Then
                    rows.Add(New List(Of (Name As String, Color As String, IsLine As Boolean)))
                    occupied = 0
                End If
                rows(rows.Count - 1).Add(item)
                occupied += width
            Next
            Return rows
        End Function

        Private Sub DrawLegend()
            If _legendItems.Count = 0 Then Return
            Dim manual = Child(Child(_legend, "layout"), "manualLayout")
            Dim fontSize = _legendText.Size
            Dim padding = fontSize * 0.8
            Dim firstBaseline = fontSize * 1.6
            Dim vertical = _legendPosition = "r" OrElse _legendPosition = "tr" OrElse _legendPosition = "l"
            If vertical Then
                Dim x = If(_legendPosition = "l", 10, _width - LegendWidth() + 2)
                Dim rowHeight = Math.Max(16, fontSize + 2)
                Dim y = If(_legendPosition = "tr", _plot.Top + 12, (_height - _legendItems.Count * rowHeight) / 2 + 12)
                If _darkBubblePreset AndAlso _legendPosition <> "tr" Then
                    rowHeight = Math.Max(rowHeight, fontSize * 1.8)
                    y = (_plot.Top + _height - 10 - (_legendItems.Count - 1) * rowHeight) / 2 + 4
                End If
                Dim position = ReadManualAnnotationPosition(manual, x - padding, y - firstBaseline)
                If position.X.HasValue Then x = position.X.Value + padding
                If position.Y.HasValue Then y = position.Y.Value + firstBaseline
                DrawLegendBox(manual, x - padding, y - firstBaseline, LegendWidth(), rowHeight * _legendItems.Count + padding)
                Dim lineKeyWidth = If(position.X.HasValue OrElse position.Y.HasValue, fontSize * 2, 9)
                For Each item In _legendItems
                    DrawLegendItem(item, x, y, lineKeyWidth)
                    y += rowHeight
                Next
                Return
            End If
            Dim rows = LegendRows()
            Dim rowY = If(_legendPosition = "t", _plot.Top - rows.Count * LegendRowHeight + 10, _height - rows.Count * LegendRowHeight - 6)
            Dim manualY = ReadManualAnnotationPosition(manual, 0, rowY - firstBaseline).Y
            If manualY.HasValue Then rowY = manualY.Value + firstBaseline
            Dim boxWidth = rows.Max(Function(row) row.Sum(Function(item) LegendItemWidth(item.Name))) + padding * 2
            Dim boxX = ReadManualAnnotationPosition(manual, (_width - boxWidth) / 2, 0).X
            DrawLegendBox(manual, boxX.GetValueOrDefault((_width - boxWidth) / 2), rowY - firstBaseline, boxWidth, rows.Count * LegendRowHeight + padding)
            For Each row In rows
                Dim rowX = Math.Max(5, (_width - row.Sum(Function(item) LegendItemWidth(item.Name))) / 2)
                Dim manualX = ReadManualAnnotationPosition(manual, rowX - padding, 0).X
                If manualX.HasValue Then rowX = manualX.Value + padding
                For Each item In row
                    DrawLegendItem(item, rowX, rowY)
                    rowX += LegendItemWidth(item.Name)
                Next
                rowY += LegendRowHeight
            Next
        End Sub

        Private Sub DrawLegendBox(manual As XElement, x As Double, y As Double, width As Double, height As Double)
            Dim style = Child(_legend, "spPr")
            If style Is Nothing Then Return
            Dim fill = Paint(style, "none")
            Dim lineStyle = style.Element(Art + "ln")
            Dim stroke = Paint(lineStyle, "none")
            If fill = "none" AndAlso stroke = "none" Then Return
            width = LegendBoxLength(manual, "w", _width, x, width)
            height = LegendBoxLength(manual, "h", _height, y, height)
            Rect(x, y, width, height, fill, stroke, ReadStrokeWidth(lineStyle))
        End Sub

        Private Shared Function LegendBoxLength(manual As XElement, coordinate As String, chartSize As Double, start As Double, fallback As Double) As Double
            Dim fraction = Number(Value(manual, coordinate))
            If Not fraction.HasValue OrElse fraction.Value <= 0 OrElse fraction.Value > 1 Then Return fallback
            Dim length = fraction.Value * chartSize
            If Value(manual, coordinate & "Mode") = "edge" Then length -= ManualLayoutOriginInset + start
            Return If(length > 0, length, fallback)
        End Function

        Private Sub DrawLegendItem(item As (Name As String, Color As String, IsLine As Boolean), x As Double, y As Double, Optional lineWidth As Double = 9)
            If item.IsLine Then
                Line(x, y - 4, x + lineWidth, y - 4, item.Color, 2)
            ElseIf _darkBubblePreset AndAlso item.Color.StartsWith("#", StringComparison.Ordinal) Then
                Start("circle", "cx", N(x + 4), "cy", N(y - 4), "r", "4", "fill", ShadedBubblePaint(item.Color))
                _writer.WriteEndElement()
            Else
                Rect(x, y - 8, 8, 8, item.Color)
            End If
            StyledLabel(x + If(item.IsLine, lineWidth + 3, 12), y, item.Name, "start", _legendText)
        End Sub

        Private Function LegendItemWidth(name As String) As Double
            Return 24 + Measure(name, _legendText)
        End Function

        Private Function Category(index As Integer, Optional level As Integer = 0) As String
            If _dateScale IsNot Nothing AndAlso level = 0 Then
                Return If(_dateScale.HasDate(index), FormatNumber(_dateScale.Serial(index), DateAxisFormat()), String.Empty)
            End If
            If level < _chart.Categories.Length AndAlso index < _chart.Categories(level).Length Then
                Return If(_chart.Categories(level)(index), String.Empty)
            End If
            Return If(level = 0, (index + 1).ToString(CultureInfo.InvariantCulture), String.Empty)
        End Function

        Private Function SeriesColor(group As Group, series As SeriesData, index As Integer) As String
            Dim style = Child(series.Xml, "spPr")
            If UsesLineColor(group, series) Then style = style?.Element(Art + "ln")
            Return If(group.IsSpatial, _chart.Fill(style, PresetAccent(index)), Paint(style, PresetAccent(index)))
        End Function

        Private Shared Function UsesLineColor(group As Group, series As SeriesData) As Boolean
            Return group.Kind = "lineChart" OrElse (group.Kind = "radarChart" AndAlso Value(group.Xml, "radarStyle") <> "filled") OrElse
                   (group.Kind = "scatterChart" AndAlso ScatterLines(group) AndAlso
                   Child(series.Xml, "spPr")?.Element(Art + "ln")?.Element(Art + "noFill") Is Nothing)
        End Function

        Private Function PointColor(series As SeriesData, index As Integer, fallback As String) As String
            Dim point As XElement = Nothing
            series.PointStyles.TryGetValue(index, point)
            Dim style = Child(point, "spPr")
            Return If(_chart.PrimaryGroup.IsSpatial, _chart.Fill(style, fallback), Paint(style, fallback))
        End Function

        Private Function TextColor(element As XElement, fallback As String) As String
            Return _chart.Fill(Child(element, "txPr")?.Descendants(Art + "defRPr").FirstOrDefault(), fallback)
        End Function

        Private Shared Function TextSize(element As XElement, fallback As Double) As Double
            Dim font = Child(element, "txPr")?.Descendants(Art + "defRPr").FirstOrDefault()
            Dim size = Number(CStr(font?.Attribute("sz")))
            Return If(size.HasValue AndAlso size.Value > 0, size.GetValueOrDefault() / 75.0, fallback)
        End Function

        Private Function FormatNumber(value As Double, format As String) As String
            If String.IsNullOrEmpty(format) OrElse String.Equals(format, "General", StringComparison.OrdinalIgnoreCase) Then Return value.ToString("G8", CultureInfo.InvariantCulture)
            Dim parsed As NumberFormat = Nothing
            If Not _numberFormats.TryGetValue(format, parsed) Then
                parsed = New NumberFormat(format)
                _numberFormats.Add(format, parsed)
            End If
            Try
                Return parsed.Format(value, CultureInfo.InvariantCulture, _date1904)
            Catch ex As OverflowException When value = 0
                ' ExcelNumberFormat cannot determine the exponent of zero in scientific formats.
                Return value.ToString(format, CultureInfo.InvariantCulture)
            End Try
        End Function

        Private Shared Function Measure(value As String, size As Double) As Double
            If String.IsNullOrEmpty(value) Then Return 0
            Dim width = 0.0
            For Each character In value
                Select Case character
                    Case " "c, "."c, ","c, ":"c, "'"c, "i"c, "l"c, "I"c
                        width += 0.26
                    Case "M"c, "W"c, "m"c, "w"c, "%"c
                        width += 0.79
                    Case Else
                        width += If(Char.IsUpper(character), 0.63, 0.51)
                End Select
            Next
            Return width * size
        End Function

        Private Shared Function WrapText(value As String, width As Double, fontSize As Double) As String
            If String.IsNullOrEmpty(value) Then Return String.Empty
            Dim lines As New List(Of String)
            For Each paragraph In value.Split(ChrW(10))
                Dim current As String = Nothing
                For Each word In paragraph.Split(" "c)
                    Dim candidate = If(current Is Nothing, word, current & " " & word)
                    If current IsNot Nothing AndAlso Measure(candidate, fontSize) > width Then
                        lines.Add(current)
                        current = word
                    Else
                        current = candidate
                    End If
                Next
                lines.Add(current)
            Next
            Return String.Join(vbLf, lines)
        End Function

        Private Shared Function CategoryLabelAngle(axis As XElement, labelWidth As Double, slot As Double) As Double
            Dim explicitAngle = Number(CStr(Child(axis, "txPr")?.Element(Art + "bodyPr")?.Attribute("rot")))
            If explicitAngle.HasValue Then Return explicitAngle.Value / 60000
            If labelWidth <= slot - 4 Then Return 0
            Return -45
        End Function

        Private Shared Function AxisLabelsAtFarSide(axis As XElement) As Boolean
            Dim labelPosition = Value(axis, "tickLblPos", "nextTo")
            Dim side = Value(axis, "axPos")
            Return labelPosition = "high" OrElse (labelPosition = "nextTo" AndAlso (side = "r" OrElse side = "t"))
        End Function

        Private Shared Function AxisFormat(axis As XElement, scale As AxisScale) As String
            Dim format = CStr(Child(axis, "numFmt")?.Attribute("formatCode"))
            Return If(scale.Percent AndAlso (String.IsNullOrEmpty(format) OrElse format = "General"), "0%", format)
        End Function

        Private Shared Function AxisDisplayUnit(axis As XElement) As Double
            Dim units = Child(axis, "dispUnits")
            Select Case Value(units, "builtInUnit")
                Case "hundreds" : Return 1.0E2
                Case "thousands" : Return 1.0E3
                Case "tenThousands" : Return 1.0E4
                Case "hundredThousands" : Return 1.0E5
                Case "millions" : Return 1.0E6
                Case "tenMillions" : Return 1.0E7
                Case "hundredMillions" : Return 1.0E8
                Case "billions" : Return 1.0E9
                Case "trillions" : Return 1.0E12
            End Select
            Dim custom = Number(Value(units, "custUnit")).GetValueOrDefault()
            Return If(custom > 0, custom, 1)
        End Function

        Private Shared Function N(number As Double) As String
            Return number.ToString("0.###", CultureInfo.InvariantCulture)
        End Function

        Private Sub Start(element As String, ParamArray attributes As String())
            _writer.WriteStartElement(element, SvgNamespace)
            For index = 0 To attributes.Length - 1 Step 2
                _writer.WriteAttributeString(attributes(index), attributes(index + 1))
            Next
        End Sub

        Private Sub Rect(x As Double, y As Double, w As Double, h As Double, fill As String,
                         Optional stroke As String = "none", Optional strokeWidth As Double = 0)
            Start("rect", "x", N(x), "y", N(y), "width", N(w), "height", N(h), "fill", fill, "stroke", stroke, "stroke-width", N(strokeWidth))
            _writer.WriteEndElement()
        End Sub

        Private Sub Line(x1 As Double, y1 As Double, x2 As Double, y2 As Double, color As String, width As Double,
                         Optional dash As String = Nothing, Optional cap As String = Nothing)
            Start("line", "x1", N(x1), "y1", N(y1), "x2", N(x2), "y2", N(y2), "stroke", color, "stroke-width", N(width))
            If dash IsNot Nothing Then _writer.WriteAttributeString("stroke-dasharray", dash)
            If cap IsNot Nothing Then _writer.WriteAttributeString("stroke-linecap", cap)
            _writer.WriteEndElement()
        End Sub

        Private Sub Path(data As String, fill As String, Optional stroke As String = "none", Optional width As Double = 0,
                         Optional dash As String = Nothing, Optional cap As String = Nothing)
            Start("path", "d", data, "fill", fill, "stroke", stroke, "stroke-width", N(width))
            If dash IsNot Nothing Then _writer.WriteAttributeString("stroke-dasharray", dash)
            If cap IsNot Nothing Then _writer.WriteAttributeString("stroke-linecap", cap)
            _writer.WriteEndElement()
        End Sub

        Private Sub Label(x As Double, y As Double, text As String, align As String, size As Double, color As String, Optional angle As Double = 0,
                          Optional bold As Boolean = False, Optional italic As Boolean = False, Optional typeface As String = Nothing)
            If String.IsNullOrEmpty(text) Then Return
            Start("text", "x", N(x), "y", N(y), "text-anchor", align, "font-size", N(size), "fill", color)
            If bold Then _writer.WriteAttributeString("font-weight", "bold")
            If italic Then _writer.WriteAttributeString("font-style", "italic")
            If typeface IsNot Nothing Then _writer.WriteAttributeString("font-family", typeface & ", " & _font & ", Arial, sans-serif")
            If angle <> 0 Then _writer.WriteAttributeString("transform", $"rotate({N(angle)} {N(x)} {N(y)})")
            Dim lines = text.Split(ChrW(10))
            If lines.Length = 1 Then
                _writer.WriteString(lines(0))
            Else
                For index = 0 To lines.Length - 1
                    Start("tspan", "x", N(x), "dy", If(index = 0, "0", N(size * 1.16)))
                    _writer.WriteString(lines(index))
                    _writer.WriteEndElement()
                Next
            End If
            _writer.WriteEndElement()
        End Sub

        Private Structure Bounds
            Friend ReadOnly Left As Double
            Friend ReadOnly Top As Double
            Friend ReadOnly Width As Double
            Friend ReadOnly Height As Double

            Friend Sub New(left As Double, top As Double, width As Double, height As Double)
                Me.Left = left
                Me.Top = top
                Me.Width = width
                Me.Height = height
            End Sub

            Friend ReadOnly Property Right As Double
                Get
                    Return Left + Width
                End Get
            End Property

            Friend ReadOnly Property Bottom As Double
                Get
                    Return Top + Height
                End Get
            End Property
        End Structure
    End Class

End Namespace
