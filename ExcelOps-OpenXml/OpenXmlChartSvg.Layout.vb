Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps
    Friend NotInheritable Partial Class OpenXmlChartSvg
        ' Excel's saved edge fractions include the four-point chart layout inset.
        Private Const ManualLayoutOriginInset As Double = 16.0 / 3.0

        Private Function GetManualPlotBounds(outer As Bounds, inner As Bounds) As Bounds?
            Dim manual = Child(Child(_chart.Plot, "layout"), "manualLayout")
            If manual Is Nothing Then Return Nothing
            Dim x = Number(Value(manual, "x"))
            Dim y = Number(Value(manual, "y"))
            Dim width = Number(Value(manual, "w"))
            Dim height = Number(Value(manual, "h"))
            If Not (x.HasValue OrElse y.HasValue OrElse width.HasValue OrElse height.HasValue) Then Return Nothing
            Dim xIsEdge = Value(manual, "xMode") = "edge"
            Dim yIsEdge = Value(manual, "yMode") = "edge"
            If Not IsLayoutFraction(x, If(xIsEdge, 0, -1)) OrElse Not IsLayoutFraction(y, If(yIsEdge, 0, -1)) OrElse
               Not IsLayoutFraction(width, 0) OrElse Not IsLayoutFraction(height, 0) Then Return Nothing

            Dim targetOuter = Value(manual, "layoutTarget", "outer") <> "inner"
            Dim target = If(targetOuter, outer, inner)
            Dim horizontal = ResolvePlotInterval(x, width, xIsEdge, Value(manual, "wMode") = "edge",
                                                 target.Left, target.Width, outer.Left + outer.Width / 2, _width)
            Dim vertical = ResolvePlotInterval(y, height, yIsEdge, Value(manual, "hMode") = "edge",
                                               target.Top, target.Height, outer.Top + outer.Height / 2, _height)
            Dim left = horizontal.Position
            Dim top = vertical.Position
            Dim right = left + horizontal.Length
            Dim bottom = top + vertical.Length
            If targetOuter Then
                ' Include outside labels and their gap inside the saved outer rectangle.
                Dim labelGap = AxisFontSize * 0.6
                left += OuterLabelInset(inner.Left - outer.Left, labelGap)
                right -= OuterLabelInset(outer.Right - inner.Right, labelGap)
                bottom -= OuterLabelInset(outer.Bottom - inner.Bottom, labelGap)
                top += If(inner.Left > outer.Left OrElse inner.Right < outer.Right, Math.Max(0, inner.Top - outer.Top) + labelGap,
                          OuterLabelInset(inner.Top - outer.Top, labelGap))
            End If
            left = Math.Max(0, left)
            top = Math.Max(0, top)
            right = Math.Min(_width, right)
            bottom = Math.Min(_height, bottom)
            If right <= left OrElse bottom <= top Then Return Nothing
            Dim plot As New Bounds(left, top, right - left, bottom - top)
            If _chart.Groups(0).Kind = "barChart" AndAlso _chart.Groups(0).Horizontal Then Return FitManualBarPlotLabels(plot)
            Return plot
        End Function

        Private Function FitManualBarPlotLabels(plot As Bounds) As Bounds
            Dim minimumShift = -plot.Left
            Dim maximumShift = _width - plot.Right
            For Each band In _cartesianBands.GroupBy(Function(item) _chart.Axis(item.Group, "valAx"))
                Dim axis = band.Key
                If Enabled(axis, "delete") OrElse Value(axis, "tickLblPos") = "none" Then Continue For
                Dim scale As New AxisScale(axis, band.ToArray(), plot.Width, HorizontalValueTickSpacing, AutoValueAxisFit.Category, True)
                Dim style = ReadAxisTextStyle(axis)
                Dim format = AxisFormat(axis, scale)
                Dim displayUnit = AxisDisplayUnit(axis)
                For Each tick In scale.Ticks()
                    Dim center = plot.Left + plot.Width * scale.Ratio(tick)
                    Dim halfWidth = Measure(FormatNumber(tick / displayUnit, format), style) / 2
                    minimumShift = Math.Max(minimumShift, PlotSideInset + halfWidth - center)
                    maximumShift = Math.Min(maximumShift, _width - PlotSideInset - halfWidth - center)
                Next
            Next
            ' Keep the saved plot width whenever a shift can make all labels fit.
            If minimumShift > maximumShift Then Return plot
            Dim shift = Math.Max(minimumShift, Math.Min(0, maximumShift))
            Return New Bounds(plot.Left + shift, plot.Top, plot.Width, plot.Height)
        End Function

        Private Function ReadManualAnnotationPosition(layout As XElement, defaultLeft As Double, defaultTop As Double) As (X As Double?, Y As Double?)
            Return (ResolveAnnotationPosition(layout, "x", defaultLeft, _width), ResolveAnnotationPosition(layout, "y", defaultTop, _height))
        End Function

        Private Shared Function ResolveAnnotationPosition(layout As XElement, coordinate As String, automatic As Double, chartSize As Double) As Double?
            Dim offset = Number(Value(layout, coordinate))
            Dim edge = Value(layout, coordinate & "Mode") = "edge"
            If Not offset.HasValue OrElse Not IsLayoutFraction(offset, If(edge, 0, -1)) Then Return Nothing
            Return offset.Value * chartSize + If(edge, -ManualLayoutOriginInset, automatic)
        End Function

        Private Function AxisTitleClearance(axis As XElement, horizontal As Boolean) As Double
            Dim title = Child(axis, "title")
            If title Is Nothing OrElse Enabled(title, "overlay") Then Return 0
            Dim style = ReadAxisTitleTextStyle(title)
            Dim text = ReadText(title, _chart.ReadReference)
            If String.IsNullOrEmpty(text) Then Return 0
            Dim thickness = style.Size * (1.4 + (text.Split(ChrW(10)).Length - 1) * 1.16)
            If horizontal Then Return thickness + 7

            Dim layout = Child(Child(title, "layout"), "manualLayout")
            Dim far = AxisLabelsAtFarSide(axis)
            Dim edgeInset = 0.0
            If Value(layout, "xMode") = "edge" Then
                Dim position = ResolveAnnotationPosition(layout, "x", 0, _width)
                If position.HasValue Then
                    Dim distance = If(far, _width - position.Value - thickness, position.Value)
                    If distance >= 0 AndAlso distance <= _width * 0.1 Then edgeInset = Math.Max(0, distance - PlotSideInset)
                End If
            End If
            Return thickness + 6 + edgeInset
        End Function

        Private Sub DrawAxisTitle(axis As XElement, horizontal As Boolean, far As Boolean)
            Dim title = Child(axis, "title")
            If title Is Nothing Then Return
            Dim text = ReadText(title, _chart.ReadReference)
            If String.IsNullOrEmpty(text) Then Return
            Dim style = ReadAxisTitleTextStyle(title)
            Dim labelSpace = If(Value(axis, "tickLblPos") = "none", 0, ReadAxisTextStyle(axis).Size + 5) + TickLabelClearance(axis)
            Dim centerX = If(horizontal, _plot.Left + _plot.Width / 2, If(far, _width - PlotSideInset, PlotSideInset + style.Size * 1.5))
            Dim centerY = If(horizontal,
                             If(far, _plot.Top - labelSpace - 6, _plot.Bottom + labelSpace + style.Size * 1.4 + 4),
                             _plot.Top + _plot.Height / 2)
            Dim textWidth = text.Split(ChrW(10)).Max(Function(line) Measure(line, style))
            Dim padding = style.Size * 0.65
            Dim manual = Child(Child(title, "layout"), "manualLayout")
            Dim body = If(Child(Child(title, "tx"), "rich")?.Element(Art + "bodyPr"), Child(title, "txPr")?.Element(Art + "bodyPr"))
            Dim angle = Number(CStr(body?.Attribute("rot"))).GetValueOrDefault(If(horizontal, 0, -5400000)) / 60000
            Dim rotated = Math.Abs(angle) = 90
            Dim position = ReadManualAnnotationPosition(manual,
                centerX - If(rotated, style.Size * 1.4, textWidth / 2 + padding),
                centerY - If(rotated, textWidth / 2 + padding, style.Size * 1.3))
            Dim x = If(position.X.HasValue, position.X.GetValueOrDefault() + If(rotated, style.Size * 1.4, padding), centerX)
            Dim y = If(position.Y.HasValue, position.Y.GetValueOrDefault() + If(rotated, padding, style.Size * 1.3), centerY)
            Dim align = "middle"
            If rotated AndAlso position.Y.HasValue Then
                align = If(angle < 0, "end", "start")
            ElseIf Not rotated AndAlso position.X.HasValue Then
                align = "start"
            End If
            StyledLabel(x, y, text, align, style, angle)
        End Sub

        Private Function ReadTitleStyle(title As XElement) As (Size As Double, Color As String, Bold As Boolean, Italic As Boolean, Typeface As String, ExcelDefault As Boolean)
            Dim compatibility = _chart.ChartSpace.Elements(XName.Get("AlternateContent", "http://schemas.openxmlformats.org/markup-compatibility/2006"))
            Dim defaultPreset = _chart.ChartSpace.Elements(ChartNamespace + "style").Concat(compatibility.Descendants(ChartNamespace + "style")).
                Any(Function(style) CStr(style.Attribute("val")) = "2")
            Dim rich = Child(Child(title, "tx"), "rich")
            Dim paragraph = rich?.Element(Art + "p")
            Dim properties = {paragraph?.Element(Art + "r")?.Element(Art + "rPr"),
                              paragraph?.Element(Art + "pPr")?.Element(Art + "defRPr"),
                              Child(title, "txPr")?.Descendants(Art + "defRPr").FirstOrDefault()}.
                Where(Function(item) item IsNot Nothing).ToArray()
            Dim size = properties.Select(Function(item) Number(CStr(item.Attribute("sz")))).FirstOrDefault(Function(value) value.HasValue AndAlso value.Value > 0)
            Dim color = properties.Select(Function(item) _chart.Fill(item, Nothing)).FirstOrDefault(Function(value) value IsNot Nothing)
            Dim bold = properties.Select(Function(item) CStr(item.Attribute("b"))).FirstOrDefault(Function(value) value IsNot Nothing)
            Dim italic = properties.Select(Function(item) CStr(item.Attribute("i"))).FirstOrDefault(Function(value) value IsNot Nothing)
            Dim family = properties.Select(Function(item) CStr(item.Element(Art + "latin")?.Attribute("typeface"))).
                FirstOrDefault(Function(value) Not String.IsNullOrWhiteSpace(value) AndAlso Not value.StartsWith("+", StringComparison.Ordinal))
            Return (If(size, 1800) / 75.0, If(color, If(_darkBubblePreset, "#FFFFFF", If(defaultPreset, _chart.Palette(1), "#595959"))),
                    If(bold Is Nothing, defaultPreset OrElse _darkBubblePreset, bold = "1" OrElse bold = "true"),
                    italic = "1" OrElse italic = "true", family, defaultPreset)
        End Function

        Private Sub DrawTitle()
            If String.IsNullOrEmpty(_titleText) Then Return
            Dim title = Child(_chart.Chart, "title")
            Dim size = _titleStyle.Size
            Dim baseline = If(_titleStyle.ExcelDefault, 10, 4) + size
            Dim manual = Child(Child(title, "layout"), "manualLayout")
            Dim padding = size * 0.55
            Dim textWidth = _titleText.Split(ChrW(10)).Max(Function(line) Measure(line, size))
            Dim position = ReadManualAnnotationPosition(manual, (_width - textWidth) / 2 - padding, baseline - size * 1.37)
            Dim x = If(position.X.HasValue, position.X.GetValueOrDefault() + padding, _width / 2)
            Dim y = If(position.Y.HasValue, position.Y.GetValueOrDefault() + size * 1.37, baseline)
            Label(x, y, _titleText, If(position.X.HasValue, "start", "middle"), size, _titleStyle.Color,
                  bold:=_titleStyle.Bold, italic:=_titleStyle.Italic, typeface:=_titleStyle.Typeface)
        End Sub

        Private Shared Function IsLayoutFraction(fraction As Double?, minimum As Double) As Boolean
            Return Not fraction.HasValue OrElse (fraction.Value >= minimum AndAlso fraction.Value <= 1)
        End Function

        Private Shared Function OuterLabelInset(reserve As Double, gap As Double) As Double
            Return If(reserve > 0, reserve + gap, 0)
        End Function

        Private Shared Function ResolvePlotInterval(offset As Double?, extent As Double?, positionIsEdge As Boolean, extentIsEdge As Boolean,
                                                    defaultPosition As Double, defaultLength As Double, defaultCenter As Double,
                                                    chartLength As Double) As (Position As Double, Length As Double)
            Dim length = defaultLength
            Dim position = defaultPosition
            If extent.HasValue AndAlso Not extentIsEdge Then
                length = extent.Value * chartLength
                position = defaultCenter - length / 2
            End If
            If offset.HasValue Then
                Dim distance = offset.Value * chartLength
                position = If(positionIsEdge, distance - ManualLayoutOriginInset, position + distance)
            End If
            If extent.HasValue AndAlso extentIsEdge Then
                length = extent.Value * chartLength - ManualLayoutOriginInset - position
            End If
            Return (position, length)
        End Function
    End Class
End Namespace
