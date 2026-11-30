Imports System.Globalization
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps
    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private ReadOnly _gradients As New Dictionary(Of XElement, String)
        Private ReadOnly _gradientDefinitions As New List(Of GradientDefinition)
        Private ReadOnly _bubbleGradients As New Dictionary(Of String, String)(StringComparer.Ordinal)
        Private ReadOnly _presetBarGradients As New Dictionary(Of (Color As String, Horizontal As Boolean), String)
        Private _hasBubbleShadow As Boolean

        Private Function Paint(shape As XElement, fallback As String) As String
            Dim pattern = shape?.Element(Art + "pattFill")
            If pattern IsNot Nothing Then Return PatternPaint(pattern, fallback)
            Dim gradient = shape?.Element(Art + "gradFill")
            Dim linear = gradient?.Element(Art + "lin")
            Dim path = gradient?.Element(Art + "path")
            If linear Is Nothing AndAlso path Is Nothing Then Return _chart.Fill(shape, fallback)

            Dim id As String = Nothing
            If _gradients.TryGetValue(gradient, id) Then Return "url(#" & id & ")"
            Dim list = gradient.Element(Art + "gsLst")
            If list Is Nothing Then Return _chart.Fill(shape, fallback)

            Dim stopFallback = If(fallback.StartsWith("#", StringComparison.Ordinal), fallback, _chart.Palette(4))
            Dim stops = list.Elements(Art + "gs").Select(Function(item) ReadGradientStop(item, stopFallback)).
                OrderBy(Function(item) item.Offset).ToArray()
            If stops.Length = 0 Then Return _chart.Fill(shape, fallback)
            If stops.Length = 1 AndAlso stops(0).Opacity = 1 Then Return stops(0).Color

            id = "chart-gradient-" & (_gradientDefinitions.Count + 1).ToString(CultureInfo.InvariantCulture)
            _gradients.Add(gradient, id)
            Dim definition As New GradientDefinition With {.Id = id, .Stops = stops}
            If linear IsNot Nothing Then
                Dim radians = Number(CStr(linear.Attribute("ang"))).GetValueOrDefault() / 60000 * Math.PI / 180
                Dim dx = Math.Cos(radians)
                Dim dy = Math.Sin(radians)
                Dim reach = 0.5 / Math.Max(Math.Abs(dx), Math.Abs(dy))
                definition.Start = (0.5 - dx * reach, 0.5 - dy * reach)
                definition.Finish = (0.5 + dx * reach, 0.5 + dy * reach)
                definition.InterpolateSrgb = True
            Else
                definition.FocalArea = GradientFocalArea(path.Element(Art + "fillToRect"))
                definition.Stops = SamplePathGradient(stops)
                definition.Rectangular = CStr(path.Attribute("path")) = "rect"
            End If
            _gradientDefinitions.Add(definition)
            Return "url(#" & id & ")"
        End Function

        Private Function ReadGradientStop(item As XElement, fallback As String) As GradientStop
            Dim color = item.Elements().FirstOrDefault()
            Dim position = GradientFraction(item.Attribute("pos"), 0)
            Dim opacity = GradientFraction(color?.Element(Art + "alpha")?.Attribute("val"), 1)
            Return New GradientStop(position, _chart.ResolveColor(color, fallback), opacity)
        End Function

        Private Shared Function GradientFocalArea(rectangle As XElement) As Bounds
            Dim left = GradientFraction(rectangle?.Attribute("l"), 0)
            Dim top = GradientFraction(rectangle?.Attribute("t"), 0)
            Dim right = Math.Max(left, 1 - GradientFraction(rectangle?.Attribute("r"), 0))
            Dim bottom = Math.Max(top, 1 - GradientFraction(rectangle?.Attribute("b"), 0))
            Return New Bounds(left, top, right - left, bottom - top)
        End Function

        Private Shared Function GradientFraction(attribute As XAttribute, fallback As Double) As Double
            Dim value = Number(CStr(attribute))
            If Not value.HasValue Then Return fallback
            Return Math.Max(0, Math.Min(1, value.Value / 100000))
        End Function

        Private Shared Function SamplePathGradient(stops As GradientStop()) As GradientStop()
            ' Office path gradients ease between adjacent stops in linear RGB.
            Const samplesPerInterval As Integer = 12
            Dim samples As New List(Of GradientStop) From {stops(0)}
            For index = 1 To stops.Length - 1
                Dim first = stops(index - 1)
                Dim last = stops(index)
                If last.Offset > first.Offset Then
                    For stepIndex = 1 To samplesPerInterval - 1
                        Dim t = stepIndex / CDbl(samplesPerInterval)
                        Dim weight = t * t * (3 - 2 * t)
                        Dim color = BlendLinearColors(first.Color, last.Color, weight)
                        samples.Add(New GradientStop(first.Offset + (last.Offset - first.Offset) * t, color,
                                                     first.Opacity + (last.Opacity - first.Opacity) * weight))
                    Next
                End If
                samples.Add(last)
            Next
            Return samples.ToArray()
        End Function

        Private Shared Function BlendLinearColors(first As String, last As String, weight As Double) As String
            Dim startColor = Integer.Parse(first.Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture)
            Dim endColor = Integer.Parse(last.Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture)
            Dim rgb = 0
            For shift = 0 To 16 Step 8
                Dim startChannel = ToLinearColor((startColor >> shift) And 255)
                Dim endChannel = ToLinearColor((endColor >> shift) And 255)
                Dim linear = startChannel + (endChannel - startChannel) * weight
                Dim srgb = If(linear <= 0.0031308, linear * 12.92, 1.055 * linear ^ (1 / 2.4) - 0.055)
                rgb = rgb Or (CInt(Math.Round(srgb * 255)) << shift)
            Next
            Return "#" & rgb.ToString("X6", CultureInfo.InvariantCulture)
        End Function

        Private Shared Function ToLinearColor(channel As Integer) As Double
            Dim srgb = channel / 255.0
            Return If(srgb <= 0.04045, srgb / 12.92, ((srgb + 0.055) / 1.055) ^ 2.4)
        End Function

        Private Sub DrawGradientDefinitions()
            If _gradientDefinitions.Count = 0 AndAlso Not _hasBubbleShadow Then Return
            Start("defs")
            For Each gradient In _gradientDefinitions
                If Not gradient.FocalArea.HasValue Then
                    DrawLinearGradient(gradient.Id, gradient.Start, gradient.Finish, gradient.Stops, "objectBoundingBox", gradient.InterpolateSrgb)
                ElseIf gradient.Rectangular Then
                    DrawRectangularGradient(gradient, gradient.FocalArea.Value)
                Else
                    DrawCircularGradient(gradient, gradient.FocalArea.Value)
                End If
            Next
            If _hasBubbleShadow Then
                Start("radialGradient", "id", "chart-bubble-shadow")
                DrawGradientStops({New GradientStop(0.78, "#000000", 0.52),
                                   New GradientStop(0.93, "#000000", 0.32),
                                   New GradientStop(1, "#000000", 0)})
                _writer.WriteEndElement()
            End If
            _writer.WriteEndElement()
        End Sub

        Private Function BubbleShadow() As String
            _hasBubbleShadow = True
            Return "url(#chart-bubble-shadow)"
        End Function

        Private Function ShadedBubblePaint(color As String) As String
            Dim paint As String = Nothing
            If _bubbleGradients.TryGetValue(color, paint) Then Return paint
            Dim id = "chart-bubble-" & (_bubbleGradients.Count + 1).ToString(CultureInfo.InvariantCulture)
            Dim body = BlendSrgb(color, "#808080", -0.14)
            _gradientDefinitions.Add(New GradientDefinition With {
                .Id = id, .Start = (0.5, 0), .Finish = (0.5, 1), .InterpolateSrgb = True,
                .Stops = {New GradientStop(0, OpenXmlExcelDataOperations.ApplyChartTint(body, 0.54), 1),
                          New GradientStop(0.029, OpenXmlExcelDataOperations.ApplyChartTint(body, 0.34), 1),
                          New GradientStop(0.078, OpenXmlExcelDataOperations.ApplyChartTint(body, 0.1), 1),
                          New GradientStop(0.54, OpenXmlExcelDataOperations.ApplyChartTint(body, -0.08), 1),
                          New GradientStop(0.94, OpenXmlExcelDataOperations.ApplyChartTint(body, -0.21), 1),
                          New GradientStop(1, OpenXmlExcelDataOperations.ApplyChartTint(body, -0.36), 1)}
            })
            paint = "url(#" & id & ")"
            _bubbleGradients.Add(color, paint)
            Return paint
        End Function

        Private Function AddPresetBarGradient(color As String, horizontal As Boolean) As String
            Dim paint As String = Nothing
            If _presetBarGradients.TryGetValue((color, horizontal), paint) Then Return paint
            Dim id = "chart-preset-bar-" & (_presetBarGradients.Count + 1).ToString(CultureInfo.InvariantCulture)
            _gradientDefinitions.Add(New GradientDefinition With {
                .Id = id, .Start = If(horizontal, (1.0, 0.5), (0.5, 0.0)), .Finish = If(horizontal, (0.0, 0.5), (0.5, 1.0)),
                .InterpolateSrgb = True,
                .Stops = {New GradientStop(0, BlendSrgb(color, "#D9D9D9", 0.24), 1),
                          New GradientStop(0.58, color, 1),
                          New GradientStop(1, OpenXmlExcelDataOperations.ApplyChartTint(color, -0.18), 1)}
            })
            paint = "url(#" & id & ")"
            _presetBarGradients.Add((color, horizontal), paint)
            Return paint
        End Function

        Private Shared Function BlendSrgb(first As String, last As String, weight As Double) As String
            Dim startColor = Integer.Parse(first.Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture)
            Dim endColor = Integer.Parse(last.Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture)
            Dim rgb = 0
            For shift = 0 To 16 Step 8
                Dim startChannel = (startColor >> shift) And 255
                Dim endChannel = (endColor >> shift) And 255
                Dim channel = Math.Max(0, Math.Min(255, CInt(startChannel + (endChannel - startChannel) * weight)))
                rgb = rgb Or (channel << shift)
            Next
            Return "#" & rgb.ToString("X6", CultureInfo.InvariantCulture)
        End Function

        Private Sub DrawLinearGradient(id As String, beginning As (X As Double, Y As Double), ending As (X As Double, Y As Double),
                                       stops As GradientStop(), units As String, Optional interpolateSrgb As Boolean = False)
            Start("linearGradient", "id", id, "gradientUnits", units, "color-interpolation", If(interpolateSrgb, "sRGB", "linearRGB"),
                  "x1", N(beginning.X), "y1", N(beginning.Y), "x2", N(ending.X), "y2", N(ending.Y))
            DrawGradientStops(stops)
            _writer.WriteEndElement()
        End Sub

        Private Sub DrawCircularGradient(gradient As GradientDefinition, focal As Bounds)
            Dim centerX = focal.Left + focal.Width / 2
            Dim centerY = focal.Top + focal.Height / 2
            Dim farX = Math.Max(centerX, 1 - centerX)
            Dim farY = Math.Max(centerY, 1 - centerY)
            Dim radius = Math.Sqrt(farX * farX + farY * farY)
            Start("radialGradient", "id", gradient.Id, "cx", N(centerX), "cy", N(centerY), "r", N(radius), "color-interpolation", "linearRGB")
            DrawGradientStops(gradient.Stops)
            _writer.WriteEndElement()
        End Sub

        Private Sub DrawRectangularGradient(gradient As GradientDefinition, focal As Bounds)
            Dim left = N(focal.Left)
            Dim right = N(focal.Right)
            Dim top = N(focal.Top)
            Dim bottom = N(focal.Bottom)
            ' Each side blends from a focal edge to the corresponding outside edge.
            Dim sides As (Name As String, Polygon As String, Start As (X As Double, Y As Double), Finish As (X As Double, Y As Double), Visible As Boolean)() = {
                ("top", $"M0 0 H1 L{right} {top} H{left} Z", (0, focal.Top), (0, 0), focal.Top > 0),
                ("right", $"M1 0 V1 L{right} {bottom} V{top} Z", (focal.Right, 0), (1, 0), focal.Right < 1),
                ("bottom", $"M0 1 H1 L{right} {bottom} H{left} Z", (0, focal.Bottom), (0, 1), focal.Bottom < 1),
                ("left", $"M0 0 V1 L{left} {bottom} V{top} Z", (focal.Left, 0), (0, 0), focal.Left > 0)
            }
            For Each side In sides
                If side.Visible Then DrawLinearGradient(gradient.Id & "-" & side.Name, side.Start, side.Finish, gradient.Stops, "userSpaceOnUse")
            Next
            Start("pattern", "id", gradient.Id, "width", "1", "height", "1",
                  "patternUnits", "objectBoundingBox", "patternContentUnits", "objectBoundingBox")
            Dim outer = gradient.Stops(gradient.Stops.Length - 1)
            If gradient.Stops.All(Function(item) item.Opacity = 1) Then Rect(0, 0, 1, 1, outer.Color)
            For Each side In sides
                If Not side.Visible Then Continue For
                Dim paint = $"url(#{gradient.Id}-{side.Name})"
                Path(side.Polygon, paint, paint, 0.001)
            Next
            If focal.Width > 0 AndAlso focal.Height > 0 Then
                Dim first = gradient.Stops(0)
                Start("rect", "x", left, "y", top, "width", N(focal.Width), "height", N(focal.Height),
                      "fill", first.Color, "fill-opacity", N(first.Opacity))
                _writer.WriteEndElement()
            End If
            _writer.WriteEndElement()
        End Sub

        Private Sub DrawGradientStops(stops As GradientStop())
            For Each entry In stops
                Start("stop", "offset", N(entry.Offset), "stop-color", entry.Color, "stop-opacity", N(entry.Opacity))
                _writer.WriteEndElement()
            Next
        End Sub

        Private Structure GradientDefinition
            Friend Id As String
            Friend Start As (X As Double, Y As Double)
            Friend Finish As (X As Double, Y As Double)
            Friend FocalArea As Bounds?
            Friend Rectangular As Boolean
            Friend InterpolateSrgb As Boolean
            Friend Stops As GradientStop()
        End Structure

        Private Structure GradientStop
            Friend ReadOnly Offset As Double
            Friend ReadOnly Color As String
            Friend ReadOnly Opacity As Double

            Friend Sub New(offset As Double, color As String, opacity As Double)
                Me.Offset = offset
                Me.Color = color
                Me.Opacity = opacity
            End Sub
        End Structure
    End Class
End Namespace
