Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps
    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private ReadOnly _gradients As New Dictionary(Of XElement, String)
        Private ReadOnly _gradientDefinitions As New List(Of (Id As String, X1 As Double, Y1 As Double, X2 As Double, Y2 As Double,
                                                               Stops As (Offset As Double, Color As String, Opacity As Double)()))

        Private Function Paint(shape As XElement, fallback As String) As String
            Dim gradient = shape?.Element(Art + "gradFill")
            Dim linear = gradient?.Element(Art + "lin")
            If linear Is Nothing Then Return _chart.Fill(shape, fallback)

            Dim id As String = Nothing
            If _gradients.TryGetValue(gradient, id) Then Return "url(#" & id & ")"

            Dim list = gradient.Element(Art + "gsLst")
            If list Is Nothing Then Return _chart.Fill(shape, fallback)
            Dim stopFallback = If(fallback.StartsWith("#", StringComparison.Ordinal), fallback, _chart.Palette(4))
            Dim stops = list.Elements(Art + "gs").
                Select(Function(item)
                           Dim color = item.Elements().FirstOrDefault()
                           Dim position = Number(CStr(item.Attribute("pos"))).GetValueOrDefault() / 100000
                           Dim opacity = Number(CStr(color?.Element(Art + "alpha")?.Attribute("val"))).GetValueOrDefault(100000) / 100000
                           Return (Offset:=Math.Max(0, Math.Min(1, position)), Color:=_chart.ResolveColor(color, stopFallback), Opacity:=Math.Max(0, Math.Min(1, opacity)))
                       End Function).OrderBy(Function(item) item.Offset).ToArray()
            If stops.Length = 0 Then Return _chart.Fill(shape, fallback)
            If stops.Length = 1 Then Return stops(0).Color
            Dim radians = Number(CStr(linear.Attribute("ang"))).GetValueOrDefault() / 60000 * Math.PI / 180
            Dim dx = Math.Cos(radians)
            Dim dy = Math.Sin(radians)
            Dim reach = 0.5 / Math.Max(Math.Abs(dx), Math.Abs(dy))
            id = "chart-gradient-" & (_gradientDefinitions.Count + 1).ToString(Globalization.CultureInfo.InvariantCulture)
            _gradients.Add(gradient, id)
            _gradientDefinitions.Add((id, 0.5 - dx * reach, 0.5 - dy * reach, 0.5 + dx * reach, 0.5 + dy * reach, stops))
            Return "url(#" & id & ")"
        End Function

        Private Sub DrawGradientDefinitions()
            If _gradientDefinitions.Count = 0 Then Return
            Start("defs")
            For Each gradient In _gradientDefinitions
                Start("linearGradient", "id", gradient.Id, "x1", N(gradient.X1), "y1", N(gradient.Y1), "x2", N(gradient.X2), "y2", N(gradient.Y2))
                For Each entry In gradient.Stops
                    Start("stop", "offset", N(entry.Offset), "stop-color", entry.Color, "stop-opacity", N(entry.Opacity))
                    _writer.WriteEndElement()
                Next
                _writer.WriteEndElement()
            Next
            _writer.WriteEndElement()
        End Sub
    End Class
End Namespace
