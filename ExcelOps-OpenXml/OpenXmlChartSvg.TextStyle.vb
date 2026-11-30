Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps

    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private Structure ChartTextStyle
            Friend Size As Double
            Friend Color As String
            Friend Typeface As String
            Friend Bold As Boolean
            Friend Italic As Boolean
        End Structure

        Private Function ReadTextStyle(element As XElement, size As Double, color As String, Optional defaultBold As Boolean = False) As ChartTextStyle
            Dim defaults = Child(_chart.ChartSpace, "txPr")?.Descendants(Art + "defRPr").FirstOrDefault()
            Dim paragraph = Child(Child(element, "tx"), "rich")?.Element(Art + "p")
            Dim properties = {paragraph?.Element(Art + "r")?.Element(Art + "rPr"),
                              paragraph?.Element(Art + "pPr")?.Element(Art + "defRPr"),
                              Child(element, "txPr")?.Descendants(Art + "defRPr").FirstOrDefault(),
                              defaults}.Where(Function(item) item IsNot Nothing).ToArray()
            Dim family = properties.Select(Function(item) CStr(item.Element(Art + "latin")?.Attribute("typeface"))).
                FirstOrDefault(Function(value) Not String.IsNullOrWhiteSpace(value))
            Select Case family
                Case "+mn-lt" : family = _font
                Case "+mj-lt" : family = If(_majorFont, _font)
            End Select
            Dim bold = properties.Select(Function(item) CStr(item.Attribute("b"))).FirstOrDefault(Function(value) value IsNot Nothing)
            Dim italic = properties.Select(Function(item) CStr(item.Attribute("i"))).FirstOrDefault(Function(value) value IsNot Nothing)
            Dim fontSize = properties.Select(Function(item) Number(CStr(item.Attribute("sz")))).FirstOrDefault(Function(value) value.GetValueOrDefault() > 0)
            Dim fontColor = properties.Select(Function(item) _chart.Fill(item, Nothing)).FirstOrDefault(Function(value) value IsNot Nothing)
            Return New ChartTextStyle With {
                .Size = If(fontSize.HasValue, fontSize.GetValueOrDefault() / 75.0, size),
                .Color = If(fontColor, color),
                .Typeface = If(String.IsNullOrWhiteSpace(family) OrElse family.StartsWith("+", StringComparison.Ordinal), Nothing, family),
                .Bold = If(bold Is Nothing, defaultBold, bold = "1" OrElse bold = "true"),
                .Italic = italic = "1" OrElse italic = "true"
            }
        End Function

        Private Function ReadAxisTextStyle(axis As XElement, Optional size As Double = AxisFontSize) As ChartTextStyle
            Return ReadTextStyle(axis, size, If(_darkBubblePreset, "#FFFFFF", If(_hasStylePreset, "#595959", _chart.Palette(1))))
        End Function

        Private Function ReadAxisTitleTextStyle(title As XElement) As ChartTextStyle
            Return ReadTextStyle(title, AxisFontSize, If(_darkBubblePreset, "#FFFFFF", _chart.Palette(1)), defaultBold:=True)
        End Function

        Private Sub StyledLabel(x As Double, y As Double, value As String, align As String, style As ChartTextStyle, Optional angle As Double = 0)
            Label(x, y, value, align, style.Size, style.Color, angle, style.Bold, style.Italic, style.Typeface)
        End Sub

        Private Shared Function Measure(value As String, style As ChartTextStyle) As Double
            If String.IsNullOrEmpty(value) Then Return 0
            Dim width = Measure(value, style.Size)
            ' Keep layout deterministic when the font is missing or differs between the SVG consumer and this process.
            Select Case If(style.Typeface, "").ToUpperInvariant()
                Case "COURIER NEW", "COURIER", "CONSOLAS", "LIBERATION MONO"
                    width = New Globalization.StringInfo(value).LengthInTextElements * style.Size * 0.6
                Case "ARIAL", "HELVETICA", "LIBERATION SANS"
                    width += value.Count(Function(character) character >= "0"c AndAlso character <= "9"c) * style.Size * 0.046
                Case "TIMES NEW ROMAN", "TIMES", "LIBERATION SERIF"
                    width -= value.Count(Function(character) character >= "0"c AndAlso character <= "9"c) * style.Size * 0.01
            End Select
            If style.Bold Then width *= 1.06
            If style.Italic Then width += style.Size * 0.08
            Return width
        End Function
    End Class

End Namespace
