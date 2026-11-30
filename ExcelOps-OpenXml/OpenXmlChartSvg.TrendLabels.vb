Imports System.Globalization
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel
Imports MathNet.Numerics.Statistics

Namespace ExcelOps
    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private ReadOnly _trendlineLabels As New List(Of (Text As String, Element As XElement))

        Private Sub QueueTrendlineLabel(trend As XElement, kind As String, fit As TrendRegression, samples As List(Of ChartSample))
            Dim showEquation = Enabled(trend, "dispEq")
            Dim showRSquared = Enabled(trend, "dispRSqr")
            If Not showEquation AndAlso Not showRSquared Then Return
            Dim element = Child(trend, "trendlineLbl")
            Dim saved = ReadText(element, _chart.ReadReference)
            If Not String.IsNullOrEmpty(saved) Then
                _trendlineLabels.Add((saved, element))
                Return
            End If
            Dim format = CStr(Child(element, "numFmt")?.Attribute("formatCode"))
            Dim lines As New List(Of String)
            If showEquation Then
                Dim equation = FormatTrendEquation(kind, fit.EquationCoefficients(), format)
                If equation IsNot Nothing Then lines.Add("y = " & equation)
            End If
            If showRSquared Then
                Dim rSquared = TrendCoefficientOfDetermination(fit, samples)
                If rSquared.HasValue Then lines.Add("R² = " & FormatTrendNumber(rSquared.Value, format))
            End If
            If lines.Count > 0 Then _trendlineLabels.Add((String.Join(vbLf, lines), element))
        End Sub

        Private Shared Function TrendCoefficientOfDetermination(fit As TrendRegression, samples As List(Of ChartSample)) As Double?
            Dim chosen = samples.Where(AddressOf fit.Uses).ToArray()
            Dim actual = chosen.Select(Function(point) point.Y).ToArray()
            Dim predicted = chosen.Select(Function(point) fit.Predict(point.X)).ToArray()
            If predicted.Any(Function(value) Double.IsNaN(value) OrElse Double.IsInfinity(value)) Then Return Nothing

            Dim ratio As Double
            If fit.ConstantIntercept.HasValue Then
                Dim reference = fit.ConstantIntercept.Value
                Dim total = actual.Sum(Function(value) (value - reference) ^ 2)
                Dim residual = actual.Select(Function(value, index) (value - predicted(index)) ^ 2).Sum()
                ratio = 1 - residual / total
            Else
                ratio = Correlation.Pearson(actual, predicted) ^ 2
            End If
            If Double.IsNaN(ratio) OrElse Double.IsInfinity(ratio) Then Return Nothing
            Return Math.Min(1, ratio)
        End Function

        Private Function FormatTrendEquation(kind As String, coefficients As Double(), format As String) As String
            If coefficients.Any(Function(value) Double.IsNaN(value) OrElse Double.IsInfinity(value)) Then Return Nothing
            Select Case kind
                Case "exp"
                    Return FormatTrendNumber(coefficients(0), format) & "e^(" & FormatTrendNumber(coefficients(1), format) & "x)"
                Case "power"
                    Return FormatTrendNumber(coefficients(0), format) & "x^(" & FormatTrendNumber(coefficients(1), format) & ")"
            End Select
            Dim equation As New System.Text.StringBuilder
            For power = coefficients.Length - 1 To 0 Step -1
                Dim coefficient = coefficients(power)
                If coefficient = 0 Then Continue For
                If equation.Length <> 0 Then
                    equation.Append(If(coefficient < 0, " - ", " + "))
                ElseIf coefficient < 0 Then
                    equation.Append("-")
                End If
                equation.Append(FormatTrendNumber(Math.Abs(coefficient), format))
                If power = 0 Then Continue For
                If kind = "log" Then
                    equation.Append("ln(x)")
                Else
                    equation.Append("x")
                    If power >= 2 Then equation.Append("²³⁴⁵⁶".Chars(power - 2))
                End If
            Next
            Return If(equation.Length = 0, FormatTrendNumber(0, format), equation.ToString())
        End Function

        Private Function FormatTrendNumber(value As Double, format As String) As String
            If Not String.IsNullOrEmpty(format) AndAlso Not String.Equals(format, "General", StringComparison.OrdinalIgnoreCase) Then
                Return FormatNumber(value, format)
            End If
            If value <> 0 AndAlso (Math.Abs(value) < 0.0001 OrElse Math.Abs(value) >= 100000000) Then
                Return value.ToString("0.####E+0", CultureInfo.InvariantCulture)
            End If
            Return value.ToString("0.####", CultureInfo.InvariantCulture)
        End Function

        Private Sub DrawTrendlineLabels()
            Dim lineOffset = 0.0
            For Each trendLabel In _trendlineLabels
                Dim element = trendLabel.Element
                Dim size = TextSize(element, AxisFontSize)
                Dim lines = trendLabel.Text.Split(ChrW(10))
                Dim padding = size * 0.42
                Dim width = lines.Max(Function(text) Measure(text, size)) + 2 * padding
                Dim height = size * (1 + (lines.Length - 1) * 1.16) + 2 * padding
                Dim automaticLeft = Math.Max(_plot.Left, _plot.Right - _plot.Width * 0.1 - width)
                Dim automaticTop = _plot.Top + 8 + lineOffset
                Dim manual = Child(Child(element, "layout"), "manualLayout")
                Dim position = ReadManualAnnotationPosition(manual, automaticLeft, automaticTop)
                Dim x = If(position.X, automaticLeft)
                Dim y = If(position.Y, automaticTop)
                Dim style = Child(element, "spPr")
                If style IsNot Nothing Then Rect(x, y, width, height, Paint(style, "none"), Paint(style.Element(Art + "ln"), "none"), 1)
                Label(x + padding, y + padding + size, trendLabel.Text, "start", size, TextColor(element, "#595959"))
                If Not position.Y.HasValue Then lineOffset += height + 3
            Next
        End Sub
    End Class
End Namespace
