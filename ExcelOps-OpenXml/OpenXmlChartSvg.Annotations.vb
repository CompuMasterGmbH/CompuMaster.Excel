Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps
    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private Sub DrawCartesianAnnotations(band As CartesianGroup, scale As AxisScale, horizontal As Boolean,
                                             reversed As Boolean, onTicks As Boolean)
            For seriesIndex = 0 To band.Group.Series.Length - 1
                Dim series = band.Group.Series(seriesIndex)
                If Child(series.Xml, "trendline") Is Nothing AndAlso Child(series.Xml, "errBars") Is Nothing Then Continue For
                Dim samples As New List(Of ChartSample)
                For index = 0 To _chart.Count - 1
                    Dim y = band.Upper(seriesIndex)(index)
                    If Not y.HasValue OrElse Not scale.CanPlot(y.Value) Then Continue For
                    Dim x = If(_dateScale Is Nothing, index + 1.0, _dateScale.Serial(index))
                    Dim category = If(band.Group.Kind = "barChart", BarCenter(band.Group, seriesIndex, index, horizontal, reversed),
                                      CategoryPosition(index, horizontal, reversed, onTicks))
                    samples.Add(New ChartSample(index, x, y.Value, category))
                Next
                Dim project As Func(Of Double, Double, (X As Double, Y As Double)) =
                    Function(x, y)
                        Dim ratio As Double
                        If _dateScale IsNot Nothing Then
                            ratio = _dateScale.Ratio(x)
                        ElseIf onTicks AndAlso _chart.Count > 1 Then
                            ratio = (x - 1) / (_chart.Count - 1)
                        Else
                            ratio = (x - 0.5) / Math.Max(1, _chart.Count)
                        End If
                        Dim category = CategoryCoordinate(ratio, horizontal, reversed)
                        Dim value = ValuePosition(y, scale, horizontal)
                        Return If(horizontal, (value, category), (category, value))
                    End Function
                DrawTrendlines(series, samples, project)
                DrawErrorBars(series, samples, False,
                              Function(sample, delta, xDirection)
                                  Dim value = ValuePosition(sample.Y + delta, scale, horizontal)
                                  Return If(horizontal, (value, sample.Pixel), (sample.Pixel, value))
                              End Function)
            Next
        End Sub

        Private Sub DrawNumericAnnotations(group As Group, xScale As AxisScale, yScale As AxisScale)
            Dim project As Func(Of Double, Double, (X As Double, Y As Double)) =
                Function(x, y) (ValuePosition(x, xScale, True), ValuePosition(y, yScale, False))
            For Each series In group.Series
                If Child(series.Xml, "trendline") Is Nothing AndAlso Child(series.Xml, "errBars") Is Nothing Then Continue For
                Dim samples As New List(Of ChartSample)
                For index = 0 To series.Values.Length - 1
                    Dim x = NumericX(series, index)
                    Dim y = series.Values(index)
                    If Not x.HasValue OrElse Not y.HasValue OrElse Not xScale.CanPlot(x.Value) OrElse Not yScale.CanPlot(y.Value) Then Continue For
                    samples.Add(New ChartSample(index, x.Value, y.Value, 0))
                Next
                DrawTrendlines(series, samples, project)
                DrawErrorBars(series, samples, True, Function(sample, delta, xDirection) project(sample.X + If(xDirection, delta, 0), sample.Y + If(xDirection, 0, delta)))
            Next
        End Sub

        Private Sub DrawTrendlines(series As SeriesData, samples As List(Of ChartSample), project As Func(Of Double, Double, (X As Double, Y As Double)))
            For Each trend In series.Xml.Elements(ChartNamespace + "trendline")
                Dim kind = Value(trend, "trendlineType", "linear")
                If kind <> "movingAvg" AndAlso Not IsRegressionTrend(kind) Then Continue For
                Dim points As IEnumerable(Of (X As Double, Y As Double))
                Dim fit As TrendRegression = Nothing
                If kind = "movingAvg" Then
                    points = MovingAverage(samples, Math.Max(2, IntValue(trend, "period", 2)))
                Else
                    fit = FitRegression(samples, trend, kind)
                    If fit Is Nothing Then Continue For
                    points = RegressionCurve(fit, trend, kind)
                End If
                Dim segment As New List(Of (X As Double, Y As Double, Baseline As Double))
                For Each point In points
                    If Double.IsNaN(point.Y) OrElse Double.IsInfinity(point.Y) Then Continue For
                    Dim pixel = project(point.X, point.Y)
                    If Double.IsNaN(pixel.X) OrElse Double.IsInfinity(pixel.X) OrElse Double.IsNaN(pixel.Y) OrElse Double.IsInfinity(pixel.Y) Then Continue For
                    segment.Add((pixel.X, pixel.Y, 0))
                Next
                If segment.Count < 2 Then Continue For
                Dim lineStyle = Child(trend, "spPr")?.Element(Art + "ln")
                Dim color = _chart.Fill(lineStyle, "#595959")
                Dim width = Number(CStr(lineStyle?.Attribute("w"))).GetValueOrDefault(19050) / 9525
                DrawSegment(segment, color, False, width, lineStyle)
                If fit IsNot Nothing Then QueueTrendlineLabel(trend, kind, fit, samples)
            Next
        End Sub

        Private Shared Function IsRegressionTrend(kind As String) As Boolean
            Return kind = "linear" OrElse kind = "exp" OrElse kind = "log" OrElse kind = "poly" OrElse kind = "power"
        End Function

        Private Shared Iterator Function MovingAverage(samples As List(Of ChartSample), period As Integer) As IEnumerable(Of (X As Double, Y As Double))
            Dim total = 0.0
            For index = 0 To samples.Count - 1
                total += samples(index).Y
                If index >= period Then total -= samples(index - period).Y
                If index + 1 >= period Then Yield (samples(index).X, total / period)
            Next
        End Function

        Private Shared Function FitRegression(samples As List(Of ChartSample), trend As XElement, kind As String) As TrendRegression
            Dim logX = kind = "log" OrElse kind = "power"
            Dim logY = kind = "exp" OrElse kind = "power"
            Dim points = samples.Where(Function(sample) (Not logX OrElse sample.X > 0) AndAlso (Not logY OrElse sample.Y > 0)).ToArray()
            If points.Length < 2 Then Return Nothing
            Dim left = points.Min(Function(sample) sample.X)
            Dim right = points.Max(Function(sample) sample.X)
            If left >= right Then Return Nothing
            Dim transformX As Func(Of Double, Double) = Function(x) If(logX, Math.Log(x), x)
            Dim xMin = transformX(left)
            Dim xSpan = transformX(right) - xMin
            If xSpan <= 0 OrElse Double.IsInfinity(xSpan) Then Return Nothing
            Dim xData = points.Select(Function(sample) (transformX(sample.X) - xMin) / xSpan).ToArray()
            Dim yData = points.Select(Function(sample) If(logY, Math.Log(sample.Y), sample.Y)).ToArray()
            Dim degree = If(kind = "poly", Math.Max(2, Math.Min(6, IntValue(trend, "order", 2))), 1)
            If xData.Distinct().Count() <= degree Then Return Nothing
            Dim coefficients As Double()
            Dim savedIntercept = Number(Value(trend, "intercept"))
            Dim hasFixedIntercept = savedIntercept.HasValue AndAlso (kind = "linear" OrElse (kind = "exp" AndAlso savedIntercept.Value > 0))
            If hasFixedIntercept Then
                Dim intercept = If(logY, Math.Log(savedIntercept.Value), savedIntercept.Value)
                Dim ratio = Math.Max(Math.Abs(left), Math.Abs(right))
                Dim adjustedX = points.Select(Function(sample) sample.X / ratio).ToArray()
                Dim slope = adjustedX.Select(Function(x, index) x * (yData(index) - intercept)).Sum() /
                            adjustedX.Sum(Function(x) x * x)
                coefficients = {intercept + slope * xMin / ratio, slope * xSpan / ratio}
            Else
                Try
                    coefficients = MathNet.Numerics.Fit.Polynomial(xData, yData, degree)
                Catch ex As ArgumentException
                    Return Nothing
                End Try
            End If
            Return New TrendRegression(left, right, xMin, xSpan, coefficients, logX, logY, If(hasFixedIntercept, savedIntercept, Nothing))
        End Function

        Private Shared Iterator Function RegressionCurve(fit As TrendRegression, trend As XElement,
                                                         kind As String) As IEnumerable(Of (X As Double, Y As Double))
            Dim left = fit.Minimum - Math.Max(0, Number(Value(trend, "backward")).GetValueOrDefault())
            Dim right = fit.Maximum + Math.Max(0, Number(Value(trend, "forward")).GetValueOrDefault())
            Dim steps = If(kind = "linear", 1, 64)
            For index = 0 To steps
                Dim x = left + (right - left) * index / steps
                Yield (x, fit.Predict(x))
            Next
        End Function

        Private NotInheritable Class TrendRegression
            Friend ReadOnly Minimum As Double
            Friend ReadOnly Maximum As Double
            Friend ReadOnly ConstantIntercept As Double?
            Private ReadOnly _origin As Double
            Private ReadOnly _span As Double
            Private ReadOnly _coefficients As Double()
            Private ReadOnly _logX As Boolean
            Private ReadOnly _logY As Boolean

            Friend Sub New(minimum As Double, maximum As Double, origin As Double, span As Double, coefficients As Double(),
                           logX As Boolean, logY As Boolean, constantIntercept As Double?)
                Me.Minimum = minimum
                Me.Maximum = maximum
                Me.ConstantIntercept = constantIntercept
                _origin = origin
                _span = span
                _coefficients = coefficients
                _logX = logX
                _logY = logY
            End Sub

            Friend Function Predict(x As Double) As Double
                If _logX AndAlso x <= 0 Then Return Double.NaN
                Dim scaled = (If(_logX, Math.Log(x), x) - _origin) / _span
                Dim result = _coefficients(_coefficients.Length - 1)
                For index = _coefficients.Length - 2 To 0 Step -1
                    result = result * scaled + _coefficients(index)
                Next
                Return If(_logY, Math.Exp(result), result)
            End Function

            Friend Function Uses(sample As ChartSample) As Boolean
                Return (Not _logX OrElse sample.X > 0) AndAlso (Not _logY OrElse sample.Y > 0)
            End Function

            Friend Function EquationCoefficients() As Double()
                ' Expand the normalized polynomial by applying t = (x - origin) / span in Horner order.
                Dim offset = -_origin / _span
                Dim translated = {_coefficients(_coefficients.Length - 1)}
                For index = _coefficients.Length - 2 To 0 Step -1
                    Dim nextTerms(translated.Length) As Double
                    nextTerms(0) = _coefficients(index)
                    For power = 0 To translated.Length - 1
                        nextTerms(power) += translated(power) * offset
                        nextTerms(power + 1) += translated(power) / _span
                    Next
                    translated = nextTerms
                Next
                If ConstantIntercept.HasValue Then translated(0) = If(_logY, Math.Log(ConstantIntercept.Value), ConstantIntercept.Value)
                If _logY Then translated(0) = Math.Exp(translated(0))
                Return translated
            End Function
        End Class

        Private Sub DrawErrorBars(series As SeriesData, samples As List(Of ChartSample), allowX As Boolean,
                                  project As Func(Of ChartSample, Double, Boolean, (X As Double, Y As Double)))
            If samples.Count = 0 Then Return
            For Each bars In series.Xml.Elements(ChartNamespace + "errBars")
                Dim xDirection = Value(bars, "errDir", "y") = "x"
                If xDirection AndAlso Not allowX Then Continue For
                Dim kind = Value(bars, "errValType", "fixedVal")
                If kind <> "fixedVal" AndAlso kind <> "percentage" AndAlso kind <> "stdDev" AndAlso kind <> "stdErr" AndAlso kind <> "cust" Then Continue For
                Dim direction = Value(bars, "errBarType", "both")
                Dim amount = Math.Max(0, Number(Value(bars, "val")).GetValueOrDefault())
                Dim plus = ErrorValues(Child(bars, "plus"), kind)
                Dim minus = ErrorValues(Child(bars, "minus"), kind)
                Dim measure = If(kind = "stdDev" OrElse kind = "stdErr", StandardDeviation(samples, xDirection), 0.0)
                If kind = "stdDev" Then amount *= measure
                If kind = "stdErr" Then amount = measure / Math.Sqrt(samples.Count)
                Dim color = _chart.Fill(Child(bars, "spPr")?.Element(Art + "ln"), "#595959")
                For Each sample In samples
                    Dim centerValue = If(xDirection, sample.X, sample.Y)
                    Dim size = If(kind = "percentage", Math.Abs(centerValue) * amount / 100.0, amount)
                    Dim up = If(direction = "minus", 0, ErrorMagnitude(kind, plus, sample.Index, size))
                    Dim down = If(direction = "plus", 0, ErrorMagnitude(kind, minus, sample.Index, size))
                    If up = 0 AndAlso down = 0 Then Continue For
                    Dim start = project(sample, -down, xDirection)
                    Dim finish = project(sample, up, xDirection)
                    Line(start.X, start.Y, finish.X, finish.Y, color, 1)
                    If Enabled(bars, "noEndCap") Then Continue For
                    Dim dx = finish.X - start.X
                    Dim dy = finish.Y - start.Y
                    Dim span = Math.Sqrt(dx * dx + dy * dy)
                    If span = 0 Then Continue For
                    Dim xCap = -dy / span * 3
                    Dim yCap = dx / span * 3
                    If down > 0 Then Line(start.X - xCap, start.Y - yCap, start.X + xCap, start.Y + yCap, color, 1)
                    If up > 0 Then Line(finish.X - xCap, finish.Y - yCap, finish.X + xCap, finish.Y + yCap, color, 1)
                Next
            Next
        End Sub

        Private Function ErrorValues(data As XElement, kind As String) As String()
            Return If(kind = "cust", ReadData(data, _chart.ReadReference), Array.Empty(Of String)())
        End Function

        Private Shared Function ErrorMagnitude(kind As String, points As String(), index As Integer, calculated As Double) As Double
            If kind <> "cust" Then Return calculated
            Return If(index < points.Length, Math.Abs(Number(points(index)).GetValueOrDefault()), 0)
        End Function

        Private Shared Function StandardDeviation(points As List(Of ChartSample), xDirection As Boolean) As Double
            If points.Count <= 1 Then Return 0
            Dim values = points.Select(Function(point) If(xDirection, point.X, point.Y)).ToArray()
            Dim average = values.Average()
            Return Math.Sqrt(values.Sum(Function(value) (value - average) ^ 2) / (values.Length - 1))
        End Function

        Private Structure ChartSample
            Friend ReadOnly Index As Integer
            Friend ReadOnly X As Double
            Friend ReadOnly Y As Double
            Friend ReadOnly Pixel As Double

            Friend Sub New(index As Integer, x As Double, y As Double, pixel As Double)
                Me.Index = index
                Me.X = x
                Me.Y = y
                Me.Pixel = pixel
            End Sub
        End Structure
    End Class
End Namespace
