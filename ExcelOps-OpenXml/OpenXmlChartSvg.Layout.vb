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
            Return New Bounds(left, top, right - left, bottom - top)
        End Function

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
