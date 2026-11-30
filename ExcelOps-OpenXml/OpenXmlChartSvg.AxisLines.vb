Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps.OpenXmlChartModel

Namespace ExcelOps

    Friend NotInheritable Partial Class OpenXmlChartSvg
        Private Function ReadAxisStroke(element As XElement, fallback As String) As (Color As String, Width As Double, Dash As String, Cap As String)
            Dim style = Child(element, "spPr")?.Element(Art + "ln")
            Dim width = ReadStrokeWidth(style)
            Dim preset = CStr(style?.Element(Art + "prstDash")?.Attribute("val"))
            Dim dottedHairline = width > 0 AndAlso width < 1 AndAlso preset = "sysDot"
            If dottedHairline Then width = 1
            Dim cap = If(dottedHairline, "square", Nothing)
            Select Case CStr(style?.Attribute("cap"))
                Case "rnd" : cap = "round"
                Case "sq" : cap = "square"
                Case "flat" : cap = "butt"
            End Select
            Return (_chart.Fill(style, fallback), width, LineDash(style, width), cap)
        End Function

        Private Shared Function ReadStrokeWidth(line As XElement) As Double
            Return Math.Max(0, Number(CStr(line?.Attribute("w"))).GetValueOrDefault(9525) / 9525)
        End Function

        Private Function ReadGridStroke(grid As XElement, fallback As String) As (Color As String, Width As Double, Dash As String, Cap As String)
            ' Legacy charts can save a gridline element without a stroke or a chart-style preset.
            If grid IsNot Nothing Then
                If Not _hasStylePreset Then
                    fallback = "#868686"
                ElseIf _classicStyle > 0 AndAlso grid.Name = ChartNamespace + "majorGridlines" AndAlso Not _darkBubblePreset Then
                    fallback = "#898989"
                End If
            End If
            Return ReadAxisStroke(grid, fallback)
        End Function

        Private Sub DrawGridLine(point As Double, horizontal As Boolean, stroke As (Color As String, Width As Double, Dash As String, Cap As String))
            If horizontal Then
                StrokeAxisLine(point, _plot.Top, point, _plot.Bottom, stroke)
            Else
                StrokeAxisLine(_plot.Left, point, _plot.Right, point, stroke)
            End If
        End Sub

        Private Sub StrokeAxisLine(x1 As Double, y1 As Double, x2 As Double, y2 As Double,
                                   stroke As (Color As String, Width As Double, Dash As String, Cap As String), Optional tick As Boolean = False)
            If stroke.Color = "none" OrElse stroke.Width <= 0 Then Return
            Line(x1, y1, x2, y2, stroke.Color, stroke.Width, If(tick, Nothing, stroke.Dash), stroke.Cap)
        End Sub

        Private Shared Function HasTickMarks(style As String) As Boolean
            Return style = "in" OrElse style = "out" OrElse style = "cross"
        End Function

        Private Shared Function TickLabelClearance(axis As XElement) As Double
            Dim major = Value(axis, "majorTickMark")
            If major = "out" OrElse major = "cross" Then Return 4
            Dim minor = Value(axis, "minorTickMark")
            Return If(minor = "out" OrElse minor = "cross", 2, 0)
        End Function

        Private Sub DrawAxisTick(point As Double, coordinate As Double, horizontal As Boolean, side As Double, style As String, length As Double,
                                 stroke As (Color As String, Width As Double, Dash As String, Cap As String))
            If Not HasTickMarks(style) Then Return
            Dim inside = If(style = "in" OrElse style = "cross", length * side, 0)
            Dim outside = If(style = "out" OrElse style = "cross", length * side, 0)
            If horizontal Then
                StrokeAxisLine(point, coordinate - inside, point, coordinate + outside, stroke, tick:=True)
            Else
                StrokeAxisLine(coordinate - inside, point, coordinate + outside, point, stroke, tick:=True)
            End If
        End Sub

        Private Iterator Function CategoryTickFractions(axis As XElement, onTicks As Boolean, available As Double) As IEnumerable(Of Double)
            Dim skip = Math.Max(1, IntValue(axis, "tickMarkSkip", 1))
            If _dateScale IsNot Nothing Then
                For Each tick In _dateScale.Ticks(available).Where(Function(unused, index) index Mod skip = 0)
                    Yield _dateScale.Ratio(tick)
                Next
            ElseIf _chart.Count > 0 Then
                Dim last = If(onTicks, _chart.Count - 1, _chart.Count)
                For index = 0 To last Step skip
                    Yield If(last = 0, 0.5, index / CDbl(last))
                Next
            End If
        End Function

        Private Function MinorCategoryFractions(major As Double(), available As Double) As IEnumerable(Of Double)
            If _dateScale IsNot Nothing Then Return _dateScale.Ticks(available, minor:=True).Select(Function(tick) _dateScale.Ratio(tick)).Except(major)
            Return major.Zip(major.Skip(1), Function(first, last) (first + last) / 2)
        End Function
    End Class

End Namespace
