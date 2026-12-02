Namespace ExcelOps

    Friend NotInheritable Class OpenXmlPrintPagination

        Friend Const MaximumPageCount As Integer = 10000

        Friend Structure Band
            Friend ReadOnly First As Integer
            Friend ReadOnly AfterLast As Integer

            Friend Sub New(first As Integer, afterLast As Integer)
                Me.First = first
                Me.AfterLast = afterLast
            End Sub
        End Structure

        Friend NotInheritable Class Axis
            Friend ReadOnly Sizes As IReadOnlyList(Of Double)
            Friend ReadOnly Content As Band
            Friend ReadOnly Titles As Band?
            Friend ReadOnly ManualBreaks As IReadOnlyCollection(Of Integer)
            Friend ReadOnly HeadingLength As Double

            Friend Sub New(sizes As IReadOnlyList(Of Double), content As Band, titles As Band?, manualBreaks As IReadOnlyCollection(Of Integer),
                           Optional headingLength As Double = 0)
                Me.Sizes = sizes
                Me.Content = content
                Me.Titles = titles
                Me.ManualBreaks = manualBreaks
                Me.HeadingLength = headingLength
            End Sub
        End Class

        Friend Structure Page
            Friend ReadOnly Rows As Band
            Friend ReadOnly Columns As Band
            Friend ReadOnly RepeatedRows As Band?
            Friend ReadOnly RepeatedColumns As Band?

            Friend Sub New(rows As (Content As Band, Repeated As Band?), columns As (Content As Band, Repeated As Band?))
                Me.Rows = rows.Content
                Me.Columns = columns.Content
                Me.RepeatedRows = rows.Repeated
                Me.RepeatedColumns = columns.Repeated
            End Sub
        End Structure

        Friend ReadOnly ScalePercent As Integer
        Friend ReadOnly Pages As IReadOnlyList(Of Page)

        Private Sub New(scalePercent As Integer, pages As IReadOnlyList(Of Page))
            Me.ScalePercent = scalePercent
            Me.Pages = pages
        End Sub

        Friend Shared Function Plan(rows As Axis, columns As Axis, width As Double, height As Double, scalePercent As Integer,
                                    fitWidth As Integer?, fitHeight As Integer?, overThenDown As Boolean) As OpenXmlPrintPagination
            If Double.IsNaN(width) OrElse Double.IsInfinity(width) OrElse width <= 0 OrElse
               Double.IsNaN(height) OrElse Double.IsInfinity(height) OrElse height <= 0 Then
                Throw New ArgumentOutOfRangeException(NameOf(width), "Page margins must leave a finite printable rectangle.")
            End If
            Dim fitting = fitWidth.HasValue OrElse fitHeight.HasValue
            If fitting Then scalePercent = FitScale(rows, columns, width, height, fitWidth.GetValueOrDefault(), fitHeight.GetValueOrDefault())
            If scalePercent < 10 OrElse scalePercent > 400 Then Throw New ArgumentOutOfRangeException(NameOf(scalePercent))

            Dim rowPages = SplitAxis(rows, height, scalePercent, useManualBreaks:=Not fitting)
            Dim columnPages = SplitAxis(columns, width, scalePercent, useManualBreaks:=Not fitting)
            If CLng(rowPages.Count) * columnPages.Count > MaximumPageCount Then Throw New NotSupportedException("The print area exceeds the Open XML export page limit.")
            Dim pages = If(overThenDown,
                rowPages.SelectMany(Function(rowPage) columnPages.Select(Function(columnPage) New Page(rowPage, columnPage))),
                columnPages.SelectMany(Function(columnPage) rowPages.Select(Function(rowPage) New Page(rowPage, columnPage))))
            Return New OpenXmlPrintPagination(scalePercent, pages.ToArray())
        End Function

        Private Shared Function FitScale(rows As Axis, columns As Axis, width As Double, height As Double, fitWidth As Integer, fitHeight As Integer) As Integer
            If fitWidth < 0 OrElse fitHeight < 0 Then Throw New ArgumentOutOfRangeException(NameOf(fitWidth))
            Dim lower = 10
            Dim upper = 100
            While lower < upper
                Dim candidate = (lower + upper + 1) \ 2
                Dim fitsWidth = fitWidth = 0 OrElse SplitAxis(columns, width, candidate, useManualBreaks:=False).Count <= fitWidth
                Dim fitsHeight = fitHeight = 0 OrElse SplitAxis(rows, height, candidate, useManualBreaks:=False).Count <= fitHeight
                If fitsWidth AndAlso fitsHeight Then
                    lower = candidate
                Else
                    upper = candidate - 1
                End If
            End While
            Return lower
        End Function

        Private Shared Function SplitAxis(axis As Axis, pageLength As Double, scalePercent As Integer,
                                          useManualBreaks As Boolean) As List(Of (Content As Band, Repeated As Band?))
            Dim result As New List(Of (Content As Band, Repeated As Band?))
            Dim breaks As New HashSet(Of Integer)(If(useManualBreaks, axis.ManualBreaks, Array.Empty(Of Integer)()))
            Dim position = axis.Content.First
            Dim unscaledLength = pageLength * 100.0 / scalePercent - axis.HeadingLength
            While position < axis.Content.AfterLast
                Dim start = position
                Dim visibleLength As Double = 0
                Dim title = RepeatBand(axis.Titles, start)
                Dim titleLength As Double = 0
                If title.HasValue Then
                    For index = title.Value.First To title.Value.AfterLast - 1
                        titleLength += axis.Sizes(index)
                    Next
                End If
                While position < axis.Content.AfterLast
                    Dim itemLength = axis.Sizes(position)
                    If visibleLength > 0 AndAlso
                        (breaks.Contains(position) OrElse (itemLength > 0 AndAlso visibleLength + itemLength + titleLength > unscaledLength + 0.000001)) Then Exit While
                    visibleLength += itemLength
                    position += 1
                End While
                If visibleLength > 0 Then result.Add((New Band(start, position), title))
            End While
            Return result
        End Function

        Private Shared Function RepeatBand(titles As Band?, pageStart As Integer) As Band?
            If Not titles.HasValue OrElse pageStart <= titles.Value.First Then Return Nothing
            Dim afterLast = Math.Min(pageStart, titles.Value.AfterLast)
            Return New Band(titles.Value.First, afterLast)
        End Function

    End Class

End Namespace
