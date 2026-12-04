Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Fills one row or column with a geometric series.</summary>
        ''' <param name="range">Single-column or single-row range to fill.</param>
        ''' <param name="startValue">Value of the first cell.</param>
        ''' <param name="factor">Multiplier for successive values.</param>
        Public Sub FillRangeGrowthSeries(range As ExcelRange, startValue As Double, factor As Double)
            If Double.IsNaN(factor) OrElse Double.IsInfinity(factor) Then Throw New ArgumentOutOfRangeException(NameOf(factor))
            FillRangeFromSeries(range, Function(index) If(index = 0, startValue, startValue * Math.Pow(factor, index)))
        End Sub

        ''' <summary>Fills one row or column with a calendar series.</summary>
        ''' <param name="range">Single-column or single-row range to fill.</param>
        ''' <param name="startValue">Date and time assigned to the first cell.</param>
        ''' <param name="stepValue">Signed number of units between entries.</param>
        ''' <param name="unit">Calendar unit. A weekday series skips weekends.</param>
        ''' <remarks>Month and year series use the original day when available and otherwise use the end of the resulting month.</remarks>
        Public Sub FillRangeDateSeries(range As ExcelRange, startValue As DateTime, stepValue As Integer, unit As ExcelDateSeriesUnit)
            If Not [Enum].IsDefined(GetType(ExcelDateSeriesUnit), unit) Then Throw New ArgumentOutOfRangeException(NameOf(unit))
            FillRangeFromSeries(range,
                Function(index)
                    Dim offset = stepValue * index
                    Select Case unit
                        Case ExcelDateSeriesUnit.Weekday
                            Return AdvanceSeriesWeekdays(startValue, offset)
                        Case ExcelDateSeriesUnit.Month
                            Return startValue.AddMonths(offset)
                        Case ExcelDateSeriesUnit.Year
                            Return startValue.AddYears(offset)
                        Case Else
                            Return startValue.AddDays(offset)
                    End Select
                End Function)
        End Sub

        ''' <summary>Fills one row or column by repeating a custom list.</summary>
        ''' <param name="range">Single-column or single-row range to fill.</param>
        ''' <param name="items">Ordered nonempty list of text values.</param>
        ''' <param name="startIndex">Zero-based index of the first list item to write.</param>
        ''' <param name="reverse">Whether to traverse the list in reverse.</param>
        Public Sub FillRangeCustomList(range As ExcelRange, items As IReadOnlyList(Of String),
                                      Optional startIndex As Integer = 0, Optional reverse As Boolean = False)
            If items Is Nothing Then Throw New ArgumentNullException(NameOf(items))
            Dim values = items.ToArray()
            If values.Length = 0 OrElse values.Any(Function(value) value Is Nothing) Then Throw New ArgumentException("Expected a list of text values.", NameOf(items))
            If startIndex < 0 OrElse startIndex >= values.Length Then Throw New ArgumentOutOfRangeException(NameOf(startIndex))
            Dim direction = If(reverse, -1, 1)
            FillRangeFromSeries(range, Function(index) values(CInt((CLng(startIndex) + direction * CLng(index) Mod values.Length + values.Length) Mod values.Length)))
        End Sub

        Private Sub FillRangeFromSeries(range As ExcelRange, makeValue As Func(Of Integer, Object))
            ValidateFormattingRange(range)
            Dim height = range.AddressEnd.RowIndex - range.AddressStart.RowIndex
            Dim width = range.AddressEnd.ColumnIndex - range.AddressStart.ColumnIndex
            If width > 0 AndAlso height > 0 Then Throw New ArgumentException("Expected a single row or column.", NameOf(range))
            Dim values(height, width) As Object
            For index = 0 To Math.Max(height, width)
                values(If(height > 0, index, 0), If(width > 0, index, 0)) = makeValue(index)
            Next
            WriteRangeValues(range.AddressStart, values)
        End Sub

        Private Shared Function AdvanceSeriesWeekdays(value As DateTime, offset As Integer) As DateTime
            If offset = 0 Then Return value
            Dim direction = Math.Sign(offset)
            Dim remaining = Math.Abs(CLng(offset))
            If value.DayOfWeek = DayOfWeek.Saturday OrElse value.DayOfWeek = DayOfWeek.Sunday Then
                Do
                    value = value.AddDays(direction)
                Loop While value.DayOfWeek = DayOfWeek.Saturday OrElse value.DayOfWeek = DayOfWeek.Sunday
                remaining -= 1
            End If
            value = value.AddDays(direction * (remaining \ 5) * 7)
            For index = 1 To CInt(remaining Mod 5)
                Do
                    value = value.AddDays(direction)
                Loop While value.DayOfWeek = DayOfWeek.Saturday OrElse value.DayOfWeek = DayOfWeek.Sunday
            Next
            Return value
        End Function

        ''' <summary>Splits a source column into text fields at fixed character positions.</summary>
        ''' <param name="source">Single-column source range containing text constants.</param>
        ''' <param name="destination">Upper-left cell of the output rectangle.</param>
        ''' <param name="fieldStarts">Increasing zero-based UTF-16 field starts, beginning with zero. The last field uses the rest of the text.</param>
        ''' <param name="trimFields">Whether to trim whitespace at both ends of each result.</param>
        ''' <remarks>Takes a snapshot before writing. Retains text, including leading zeroes, and clears fields beyond a short source row.</remarks>
        Public Sub SplitRangeFixedWidthText(source As ExcelRange, destination As ExcelCell, fieldStarts As IReadOnlyList(Of Integer),
                                            Optional trimFields As Boolean = True)
            ValidateFormattingRange(source)
            ValidateAddress(destination)
            Dim first = source.AddressStart
            Dim last = source.AddressEnd
            If first.ColumnIndex <> last.ColumnIndex Then Throw New ArgumentException("Expected a single source column.", NameOf(source))
            If fieldStarts Is Nothing Then Throw New ArgumentNullException(NameOf(fieldStarts))
            Dim positions = fieldStarts.ToArray()
            If positions.Length = 0 OrElse positions(0) <> 0 OrElse Not positions.SequenceEqual(positions.Distinct().OrderBy(Function(index) index)) Then
                Throw New ArgumentException("Expected increasing field starts beginning with zero.", NameOf(fieldStarts))
            End If
            If positions.Length > ColumnCount - destination.ColumnIndex Then Throw New ArgumentException("The fields exceed the destination worksheet.", NameOf(fieldStarts))
            ValidateCoordinates(destination.RowIndex + last.RowIndex - first.RowIndex, destination.ColumnIndex + positions.Length - 1)
            Using LockWorkbookOperation()
                Dim values(last.RowIndex - first.RowIndex, positions.Length - 1) As Object
                For row = first.RowIndex To last.RowIndex
                    Dim stored = GetCell(first.SheetName, row, first.ColumnIndex)
                    If stored?.CellFormula IsNot Nothing Then Throw UnsupportedOperation("Splitting a source column with formulas")
                    Dim value = ReadCellValue(first.SheetName, row, first.ColumnIndex, stored)
                    If value Is Nothing Then Continue For
                    Dim text = TryCast(value, String)
                    If text Is Nothing OrElse If(stored?.DataType?.Value, CellValues.Number) = CellValues.Error Then
                        Throw UnsupportedOperation("Splitting a source column with non-text values")
                    End If
                    For field = 0 To positions.Length - 1
                        Dim begin = positions(field)
                        If begin >= text.Length Then Exit For
                        Dim finish = If(field + 1 = positions.Length, text.Length, Math.Min(text.Length, positions(field + 1)))
                        If Char.IsLowSurrogate(text(begin)) OrElse (finish < text.Length AndAlso Char.IsLowSurrogate(text(finish))) Then
                            Throw New ArgumentException("A field starts inside a character.", NameOf(fieldStarts))
                        End If
                        Dim segment = text.Substring(begin, finish - begin)
                        values(row - first.RowIndex, field) = If(trimFields, segment.Trim(), segment)
                    Next
                Next
                WriteRangeValues(destination, values)
            End Using
        End Sub

    End Class

End Namespace
