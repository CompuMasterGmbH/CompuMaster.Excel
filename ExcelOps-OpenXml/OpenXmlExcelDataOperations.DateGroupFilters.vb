Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared ReadOnly DateGroupPrecisions As DateTimeGroupingValues() = {
            DateTimeGroupingValues.Year, DateTimeGroupingValues.Month, DateTimeGroupingValues.Day,
            DateTimeGroupingValues.Hour, DateTimeGroupingValues.Minute, DateTimeGroupingValues.Second
        }

        ''' <summary>Sets worksheet AutoFilter date groups and reapplies row visibility.</summary>
        ''' <param name="range">Filter rectangle including the header.</param>
        ''' <param name="filters">Date group criteria on distinct fields. An empty list clears these criteria.</param>
        ''' <param name="valueFilters">Optional displayed-value criteria for additional fields.</param>
        Public Sub SetWorksheetDateGroupFilters(range As ExcelRange, filters As IReadOnlyList(Of ExcelDateGroupFilter),
                                                Optional valueFilters As IReadOnlyList(Of ExcelValueFilter) = Nothing)
            ValidateFormattingRange(range)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(range.SheetName)
                Dim previous = part.Worksheet.GetFirstChild(Of AutoFilter)()
                ValidateWorksheetFilterRange(range, previous)
                InstallWorksheetFilter(part, range, previous, CreateDateGroupAutoFilter(range, filters, valueFilters, previous))
            End Using
        End Sub

        ''' <summary>Sets Excel table AutoFilter date groups and reapplies row visibility.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the table.</param>
        ''' <param name="tableName">Name of the table.</param>
        ''' <param name="filters">Date group criteria on distinct fields. An empty list clears these criteria.</param>
        ''' <param name="valueFilters">Optional displayed-value criteria for additional fields.</param>
        Public Sub SetExcelTableDateGroupFilters(sheetName As String, tableName As String, filters As IReadOnlyList(Of ExcelDateGroupFilter),
                                                Optional valueFilters As IReadOnlyList(Of ExcelValueFilter) = Nothing)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim tablePart = FindTableForFiltering(part, tableName)
                Dim table = DirectCast(CurrentTable(tablePart).CloneNode(True), Table)
                Dim range = TableFilterRange(sheetName, table)
                Dim previous = table.GetFirstChild(Of AutoFilter)()
                InstallTableFilter(part, tablePart, table, range, previous, CreateDateGroupAutoFilter(range, filters, valueFilters, previous))
            End Using
        End Sub

        ''' <summary>Reads stored date group criteria for a worksheet or Excel table.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="tableName">Table name, or null to inspect the worksheet filter.</param>
        ''' <returns>Date group criteria in filter-column order.</returns>
        Public Function GetDateGroupFilters(sheetName As String, Optional tableName As String = Nothing) As IReadOnlyList(Of ExcelDateGroupFilter)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim stored = If(tableName Is Nothing, part.Worksheet.GetFirstChild(Of AutoFilter)(),
                    CurrentTable(FindTableForFiltering(part, tableName)).GetFirstChild(Of AutoFilter)())
                Dim criteria = If(stored?.Elements(Of FilterColumn)(), Enumerable.Empty(Of FilterColumn)()).
                    Where(AddressOf IsDateGroupFilterColumn).Select(AddressOf ReadDateGroupFilter).ToArray()
                Return Array.AsReadOnly(criteria)
            End Using
        End Function

        Private Shared Function CreateDateGroupAutoFilter(range As ExcelRange, filters As IReadOnlyList(Of ExcelDateGroupFilter),
                                                          valueFilters As IReadOnlyList(Of ExcelValueFilter), previous As AutoFilter) As AutoFilter
            If filters Is Nothing Then Throw New ArgumentNullException(NameOf(filters))
            Dim groups = filters.ToArray()
            If groups.Any(Function(item) item Is Nothing) Then Throw New ArgumentException("Expected date group criteria.", NameOf(filters))
            Dim valueLists = groups.Select(Function(item) New ExcelValueFilter(item.ColumnIndex, Array.Empty(Of String)(), item.IncludeBlanks)).
                Concat(If(valueFilters, Array.Empty(Of ExcelValueFilter)())).ToArray()
            Dim result = CreateValueAutoFilter(range, ValidateValueFilters(range, valueLists), previous)
            Dim fields = result.Elements(Of FilterColumn)().ToDictionary(Function(column) CInt(column.ColumnId.Value))
            For Each group In groups
                Dim list = fields(group.ColumnIndex).GetFirstChild(Of Filters)()
                list.CalendarType = CalendarValues.Gregorian
                For Each entry In group.Groups.GroupBy(Function(item) (item.Precision, item.Value)).Select(Function(item) item.First())
                    Dim day = entry.Value
                    Dim precision = entry.Precision
                    Dim item As New DateGroupItem With {.Year = CUShort(day.Year), .DateTimeGrouping = DateGroupPrecisions(CInt(precision))}
                    If precision >= ExcelDateFilterPrecision.Month Then item.Month = CUShort(day.Month)
                    If precision >= ExcelDateFilterPrecision.Day Then item.Day = CUShort(day.Day)
                    If precision >= ExcelDateFilterPrecision.Hour Then item.Hour = CUShort(day.Hour)
                    If precision >= ExcelDateFilterPrecision.Minute Then item.Minute = CUShort(day.Minute)
                    If precision = ExcelDateFilterPrecision.Second Then item.Second = CUShort(day.Second)
                    list.AppendChild(item)
                Next
            Next
            Return result
        End Function

        Private Shared Function IsDateGroupFilterColumn(column As FilterColumn) As Boolean
            Return If(column.GetFirstChild(Of Filters)()?.Elements(Of DateGroupItem)().Any(), False)
        End Function

        Private Shared Function ReadDateGroupFilter(column As FilterColumn) As ExcelDateGroupFilter
            Dim list = column.GetFirstChild(Of Filters)()
            Dim calendar = If(list.CalendarType?.Value, CalendarValues.Gregorian)
            If calendar <> CalendarValues.None AndAlso calendar <> CalendarValues.Gregorian AndAlso calendar <> CalendarValues.GregorianUs Then
                Throw New NotSupportedException("The saved AutoFilter selects groups in a non-Gregorian calendar.")
            End If
            If column.ColumnId Is Nothing OrElse column.ColumnId.Value >= ColumnCount OrElse
               list.ChildElements.Any(Function(item) Not TypeOf item Is DateGroupItem) Then
                Throw New NotSupportedException("The saved date group filter has unsupported criteria.")
            End If
            Return New ExcelDateGroupFilter(CInt(column.ColumnId.Value), list.Elements(Of DateGroupItem)().Select(AddressOf ReadDateGroupSelection),
                If(list.Blank?.Value, False))
        End Function

        Private Shared Function ReadDateGroupSelection(item As DateGroupItem) As ExcelDateFilterSelection
            If item.DateTimeGrouping Is Nothing Then Throw New NotSupportedException("A saved date group has no precision.")
            Dim index = Array.IndexOf(DateGroupPrecisions, item.DateTimeGrouping.Value)
            If index < 0 Then Throw New NotSupportedException("A saved date group uses unsupported precision.")
            Dim precision = CType(index, ExcelDateFilterPrecision)
            Try
                Dim value As New DateTime(If(item.Year?.Value, CUShort(0)),
                    If(precision >= ExcelDateFilterPrecision.Month, If(item.Month?.Value, CUShort(0)), 1),
                    If(precision >= ExcelDateFilterPrecision.Day, If(item.Day?.Value, CUShort(0)), 1),
                    If(precision >= ExcelDateFilterPrecision.Hour, If(item.Hour?.Value, UShort.MaxValue), 0),
                    If(precision >= ExcelDateFilterPrecision.Minute, If(item.Minute?.Value, UShort.MaxValue), 0),
                    If(precision = ExcelDateFilterPrecision.Second, If(item.Second?.Value, UShort.MaxValue), 0))
                Return New ExcelDateFilterSelection(value, precision)
            Catch ex As ArgumentOutOfRangeException
                Throw New NotSupportedException("The saved date group is outside the supported Gregorian date range.", ex)
            End Try
        End Function

        Private Function BuildDateGroupFilterTest(range As ExcelRange, column As FilterColumn) As Func(Of Integer, Boolean)
            Dim criterion = ReadDateGroupFilter(column)
            Dim field = range.AddressStart.ColumnIndex + criterion.ColumnIndex
            Dim spans = MergeDateFilterSpans(criterion.Groups)
            Return Function(row)
                       Dim current = ReadCalendarFilterSerial(range.SheetName, row, field)
                       If current.HasValue AndAlso MatchesDateFilterSpan(spans, current.Value) Then
                           Return True
                       End If
                       Return criterion.IncludeBlanks AndAlso String.IsNullOrEmpty(LookupCellFormattedText(range.SheetName, row, field))
                   End Function
        End Function

        Private Function MergeDateFilterSpans(groups As IReadOnlyList(Of ExcelDateFilterSelection)) As (First As Double, Last As Double)()
            Dim spans As New List(Of (First As Double, Last As Double))
            For Each group In groups.OrderBy(Function(item) item.Value)
                Dim current = (First:=ComparisonDateSerial(group.Value), Last:=DateGroupEndSerial(group))
                Dim index = spans.Count - 1
                If index >= 0 AndAlso current.First <= spans(index).Last Then
                    spans(index) = (spans(index).First, System.Math.Max(spans(index).Last, current.Last))
                Else
                    spans.Add(current)
                End If
            Next
            Return spans.ToArray()
        End Function

        Private Shared Function MatchesDateFilterSpan(spans As (First As Double, Last As Double)(), value As Double) As Boolean
            Dim first = 0
            Dim last = spans.Length - 1
            While first <= last
                Dim middle = first + (last - first) \ 2
                If value < spans(middle).First Then
                    last = middle - 1
                ElseIf value >= spans(middle).Last Then
                    first = middle + 1
                Else
                    Return True
                End If
            End While
            Return False
        End Function

        Private Function DateGroupEndSerial(group As ExcelDateFilterSelection) As Double
            Dim start = group.Value
            Dim finish As DateTime
            Try
                Select Case group.Precision
                    Case ExcelDateFilterPrecision.Year : finish = start.AddYears(1)
                    Case ExcelDateFilterPrecision.Month : finish = start.AddMonths(1)
                    Case ExcelDateFilterPrecision.Day : finish = start.AddDays(1)
                    Case ExcelDateFilterPrecision.Hour : finish = start.AddHours(1)
                    Case ExcelDateFilterPrecision.Minute : finish = start.AddMinutes(1)
                    Case Else : finish = start.AddSeconds(1)
                End Select
            Catch ex As ArgumentOutOfRangeException When start.Year = DateTime.MaxValue.Year
                Return Double.PositiveInfinity
            End Try
            Dim serial = ComparisonDateSerial(finish)
            If serial = 61 AndAlso start.Date = New DateTime(1900, 2, 28) AndAlso group.Precision >= ExcelDateFilterPrecision.Day Then Return 60
            Return serial
        End Function

    End Class

End Namespace
