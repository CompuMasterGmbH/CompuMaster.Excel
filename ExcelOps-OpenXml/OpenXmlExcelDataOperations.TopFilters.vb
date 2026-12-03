Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Sets top or bottom worksheet AutoFilter criteria and reapplies row visibility.</summary>
        ''' <param name="range">Filter rectangle including the header.</param>
        ''' <param name="filters">Ranking criteria on distinct fields.</param>
        ''' <param name="comparisons">Optional comparison criteria on additional fields.</param>
        Public Sub SetWorksheetTopFilters(range As ExcelRange, filters As IReadOnlyList(Of ExcelTopFilter),
                                          Optional comparisons As IReadOnlyList(Of ExcelComparisonFilter) = Nothing)
            ValidateFormattingRange(range)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(range.SheetName)
                Dim previous = part.Worksheet.GetFirstChild(Of AutoFilter)()
                ValidateWorksheetFilterRange(range, previous)
                InstallWorksheetFilter(part, range, previous, CreateTopAutoFilter(range, filters, comparisons, previous))
            End Using
        End Sub

        ''' <summary>Sets top or bottom Excel table AutoFilter criteria and reapplies row visibility.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the table.</param>
        ''' <param name="tableName">Name of the table.</param>
        ''' <param name="filters">Ranking criteria on distinct fields.</param>
        ''' <param name="comparisons">Optional comparison criteria on additional fields.</param>
        Public Sub SetExcelTableTopFilters(sheetName As String, tableName As String, filters As IReadOnlyList(Of ExcelTopFilter),
                                           Optional comparisons As IReadOnlyList(Of ExcelComparisonFilter) = Nothing)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim tablePart = FindTableForFiltering(part, tableName)
                Dim table = DirectCast(CurrentTable(tablePart).CloneNode(True), Table)
                Dim range = TableFilterRange(sheetName, table)
                Dim previous = table.GetFirstChild(Of AutoFilter)()
                InstallTableFilter(part, tablePart, table, range, previous, CreateTopAutoFilter(range, filters, comparisons, previous))
            End Using
        End Sub

        ''' <summary>Reads stored ranking criteria for a worksheet or Excel table.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="tableName">Table name, or null to inspect the worksheet filter.</param>
        ''' <returns>Top or bottom criteria in filter-column order.</returns>
        Public Function GetTopFilters(sheetName As String, Optional tableName As String = Nothing) As IReadOnlyList(Of ExcelTopFilter)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim stored = If(tableName Is Nothing, part.Worksheet.GetFirstChild(Of AutoFilter)(),
                    CurrentTable(FindTableForFiltering(part, tableName)).GetFirstChild(Of AutoFilter)())
                Dim criteria = If(stored?.Elements(Of FilterColumn)(), Enumerable.Empty(Of FilterColumn)()).
                    Where(Function(column) column.Top10 IsNot Nothing).Select(AddressOf ReadTopFilter).ToArray()
                Return Array.AsReadOnly(criteria)
            End Using
        End Function

        Private Function CreateTopAutoFilter(range As ExcelRange, filters As IReadOnlyList(Of ExcelTopFilter),
                                            comparisons As IReadOnlyList(Of ExcelComparisonFilter), previous As AutoFilter) As AutoFilter
            If filters Is Nothing Then Throw New ArgumentNullException(NameOf(filters))
            Dim result = CreateComparisonAutoFilter(range, If(comparisons, Array.Empty(Of ExcelComparisonFilter)()), previous)
            Dim fields = result.Elements(Of FilterColumn)().ToDictionary(Function(column) CInt(column.ColumnId.Value))
            Dim width = range.AddressEnd.ColumnIndex - range.AddressStart.ColumnIndex + 1
            For Each condition In filters
                If condition Is Nothing OrElse condition.ColumnIndex >= width OrElse fields.ContainsKey(condition.ColumnIndex) Then
                    Throw New ArgumentException("Expected distinct ranking and comparison fields within the filter range.", NameOf(filters))
                End If
                fields.Add(condition.ColumnIndex, New FilterColumn(New Top10 With {
                    .Top = Not condition.Bottom, .Percent = condition.Percent, .Val = CDbl(condition.Limit)
                }) With {.ColumnId = CUInt(condition.ColumnIndex)})
            Next
            result.RemoveAllChildren(Of FilterColumn)()
            Dim sort = result.GetFirstChild(Of SortState)()
            For Each field In fields.OrderBy(Function(entry) entry.Key)
                result.InsertBefore(field.Value, sort)
            Next
            Return result
        End Function

        Private Shared Function ReadTopFilter(column As FilterColumn) As ExcelTopFilter
            Dim stored = column.Top10
            Dim limit = If(stored.Val?.Value, 0)
            Dim percent = If(stored.Percent?.Value, False)
            If column.ColumnId Is Nothing OrElse limit < 1 OrElse limit > If(percent, 100, Integer.MaxValue) OrElse
                limit <> System.Math.Floor(limit) Then Throw New NotSupportedException("Expected a whole, positive AutoFilter ranking limit.")
            Return New ExcelTopFilter(CInt(column.ColumnId.Value), CInt(limit), Not If(stored.Top?.Value, True), percent)
        End Function

        Private Function BuildTopFilterTest(range As ExcelRange, column As FilterColumn, refresh As Boolean) As Func(Of Integer, Boolean)
            Dim condition = ReadTopFilter(column)
            Dim field = range.AddressStart.ColumnIndex + condition.ColumnIndex
            Dim threshold = column.Top10.FilterValue?.Value
            If refresh OrElse Not threshold.HasValue Then
                Dim numbers As New List(Of Double)
                For row = range.AddressStart.RowIndex + 1 To range.AddressEnd.RowIndex
                    Dim value = ReadRankedFilterValue(range.SheetName, row, field)
                    If value.HasValue Then numbers.Add(value.Value)
                Next
                threshold = Nothing
                If numbers.Count > 0 Then
                    numbers.Sort()
                    Dim count = If(condition.Percent,
                        System.Math.Max(1, CInt(System.Math.Floor(CDbl(numbers.Count) * condition.Limit / 100))),
                        System.Math.Min(condition.Limit, numbers.Count))
                    threshold = numbers(If(condition.Bottom, count - 1, numbers.Count - count))
                End If
                If refresh Then column.Top10.FilterValue = If(threshold.HasValue, New DoubleValue(threshold.GetValueOrDefault()), Nothing)
            End If
            Return Function(row)
                       If Not threshold.HasValue Then Return False
                       Dim actual = ReadRankedFilterValue(range.SheetName, row, field)
                       Return actual.HasValue AndAlso If(condition.Bottom, actual.Value <= threshold.Value, actual.Value >= threshold.Value)
                   End Function
        End Function

        Private Function ReadRankedFilterValue(sheetName As String, row As Integer, field As Integer) As Double?
            Dim raw = ReadCellValue(sheetName, row, field, GetCell(sheetName, row, field))
            If TypeOf raw Is DateTime Then Return ComparisonDateSerial(DirectCast(raw, DateTime))
            If Not TypeOf raw Is Double Then Return Nothing
            Dim number = CDbl(raw)
            Return If(Double.IsNaN(number) OrElse Double.IsInfinity(number), Nothing, CType(number, Double?))
        End Function

    End Class

End Namespace
