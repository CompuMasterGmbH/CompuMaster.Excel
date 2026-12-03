Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ' In the same order as ExcelDynamicFilterKind. The SDK aliases the compact Q1 and M1 names.
        Private Shared ReadOnly DynamicFilterKinds As DynamicFilterValues() = {
            DynamicFilterValues.AboveAverage, DynamicFilterValues.BelowAverage,
            DynamicFilterValues.Today, DynamicFilterValues.Yesterday, DynamicFilterValues.Tomorrow,
            DynamicFilterValues.ThisWeek, DynamicFilterValues.LastWeek, DynamicFilterValues.NextWeek,
            DynamicFilterValues.ThisMonth, DynamicFilterValues.LastMonth, DynamicFilterValues.NextMonth,
            DynamicFilterValues.ThisQuarter, DynamicFilterValues.LastQuarter, DynamicFilterValues.NextQuarter,
            DynamicFilterValues.ThisYear, DynamicFilterValues.LastYear, DynamicFilterValues.NextYear, DynamicFilterValues.YearToDate,
            DynamicFilterValues.Quarter1, DynamicFilterValues.Quarter2, DynamicFilterValues.Quarter3, DynamicFilterValues.Quarter4,
            DynamicFilterValues.January, DynamicFilterValues.February, DynamicFilterValues.March, DynamicFilterValues.April,
            DynamicFilterValues.May, DynamicFilterValues.June, DynamicFilterValues.July, DynamicFilterValues.August,
            DynamicFilterValues.September, DynamicFilterValues.October, DynamicFilterValues.November, DynamicFilterValues.December
        }

        ''' <summary>Sets worksheet AutoFilter date periods or average criteria and reapplies row visibility.</summary>
        ''' <param name="range">Filter rectangle including the header.</param>
        ''' <param name="filters">Dynamic criteria on distinct fields. An empty list clears the criteria.</param>
        ''' <param name="referenceDate">Date used to resolve relative periods, or the current local date if omitted.</param>
        Public Sub SetWorksheetDynamicFilters(range As ExcelRange, filters As IReadOnlyList(Of ExcelDynamicFilter),
                                              Optional referenceDate As DateTime? = Nothing)
            ValidateFormattingRange(range)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(range.SheetName)
                Dim previous = part.Worksheet.GetFirstChild(Of AutoFilter)()
                ValidateWorksheetFilterRange(range, previous)
                InstallWorksheetFilter(part, range, previous, CreateDynamicAutoFilter(range, filters, previous), referenceDate)
            End Using
        End Sub

        ''' <summary>Sets Excel table AutoFilter date periods or average criteria and reapplies row visibility.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the table.</param>
        ''' <param name="tableName">Name of the table.</param>
        ''' <param name="filters">Dynamic criteria on distinct fields. An empty list clears the criteria.</param>
        ''' <param name="referenceDate">Date used to resolve relative periods, or the current local date if omitted.</param>
        Public Sub SetExcelTableDynamicFilters(sheetName As String, tableName As String, filters As IReadOnlyList(Of ExcelDynamicFilter),
                                               Optional referenceDate As DateTime? = Nothing)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim tablePart = FindTableForFiltering(part, tableName)
                Dim table = DirectCast(CurrentTable(tablePart).CloneNode(True), Table)
                Dim range = TableFilterRange(sheetName, table)
                Dim previous = table.GetFirstChild(Of AutoFilter)()
                InstallTableFilter(part, tablePart, table, range, previous, CreateDynamicAutoFilter(range, filters, previous), referenceDate)
            End Using
        End Sub

        ''' <summary>Reads stored dynamic criteria for a worksheet or Excel table.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="tableName">Table name, or null to inspect the worksheet filter.</param>
        ''' <returns>Supported dynamic criteria in filter-column order.</returns>
        Public Function GetDynamicFilters(sheetName As String, Optional tableName As String = Nothing) As IReadOnlyList(Of ExcelDynamicFilter)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim stored = If(tableName Is Nothing, part.Worksheet.GetFirstChild(Of AutoFilter)(),
                    CurrentTable(FindTableForFiltering(part, tableName)).GetFirstChild(Of AutoFilter)())
                Dim criteria = If(stored?.Elements(Of FilterColumn)(), Enumerable.Empty(Of FilterColumn)()).
                    Where(Function(column) column.GetFirstChild(Of DynamicFilter)() IsNot Nothing).
                    Select(AddressOf ReadDynamicFilter).ToArray()
                Return Array.AsReadOnly(criteria)
            End Using
        End Function

        Private Shared Function CreateDynamicAutoFilter(range As ExcelRange, filters As IReadOnlyList(Of ExcelDynamicFilter), previous As AutoFilter) As AutoFilter
            If filters Is Nothing Then Throw New ArgumentNullException(NameOf(filters))
            Dim width = range.AddressEnd.ColumnIndex - range.AddressStart.ColumnIndex + 1
            Dim usedFields As New HashSet(Of Integer)
            Dim result As New AutoFilter With {.Reference = WorksheetRuleAddress(range)}
            For Each condition In filters.OrderBy(Function(item) If(item?.ColumnIndex, -1))
                If condition Is Nothing OrElse condition.ColumnIndex >= width OrElse Not usedFields.Add(condition.ColumnIndex) Then
                    Throw New ArgumentException("Expected distinct dynamic filter fields within the range.", NameOf(filters))
                End If
                result.AppendChild(New FilterColumn(New DynamicFilter With {.Type = DynamicFilterKinds(CInt(condition.Kind))}) With {
                    .ColumnId = CUInt(condition.ColumnIndex)
                })
            Next
            Dim sort = previous?.GetFirstChild(Of SortState)()
            If sort IsNot Nothing Then result.AppendChild(sort.CloneNode(True))
            Return result
        End Function

        Private Shared Function ReadDynamicFilter(column As FilterColumn) As ExcelDynamicFilter
            Dim stored = column.GetFirstChild(Of DynamicFilter)()
            Dim index = Array.IndexOf(DynamicFilterKinds, If(stored.Type?.Value, DynamicFilterValues.Null))
            If column.ColumnId Is Nothing OrElse index < 0 Then Throw New NotSupportedException("The saved dynamic AutoFilter type is unsupported.")
            Return New ExcelDynamicFilter(CInt(column.ColumnId.Value), CType(index, ExcelDynamicFilterKind))
        End Function

        Private Function BuildDynamicFilterTest(range As ExcelRange, column As FilterColumn, refresh As Boolean, today As DateTime) As Func(Of Integer, Boolean)
            Dim condition = ReadDynamicFilter(column)
            Dim stored = column.GetFirstChild(Of DynamicFilter)()
            Dim field = range.AddressStart.ColumnIndex + condition.ColumnIndex
            If condition.Kind <= ExcelDynamicFilterKind.BelowAverage Then
                Return BuildAverageFilterTest(range, field, stored, condition.Kind = ExcelDynamicFilterKind.AboveAverage, refresh)
            End If
            If condition.Kind >= ExcelDynamicFilterKind.Quarter1 Then
                Return Function(row)
                           Dim serial = ReadCalendarFilterSerial(range.SheetName, row, field)
                           If Not serial.HasValue Then Return False
                           Dim date1904 = If(WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False)
                           Dim day = System.Math.Floor(serial.Value)
                           Dim month = If(Not date1904 AndAlso day = 60, 2, PivotDateFromSerial(day, date1904).Month)
                           If condition.Kind >= ExcelDynamicFilterKind.January Then Return month - 1 = condition.Kind - ExcelDynamicFilterKind.January
                           Return (month - 1) \ 3 = condition.Kind - ExcelDynamicFilterKind.Quarter1
                       End Function
            End If

            Dim first = If(stored.Val?.Value, If(stored.ValIso Is Nothing, New Double?(), ComparisonDateSerial(stored.ValIso.Value)))
            Dim last = If(stored.MaxVal?.Value, If(stored.MaxValIso Is Nothing, New Double?(), ComparisonDateSerial(stored.MaxValIso.Value)))
            If refresh OrElse Not first.HasValue OrElse Not last.HasValue Then
                Dim bounds = DynamicFilterPeriod(condition.Kind, today)
                first = ComparisonDateSerial(bounds.Start)
                last = ComparisonDateSerial(bounds.End)
                If refresh Then
                    stored.Val = first.Value
                    stored.MaxVal = last.Value
                    stored.ValIso = Nothing
                    stored.MaxValIso = Nothing
                End If
            End If
            Return Function(row)
                       Dim serial = ReadCalendarFilterSerial(range.SheetName, row, field)
                       Return serial.HasValue AndAlso serial.Value >= first.Value AndAlso serial.Value < last.Value
                   End Function
        End Function

        Private Function BuildAverageFilterTest(range As ExcelRange, field As Integer, stored As DynamicFilter,
                                                above As Boolean, refresh As Boolean) As Func(Of Integer, Boolean)
            Dim average = stored.Val?.Value
            If refresh OrElse Not average.HasValue Then
                average = Enumerable.Range(range.AddressStart.RowIndex + 1, range.AddressEnd.RowIndex - range.AddressStart.RowIndex).
                    Average(Function(row) ReadRankedFilterValue(range.SheetName, row, field))
                If average.HasValue AndAlso Double.IsInfinity(average.Value) Then
                    Throw New NotSupportedException("The numeric AutoFilter average is outside the supported range.")
                End If
                If refresh Then stored.Val = If(average.HasValue, New DoubleValue(average.GetValueOrDefault()), Nothing)
            End If
            Return Function(row)
                       If Not average.HasValue Then Return False
                       Dim value = ReadRankedFilterValue(range.SheetName, row, field)
                       Return value.HasValue AndAlso If(above, value.Value > average.Value, value.Value < average.Value)
                   End Function
        End Function

        Private Function ReadCalendarFilterSerial(sheet As String, row As Integer, field As Integer) As Double?
            Dim value = ReadCellValue(sheet, row, field, GetCell(sheet, row, field))
            If TypeOf value Is DateTime Then Return ComparisonDateSerial(DirectCast(value, DateTime))
            If Not TypeOf value Is Double OrElse Not IsCalendarNumberFormat(LookupCellFormat(sheet, row, field)) Then Return Nothing
            Dim serial = CDbl(value)
            Dim date1904 = If(WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False)
            If Double.IsNaN(serial) OrElse serial < If(date1904, 0, 1) OrElse serial >= If(date1904, 2957004, 2958466) Then Return Nothing
            Return serial
        End Function

        Private Shared Function DynamicFilterPeriod(kind As ExcelDynamicFilterKind, today As DateTime) As (Start As DateTime, [End] As DateTime)
            Select Case kind
                Case ExcelDynamicFilterKind.Today, ExcelDynamicFilterKind.Yesterday, ExcelDynamicFilterKind.Tomorrow
                    Dim start = today.AddDays(If(kind = ExcelDynamicFilterKind.Yesterday, -1, If(kind = ExcelDynamicFilterKind.Tomorrow, 1, 0)))
                    Return (start, start.AddDays(1))
                Case ExcelDynamicFilterKind.ThisWeek, ExcelDynamicFilterKind.LastWeek, ExcelDynamicFilterKind.NextWeek
                    Dim start = today.AddDays(-CInt(today.DayOfWeek) + PeriodOffset(kind, ExcelDynamicFilterKind.ThisWeek) * 7)
                    Return (start, start.AddDays(7))
                Case ExcelDynamicFilterKind.ThisMonth, ExcelDynamicFilterKind.LastMonth, ExcelDynamicFilterKind.NextMonth
                    Dim start = New DateTime(today.Year, today.Month, 1).AddMonths(PeriodOffset(kind, ExcelDynamicFilterKind.ThisMonth))
                    Return (start, start.AddMonths(1))
                Case ExcelDynamicFilterKind.ThisQuarter, ExcelDynamicFilterKind.LastQuarter, ExcelDynamicFilterKind.NextQuarter
                    Dim start = New DateTime(today.Year, ((today.Month - 1) \ 3) * 3 + 1, 1).AddMonths(PeriodOffset(kind, ExcelDynamicFilterKind.ThisQuarter) * 3)
                    Return (start, start.AddMonths(3))
                Case ExcelDynamicFilterKind.ThisYear, ExcelDynamicFilterKind.LastYear, ExcelDynamicFilterKind.NextYear
                    Dim start = New DateTime(today.Year + PeriodOffset(kind, ExcelDynamicFilterKind.ThisYear), 1, 1)
                    Return (start, start.AddYears(1))
                Case ExcelDynamicFilterKind.YearToDate
                    Return (New DateTime(today.Year, 1, 1), today.AddDays(1))
                Case Else
                    Throw New NotSupportedException("The dynamic AutoFilter type has no relative date period.")
            End Select
        End Function

        Private Shared Function PeriodOffset(kind As ExcelDynamicFilterKind, current As ExcelDynamicFilterKind) As Integer
            If kind = current Then Return 0
            Return If(CInt(kind) = CInt(current) + 1, -1, 1)
        End Function

    End Class

End Namespace
