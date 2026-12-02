Imports System.Globalization
Imports System.Xml
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Reads simple value filters for a worksheet or one of its tables.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="tableName">Name of a table, or null to read the worksheet filter.</param>
        ''' <returns>Detached filters. A filter without active criteria yields an empty list.</returns>
        ''' <exception cref="NotSupportedException">The saved filter has criteria other than a value list.</exception>
        Public Function GetValueFilters(sheetName As String, Optional tableName As String = Nothing) As IReadOnlyList(Of ExcelValueFilter)
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(sheetName)
                Dim filter = If(tableName Is Nothing, worksheet.Worksheet.GetFirstChild(Of AutoFilter)(),
                    CurrentTable(FindTableForFiltering(worksheet, tableName)).GetFirstChild(Of AutoFilter)())
                Return Array.AsReadOnly(ReadValueFilterCriteria(filter))
            End Using
        End Function

        ''' <summary>Sets the worksheet autofilter and applies its value criteria to the data rows.</summary>
        ''' <param name="range">Filter range, including the header row. Use the same range when updating existing criteria.</param>
        ''' <param name="filters">Value criteria. An empty list clears the criteria and keeps the filter dropdowns.</param>
        Public Sub SetWorksheetValueFilters(range As ExcelRange, filters As IReadOnlyList(Of ExcelValueFilter))
            ValidateFormattingRange(range)
            Dim criteria = ValidateValueFilters(range, filters)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(range.SheetName)
                Dim previous = part.Worksheet.GetFirstChild(Of AutoFilter)()
                If previous IsNot Nothing AndAlso Not String.Equals(previous.Reference?.Value, WorksheetRuleAddress(range), StringComparison.OrdinalIgnoreCase) Then
                    Throw UnsupportedOperation("Changing the range of an existing worksheet autofilter")
                End If
                EnsureNoOtherFiltersInRange(part, range, Nothing)
                Dim replacement = CreateValueAutoFilter(range, criteria, previous)
                Dim changes = PrepareValueFilterVisibility(range, ReadValueFilterCriteria(previous), criteria)
                If previous Is Nothing Then
                    part.Worksheet.AddChild(replacement)
                Else
                    part.Worksheet.ReplaceChild(replacement, previous)
                End If
                If part.Worksheet.SheetProperties Is Nothing Then part.Worksheet.AddChild(New SheetProperties())
                part.Worksheet.SheetProperties.FilterMode = criteria.Length > 0
                ApplyValueFilterVisibility(GetSheetData(part), changes)
                _changedSheets.Add(part)
                ResetCalculationDependencies()
                RecalculationRequired = True
            End Using
        End Sub

        ''' <summary>Applies simple value filters to a worksheet table.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="tableName">Name of the table.</param>
        ''' <param name="filters">Value criteria. An empty list clears existing criteria.</param>
        Public Sub SetExcelTableValueFilters(sheetName As String, tableName As String, filters As IReadOnlyList(Of ExcelValueFilter))
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim tablePart = FindTableForFiltering(part, tableName)
                Dim table = DirectCast(CurrentTable(tablePart).CloneNode(True), Table)
                If If(table.HeaderRowCount?.Value, 1UI) <> 1UI Then Throw UnsupportedOperation("Filtering a table without one header row")
                Dim previous = table.GetFirstChild(Of AutoFilter)()
                Dim range As New ExcelRange(sheetName, table.Reference.Value)
                If If(table.TotalsRowCount?.Value, 0UI) = 1UI Then
                    Dim last = range.AddressEnd
                    range.AddressEnd = New ExcelCell(sheetName, last.RowIndex - 1, last.ColumnIndex, ExcelCell.ValueTypes.All)
                End If
                Dim criteria = ValidateValueFilters(range, filters)
                EnsureNoOtherFiltersInRange(part, range, tablePart)
                Dim replacement = CreateValueAutoFilter(range, criteria, previous)
                Dim changes = PrepareValueFilterVisibility(range, ReadValueFilterCriteria(previous), criteria)
                If previous Is Nothing Then
                    table.AddChild(replacement)
                Else
                    table.ReplaceChild(replacement, previous)
                End If
                _changedTables(tablePart) = table
                ApplyValueFilterVisibility(GetSheetData(part), changes)
                _changedSheets.Add(part)
                ResetCalculationDependencies()
                RecalculationRequired = True
            End Using
        End Sub

        Private Function FindTableForFiltering(worksheet As DocumentFormat.OpenXml.Packaging.WorksheetPart, name As String) As DocumentFormat.OpenXml.Packaging.TableDefinitionPart
            Dim result = worksheet.TableDefinitionParts.SingleOrDefault(
                Function(item) String.Equals(CurrentTable(item).DisplayName?.Value, name, StringComparison.OrdinalIgnoreCase))
            If result Is Nothing Then Throw New ArgumentException("The worksheet has no table with that name.", NameOf(name))
            Return result
        End Function

        Private Sub EnsureNoOtherFiltersInRange(part As DocumentFormat.OpenXml.Packaging.WorksheetPart, range As ExcelRange,
                                                 currentTablePart As DocumentFormat.OpenXml.Packaging.TableDefinitionPart)
            Dim worksheetFilter = part.Worksheet.GetFirstChild(Of AutoFilter)()
            If currentTablePart IsNot Nothing AndAlso FilterRowsOverlap(worksheetFilter, range) Then
                Throw UnsupportedOperation("Applying table filters to rows shared with another active filter")
            End If
            If part.TableDefinitionParts.Any(Function(item) item IsNot currentTablePart AndAlso
                FilterRowsOverlap(CurrentTable(item).GetFirstChild(Of AutoFilter)(), range)) Then
                Throw UnsupportedOperation("Applying a filter to rows shared with another active table filter")
            End If
        End Sub

        Private Shared Function FilterRowsOverlap(filter As AutoFilter, range As ExcelRange) As Boolean
            If filter?.Reference Is Nothing OrElse Not filter.Elements(Of FilterColumn)().Any(Function(column) column.HasChildren) Then Return False
            Dim other As New ExcelRange(range.SheetName, filter.Reference.Value)
            Return range.AddressStart.RowIndex <= other.AddressEnd.RowIndex AndAlso other.AddressStart.RowIndex <= range.AddressEnd.RowIndex
        End Function

        Private Shared Function ReadValueFilterCriteria(filter As AutoFilter) As ExcelValueFilter()
            If filter Is Nothing Then Return Array.Empty(Of ExcelValueFilter)()
            Dim result As New List(Of ExcelValueFilter)
            For Each column In filter.Elements(Of FilterColumn)()
                If Not column.HasChildren Then Continue For
                Dim values = column.GetFirstChild(Of Filters)()
                If values Is Nothing OrElse values.ChildElements.Any(Function(item) Not TypeOf item Is Filter) Then
                    Throw New NotSupportedException("The range has filter criteria other than a value list.")
                End If
                result.Add(New ExcelValueFilter(CInt(column.ColumnId.Value), values.Elements(Of Filter)().Select(Function(item) item.Val.Value),
                                                If(values.Blank?.Value, False)))
            Next
            Return result.ToArray()
        End Function

        Private Shared Function ValidateValueFilters(range As ExcelRange, filters As IReadOnlyList(Of ExcelValueFilter)) As ExcelValueFilter()
            If filters Is Nothing Then Throw New ArgumentNullException(NameOf(filters))
            Dim seen As New HashSet(Of Integer)
            Dim width = range.AddressEnd.ColumnIndex - range.AddressStart.ColumnIndex + 1
            Dim criteria = filters.ToArray()
            For Each item In criteria
                If item Is Nothing OrElse item.ColumnIndex < 0 OrElse item.ColumnIndex >= width OrElse Not seen.Add(item.ColumnIndex) Then
                    Throw New ArgumentException("Each filter must have a unique column within the range.", NameOf(filters))
                End If
                For Each value In item.Values
                    If String.IsNullOrEmpty(value) Then Throw New ArgumentException("Use IncludeBlanks to filter empty cells.", NameOf(filters))
                    XmlConvert.VerifyXmlChars(value)
                Next
            Next
            Return criteria
        End Function

        Private Shared Function CreateValueAutoFilter(range As ExcelRange, criteria As ExcelValueFilter(), previous As AutoFilter) As AutoFilter
            Dim filter As New AutoFilter With {.Reference = WorksheetRuleAddress(range)}
            For Each item In criteria.OrderBy(Function(entry) entry.ColumnIndex)
                Dim list As New Filters With {.Blank = item.IncludeBlanks}
                For Each value In item.Values.Distinct(StringComparer.OrdinalIgnoreCase)
                    list.AppendChild(New Filter With {.Val = value})
                Next
                filter.AppendChild(New FilterColumn(list) With {.ColumnId = CUInt(item.ColumnIndex)})
            Next
            Dim sort = previous?.GetFirstChild(Of SortState)()
            If sort IsNot Nothing Then filter.AppendChild(sort.CloneNode(True))
            Return filter
        End Function

        Private Function PrepareValueFilterVisibility(range As ExcelRange, previous As ExcelValueFilter(),
                                                       criteria As ExcelValueFilter()) As List(Of (Index As Integer, Hidden As Boolean))
            Dim result As New List(Of (Index As Integer, Hidden As Boolean))
            Dim data = GetSheetData(GetWorksheetPart(range.SheetName))
            Dim oldFilters = PrepareFilterLookups(previous)
            Dim newFilters = PrepareFilterLookups(criteria)
            For rowIndex = range.AddressStart.RowIndex + 1 To range.AddressEnd.RowIndex
                Dim row = FindRow(data, rowIndex, False)
                Dim oldHidden = If(row?.Hidden?.Value, False)
                Dim keepHidden = oldHidden AndAlso ValueFiltersMatch(range, rowIndex, oldFilters)
                Dim hide = keepHidden OrElse Not ValueFiltersMatch(range, rowIndex, newFilters)
                If oldHidden <> hide Then result.Add((rowIndex, hide))
            Next
            Return result
        End Function

        Private Shared Function PrepareFilterLookups(criteria As IEnumerable(Of ExcelValueFilter)) As (Column As Integer, Values As HashSet(Of String), Blanks As Boolean)()
            Return criteria.Select(Function(item) (item.ColumnIndex, New HashSet(Of String)(item.Values, StringComparer.OrdinalIgnoreCase), item.IncludeBlanks)).ToArray()
        End Function

        Private Function ValueFiltersMatch(range As ExcelRange, row As Integer, criteria As (Column As Integer, Values As HashSet(Of String), Blanks As Boolean)()) As Boolean
            For Each item In criteria
                Dim column = range.AddressStart.ColumnIndex + item.Column
                Dim text = LookupCellFormattedText(range.SheetName, row, column)
                If Not If(String.IsNullOrEmpty(text), item.Blanks, item.Values.Contains(text)) Then Return False
            Next
            Return True
        End Function

        Private Shared Sub ApplyValueFilterVisibility(data As SheetData, changes As IEnumerable(Of (Index As Integer, Hidden As Boolean)))
            For Each item In changes
                FindRow(data, item.Index, True).Hidden = If(item.Hidden, New BooleanValue(True), Nothing)
            Next
        End Sub

        ''' <summary>Sorts the rows of a rectangular value range by one or more columns.</summary>
        ''' <param name="range">The rectangular range containing the data.</param>
        ''' <param name="keys">Sort fields in precedence order.</param>
        ''' <param name="hasHeader">True to exclude the first row from the sort.</param>
        ''' <remarks>Retains the order of tied rows and moves explicit cell styles with the values. Formula, merged, filtered, or annotated cells must be handled separately.</remarks>
        Public Sub SortRangeValues(range As ExcelRange, keys As IReadOnlyList(Of ExcelSortKey), Optional hasHeader As Boolean = True)
            ValidateFormattingRange(range)
            If keys Is Nothing Then Throw New ArgumentNullException(NameOf(keys))
            Dim fields = keys.ToArray()
            Dim first = range.AddressStart
            Dim last = range.AddressEnd
            Dim width = last.ColumnIndex - first.ColumnIndex + 1
            If fields.Length = 0 OrElse fields.Any(Function(field) field Is Nothing OrElse field.ColumnIndex < 0 OrElse field.ColumnIndex >= width) Then
                Throw New ArgumentException("Expected sort keys within the range.", NameOf(keys))
            End If
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(range.SheetName)
                Dim worksheet = part.Worksheet
                If MergedCells(range.SheetName).Any(Function(merge) IntersectsRange(merge, range)) OrElse
                    FilterRowsOverlap(worksheet.GetFirstChild(Of AutoFilter)(), range) OrElse
                    part.TableDefinitionParts.Any(Function(item) FilterRowsOverlap(CurrentTable(item).GetFirstChild(Of AutoFilter)(), range)) Then
                    Throw UnsupportedOperation("Sorting a value range with merged cells or active filters")
                End If
                Dim data = GetSheetData(part)
                Dim records As New List(Of (Row As Integer, Cells As Cell(), Values As Object()))
                Dim firstRow = first.RowIndex + If(hasHeader, 1, 0)
                For rowIndex = firstRow To last.RowIndex
                    Dim row = FindRow(data, rowIndex, False)
                    Dim cells(width - 1) As Cell
                    Dim values(width - 1) As Object
                    For offset = 0 To width - 1
                        Dim column = first.ColumnIndex + offset
                        Dim cell = FindCell(row, rowIndex, column, False)
                        If cell?.CellFormula IsNot Nothing OrElse IsGroupedFormulaCell(part, range.SheetName, rowIndex, column, cell?.CellFormula) Then
                            Throw UnsupportedOperation("Sorting cells containing formulas")
                        End If
                        If cell IsNot Nothing Then cells(offset) = DirectCast(cell.CloneNode(True), Cell)
                        values(offset) = ReadCellValue(range.SheetName, rowIndex, column, cell)
                    Next
                    records.Add((rowIndex, cells, values))
                Next
                If records.Count < 2 Then Return
                RejectSortedAnnotations(part, range)
                Dim comparer = LoadOptions.FormulaEvaluationCulture.CompareInfo
                records.Sort(
                    Function(left, right)
                        For Each field In fields
                            Dim result = CompareSortValues(left.Values(field.ColumnIndex), right.Values(field.ColumnIndex), comparer, field.Descending)
                            If result <> 0 Then Return result
                        Next
                        Return left.Row.CompareTo(right.Row)
                    End Function)
                For offset = 0 To records.Count - 1
                    Dim targetIndex = firstRow + offset
                    Dim source = records(offset)
                    If targetIndex = source.Row Then Continue For
                    Dim row = FindRow(data, targetIndex, False)
                    For cellOffset = 0 To width - 1
                        Dim column = first.ColumnIndex + cellOffset
                        Dim original = FindCell(row, targetIndex, column, False)
                        Dim replacement = source.Cells(cellOffset)
                        If replacement IsNot Nothing Then
                            replacement.CellReference = ExcelCell.LocalCellAddress(targetIndex, column)
                            row = If(row, FindRow(data, targetIndex, True))
                            original = If(original, FindCell(row, targetIndex, column, True))
                            row.ReplaceChild(replacement, original)
                        Else
                            original?.Remove()
                        End If
                    Next
                Next
                UpdateDimension(worksheet, range.SheetName, last.RowIndex, last.ColumnIndex)
                _changedSheets.Add(part)
                ResetCalculationDependencies()
                RecalculationRequired = True
            End Using
        End Sub

        Private Sub RejectSortedAnnotations(part As DocumentFormat.OpenXml.Packaging.WorksheetPart, range As ExcelRange)
            Dim notes = part.WorksheetCommentsPart?.Comments?.CommentList?.Elements(Of Comment)()
            If If(notes?.Any(Function(item) IntersectsRange(range, New ExcelRange(range.SheetName, item.Reference.Value))), False) OrElse
                part.WorksheetThreadedCommentsParts.Any() OrElse
                part.Worksheet.Descendants(Of Hyperlink)().Any(Function(item) IntersectsRange(range, New ExcelRange(range.SheetName, item.Reference.Value))) Then
                Throw UnsupportedOperation("Sorting a value range with cell notes, comments or hyperlinks")
            End If
        End Sub

        Private Shared Function CompareSortValues(left As Object, right As Object, comparer As CompareInfo, descending As Boolean) As Integer
            If left Is Nothing Then Return If(right Is Nothing, 0, 1)
            If right Is Nothing Then Return -1
            Dim firstRank = SortTypeRank(left)
            Dim secondRank = SortTypeRank(right)
            Dim result = firstRank.CompareTo(secondRank)
            If result = 0 Then
                Select Case firstRank
                    Case 0 : result = CDbl(left).CompareTo(CDbl(right))
                    Case 1 : result = comparer.Compare(CStr(left), CStr(right), CompareOptions.IgnoreCase)
                    Case 2 : result = CBool(left).CompareTo(CBool(right))
                End Select
            End If
            Return If(descending, -System.Math.Sign(result), System.Math.Sign(result))
        End Function

        Private Shared Function SortTypeRank(value As Object) As Integer
            If TypeOf value Is Double Then Return 0
            If TypeOf value Is String Then Return 1
            If TypeOf value Is Boolean Then Return 2
            Return 3
        End Function

    End Class

End Namespace
