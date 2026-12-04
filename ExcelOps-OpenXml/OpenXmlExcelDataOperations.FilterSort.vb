Imports System.Globalization
Imports System.Xml
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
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
                ValidateWorksheetFilterRange(range, previous)
                InstallWorksheetFilter(part, range, previous, CreateValueAutoFilter(range, criteria, previous))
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
                Dim previous = table.GetFirstChild(Of AutoFilter)()
                Dim range = TableFilterRange(sheetName, table)
                Dim criteria = ValidateValueFilters(range, filters)
                InstallTableFilter(part, tablePart, table, range, previous, CreateValueAutoFilter(range, criteria, previous))
            End Using
        End Sub

        Private Shared Function TableFilterRange(sheetName As String, table As Table) As ExcelRange
            If If(table.HeaderRowCount?.Value, 1UI) <> 1UI Then Throw New NotSupportedException("Filtering requires one table header row.")
            Dim range As New ExcelRange(sheetName, table.Reference.Value)
            If If(table.TotalsRowCount?.Value, 0UI) = 1UI Then
                Dim last = range.AddressEnd
                range.AddressEnd = New ExcelCell(sheetName, last.RowIndex - 1, last.ColumnIndex, ExcelCell.ValueTypes.All)
            End If
            Return range
        End Function

        Private Sub ValidateWorksheetFilterRange(range As ExcelRange, previous As AutoFilter)
            If previous IsNot Nothing AndAlso Not String.Equals(previous.Reference?.Value, WorksheetRuleAddress(range), StringComparison.OrdinalIgnoreCase) Then
                Throw UnsupportedOperation("Changing the range of an existing worksheet autofilter")
            End If
        End Sub

        Private Sub InstallWorksheetFilter(part As WorksheetPart, range As ExcelRange, previous As AutoFilter, replacement As AutoFilter,
                                           Optional referenceDate As DateTime? = Nothing, Optional candidateStyles As Stylesheet = Nothing)
            EnsureNoOtherFiltersInRange(part, range, Nothing)
            Dim advanced As ExcelRange = Nothing
            If previous Is Nothing AndAlso If(part.Worksheet.SheetProperties?.FilterMode?.Value, False) Then
                Dim saved = ReadAdvancedFilterRanges(range.SheetName)
                If saved.HasValue Then advanced = saved.Value.DataRange
            End If
            If advanced IsNot Nothing Then EnsureNoOtherFiltersInRange(part, advanced, Nothing)
            Dim changes = PrepareValueFilterVisibility(range, previous, replacement, referenceDate, candidateStyles, advanced)
            If advanced IsNot Nothing Then changes.AddRange(PrepareAdvancedFilterVisibility(part, advanced, range, Nothing))
            If previous Is Nothing Then
                part.Worksheet.AddChild(replacement)
            Else
                part.Worksheet.ReplaceChild(replacement, previous)
            End If
            If part.Worksheet.SheetProperties Is Nothing Then part.Worksheet.AddChild(New SheetProperties())
            part.Worksheet.SheetProperties.FilterMode = replacement.Elements(Of FilterColumn)().Any(Function(column) column.HasChildren)
            ApplyValueFilterVisibility(GetSheetData(part), changes)
            If candidateStyles IsNot Nothing Then _editedStyles = candidateStyles
            _changedSheets.Add(part)
            ResetCalculationDependencies()
            RecalculationRequired = True
        End Sub

        Private Sub InstallTableFilter(part As WorksheetPart, tablePart As TableDefinitionPart, table As Table,
                                       range As ExcelRange, previous As AutoFilter, replacement As AutoFilter,
                                       Optional referenceDate As DateTime? = Nothing, Optional candidateStyles As Stylesheet = Nothing)
            EnsureNoOtherFiltersInRange(part, range, tablePart)
            Dim changes = PrepareValueFilterVisibility(range, previous, replacement, referenceDate, candidateStyles)
            If previous Is Nothing Then
                table.AddChild(replacement)
            Else
                table.ReplaceChild(replacement, previous)
            End If
            _changedTables(tablePart) = table
            ApplyValueFilterVisibility(GetSheetData(part), changes)
            If candidateStyles IsNot Nothing Then _editedStyles = candidateStyles
            _changedSheets.Add(part)
            ResetCalculationDependencies()
            RecalculationRequired = True
        End Sub

        ''' <summary>Reapplies supported worksheet AutoFilter criteria to the current cell values.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <remarks>Retains hidden outline rows. Within the filter's data rows, individual hidden flags are replaced by the current filter and outline results.</remarks>
        Public Sub ReapplyWorksheetValueFilters(sheetName As String)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                ReapplyValueFilters(part, sheetName, part.Worksheet, Nothing)
            End Using
        End Sub

        ''' <summary>Reapplies supported Excel table AutoFilter criteria to the current cell values.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the table.</param>
        ''' <param name="tableName">Name of the table.</param>
        ''' <remarks>Retains hidden outline rows. Within the filter's data rows, individual hidden flags are replaced by the current filter and outline results.</remarks>
        Public Sub ReapplyExcelTableValueFilters(sheetName As String, tableName As String)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim table = FindTableForFiltering(part, tableName)
                Dim replacement = DirectCast(CurrentTable(table).CloneNode(True), Table)
                ReapplyValueFilters(part, sheetName, replacement, table)
            End Using
        End Sub

        Private Sub ReapplyValueFilters(part As WorksheetPart, sheetName As String, parent As OpenXmlCompositeElement, table As TableDefinitionPart)
            Dim filter = parent.GetFirstChild(Of AutoFilter)()
            If filter?.Reference Is Nothing OrElse Not filter.Elements(Of FilterColumn)().Any(Function(column) column.HasChildren) Then Return
            Dim range As New ExcelRange(sheetName, filter.Reference.Value)
            EnsureNoOtherFiltersInRange(part, range, table)
            Dim updated = DirectCast(filter.CloneNode(True), AutoFilter)
            Dim matches = BuildFilterRowPredicate(range, updated, refreshThresholds:=True)
            Dim data = GetSheetData(part)
            Dim outline = OutlineHiddenRows(part, range.AddressStart.RowIndex + 1, range.AddressEnd.RowIndex)
            Dim pending As New List(Of (Index As Integer, Hidden As Boolean))
            For index = range.AddressStart.RowIndex + 1 To range.AddressEnd.RowIndex
                Dim hidden = outline.Contains(index) OrElse Not matches(index)
                If If(FindRow(data, index, False)?.Hidden?.Value, False) <> hidden Then pending.Add((index, hidden))
            Next
            Dim metadataChanged = Not String.Equals(filter.OuterXml, updated.OuterXml, StringComparison.Ordinal)
            If pending.Count = 0 AndAlso Not metadataChanged Then Return
            If metadataChanged Then
                parent.ReplaceChild(updated, filter)
                If table IsNot Nothing Then _changedTables(table) = DirectCast(parent, Table)
            End If
            ApplyValueFilterVisibility(data, pending)
            _changedSheets.Add(part)
            ResetCalculationDependencies()
            RecalculationRequired = True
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
            If currentTablePart IsNot Nothing AndAlso worksheetFilter Is Nothing AndAlso If(part.Worksheet.SheetProperties?.FilterMode?.Value, False) Then
                Dim saved = ReadAdvancedFilterRanges(range.SheetName)
                If saved.HasValue AndAlso range.AddressStart.RowIndex < saved.Value.DataRange.AddressEnd.RowIndex + 1 AndAlso
                    saved.Value.DataRange.AddressStart.RowIndex < range.AddressEnd.RowIndex + 1 Then
                    Throw UnsupportedOperation("Applying table filters to rows shared with an active advanced filter")
                End If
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

        Private Function PrepareValueFilterVisibility(range As ExcelRange, previous As AutoFilter,
                                                       replacement As AutoFilter, referenceDate As DateTime?,
                                                       candidateStyles As Stylesheet, Optional priorAdvancedRange As ExcelRange = Nothing) As List(Of (Index As Integer, Hidden As Boolean))
            Dim result As New List(Of (Index As Integer, Hidden As Boolean))
            Dim data = GetSheetData(GetWorksheetPart(range.SheetName))
            Dim oldFilters = BuildFilterRowPredicate(range, previous)
            Dim newFilters = BuildFilterRowPredicate(range, replacement, refreshThresholds:=True, referenceDate:=referenceDate, candidateStyles:=candidateStyles)
            Dim outline = OutlineHiddenRows(GetWorksheetPart(range.SheetName), range.AddressStart.RowIndex + 1, range.AddressEnd.RowIndex)
            For rowIndex = range.AddressStart.RowIndex + 1 To range.AddressEnd.RowIndex
                Dim row = FindRow(data, rowIndex, False)
                Dim oldHidden = If(row?.Hidden?.Value, False)
                Dim inPriorAdvanced = priorAdvancedRange IsNot Nothing AndAlso rowIndex > priorAdvancedRange.AddressStart.RowIndex AndAlso
                    rowIndex <= priorAdvancedRange.AddressEnd.RowIndex
                Dim keepHidden = oldHidden AndAlso Not inPriorAdvanced AndAlso oldFilters(rowIndex)
                Dim hide = keepHidden OrElse outline.Contains(rowIndex) OrElse Not newFilters(rowIndex)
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
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(range.SheetName)
                If FilterRowsOverlap(part.Worksheet.GetFirstChild(Of AutoFilter)(), range) OrElse
                    part.TableDefinitionParts.Any(Function(item) FilterRowsOverlap(CurrentTable(item).GetFirstChild(Of AutoFilter)(), range)) Then
                    Throw UnsupportedOperation("Sorting a value range with active filters")
                End If
                ApplyRangeSort(part, range, keys, hasHeader, leftToRight:=False, matchCase:=False, valuesOnly:=True)
            End Using
        End Sub

        ''' <summary>Sorts the visible rows or columns of a worksheet range and saves the sort definition.</summary>
        ''' <param name="range">Rectangular range, including the header when present.</param>
        ''' <param name="keys">Positional fields in precedence order, measured from the first column or, for a left-to-right sort, first row.</param>
        ''' <param name="hasHeader">Whether to exclude the first row or, for a left-to-right sort, first column.</param>
        ''' <param name="leftToRight">Whether to rearrange columns according to values in the key rows.</param>
        ''' <param name="matchCase">Whether text comparisons distinguish letter case.</param>
        ''' <remarks>Sorts ordinary formulas using cached key results and adjusts relative references in moved formulas. References elsewhere stay at their original coordinates. Use <see cref="SortExcelTable"/> for table data.</remarks>
        Public Sub SortRange(range As ExcelRange, keys As IReadOnlyList(Of ExcelSortKey), Optional hasHeader As Boolean = True,
                             Optional leftToRight As Boolean = False, Optional matchCase As Boolean = False)
            SortRange(range, keys, Nothing, hasHeader, leftToRight, matchCase)
        End Sub

        ''' <inheritdoc cref="SortRange(ExcelRange, IReadOnlyList(Of ExcelSortKey), Boolean, Boolean, Boolean)"/>
        ''' <param name="comparisonCulture">Culture for text comparisons, or null to use the workbook's formula evaluation culture.</param>
        Public Sub SortRange(range As ExcelRange, keys As IReadOnlyList(Of ExcelSortKey), comparisonCulture As CultureInfo,
                             Optional hasHeader As Boolean = True, Optional leftToRight As Boolean = False, Optional matchCase As Boolean = False)
            ValidateFormattingRange(range)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(range.SheetName)
                If part.TableDefinitionParts.Any(Function(item) IntersectsRange(range, New ExcelRange(range.SheetName, CurrentTable(item).Reference.Value))) Then
                    Throw UnsupportedOperation("Sorting a worksheet range that overlaps an Excel table. Use SortExcelTable")
                End If
                If part.TableDefinitionParts.Any(Function(item) FilterRowsOverlap(CurrentTable(item).GetFirstChild(Of AutoFilter)(), range)) Then
                    Throw UnsupportedOperation("Sorting rows shared with another active table filter")
                End If
                Dim filter = part.Worksheet.GetFirstChild(Of AutoFilter)()
                Dim hasMatchingFilter = filter IsNot Nothing AndAlso
                    String.Equals(filter.Reference?.Value?.Replace("$", ""), WorksheetRuleAddress(range), StringComparison.OrdinalIgnoreCase)
                If FilterRowsOverlap(filter, range) AndAlso (Not hasMatchingFilter OrElse leftToRight OrElse Not hasHeader) Then
                    Throw UnsupportedOperation("Sorting a range that only partially matches an active worksheet filter or uses a different orientation")
                End If
                Dim sortInFilter = hasMatchingFilter AndAlso Not leftToRight
                Dim priorRangeSort As SortState = Nothing
                If sortInFilter Then
                    BuildFilterRowPredicate(range, filter)
                    Dim oldState = part.Worksheet.GetFirstChild(Of SortState)()
                    If oldState?.Reference IsNot Nothing AndAlso IntersectsRange(range, New ExcelRange(range.SheetName, oldState.Reference.Value)) Then
                        priorRangeSort = oldState
                    End If
                End If
                Dim state = ApplyRangeSort(part, range, keys, hasHeader, leftToRight, matchCase, valuesOnly:=False, comparisonCulture:=comparisonCulture)
                If state Is Nothing Then Return
                If sortInFilter Then
                    ReplaceSortState(filter, state)
                    priorRangeSort?.Remove()
                Else
                    ReplaceSortState(part.Worksheet, state)
                End If
            End Using
        End Sub

        ''' <summary>Sorts the visible data rows of an Excel table and saves the sort definition.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the table.</param>
        ''' <param name="tableName">Name of the table.</param>
        ''' <param name="keys">Column names or zero-based column offsets in precedence order.</param>
        ''' <param name="matchCase">Whether text comparisons distinguish letter case.</param>
        ''' <remarks>Preserves the table header, totals, and supported AutoFilter criteria. Sorts ordinary formulas using cached key results and adjusts relative references in moved formulas.</remarks>
        Public Sub SortExcelTable(sheetName As String, tableName As String, keys As IReadOnlyList(Of ExcelSortKey),
                                  Optional matchCase As Boolean = False)
            SortExcelTable(sheetName, tableName, keys, Nothing, matchCase)
        End Sub

        ''' <inheritdoc cref="SortExcelTable(String, String, IReadOnlyList(Of ExcelSortKey), Boolean)"/>
        ''' <param name="comparisonCulture">Culture for text comparisons, or null to use the workbook's formula evaluation culture.</param>
        Public Sub SortExcelTable(sheetName As String, tableName As String, keys As IReadOnlyList(Of ExcelSortKey),
                                  comparisonCulture As CultureInfo, Optional matchCase As Boolean = False)
            If keys Is Nothing Then Throw New ArgumentNullException(NameOf(keys))
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim tablePart = FindTableForFiltering(part, tableName)
                Dim table = DirectCast(CurrentTable(tablePart).CloneNode(True), Table)
                Dim tableRange As New ExcelRange(sheetName, table.Reference.Value)
                Dim headerCount = If(table.HeaderRowCount?.Value, 1UI)
                Dim totalCount = If(table.TotalsRowCount?.Value, 0UI)
                If headerCount > 1UI OrElse totalCount > 1UI Then Throw UnsupportedOperation("Sorting a table with multiple header or total rows")
                Dim last = tableRange.AddressEnd
                If last.RowIndex - CInt(totalCount) < tableRange.AddressStart.RowIndex Then Return
                tableRange.AddressEnd = New ExcelCell(sheetName, last.RowIndex - CInt(totalCount), last.ColumnIndex, ExcelCell.ValueTypes.All)
                EnsureNoOtherFiltersInRange(part, tableRange, tablePart)
                Dim filter = table.GetFirstChild(Of AutoFilter)()
                BuildFilterRowPredicate(tableRange, filter)
                Dim names = table.GetFirstChild(Of TableColumns)().Elements(Of TableColumn)().Select(Function(column) column.Name.Value).ToArray()
                Dim state = ApplyRangeSort(part, tableRange, keys, headerCount = 1UI, leftToRight:=False, matchCase:=matchCase,
                                           valuesOnly:=False, comparisonCulture:=comparisonCulture, columnNames:=names)
                If state Is Nothing Then Return
                ReplaceSortState(table, state)
                Dim oldState = filter?.GetFirstChild(Of SortState)()
                oldState?.Remove()
                _changedTables(tablePart) = table
            End Using
        End Sub

        Private Shared Sub ReplaceSortState(parent As OpenXmlCompositeElement, state As SortState)
            Dim previous = parent.GetFirstChild(Of SortState)()
            If previous Is Nothing Then
                parent.AddChild(state)
            Else
                parent.ReplaceChild(state, previous)
            End If
        End Sub

        Private Function ApplyRangeSort(part As WorksheetPart, range As ExcelRange, keys As IReadOnlyList(Of ExcelSortKey), hasHeader As Boolean,
                                        leftToRight As Boolean, matchCase As Boolean, valuesOnly As Boolean,
                                        Optional comparisonCulture As CultureInfo = Nothing, Optional columnNames As String() = Nothing) As SortState
            If keys Is Nothing Then Throw New ArgumentNullException(NameOf(keys))
            Dim first = range.AddressStart
            Dim last = range.AddressEnd
            Dim start = If(leftToRight, first.ColumnIndex, first.RowIndex) + If(hasHeader, 1, 0)
            Dim finish = If(leftToRight, last.ColumnIndex, last.RowIndex)
            Dim perpendicular = If(leftToRight, first.RowIndex, first.ColumnIndex)
            Dim width = If(leftToRight, last.RowIndex, last.ColumnIndex) - perpendicular + 1
            Dim culture = If(comparisonCulture, LoadOptions.FormulaEvaluationCulture)
            Dim fields = ResolveSortFields(keys, width, columnNames, culture, matchCase, valuesOnly)
            Dim worksheet = part.Worksheet
            If MergedCells(range.SheetName).Any(Function(merge) IntersectsRange(merge, range)) Then
                Throw UnsupportedOperation("Sorting a range with merged cells")
            End If
            If Not valuesOnly Then ValidateAdvancedSortRange(part, range, start, finish, leftToRight, fields.Any(Function(field) field.Key.Criterion <> ExcelSortCriterion.Value))
            Dim data = GetSheetData(part)
            Dim hiddenColumns As Column() = Nothing
            If leftToRight Then
                Dim columnGroups = worksheet.Elements(Of Columns)().ToArray()
                If columnGroups.Length > 1 Then Throw UnsupportedOperation("Sorting columns with multiple column layout groups")
                hiddenColumns = ReadColumnLayouts(columnGroups.SingleOrDefault())
            End If
            Dim targets As New List(Of Integer)
            Dim records As New List(Of (Position As Integer, Cells As Cell(), Values As Object()))
            Dim dateOffset = If(If(WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False), 1462, 0)
            Dim useDisplay = fields.Any(Function(field) field.Key.Criterion <> ExcelSortCriterion.Value)
            Dim palette = If(useDisplay, GetThemePalette(), Nothing)
            Dim rules = If(useDisplay, ReadConditionalDisplayRules(worksheet, range.SheetName), Nothing)
            Dim calculation As FormulaCalculation = Nothing
            Dim sharedGroups As Dictionary(Of UInteger, SharedFormulaGroup) = Nothing
            Dim checkedSharedGroups As New HashSet(Of UInteger)
            For index = start To finish
                If Not valuesOnly AndAlso If(leftToRight, If(hiddenColumns(index)?.Hidden?.Value, False), If(FindRow(data, index, False)?.Hidden?.Value, False)) Then Continue For
                targets.Add(index)
            Next
            For Each index In targets
                Dim cells(width - 1) As Cell
                Dim values(fields.Length - 1) As Object
                For offset = 0 To width - 1
                    Dim rowIndex = If(leftToRight, perpendicular + offset, index)
                    Dim column = If(leftToRight, index, perpendicular + offset)
                    Dim cell = FindCell(FindRow(data, rowIndex, False), rowIndex, column, False)
                    If IsGroupedFormulaCell(part, range.SheetName, rowIndex, column, cell?.CellFormula, includeShared:=valuesOnly) OrElse
                       (valuesOnly AndAlso cell?.CellFormula IsNot Nothing) Then Throw UnsupportedOperation("Sorting this range would move a formula unsupported by the requested sort")
                    If cell IsNot Nothing Then cells(offset) = DirectCast(cell.CloneNode(True), Cell)
                    Dim copiedFormula = cells(offset)?.CellFormula
                    If If(copiedFormula?.FormulaType?.Value, CellFormulaValues.Normal) = CellFormulaValues.Shared Then
                        If sharedGroups Is Nothing Then sharedGroups = ReadSharedFormulaGroups(data.Descendants(Of Cell)())
                        If copiedFormula.SharedIndex Is Nothing Then Throw New IO.InvalidDataException("A shared formula has no group index.")
                        Dim group As SharedFormulaGroup = Nothing
                        If Not sharedGroups.TryGetValue(copiedFormula.SharedIndex.Value, group) Then
                            Throw New IO.InvalidDataException("A shared formula has no anchor.")
                        End If
                        If checkedSharedGroups.Add(copiedFormula.SharedIndex.Value) Then
                            Dim firstPosition = If(leftToRight, group.First.Column, group.First.Row)
                            Dim lastPosition = If(leftToRight, group.Last.Column, group.Last.Row)
                            If targets.BinarySearch(firstPosition) < 0 OrElse
                               targets.BinarySearch(lastPosition) <> targets.BinarySearch(firstPosition) + lastPosition - firstPosition OrElse
                               If(leftToRight, group.First.Row, group.First.Column) < perpendicular OrElse
                               If(leftToRight, group.Last.Row, group.Last.Column) >= perpendicular + width Then
                                Throw UnsupportedOperation("Sorting only part of a shared formula group or a group with hidden detail")
                            End If
                        End If
                        Dim text = ResolveSharedFormulaText(copiedFormula, sharedGroups, range.SheetName, rowIndex, column, Nothing, True)
                        MakeIndividualFormula(copiedFormula, text)
                    End If
                    If valuesOnly Then ReadCellValue(range.SheetName, rowIndex, column, cell)
                Next
                For fieldIndex = 0 To fields.Length - 1
                    Dim field = fields(fieldIndex)
                    Dim rowIndex = If(leftToRight, perpendicular + field.Offset, index)
                    Dim column = If(leftToRight, index, perpendicular + field.Offset)
                    If field.Key.Criterion = ExcelSortCriterion.Value Then
                        Dim cell = cells(field.Offset)
                        Dim value = ReadCellValue(range.SheetName, rowIndex, column, cell)
                        If Not valuesOnly AndAlso cell?.DataType?.Value = CellValues.Error Then value = New FormulaError(CStr(value))
                        If Not valuesOnly AndAlso TypeOf value Is DateTime Then
                            Dim dateValue = DirectCast(value, DateTime)
                            Dim serial = dateValue.ToOADate()
                            value = serial - If(dateOffset = 0 AndAlso dateValue < New DateTime(1900, 3, 1), 1, dateOffset)
                        End If
                        values(fieldIndex) = value
                    Else
                        values(fieldIndex) = ReadVisualSortKey(New ExcelCell(range.SheetName, rowIndex, column, ExcelCell.ValueTypes.All),
                                                               field.Key, palette, rules, calculation)
                    End If
                Next
                records.Add((index, cells, values))
            Next
            If records.Count < 2 AndAlso (valuesOnly OrElse start > finish) Then Return Nothing
            RejectSortedAnnotations(part, range)
            Dim styles As Stylesheet = Nothing
            Dim state = If(valuesOnly, Nothing, CreateRangeSortState(start, finish, perpendicular, width, leftToRight, matchCase, fields, styles))
            If records.Count < 2 Then
                If styles IsNot Nothing Then _editedStyles = styles
                _changedSheets.Add(part)
                Return state
            End If
            Dim comparer = culture.CompareInfo
            records.Sort(
                Function(left, right)
                    For fieldIndex = 0 To fields.Length - 1
                        Dim result = CompareSortField(fields(fieldIndex), left.Values(fieldIndex), right.Values(fieldIndex), comparer, matchCase)
                        If result <> 0 Then Return result
                    Next
                    Return left.Position.CompareTo(right.Position)
                End Function)
            ' Translate and validate every moved formula before changing any worksheet cell.
            Dim tableNames As HashSet(Of String) = Nothing
            For index = 0 To records.Count - 1
                Dim source = records(index)
                Dim delta = targets(index) - source.Position
                If delta = 0 Then Continue For
                For Each cell In source.Cells
                    If cell?.CellFormula Is Nothing Then Continue For
                    If tableNames Is Nothing Then
                        tableNames = WorkbookPart.WorksheetParts.SelectMany(Function(item) item.TableDefinitionParts).
                            Select(Function(item) CurrentTable(item).DisplayName.Value).ToHashSet(StringComparer.OrdinalIgnoreCase)
                    End If
                    cell.CellFormula.Text = RewriteFormula(cell.CellFormula.Text, range.SheetName, range.SheetName, Nothing, Nothing, False, tableNames,
                        copyRowOffset:=If(leftToRight, 0, delta), copyColumnOffset:=If(leftToRight, delta, 0), allowSpillReferences:=True)
                    cell.CellValue = Nothing
                Next
            Next
            For index = 0 To records.Count - 1
                Dim target = targets(index)
                Dim source = records(index)
                If source.Position = target AndAlso sharedGroups Is Nothing Then Continue For
                For offset = 0 To width - 1
                    Dim rowIndex = If(leftToRight, perpendicular + offset, target)
                    Dim column = If(leftToRight, target, perpendicular + offset)
                    Dim row = FindRow(data, rowIndex, False)
                    Dim original = FindCell(row, rowIndex, column, False)
                    If source.Position = target AndAlso If(original?.CellFormula?.FormulaType?.Value, CellFormulaValues.Normal) <>
                        CellFormulaValues.Shared Then Continue For
                    Dim replacement = source.Cells(offset)
                    WriteRangeCellCopy(data, rowIndex, column, replacement)
                Next
            Next
            UpdateDimension(worksheet, range.SheetName, last.RowIndex, last.ColumnIndex)
            If sharedGroups IsNot Nothing Then InvalidateGroupedFormulaRanges(part)
            If styles IsNot Nothing Then _editedStyles = styles
            _changedSheets.Add(part)
            ResetCalculationDependencies()
            RecalculationRequired = True
            Return state
        End Function

        Private Sub ValidateAdvancedSortRange(part As WorksheetPart, range As ExcelRange, first As Integer, last As Integer,
                                              leftToRight As Boolean, allowUniformConditionalRules As Boolean,
                                              Optional operation As String = "Sorting")
            Dim worksheet = part.Worksheet
            If If(worksheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) Then Throw UnsupportedOperation(operation & " in a protected worksheet")
            Dim validations = worksheet.Elements(Of DataValidations)().SelectMany(Function(group) group.Elements(Of DataValidation)())
            For Each reference In validations.SelectMany(Function(item) If(item.SequenceOfReferences?.InnerText, "").Split({" "c}, StringSplitOptions.RemoveEmptyEntries))
                If IntersectsRange(range, New ExcelRange(range.SheetName, reference)) Then Throw UnsupportedOperation(operation & " with data validation")
            Next
            If worksheet.Descendants(Of DocumentFormat.OpenXml.Office2010.Excel.DataValidation)().Any() OrElse
               worksheet.Descendants(Of DocumentFormat.OpenXml.Office2010.Excel.ConditionalFormatting)().Any() Then
                Throw UnsupportedOperation(operation & " with extended data validation or conditional formatting")
            End If
            For Each rule In worksheet.Elements(Of ConditionalFormatting)()
                For Each reference In If(rule.SequenceOfReferences?.InnerText, "").Split({" "c}, StringSplitOptions.RemoveEmptyEntries)
                    Dim bounds As New ExcelRange(range.SheetName, reference)
                    If Not IntersectsRange(range, bounds) Then Continue For
                    Dim low = If(leftToRight, bounds.AddressStart.ColumnIndex, bounds.AddressStart.RowIndex)
                    Dim high = If(leftToRight, bounds.AddressEnd.ColumnIndex, bounds.AddressEnd.RowIndex)
                    If Not allowUniformConditionalRules OrElse low > first OrElse high < last Then
                        Throw UnsupportedOperation(operation & " with conditional formatting that cannot be retained")
                    End If
                Next
            Next
            If part.PivotTableParts.Any(Function(pivot) pivot.PivotTableDefinition.Location?.Reference IsNot Nothing AndAlso
                IntersectsRange(range, New ExcelRange(range.SheetName, pivot.PivotTableDefinition.Location.Reference.Value))) Then
                Throw UnsupportedOperation(operation & " across an existing PivotTable")
            End If
        End Sub

        Private Function CreateRangeSortState(first As Integer, last As Integer, perpendicular As Integer, width As Integer,
                                             leftToRight As Boolean, matchCase As Boolean, fields As ResolvedSortField(),
                                             ByRef styles As Stylesheet) As SortState
            Dim area = Function(startField As Integer, endField As Integer) As String
                           Dim start = If(leftToRight, ExcelCell.LocalCellAddress(startField, first), ExcelCell.LocalCellAddress(first, startField))
                           Dim finish = If(leftToRight, ExcelCell.LocalCellAddress(endField, last), ExcelCell.LocalCellAddress(last, endField))
                           Return start & ":" & finish
                       End Function
            Dim state As New SortState With {.Reference = area(perpendicular, perpendicular + width - 1)}
            If leftToRight Then state.ColumnSort = True
            If matchCase Then state.CaseSensitive = True
            For Each field In fields
                Dim index = perpendicular + field.Offset
                Dim condition As New SortCondition With {.Reference = area(index, index)}
                WriteSortKeyCondition(condition, field.Key, styles)
                state.AppendChild(condition)
            Next
            Return state
        End Function

        Private Shared Sub WriteRangeCellCopy(data As SheetData, rowIndex As Integer, columnIndex As Integer, replacement As Cell)
            Dim row = FindRow(data, rowIndex, False)
            Dim original = FindCell(row, rowIndex, columnIndex, False)
            If replacement Is Nothing Then
                original?.Remove()
            Else
                replacement.CellReference = ExcelCell.LocalCellAddress(rowIndex, columnIndex)
                row = If(row, FindRow(data, rowIndex, True))
                original = If(original, FindCell(row, rowIndex, columnIndex, True))
                row.ReplaceChild(replacement, original)
            End If
        End Sub

        Private Sub RejectSortedAnnotations(part As DocumentFormat.OpenXml.Packaging.WorksheetPart, range As ExcelRange,
                                             Optional operation As String = "Sorting a value range")
            Dim notes = part.WorksheetCommentsPart?.Comments?.CommentList?.Elements(Of Comment)()
            If If(notes?.Any(Function(item) IntersectsRange(range, New ExcelRange(range.SheetName, item.Reference.Value))), False) OrElse
                part.WorksheetThreadedCommentsParts.Any() OrElse
                part.Worksheet.Descendants(Of Hyperlink)().Any(Function(item) IntersectsRange(range, New ExcelRange(range.SheetName, item.Reference.Value))) Then
                Throw UnsupportedOperation(operation & " with cell notes, comments or hyperlinks")
            End If
        End Sub

        Private Shared Function CompareSortValues(left As Object, right As Object, comparer As CompareInfo, descending As Boolean,
                                                  Optional matchCase As Boolean = False) As Integer
            If left Is Nothing Then Return If(right Is Nothing, 0, 1)
            If right Is Nothing Then Return -1
            Dim firstRank = SortTypeRank(left)
            Dim secondRank = SortTypeRank(right)
            Dim result = firstRank.CompareTo(secondRank)
            If result = 0 Then
                Select Case firstRank
                    Case 0 : result = CDbl(left).CompareTo(CDbl(right))
                    Case 1 : result = comparer.Compare(CStr(left), CStr(right), If(matchCase, CompareOptions.None, CompareOptions.IgnoreCase))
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
