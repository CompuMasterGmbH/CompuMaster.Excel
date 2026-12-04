Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Groups consecutive whole rows, adding one outline level.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="firstRow">First zero-based detail row.</param>
        ''' <param name="lastRow">Last zero-based detail row, inclusive.</param>
        Public Sub GroupRows(sheetName As String, firstRow As Integer, lastRow As Integer)
            ChangeOutline(sheetName, False, OutlineEdit.Group, firstRow, lastRow)
        End Sub

        ''' <summary>Groups consecutive whole columns, adding one outline level.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="firstColumn">First zero-based detail column.</param>
        ''' <param name="lastColumn">Last zero-based detail column, inclusive.</param>
        Public Sub GroupColumns(sheetName As String, firstColumn As Integer, lastColumn As Integer)
            ChangeOutline(sheetName, True, OutlineEdit.Group, firstColumn, lastColumn)
        End Sub

        ''' <summary>Removes the specified row group and retains any nested groups.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="firstRow">First zero-based detail row of the group.</param>
        ''' <param name="lastRow">Last zero-based detail row of the group, inclusive.</param>
        Public Sub UngroupRows(sheetName As String, firstRow As Integer, lastRow As Integer)
            ChangeOutline(sheetName, False, OutlineEdit.Ungroup, firstRow, lastRow)
        End Sub

        ''' <summary>Removes the specified column group and retains any nested groups.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="firstColumn">First zero-based detail column of the group.</param>
        ''' <param name="lastColumn">Last zero-based detail column of the group, inclusive.</param>
        Public Sub UngroupColumns(sheetName As String, firstColumn As Integer, lastColumn As Integer)
            ChangeOutline(sheetName, True, OutlineEdit.Ungroup, firstColumn, lastColumn)
        End Sub

        ''' <summary>Expands or collapses a row group.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="firstRow">First zero-based detail row of the group.</param>
        ''' <param name="lastRow">Last zero-based detail row of the group, inclusive.</param>
        ''' <param name="collapsed">Whether to hide the detail rows.</param>
        Public Sub SetRowGroupCollapsed(sheetName As String, firstRow As Integer, lastRow As Integer, collapsed As Boolean)
            ChangeOutline(sheetName, False, If(collapsed, OutlineEdit.Collapse, OutlineEdit.Expand), firstRow, lastRow)
        End Sub

        ''' <summary>Expands or collapses a column group.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="firstColumn">First zero-based detail column of the group.</param>
        ''' <param name="lastColumn">Last zero-based detail column of the group, inclusive.</param>
        ''' <param name="collapsed">Whether to hide the detail columns.</param>
        Public Sub SetColumnGroupCollapsed(sheetName As String, firstColumn As Integer, lastColumn As Integer, collapsed As Boolean)
            ChangeOutline(sheetName, True, If(collapsed, OutlineEdit.Collapse, OutlineEdit.Expand), firstColumn, lastColumn)
        End Sub

        ''' <summary>Shows row detail through the specified Excel outline depth.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="levels">Visible depth from 1 (summary only) to 8 (all detail).</param>
        Public Sub ShowRowOutlineLevels(sheetName As String, levels As Integer)
            ChangeOutline(sheetName, False, OutlineEdit.ShowLevels, levels:=levels)
        End Sub

        ''' <summary>Shows column detail through the specified Excel outline depth.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="levels">Visible depth from 1 (summary only) to 8 (all detail).</param>
        Public Sub ShowColumnOutlineLevels(sheetName As String, levels As Integer)
            ChangeOutline(sheetName, True, OutlineEdit.ShowLevels, levels:=levels)
        End Sub

        ''' <summary>Clears the row outline and shows detail hidden by the outline.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        Public Sub ClearRowOutline(sheetName As String)
            ChangeOutline(sheetName, False, OutlineEdit.Clear)
        End Sub

        ''' <summary>Clears the column outline and shows detail hidden by the outline.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        Public Sub ClearColumnOutline(sheetName As String)
            ChangeOutline(sheetName, True, OutlineEdit.Clear)
        End Sub

        ''' <summary>Reads the worksheet's summary placement and outline symbol visibility.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>Summary placement and effective symbol visibility for the first workbook view.</returns>
        Public Function GetWorksheetOutlineSettings(sheetName As String) As (SummaryBelow As Boolean, SummaryRight As Boolean, ShowSymbols As Boolean)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim settings = part.Worksheet.SheetProperties?.OutlineProperties
                Dim view = GetWorksheetView(part, 0UI, False)
                Return (If(settings?.SummaryBelow?.Value, True), If(settings?.SummaryRight?.Value, True),
                        If(view?.ShowOutlineSymbols?.Value, If(settings?.ShowOutlineSymbols?.Value, True)))
            End Using
        End Function

        ''' <summary>Reads whether a worksheet row carries a collapsed outline marker.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="rowIndex">Zero-based index of the summary row.</param>
        ''' <returns>Whether Excel stores a collapsed marker on that row.</returns>
        Public Function GetRowOutlineCollapsedMarker(sheetName As String, rowIndex As Integer) As Boolean
            ValidateCoordinates(rowIndex, 0)
            Using LockWorkbookOperation()
                Return If(FindRow(GetSheetData(GetWorksheetPart(sheetName)), rowIndex, False)?.Collapsed?.Value, False)
            End Using
        End Function

        ''' <summary>Reads whether a worksheet column carries a collapsed outline marker.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="columnIndex">Zero-based index of the summary column.</param>
        ''' <returns>Whether Excel stores a collapsed marker on that column.</returns>
        Public Function GetColumnOutlineCollapsedMarker(sheetName As String, columnIndex As Integer) As Boolean
            ValidateCoordinates(0, columnIndex)
            Using LockWorkbookOperation()
                Dim index = CUInt(columnIndex + 1)
                Dim layout = GetWorksheetPart(sheetName).Worksheet.Elements(Of Columns)().
                    SelectMany(Function(group) group.Elements(Of Column)()).
                    FirstOrDefault(Function(column) column.Min.Value <= index AndAlso index <= column.Max.Value)
                Return If(layout?.Collapsed?.Value, False)
            End Using
        End Function

        ''' <summary>Changes where groups display their summaries and whether outline controls are visible.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="summaryBelow">Whether summary rows follow their details, or null to retain the setting.</param>
        ''' <param name="summaryRight">Whether summary columns follow their details, or null to retain the setting.</param>
        ''' <param name="showSymbols">Whether to display the outline controls in the first workbook view, or null to retain the setting.</param>
        ''' <exception cref="NotSupportedException">A change in summary placement would move the control of a collapsed group.</exception>
        Public Sub SetWorksheetOutlineSettings(sheetName As String, Optional summaryBelow As Boolean? = Nothing,
                                               Optional summaryRight As Boolean? = Nothing, Optional showSymbols As Boolean? = Nothing)
            If Not summaryBelow.HasValue AndAlso Not summaryRight.HasValue AndAlso Not showSymbols.HasValue Then Return
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim worksheet = part.Worksheet
                Dim properties = worksheet.SheetProperties
                Dim outline = properties?.OutlineProperties
                If summaryBelow.HasValue AndAlso summaryBelow.Value <> If(outline?.SummaryBelow?.Value, True) AndAlso
                   GetSheetData(part).Elements(Of Row)().Any(Function(row) If(row.Collapsed?.Value, False)) Then
                    Throw UnsupportedOperation("Changing summary row position while row groups are collapsed")
                End If
                If summaryRight.HasValue AndAlso summaryRight.Value <> If(outline?.SummaryRight?.Value, True) AndAlso
                   worksheet.Elements(Of Columns)().SelectMany(Function(group) group.Elements(Of Column)()).
                       Any(Function(column) If(column.Collapsed?.Value, False)) Then
                    Throw UnsupportedOperation("Changing summary column position while column groups are collapsed")
                End If
                If properties Is Nothing Then
                    properties = New SheetProperties()
                    worksheet.AddChild(properties)
                End If
                If outline Is Nothing Then
                    outline = New OutlineProperties()
                    properties.OutlineProperties = outline
                End If
                If summaryBelow.HasValue Then outline.SummaryBelow = summaryBelow.Value
                If summaryRight.HasValue Then outline.SummaryRight = summaryRight.Value
                If showSymbols.HasValue Then
                    outline.ShowOutlineSymbols = showSymbols.Value
                    GetOrCreateFirstWorkbookView()
                    GetWorksheetView(part, 0UI, True).ShowOutlineSymbols = showSymbols.Value
                End If
                _changedSheets.Add(part)
            End Using
        End Sub

        Private Enum OutlineEdit
            Group
            Ungroup
            Collapse
            Expand
            ShowLevels
            Clear
            ApplyFormulaLevels
        End Enum

        Private Structure OutlinePosition
            Friend Level As Integer
            Friend Hidden As Boolean
            Friend Collapsed As Boolean
        End Structure

        Private Sub ChangeOutline(sheetName As String, byColumn As Boolean, edit As OutlineEdit,
                                  Optional first As Integer = 0, Optional last As Integer = 0, Optional levels As Integer = 0,
                                  Optional formulaLevels As IReadOnlyDictionary(Of Integer, Integer) = Nothing)
            Dim limit = If(byColumn, ColumnCount, RowCount)
            If first < 0 OrElse first >= limit Then Throw New ArgumentOutOfRangeException(NameOf(first))
            If last < first OrElse last >= limit Then Throw New ArgumentOutOfRangeException(NameOf(last))
            If edit = OutlineEdit.ShowLevels AndAlso (levels < 1 OrElse levels > 8) Then Throw New ArgumentOutOfRangeException(NameOf(levels))

            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim worksheet = part.Worksheet
                If If(worksheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) Then Throw UnsupportedOperation("Changing the outline of a protected worksheet")
                Dim summary = worksheet.SheetProperties?.OutlineProperties
                Dim summaryAfter = If(byColumn, If(summary?.SummaryRight?.Value, True), If(summary?.SummaryBelow?.Value, True))
                Dim columns As Columns = Nothing
                Dim layouts As Column() = Nothing
                Dim data As SheetData = Nothing
                Dim rows As Dictionary(Of Integer, Row) = Nothing
                Dim extent = last
                If byColumn Then
                    Dim groups = worksheet.Elements(Of Columns)().ToArray()
                    If groups.Length > 1 Then Throw UnsupportedOperation("Changing outlines in a worksheet with multiple column layout groups")
                    columns = groups.SingleOrDefault()
                    layouts = ReadColumnLayouts(columns)
                    extent = System.Math.Max(extent, Array.FindLastIndex(layouts, Function(column) column IsNot Nothing))
                Else
                    data = GetSheetData(part)
                    rows = data.Elements(Of Row)().Where(Function(row) row.RowIndex IsNot Nothing).
                        ToDictionary(Function(row) CInt(row.RowIndex.Value) - 1)
                    extent = System.Math.Max(extent, rows.Keys.DefaultIfEmpty(0).Max())
                End If
                If extent >= limit Then Throw UnsupportedOperation("Changing an outline outside the worksheet bounds")
                Dim original(System.Math.Min(extent + 1, limit - 1)) As OutlinePosition
                If byColumn Then
                    For index = 0 To extent
                        Dim column = layouts(index)
                        original(index) = New OutlinePosition With {
                            .Level = If(column?.OutlineLevel?.Value, CByte(0)),
                            .Hidden = If(column?.Hidden?.Value, False), .Collapsed = If(column?.Collapsed?.Value, False)
                        }
                    Next
                Else
                    For Each item In rows
                        Dim row = item.Value
                        original(item.Key) = New OutlinePosition With {
                            .Level = If(row.OutlineLevel?.Value, CByte(0)),
                            .Hidden = If(row.Hidden?.Value, False), .Collapsed = If(row.Collapsed?.Value, False)
                        }
                    Next
                End If
                Dim changed = PrepareOutlineChange(original, summaryAfter, edit, first, last, levels, formulaLevels)
                If changed Is Nothing Then Return
                If Not byColumn Then PreserveOutlineFilterVisibility(part, sheetName, original, changed)
                For index = 0 To changed.Length - 1
                    Dim position = changed(index)
                    If position.Level = original(index).Level AndAlso position.Hidden = original(index).Hidden AndAlso
                       position.Collapsed = original(index).Collapsed Then Continue For
                    Dim levelFlag = If(position.Level = 0, Nothing, New ByteValue(CByte(position.Level)))
                    Dim hiddenFlag = If(position.Hidden, New BooleanValue(True), Nothing)
                    Dim collapsedFlag = If(position.Collapsed, New BooleanValue(True), Nothing)
                    If byColumn Then
                        Dim column = If(DirectCast(layouts(index)?.CloneNode(False), Column), New Column())
                        column.OutlineLevel = levelFlag
                        column.Hidden = hiddenFlag
                        column.Collapsed = collapsedFlag
                        layouts(index) = column
                    Else
                        Dim row As Row = Nothing
                        If Not rows.TryGetValue(index, row) Then row = FindRow(data, index, True)
                        row.OutlineLevel = levelFlag
                        row.Hidden = hiddenFlag
                        row.Collapsed = collapsedFlag
                    End If
                Next

                Dim format = EnsureOutlineSheetFormat(worksheet)
                Dim maximum = CByte(changed.Max(Function(position) position.Level))
                If byColumn Then
                    Dim replacement = BuildColumnLayouts(columns, layouts)
                    If columns Is Nothing Then
                        worksheet.AddChild(replacement)
                    Else
                        worksheet.ReplaceChild(replacement, columns)
                    End If
                    format.OutlineLevelColumn = If(maximum = 0, Nothing, New ByteValue(maximum))
                Else
                    format.OutlineLevelRow = If(maximum = 0, Nothing, New ByteValue(maximum))
                    ResetCalculationDependencies()
                    RecalculationRequired = True
                End If
                _changedSheets.Add(part)
            End Using
        End Sub

        Private Function PrepareOutlineChange(original As OutlinePosition(), summaryAfter As Boolean, edit As OutlineEdit,
                                              first As Integer, last As Integer, levels As Integer,
                                              formulaLevels As IReadOnlyDictionary(Of Integer, Integer)) As OutlinePosition()
            Dim groups = ReadOutlineGroups(original)
            Dim exact = groups.FindIndex(Function(group) group.First = first AndAlso group.Last = last)
            If (edit = OutlineEdit.Ungroup OrElse edit = OutlineEdit.Collapse OrElse edit = OutlineEdit.Expand) AndAlso exact < 0 Then
                Throw New ArgumentException("The selected detail range does not match an outline group.")
            End If
            If groups.Count = 0 AndAlso edit <> OutlineEdit.Group AndAlso edit <> OutlineEdit.ApplyFormulaLevels Then Return Nothing
            If edit = OutlineEdit.Group AndAlso exact >= 0 Then Throw New ArgumentException("The selected detail range is already an outline group.")
            Dim changed = DirectCast(original.Clone(), OutlinePosition())
            If edit = OutlineEdit.Group OrElse edit = OutlineEdit.Ungroup Then
                For index = first To last
                    Dim level = changed(index).Level + If(edit = OutlineEdit.Group, 1, -1)
                    If level > 7 Then Throw UnsupportedOperation("Creating an outline deeper than seven detail levels")
                    changed(index).Level = level
                Next
            ElseIf edit = OutlineEdit.Clear OrElse edit = OutlineEdit.ApplyFormulaLevels Then
                For index = 0 To changed.Length - 1
                    Dim level As Integer = 0
                    If formulaLevels IsNot Nothing Then formulaLevels.TryGetValue(index, level)
                    changed(index).Level = level
                Next
            End If

            Dim collapsed = ReadCollapsedOutlineGroups(original, groups, summaryAfter)
            For Each group In collapsed
                Dim marker = If(summaryAfter, group.Last + 1, group.First - 1)
                For index = group.First To group.Last
                    changed(index).Hidden = False
                Next
                changed(marker).Collapsed = False
            Next

            Dim resultingGroups = ReadOutlineGroups(changed)
            Dim toCollapse = resultingGroups.Where(
                Function(group)
                    If edit = OutlineEdit.ShowLevels Then Return group.Level = levels
                    If group.First = first AndAlso group.Last = last Then
                        If edit = OutlineEdit.Collapse Then Return True
                        If edit = OutlineEdit.Expand Then Return False
                    End If
                    Return collapsed.Contains((group.First, group.Last))
                End Function).ToArray()
            If edit = OutlineEdit.Group OrElse edit = OutlineEdit.Ungroup Then
                Dim preserved = toCollapse.Select(Function(group) (group.First, group.Last)).ToHashSet()
                For Each item In collapsed
                    If edit = OutlineEdit.Ungroup AndAlso item.First = first AndAlso item.Last = last Then Continue For
                    If Not preserved.Contains(item) Then
                        Throw UnsupportedOperation("Changing the boundaries of a collapsed outline group. Expand the group first")
                    End If
                Next
            End If
            For Each group In toCollapse
                Dim marker = If(summaryAfter, group.Last + 1, group.First - 1)
                If marker < 0 OrElse marker >= changed.Length Then Throw UnsupportedOperation("Collapsing an outline without a worksheet row or column for its summary")
                If edit = OutlineEdit.Collapse AndAlso changed(marker).Collapsed Then
                    Throw UnsupportedOperation("Collapsing two groups with a shared summary marker independently")
                End If
                For index = group.First To group.Last
                    changed(index).Hidden = True
                Next
                changed(marker).Collapsed = True
            Next
            Return changed
        End Function

        Private Function ReadOutlineGroups(positions As OutlinePosition()) As List(Of (First As Integer, Last As Integer, Level As Integer))
            Dim groups As New List(Of (First As Integer, Last As Integer, Level As Integer))
            Dim starts(7) As Integer
            Dim previous = 0
            For index = 0 To positions.Length
                Dim level = If(index = positions.Length, 0, positions(index).Level)
                If level > 7 Then Throw UnsupportedOperation("Changing an outline with more than seven detail levels")
                For closed = previous To level + 1 Step -1
                    groups.Add((starts(closed), index - 1, closed))
                Next
                For opened = previous + 1 To level
                    starts(opened) = index
                Next
                previous = level
            Next
            Return groups
        End Function

        Private Shared Function ReadCollapsedOutlineGroups(positions As OutlinePosition(),
                                                          groups As IEnumerable(Of (First As Integer, Last As Integer, Level As Integer)),
                                                          summaryAfter As Boolean) As HashSet(Of (First As Integer, Last As Integer))
            Dim collapsed As New HashSet(Of (First As Integer, Last As Integer))
            Dim markers As New HashSet(Of Integer)
            For Each group In groups.OrderBy(Function(item) item.Level)
                Dim marker = If(summaryAfter, group.Last + 1, group.First - 1)
                If marker < 0 OrElse marker >= positions.Length OrElse Not positions(marker).Collapsed OrElse markers.Contains(marker) Then Continue For
                If Enumerable.Range(group.First, group.Last - group.First + 1).All(Function(index) positions(index).Hidden) Then
                    markers.Add(marker)
                    collapsed.Add((group.First, group.Last))
                End If
            Next
            Return collapsed
        End Function

        Private Function OutlineHiddenRows(part As WorksheetPart, first As Integer, last As Integer) As HashSet(Of Integer)
            Dim result As New HashSet(Of Integer)
            Dim rows = GetSheetData(part).Elements(Of Row)().Where(Function(row) row.RowIndex IsNot Nothing AndAlso
                (row.OutlineLevel IsNot Nothing OrElse If(row.Collapsed?.Value, False))).ToArray()
            If Not rows.Any(Function(row) If(row.Collapsed?.Value, False)) Then Return result
            Dim positions(CInt(rows.Max(Function(row) row.RowIndex.Value)) - 1) As OutlinePosition
            For Each row In rows
                positions(CInt(row.RowIndex.Value) - 1) = New OutlinePosition With {
                    .Level = If(row.OutlineLevel?.Value, CByte(0)),
                    .Hidden = If(row.Hidden?.Value, False), .Collapsed = If(row.Collapsed?.Value, False)
                }
            Next
            Dim summaryAfter = If(part.Worksheet.SheetProperties?.OutlineProperties?.SummaryBelow?.Value, True)
            For Each group In ReadCollapsedOutlineGroups(positions, ReadOutlineGroups(positions), summaryAfter)
                For index = System.Math.Max(first, group.First) To System.Math.Min(last, group.Last)
                    result.Add(index)
                Next
            Next
            Return result
        End Function

        Private Sub PreserveOutlineFilterVisibility(part As WorksheetPart, sheetName As String, original As OutlinePosition(), changed As OutlinePosition())
            Dim filters = part.TableDefinitionParts.Select(Function(table) CurrentTable(table).GetFirstChild(Of AutoFilter)()).
                Concat({part.Worksheet.GetFirstChild(Of AutoFilter)()})
            For Each filter In filters
                If filter?.Reference Is Nothing OrElse Not filter.Elements(Of FilterColumn)().Any(Function(column) column.HasChildren) Then Continue For
                Dim area As New ExcelRange(sheetName, filter.Reference.Value)
                Dim criteria As Func(Of Integer, Boolean) = Nothing
                For index = area.AddressStart.RowIndex + 1 To System.Math.Min(area.AddressEnd.RowIndex, changed.Length - 1)
                    If Not original(index).Hidden OrElse changed(index).Hidden Then Continue For
                    If criteria Is Nothing Then criteria = BuildFilterRowPredicate(area, filter)
                    If Not criteria(index) Then changed(index).Hidden = True
                Next
            Next
        End Sub

    End Class

End Namespace
