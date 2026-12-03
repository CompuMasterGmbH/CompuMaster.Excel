Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Const MaximumCellFormattingBatchSize As Integer = 10000

        ''' <summary>Applies selected formatting to the union of ranges on one worksheet.</summary>
        ''' <param name="ranges">The rectangles to format, including any blank cells.</param>
        ''' <param name="formatting">The properties to update. Unspecified formatting and cell contents are retained.</param>
        ''' <returns>Whether any stored cell formatting changed.</returns>
        ''' <remarks>Overlapping cells are formatted once. The operation retains worksheet formulas and their cached results.
        ''' Use <see cref="ApplyCellFormatting"/> for border formatting on a single rectangular range.</remarks>
        ''' <exception cref="ArgumentException">The ranges cover more than 10,000 distinct cells or span different worksheets.</exception>
        ''' <exception cref="NotSupportedException">The worksheet forbids formatting cells or the requested patch contains borders.</exception>
        Public Function ApplyCellFormattingToRanges(ranges As IReadOnlyList(Of ExcelRange), formatting As ExcelCellFormatting) As Boolean
            If ranges Is Nothing Then Throw New ArgumentNullException(NameOf(ranges))
            If formatting Is Nothing Then Throw New ArgumentNullException(NameOf(formatting))
            If ranges.Count = 0 Then Return False

            ValidateCellFormatting(formatting)
            If ChangesCellBorders(formatting) Then Throw UnsupportedOperation("Changing borders for multiple ranges")
            Dim changesFont = ChangesCellFont(formatting)
            Dim changesAlignment = ChangesCellAlignment(formatting)
            Dim sheetName As String = Nothing
            Dim selectedRows = ReadFormattingBatch(ranges, sheetName)
            If Not (changesFont OrElse changesAlignment OrElse
                    formatting.FillColor.HasValue OrElse formatting.FillStyleColor IsNot Nothing OrElse formatting.NumberFormat IsNot Nothing) Then Return False

            Using LockWorkbookOperation()
                Dim allowed = GetWorksheetAllowedActions(sheetName)
                If allowed.HasValue AndAlso Not allowed.Value.HasFlag(ExcelWorksheetAllowedActions.FormatCells) Then
                    Throw UnsupportedOperation("Formatting cells on a worksheet that forbids formatting")
                End If
                Dim part = GetWorksheetPart(sheetName)
                Dim worksheet = part.Worksheet
                Dim data = GetSheetData(part)
                Dim styles = If(DirectCast(CurrentStyles?.CloneNode(True), Stylesheet), New Stylesheet())
                InitializeCellFormats(styles)
                Dim sourceCellFormatCount = CUInt(styles.CellFormats.ChildElements.Count)
                Dim changedFormats As New Dictionary(Of UInteger, UInteger)
                Dim updates As New List(Of (Cell As Cell, StyleIndex As UInteger))
                Dim newCells As New List(Of (Parent As Row, Child As Cell, NextChild As OpenXmlElement))
                Dim newRows As New List(Of (Child As Row, NextRow As Row))

                ' Prepare every style and insertion point before changing the live worksheet.
                Using rows = EnumerateWorksheetRows(data).GetEnumerator()
                    Dim hasRow = rows.MoveNext()
                    For Each selected In selectedRows
                        While hasRow AndAlso rows.Current.Index < selected.Key
                            hasRow = rows.MoveNext()
                        End While
                        Dim existingRow = If(hasRow AndAlso rows.Current.Index = selected.Key, rows.Current.Value, Nothing)
                        Dim row = If(existingRow, New Row With {.RowIndex = CUInt(selected.Key + 1)})
                        Using cells = row.Elements(Of Cell)().GetEnumerator()
                            Dim nextColumn = -1
                            Dim nextCell = ReadNextFormattingCell(cells, nextColumn)
                            Dim extension = row.GetFirstChild(Of ExtensionList)()
                            For Each column In selected.Value
                                While nextCell IsNot Nothing AndAlso nextColumn < column
                                    nextCell = ReadNextFormattingCell(cells, nextColumn)
                                End While
                                Dim existingCell = If(nextCell IsNot Nothing AndAlso nextColumn = column, nextCell, Nothing)
                                Dim previousStyle = WorksheetCellStyleIndex(worksheet, row, existingCell, column)
                                Dim updatedStyle As UInteger
                                If Not changedFormats.TryGetValue(previousStyle, updatedStyle) Then
                                    Dim template = If(previousStyle < sourceCellFormatCount, GetCellFormat(styles, previousStyle), Nothing)
                                    If template Is Nothing Then Throw New IO.InvalidDataException("A worksheet style points outside the workbook's style table.")
                                    Dim updated = DirectCast(template.CloneNode(True), CellFormat)
                                    ApplyFormatChanges(styles, updated, formatting, changesFont, changesAlignment, False, RangeEdges.None)
                                    updatedStyle = WorksheetStyleTransfer.AppendStyleRecord(styles.CellFormats, updated)
                                    changedFormats.Add(previousStyle, updatedStyle)
                                End If
                                If updatedStyle = previousStyle Then Continue For

                                If existingCell IsNot Nothing Then
                                    updates.Add((existingCell, updatedStyle))
                                Else
                                    Dim child As New Cell With {.CellReference = ExcelCell.LocalCellAddress(selected.Key, column), .StyleIndex = updatedStyle}
                                    If existingRow Is Nothing Then
                                        row.AppendChild(child)
                                    Else
                                        newCells.Add((row, child, If(DirectCast(nextCell, OpenXmlElement), extension)))
                                    End If
                                End If
                            Next
                        End Using
                        If existingRow Is Nothing AndAlso row.HasChildren Then newRows.Add((row, If(hasRow, rows.Current.Value, Nothing)))
                    Next
                End Using
                If updates.Count = 0 AndAlso newCells.Count = 0 AndAlso newRows.Count = 0 Then Return False

                Dim dimension = worksheet.SheetDimension
                Dim updatedDimension As String = Nothing
                If dimension?.Reference IsNot Nothing Then
                    Dim staged As New Worksheet(DirectCast(dimension.CloneNode(True), SheetDimension))
                    UpdateDimension(staged, sheetName, selectedRows.First().Key, selectedRows.Min(Function(row) row.Value.Min))
                    UpdateDimension(staged, sheetName, selectedRows.Last().Key, selectedRows.Max(Function(row) row.Value.Max))
                    updatedDimension = staged.SheetDimension.Reference.Value
                End If

                For Each entry In newRows
                    data.InsertBefore(entry.Child, entry.NextRow)
                Next
                For Each entry In newCells
                    entry.Parent.InsertBefore(entry.Child, entry.NextChild)
                Next
                For Each entry In updates
                    entry.Cell.StyleIndex = entry.StyleIndex
                Next
                If updatedDimension IsNot Nothing Then dimension.Reference = updatedDimension
                _editedStyles = styles
                _changedSheets.Add(part)
                Return True
            End Using
        End Function

        Private Shared Function ReadFormattingBatch(ranges As IReadOnlyList(Of ExcelRange), ByRef sheetName As String) As SortedDictionary(Of Integer, SortedSet(Of Integer))
            Dim selected As New SortedDictionary(Of Integer, SortedSet(Of Integer))
            Dim count = 0
            Dim seen As New HashSet(Of (FirstRow As Integer, LastRow As Integer, FirstColumn As Integer, LastColumn As Integer))
            For Each range In ranges
                ValidateFormattingRange(range)
                Dim first = range.AddressStart
                Dim last = range.AddressEnd
                If sheetName Is Nothing Then sheetName = first.SheetName
                If Not String.Equals(first.SheetName, sheetName, StringComparison.OrdinalIgnoreCase) Then
                    Throw New ArgumentException("Expected ranges on the same worksheet.", NameOf(ranges))
                End If
                If CLng(last.RowIndex - first.RowIndex + 1) * (last.ColumnIndex - first.ColumnIndex + 1) > MaximumCellFormattingBatchSize Then
                    Throw New ArgumentException("The selected ranges contain more than 10,000 distinct cells.", NameOf(ranges))
                End If
                If Not seen.Add((first.RowIndex, last.RowIndex, first.ColumnIndex, last.ColumnIndex)) Then Continue For
                For row = first.RowIndex To last.RowIndex
                    Dim columns As SortedSet(Of Integer) = Nothing
                    If Not selected.TryGetValue(row, columns) Then
                        columns = New SortedSet(Of Integer)
                        selected.Add(row, columns)
                    End If
                    For column = first.ColumnIndex To last.ColumnIndex
                        If columns.Add(column) Then count += 1
                        If count > MaximumCellFormattingBatchSize Then
                            Throw New ArgumentException("The selected ranges contain more than 10,000 distinct cells.", NameOf(ranges))
                        End If
                    Next
                Next
            Next
            Return selected
        End Function

        Private Shared Function ReadNextFormattingCell(cells As IEnumerator(Of Cell), ByRef column As Integer) As Cell
            If Not cells.MoveNext() Then Return Nothing
            Dim current = cells.Current
            column = If(current.CellReference Is Nothing, column + 1,
                        New ExcelCell(Nothing, current.CellReference.Value, ExcelCell.ValueTypes.All).ColumnIndex)
            Return current
        End Function

    End Class

End Namespace
