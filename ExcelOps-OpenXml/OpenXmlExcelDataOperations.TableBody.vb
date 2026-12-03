Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Inserts data rows in an Excel table and fills existing calculated columns.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the table.</param>
        ''' <param name="tableName">Name of the table.</param>
        ''' <param name="rowIndex">Zero-based data row before which to insert. Use the data row count to append.</param>
        ''' <param name="rowCount">Number of rows to insert.</param>
        ''' <remarks>Shifts cells only in the table's columns and updates supported workbook references. With an active filter, rows can only be appended.</remarks>
        Public Sub AddExcelTableRows(sheetName As String, tableName As String, rowIndex As Integer, rowCount As Integer)
            EditTableBody(sheetName, tableName, rowIndex, rowCount, vertical:=True, insert:=True)
        End Sub

        ''' <summary>Removes data rows from an Excel table.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the table.</param>
        ''' <param name="tableName">Name of the table.</param>
        ''' <param name="rowIndex">Zero-based index of the first data row to remove.</param>
        ''' <param name="rowCount">Number of rows to remove.</param>
        ''' <remarks>Shifts cells only in the table's columns. Clear active filter criteria first. If all data rows are removed, the table retains an empty insertion row.</remarks>
        Public Sub RemoveExcelTableRows(sheetName As String, tableName As String, rowIndex As Integer, rowCount As Integer)
            EditTableBody(sheetName, tableName, rowIndex, rowCount, vertical:=True, insert:=False)
        End Sub

        ''' <summary>Inserts columns with generated unique headers in an Excel table.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the table.</param>
        ''' <param name="tableName">Name of the table.</param>
        ''' <param name="columnIndex">Zero-based field before which to insert. Use the field count to append.</param>
        ''' <param name="columnCount">Number of columns to insert.</param>
        ''' <remarks>Shifts cells only in the table's rows and updates supported workbook references.</remarks>
        Public Sub AddExcelTableColumns(sheetName As String, tableName As String, columnIndex As Integer, columnCount As Integer)
            EditTableBody(sheetName, tableName, columnIndex, columnCount, vertical:=False, insert:=True)
        End Sub

        ''' <summary>Removes columns from an Excel table.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the table.</param>
        ''' <param name="tableName">Name of the table.</param>
        ''' <param name="columnIndex">Zero-based index of the first field to remove.</param>
        ''' <param name="columnCount">Number of columns to remove. At least one field must remain.</param>
        ''' <remarks>Shifts cells only in the table's rows. Structured references to removed fields become invalid, and remaining filter fields are remapped.</remarks>
        Public Sub RemoveExcelTableColumns(sheetName As String, tableName As String, columnIndex As Integer, columnCount As Integer)
            EditTableBody(sheetName, tableName, columnIndex, columnCount, vertical:=False, insert:=False)
        End Sub

        Private Sub EditTableBody(sheetName As String, tableName As String, index As Integer, count As Integer, vertical As Boolean, insert As Boolean)
            If index < 0 Then Throw New ArgumentOutOfRangeException(NameOf(index))
            If count < 0 Then Throw New ArgumentOutOfRangeException(NameOf(count))
            If count = 0 Then Return
            WorkbookApplicationCallback.ThrowIfActive()
            SyncLock WorkbookSessionLock
                Dim workbooks = If(WorkbookSession?.Snapshot(), {Me})
                WithLockedWorkbooks(workbooks,
                    Function()
                        Dim sheet = GetWorksheetPart(sheetName)
                        Dim part = FindTableForFiltering(sheet, tableName)
                        Dim source = CurrentTable(part)
                        ValidateLocallyEditableTable(sheet, part, source, "Editing the table data area")
                        Dim table As New StructuralTable(sheet, sheetName, part, source)
                        Dim first = If(vertical, table.FirstDataRow, table.First.Column)
                        Dim size = If(vertical, table.LastDataRow, table.Last.Column) - first + 1
                        Dim placeholder = vertical AndAlso If(source.InsertRow?.Value, False)
                        If placeholder Then size = 0
                        If index > size OrElse (Not insert AndAlso (count > size - index OrElse (Not vertical AndAlso count >= size))) Then
                            Throw New ArgumentException("The edit lies outside the table or would remove every column.")
                        End If
                        If vertical AndAlso (Not insert OrElse index < size) AndAlso HasTableFilterCriteria(source.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.AutoFilter)()) Then
                            Throw New StructuralReferenceCompatibilityException(EngineName,
                                "Excel only appends data rows when a table filter is active. Clear the criteria before inserting within or removing data rows.")
                        End If
                        Dim consumed = insert AndAlso placeholder
                        Dim start = first + index + If(consumed, 1, 0)
                        Dim shiftCount = count - If(consumed, 1, 0)
                        If shiftCount > 0 Then ValidateStructuralSpan(start, shiftCount, If(vertical, RowCount, ColumnCount), NameOf(index), NameOf(count))
                        Dim otherFirst = If(vertical, table.First.Column, table.First.Row)
                        Dim otherLast = If(vertical, table.Last.Column, table.Last.Row)
                        Dim shift As New StructuralShift(vertical, start, shiftCount, otherFirst, otherLast - otherFirst + 1, insert) With {
                            .TableBodyTarget = part, .ConsumesTablePlaceholder = consumed
                        }
                        ApplyEditToSession(workbooks, sheetName, shift, Nothing, updateFormulasAndReferences:=True)
                        Return True
                    End Function)
            End SyncLock
        End Sub

    End Class

End Namespace
