Imports System.Globalization
Imports System.Text.RegularExpressions
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared ReadOnly TableTotalFunctions As TotalsRowFunctionValues() = {
            TotalsRowFunctionValues.None, TotalsRowFunctionValues.Sum, TotalsRowFunctionValues.Minimum,
            TotalsRowFunctionValues.Maximum, TotalsRowFunctionValues.Average, TotalsRowFunctionValues.Count,
            TotalsRowFunctionValues.CountNumbers, TotalsRowFunctionValues.StandardDeviation,
            TotalsRowFunctionValues.Variance, TotalsRowFunctionValues.Custom
        }

        Private Shared ReadOnly TableTotalSubtotalCodes As Integer() = {0, 109, 105, 104, 101, 103, 102, 107, 110, 0}

        ''' <summary>Reads the stored totals settings for an Excel table.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the table.</param>
        ''' <param name="tableName">Name of the table.</param>
        ''' <returns>Column totals and labels, including settings retained while the totals row is hidden.</returns>
        Public Function GetExcelTableTotals(sheetName As String, tableName As String) As IReadOnlyList(Of ExcelTableTotal)
            Using LockWorkbookOperation()
                Dim table = CurrentTable(FindTableForFiltering(GetWorksheetPart(sheetName), tableName))
                Return Array.AsReadOnly(ReadExcelTableTotals(table))
            End Using
        End Function

        ''' <summary>Shows, hides, or configures an Excel table's totals row.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the table.</param>
        ''' <param name="tableName">Name of the table.</param>
        ''' <param name="visible">True to show the totals row after the last data row.</param>
        ''' <param name="totals">Complete totals settings, or null to retain saved settings or initialize Excel-style defaults.</param>
        ''' <remarks>Showing or hiding the row shifts cells below the table in its columns and updates supported references.
        ''' Hiding the row retains the settings for later use. The table header, data rows, filters, and supported saved sorts retain their coordinates.</remarks>
        Public Sub SetExcelTableTotalsRow(sheetName As String, tableName As String, visible As Boolean,
                                         Optional totals As IReadOnlyList(Of ExcelTableTotal) = Nothing)
            WorkbookApplicationCallback.ThrowIfActive()
            SyncLock WorkbookSessionLock
                Dim workbooks = If(WorkbookSession?.Snapshot(), {Me})
                WithLockedWorkbooks(workbooks,
                    Function()
                        SetTableTotalsUnderLock(workbooks, sheetName, tableName, visible, totals)
                        Return True
                    End Function)
            End SyncLock
        End Sub

        Private Sub SetTableTotalsUnderLock(workbooks As OpenXmlExcelDataOperations(), sheetName As String, tableName As String,
                                            visible As Boolean, totals As IReadOnlyList(Of ExcelTableTotal))
            Dim sheet = GetWorksheetPart(sheetName)
            Dim part = FindTableForFiltering(sheet, tableName)
            Dim current = CurrentTable(part)
            Dim table As New StructuralTable(sheet, sheetName, part, current)
            Dim alreadyVisible = table.TotalsCount = 1
            If visible = alreadyVisible AndAlso totals Is Nothing Then Return
            ValidateLocallyEditableTable(sheet, part, current, "Updating table totals")
            Dim width = table.Last.Column - table.First.Column + 1
            Dim definitions = If(totals Is Nothing, Nothing, ValidateExcelTableTotals(totals, width))
            If visible AndAlso Not alreadyVisible AndAlso definitions Is Nothing AndAlso Not current.TableColumns.Elements(Of TableColumn)().
                Any(Function(column) column.TotalsRowFunction IsNot Nothing OrElse column.TotalsRowLabel IsNot Nothing OrElse column.TotalsRowFormula IsNot Nothing) Then
                definitions = DefaultTableTotals(table, width)
            End If
            If visible = alreadyVisible Then
                UpdateTableTotalsInPlace(table, definitions, visible)
                Return
            End If
            Dim row = table.Last.Row + If(visible, 1, 0)
            If row >= RowCount OrElse table.FirstDataRow > table.LastDataRow Then
                Throw UnsupportedOperation("Changing totals on a table without room for a data row and a totals row")
            End If
            Dim shift As New StructuralShift(vertical:=True, start:=row, count:=1, otherStart:=table.First.Column,
                                            otherCount:=width, inserting:=visible) With {
                .TableTotalsTarget = part, .TableTotalsDefinitions = definitions
            }
            ApplyEditToSession(workbooks, sheetName, shift, Nothing, updateFormulasAndReferences:=True)
        End Sub

        Private Function DefaultTableTotals(table As StructuralTable, width As Integer) As ExcelTableTotal()
            Dim values As New List(Of ExcelTableTotal)
            If width > 1 Then
                values.Add(ExcelTableTotal.ForLabel(0, If(CultureInfo.CurrentUICulture.TwoLetterISOLanguageName = "de", "Ergebnis", "Total")))
            End If
            Dim cell = GetCell(table.SheetName, table.FirstDataRow, table.Last.Column)
            Dim value = If(IsMissingFormulaResult(cell), Nothing,
                ReadCellValue(table.SheetName, table.FirstDataRow, table.Last.Column, cell))
            Dim calculation = If(TypeOf value Is Double OrElse TypeOf value Is DateTime, ExcelTableTotalFunction.Sum, ExcelTableTotalFunction.Count)
            values.Add(New ExcelTableTotal(width - 1, calculation))
            Return values.ToArray()
        End Function

        Private Shared Function ValidateExcelTableTotals(totals As IReadOnlyList(Of ExcelTableTotal), width As Integer) As ExcelTableTotal()
            Dim result = totals.ToArray()
            Dim seen As New HashSet(Of Integer)
            For Each item In result
                If item Is Nothing OrElse item.ColumnIndex >= width OrElse Not seen.Add(item.ColumnIndex) Then
                    Throw New ArgumentException("Expected distinct totals fields within the table.", NameOf(totals))
                End If
                If item.Label IsNot Nothing Then Xml.XmlConvert.VerifyXmlChars(item.Label)
                If item.Formula IsNot Nothing Then Xml.XmlConvert.VerifyXmlChars(item.Formula)
            Next
            Return result
        End Function

        Private Shared Function ReadExcelTableTotals(table As Table) As ExcelTableTotal()
            Dim result As New List(Of ExcelTableTotal)
            Dim columns = table.TableColumns?.Elements(Of TableColumn)().ToArray()
            If columns Is Nothing Then Throw New IO.InvalidDataException("A table has no column definitions.")
            For index = 0 To columns.Length - 1
                Dim column = columns(index)
                If column.TotalsRowFormula IsNot Nothing Then
                    result.Add(ExcelTableTotal.ForFormula(index, column.TotalsRowFormula.Text))
                ElseIf column.TotalsRowLabel IsNot Nothing Then
                    result.Add(ExcelTableTotal.ForLabel(index, DecodeText(column.TotalsRowLabel.Value)))
                ElseIf column.TotalsRowFunction IsNot Nothing AndAlso column.TotalsRowFunction.Value <> TotalsRowFunctionValues.None Then
                    Dim operation = Array.IndexOf(TableTotalFunctions, column.TotalsRowFunction.Value)
                    If operation < 0 OrElse operation = CInt(ExcelTableTotalFunction.Custom) Then
                        Throw New NotSupportedException("The saved totals calculation is unsupported or lacks its formula.")
                    End If
                    result.Add(New ExcelTableTotal(index, CType(operation, ExcelTableTotalFunction)))
                End If
            Next
            Return result.ToArray()
        End Function

        Private Shared Sub ApplyExcelTableTotals(columns As TableColumn(), definitions As ExcelTableTotal())
            If definitions Is Nothing Then Return
            For Each column In columns
                column.TotalsRowLabel = Nothing
                column.TotalsRowFunction = TotalsRowFunctionValues.None
                column.TotalsRowFormula = Nothing
            Next
            For Each total In definitions
                Dim column = columns(total.ColumnIndex)
                column.TotalsRowFunction = TableTotalFunctions(CInt(total.Calculation))
                If total.Label IsNot Nothing Then column.TotalsRowLabel = EncodeText(total.Label)
                If total.Formula IsNot Nothing Then column.TotalsRowFormula = New TotalsRowFormula(total.Formula)
            Next
        End Sub

        Private Shared Function ReadTotalCellContent(column As TableColumn) As (Formula As String, Label As String)
            If column.TotalsRowFormula IsNot Nothing Then Return (column.TotalsRowFormula.Text, Nothing)
            If column.TotalsRowLabel IsNot Nothing Then Return (Nothing, DecodeText(column.TotalsRowLabel.Value))
            Dim operation = Array.IndexOf(TableTotalFunctions, If(column.TotalsRowFunction?.Value, TotalsRowFunctionValues.None))
            If operation = 0 Then Return Nothing
            If operation < 0 OrElse operation = CInt(ExcelTableTotalFunction.Custom) Then
                Throw New NotSupportedException("The saved totals calculation is unsupported or lacks its formula.")
            End If
            Dim selector = Regex.Replace(DecodeText(column.Name.Value), "[\[\]#'@]", "'$0")
            Return ("SUBTOTAL(" & TableTotalSubtotalCodes(operation).ToString(CultureInfo.InvariantCulture) & ",[" & selector & "])", Nothing)
        End Function

        Private Sub ValidatePivotShiftAroundTable(sheet As WorksheetPart, sheetName As String, shift As StructuralShift)
            If shift.Count = 0 Then Return
            For Each pivot In sheet.PivotTableParts
                Dim address = pivot.PivotTableDefinition.Location?.Reference?.Value
                If address Is Nothing Then Continue For
                Dim area = ReadStructuralRange(address)
                If If(shift.Vertical, area.Last.Row, area.Last.Column) >= shift.Start AndAlso
                    shift.OverlapsOtherAxis(If(shift.Vertical, area.First.Column, area.First.Row), If(shift.Vertical, area.Last.Column, area.Last.Row)) Then
                    Throw UnsupportedOperation("Shifting table cells through a PivotTable report")
                End If
            Next
            For Each cache In WorkbookPart.PivotTableCacheDefinitionParts
                Dim source = LocalPivotWorksheetSource(cache.PivotCacheDefinition)
                If source Is Nothing OrElse source.Name IsNot Nothing OrElse source.Reference Is Nothing OrElse
                    Not TableNamesEqual(source.Sheet?.Value, sheetName) Then Continue For
                Dim area = ReadStructuralRange(source.Reference.Value)
                If If(shift.Vertical, area.Last.Row, area.Last.Column) >= shift.Start AndAlso
                    shift.OverlapsOtherAxis(If(shift.Vertical, area.First.Column, area.First.Row), If(shift.Vertical, area.Last.Column, area.Last.Row)) Then
                    Throw UnsupportedOperation("Shifting table cells through a fixed PivotTable source")
                End If
            Next
        End Sub

        Private Sub UpdateTableTotalsInPlace(table As StructuralTable, definitions As ExcelTableTotal(), visible As Boolean)
            Dim sheetId = WorkbookPart.GetIdOfPart(table.Worksheet)
            Dim tableId = table.Worksheet.GetIdOfPart(table.Part)
            If visible Then
                Dim totals = CellRectangle(table.SheetName, table.Last.Row, table.First.Column, table.Last.Row, table.Last.Column)
                CheckFormulaGroups(table.Worksheet, table.SheetName, totals, allowEntireGroup:=False)
            End If
            Using changes As New StagedWorkbookChanges()
                changes.Add(Me,
                    Sub(book)
                        Dim sheet = DirectCast(book.GetPartById(sheetId), WorksheetPart)
                        Dim staged = DirectCast(sheet.GetPartById(tableId), TableDefinitionPart).Table
                        Dim columns = staged.TableColumns.Elements(Of TableColumn)().ToArray()
                        ApplyExcelTableTotals(columns, definitions)
                        staged.Save()
                        If Not visible Then Return
                        Dim row = FindRow(GetSheetData(sheet), table.Last.Row, True)
                        For index = 0 To columns.Length - 1
                            Dim content = ReadTotalCellContent(columns(index))
                            Dim cell = FindCell(row, table.Last.Row, table.First.Column + index, True)
                            cell.CellValue = Nothing
                            cell.CellFormula = Nothing
                            cell.InlineString = Nothing
                            cell.DataType = Nothing
                            If content.Formula IsNot Nothing Then
                                cell.CellFormula = New CellFormula(content.Formula)
                            ElseIf content.Label IsNot Nothing Then
                                cell.DataType = CellValues.InlineString
                                cell.InlineString = New InlineString(New Text(EncodeText(content.Label)) With {.Space = SpaceProcessingModeValues.Preserve})
                            End If
                        Next
                        SaveWorksheet(sheet.Worksheet, sheet)
                    End Sub)
                changes.Apply()
            End Using
        End Sub

    End Class

End Namespace
