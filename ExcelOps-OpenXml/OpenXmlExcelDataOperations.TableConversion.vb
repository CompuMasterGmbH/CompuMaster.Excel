Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports OfficeExcel = DocumentFormat.OpenXml.Office.Excel
Imports Excel2010 = DocumentFormat.OpenXml.Office2010.Excel

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Removes the Excel table definition and converts the cells to a normal worksheet range.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the table.</param>
        ''' <param name="tableName">Name of the table to convert.</param>
        ''' <returns>True when the table was removed. False when the worksheet had no table with the given name.</returns>
        ''' <remarks>Retains the cell contents and explicit formatting, recalculates on next load, and removes the table's automatic style and filter.
        ''' Structured references become ordinary cell references. Local PivotTable cache sources become fixed ranges.</remarks>
        Public Function RemoveExcelTable(sheetName As String, tableName As String) As Boolean
            ValidateEditableDefinedName(tableName)
            Using LockWorkbookOperation()
                Dim sheet = GetWorksheetPart(sheetName)
                Dim target = sheet.TableDefinitionParts.SingleOrDefault(Function(part) TableNamesEqual(CurrentTable(part).DisplayName?.Value, tableName))
                If target Is Nothing Then Return False
                If If(WorkbookPart.Workbook.WorkbookProtection?.LockStructure?.Value, False) OrElse
                   If(sheet.Worksheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) Then
                    Throw UnsupportedOperation("Converting a table in a protected workbook or worksheet")
                End If
                Dim table = CurrentTable(target)
                If If(table.TableType?.Value, TableValues.Worksheet) <> TableValues.Worksheet OrElse target.Parts.Any() OrElse
                   target.ExternalRelationships.Any() Then Throw UnsupportedOperation("Converting a table with external or XML-mapped data")

                Dim removed As New StructuralTable(sheet, sheetName, target, table)
                Dim filter = table.GetFirstChild(Of AutoFilter)()
                Dim visibility As IReadOnlyList(Of (Index As Integer, Hidden As Boolean)) = Nothing
                If filter IsNot Nothing AndAlso filter.Elements(Of FilterColumn)().Any(Function(column) column.HasChildren) Then
                    Dim range = TableFilterRange(sheetName, table)
                    EnsureNoOtherFiltersInRange(sheet, range, target)
                    visibility = PrepareValueFilterVisibility(range, filter, Nothing, Nothing, Nothing)
                End If
                Dim sheetId = WorkbookPart.GetIdOfPart(sheet)
                Dim tableId = sheet.GetIdOfPart(target)
                Using changes As New StagedWorkbookChanges()
                    changes.Add(Me,
                        Sub(book)
                            EditTableReferences(book, removed.Source.DisplayName.Value, Nothing, removed)
                            Dim worksheet = DirectCast(book.GetPartById(sheetId), WorksheetPart)
                            Dim tableParts = worksheet.Worksheet.GetFirstChild(Of TableParts)()
                            Dim entry = tableParts?.Elements(Of TablePart)().SingleOrDefault(Function(item) item.Id?.Value = tableId)
                            If entry Is Nothing Then Throw New IO.InvalidDataException("The table relationship is not present in the worksheet.")
                            entry.Remove()
                            tableParts.Count = CUInt(tableParts.ChildElements.Count)
                            If Not tableParts.HasChildren Then tableParts.Remove()
                            worksheet.DeletePart(tableId)
                            If visibility IsNot Nothing Then
                                ApplyValueFilterVisibility(GetSheetData(worksheet), visibility)
                                If worksheet.Worksheet.SheetProperties IsNot Nothing Then
                                    Dim filters = worksheet.TableDefinitionParts.Select(Function(part) part.Table.GetFirstChild(Of AutoFilter)()).
                                        Concat({worksheet.Worksheet.GetFirstChild(Of AutoFilter)()})
                                    worksheet.Worksheet.SheetProperties.FilterMode =
                                        filters.Any(Function(item) item IsNot Nothing AndAlso item.Elements(Of FilterColumn)().Any(Function(column) column.HasChildren))
                                End If
                            End If
                            SaveWorksheet(worksheet.Worksheet, worksheet)
                        End Sub)
                    changes.Apply()
                End Using
                Return True
            End Using
        End Function

        Private Shared Function ReplacementTableReference(newName As String, removed As StructuralTable, selector As String, rowIndex As Integer?) As String
            If removed Is Nothing Then Return newName & selector
            Dim reference = If(selector Is Nothing, New StructuredTableReference(), StructuredTableReference.Parse(selector))
            Dim currentRow = reference.Rows = TableRows.CurrentRow
            If currentRow AndAlso Not rowIndex.HasValue Then
                Throw New NotSupportedException("A current-row table reference needs a worksheet cell or rule anchor before conversion.")
            End If
            Dim resolved = FormulaCalculation.TableReferenceArea(removed, reference, rowIndex.GetValueOrDefault(-1))
            Dim failure = TryCast(resolved, FormulaError)
            If failure IsNot Nothing Then Return failure.Code
            Dim area = DirectCast(resolved, FormulaArea)
            Dim first As New ExcelCell(area.Sheet, area.FirstRow, area.FirstColumn, ExcelCell.ValueTypes.All)
            Dim last As New ExcelCell(area.Sheet, area.LastRow, area.LastColumn, ExcelCell.ValueTypes.All)
            Dim start = first.Address(False, True, Not currentRow)
            Dim finish = last.Address(False, True, Not currentRow)
            Return FormatSheetName(area.Sheet) & If(start = finish, start, start & ":" & finish)
        End Function

        Private Shared Function ReadTableRuleContext(formula As OpenXmlLeafTextElement, table As StructuralTable) As (
            Applies As Boolean, Contained As Boolean, Anchor As Integer)
            Dim formatting = formula.Ancestors(Of ConditionalFormatting)().FirstOrDefault()
            Dim validation = formula.Ancestors(Of DataValidation)().FirstOrDefault()
            Dim references = If(formatting?.SequenceOfReferences?.InnerText, validation?.SequenceOfReferences?.InnerText)
            If references Is Nothing Then
                Dim extendedRule = formula.Ancestors().FirstOrDefault(Function(item)
                    Return TypeOf item Is Excel2010.ConditionalFormatting OrElse TypeOf item Is Excel2010.DataValidation
                End Function)
                references = extendedRule?.GetFirstChild(Of OfficeExcel.ReferenceSequence)()?.Text
            End If
            If String.IsNullOrWhiteSpace(references) Then Return Nothing
            Dim intervals = references.Split({" "c}, StringSplitOptions.RemoveEmptyEntries).
                Select(Function(address) New ExcelRange(table.SheetName, address)).ToArray()
            Dim bounds As New ExcelRange(table.SheetName, table.Source.Reference.Value)
            If Not intervals.Any(Function(item) IntersectsRange(item, bounds)) Then Return Nothing
            Dim contained = intervals.All(Function(item)
                Return item.AddressStart.RowIndex >= table.First.Row AndAlso item.AddressEnd.RowIndex <= table.Last.Row AndAlso
                    item.AddressStart.ColumnIndex >= table.First.Column AndAlso item.AddressEnd.ColumnIndex <= table.Last.Column
            End Function)
            Return (True, contained, intervals(0).AddressStart.RowIndex)
        End Function

    End Class

End Namespace
