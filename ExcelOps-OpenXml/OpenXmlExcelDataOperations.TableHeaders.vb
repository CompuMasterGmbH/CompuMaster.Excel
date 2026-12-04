Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Shows or hides an Excel table's header row without moving its data cells.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the table.</param>
        ''' <param name="tableName">Name of the table.</param>
        ''' <param name="visible">True to restore the saved column names in the row above the data.</param>
        ''' <remarks>Hiding the header clears the header cells and removes the table's AutoFilter. Showing the header restores
        ''' the saved column names and creates filter buttons with no criteria. It requires a free row immediately above the table.</remarks>
        Public Sub SetExcelTableHeadersVisible(sheetName As String, tableName As String, visible As Boolean)
            Using LockWorkbookOperation()
                Dim sheet = GetWorksheetPart(sheetName)
                Dim part = FindTableForFiltering(sheet, tableName)
                Dim table = CurrentTable(part)
                Dim bounds As New StructuralTable(sheet, sheetName, part, table)
                If (bounds.HeaderCount = 1) = visible Then Return
                ValidateLocallyEditableTable(sheet, part, table, "Changing table headers")

                Dim headerIndex = bounds.FirstDataRow - 1
                If headerIndex < 0 OrElse bounds.FirstDataRow > bounds.LastDataRow Then
                    Throw UnsupportedOperation("Changing the headers of a table without room for a header and data rows")
                End If
                Dim header = CellRectangle(sheetName, headerIndex, bounds.First.Column, headerIndex, bounds.Last.Column)
                Dim names = table.TableColumns?.Elements(Of TableColumn)().Select(Function(column) DecodeText(column.Name?.Value)).ToArray()
                If names Is Nothing OrElse names.Length <> bounds.Last.Column - bounds.First.Column + 1 OrElse
                    names.Any(Function(name) String.IsNullOrWhiteSpace(name)) OrElse names.Distinct(StringComparer.OrdinalIgnoreCase).Count() <> names.Length Then
                    Throw New IO.InvalidDataException("A table header requires unique names for all columns.")
                End If
                CheckFormulaGroups(sheet, sheetName, header, allowEntireGroup:=False)
                If visible Then
                    CheckUnoccupiedTableHeader(sheet, bounds, headerIndex, header)
                End If
                Dim filter = table.GetFirstChild(Of AutoFilter)()
                Dim visibility As IReadOnlyList(Of (Index As Integer, Hidden As Boolean)) = Nothing
                If Not visible AndAlso HasTableFilterCriteria(filter) Then
                    Dim filterRange = TableFilterRange(sheetName, table)
                    EnsureNoOtherFiltersInRange(sheet, filterRange, part)
                    visibility = PrepareValueFilterVisibility(filterRange, filter, Nothing, Nothing, Nothing)
                End If

                Dim sheetId = WorkbookPart.GetIdOfPart(sheet)
                Dim tableId = sheet.GetIdOfPart(part)
                Using changes As New StagedWorkbookChanges()
                    changes.Add(Me,
                        Sub(book)
                            Dim worksheet = DirectCast(book.GetPartById(sheetId), WorksheetPart)
                            Dim staged = DirectCast(worksheet.GetPartById(tableId), TableDefinitionPart).Table
                            Dim firstRow = If(visible, headerIndex, bounds.FirstDataRow)
                            staged.HeaderRowCount = If(visible, 1UI, 0UI)
                            staged.Reference = TableRowRectangle(firstRow, bounds.Last.Row, bounds.First.Column, bounds.Last.Column)
                            staged.GetFirstChild(Of AutoFilter)()?.Remove()
                            If visible Then
                                staged.AddChild(New AutoFilter With {.Reference =
                                    TableRowRectangle(firstRow, bounds.LastDataRow, bounds.First.Column, bounds.Last.Column)})
                            End If
                            staged.Save()

                            Dim data = GetSheetData(worksheet)
                            Dim row = FindRow(data, headerIndex, visible)
                            For offset = 0 To names.Length - 1
                                Dim cell = FindCell(row, headerIndex, bounds.First.Column + offset, visible)
                                If cell Is Nothing Then Continue For
                                cell.CellValue = Nothing
                                cell.CellFormula = Nothing
                                cell.InlineString = Nothing
                                cell.DataType = Nothing
                                If visible Then
                                    cell.DataType = CellValues.InlineString
                                    cell.InlineString = New InlineString(New Text(EncodeText(names(offset))) With {.Space = SpaceProcessingModeValues.Preserve})
                                End If
                            Next
                            If visibility IsNot Nothing Then
                                ApplyValueFilterVisibility(data, visibility)
                                RefreshTableWorksheetFilterMode(worksheet)
                            End If
                            If visible Then UpdateDimension(worksheet.Worksheet, sheetName, headerIndex, bounds.Last.Column)
                            SaveWorksheet(worksheet.Worksheet, worksheet)
                        End Sub)
                    changes.Apply()
                End Using
            End Using
        End Sub

        Private Sub CheckUnoccupiedTableHeader(sheet As WorksheetPart, table As StructuralTable, row As Integer, header As ExcelRange)
            Dim sheetName = header.SheetName
            If MergedCells(sheetName).Any(Function(item) IntersectsRange(header, item)) OrElse
                sheet.TableDefinitionParts.Any(Function(part) part IsNot table.Part AndAlso
                    IntersectsRange(header, New ExcelRange(sheetName, CurrentTable(part).Reference.Value))) OrElse
                sheet.PivotTableParts.Any(Function(part) part.PivotTableDefinition.Location?.Reference IsNot Nothing AndAlso
                    IntersectsRange(header, New ExcelRange(sheetName, part.PivotTableDefinition.Location.Reference.Value))) Then
                Throw UnsupportedOperation("Showing a table header over a merged range, another table, or a PivotTable")
            End If
            For column = table.First.Column To table.Last.Column
                Dim cell = GetCell(sheetName, row, column)
                If cell?.CellFormula IsNot Nothing OrElse cell?.CellValue IsNot Nothing OrElse cell?.InlineString IsNot Nothing Then
                    Throw UnsupportedOperation("Showing a table header over cells with existing contents")
                End If
            Next
        End Sub

        Private Shared Function TableRowRectangle(firstRow As Integer, lastRow As Integer, firstColumn As Integer, lastColumn As Integer) As String
            Return ExcelCell.LocalCellAddress(firstRow, firstColumn) & ":" & ExcelCell.LocalCellAddress(lastRow, lastColumn)
        End Function

        Private Shared Function HasTableFilterCriteria(filter As AutoFilter) As Boolean
            Return filter IsNot Nothing AndAlso filter.Elements(Of FilterColumn)().Any(Function(column) column.HasChildren)
        End Function

        Private Shared Sub RefreshTableWorksheetFilterMode(worksheet As WorksheetPart)
            If worksheet.Worksheet.SheetProperties Is Nothing Then Return
            Dim filters = worksheet.TableDefinitionParts.Select(Function(part) part.Table.GetFirstChild(Of AutoFilter)()).
                Concat({worksheet.Worksheet.GetFirstChild(Of AutoFilter)()})
            worksheet.Worksheet.SheetProperties.FilterMode = filters.Any(AddressOf HasTableFilterCriteria)
        End Sub

    End Class

End Namespace
