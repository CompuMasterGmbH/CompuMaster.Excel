Imports System.IO
Imports DocumentFormat.OpenXml
Imports System.Globalization
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private ReadOnly _changedTables As New ChangedPartDictionary(Of TableDefinitionPart, Table)(AddressOf MarkUnsaved)

        Private NotInheritable Class StructuralTable
            Friend ReadOnly Worksheet As WorksheetPart
            Friend ReadOnly SheetName As String
            Friend ReadOnly Part As TableDefinitionPart
            Friend ReadOnly Source As Table
            Friend ReadOnly First As ReferenceEndpoint
            Friend ReadOnly Last As ReferenceEndpoint
            Friend ReadOnly HeaderCount As Integer
            Friend ReadOnly TotalsCount As Integer

            Friend TargetFirstRow As Integer
            Friend TargetLastRow As Integer
            Friend TargetFirstColumn As Integer
            Friend TargetLastColumn As Integer
            Friend AddsDataRows As Boolean
            Friend ConsumesPlaceholder As Boolean
            Friend RemovesFirstDataRow As Boolean
            Friend RemovesTotalsRow As Boolean
            Friend AddsTotalsRow As Boolean
            Friend TogglesTotalsRow As Boolean
            Friend ClearsDataBody As Boolean
            Friend FilterVisibility As IReadOnlyList(Of (Index As Integer, Hidden As Boolean))
            Friend ColumnEditOffset As Integer = -1
            Friend ReadOnly DeletedColumnNames As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

            Friend Sub New(worksheet As WorksheetPart, sheetName As String, part As TableDefinitionPart, source As Table)
                Me.Worksheet = worksheet
                Me.SheetName = sheetName
                Me.Part = part
                Me.Source = source
                Dim area = ReadStructuralRange(source.Reference?.Value)
                First = area.First
                Last = area.Last
                TargetFirstRow = First.Row
                TargetLastRow = Last.Row
                TargetFirstColumn = First.Column
                TargetLastColumn = Last.Column
                Dim headers = If(source.HeaderRowCount?.Value, 1UI)
                Dim totals = If(source.TotalsRowCount?.Value, 0UI)
                If headers > 1UI OrElse totals > 1UI OrElse headers + totals > CUInt(Last.Row - First.Row + 1) Then
                    Throw New NotSupportedException("Updating references in a table with unsupported header or totals rows.")
                End If
                HeaderCount = CInt(headers)
                TotalsCount = CInt(totals)
            End Sub

            Friend ReadOnly Property FirstDataRow As Integer
                Get
                    Return First.Row + HeaderCount
                End Get
            End Property

            Friend ReadOnly Property LastDataRow As Integer
                Get
                    Return Last.Row - TotalsCount
                End Get
            End Property

            Friend Function FormatRange(lastRow As Integer) As String
                Return ExcelCell.LocalCellAddress(TargetFirstRow, TargetFirstColumn) & ":" &
                       ExcelCell.LocalCellAddress(lastRow, TargetLastColumn)
            End Function
        End Class

        Private Function GetStructuralTables(sheets As IEnumerable(Of Sheet), Optional book As WorkbookPart = Nothing) As List(Of StructuralTable)
            Dim result As New List(Of StructuralTable)
            book = If(book, WorkbookPart)
            For Each sheet In sheets
                Dim worksheet = TryCast(book.GetPartById(sheet.Id.Value), WorksheetPart)
                If worksheet Is Nothing Then Continue For
                For Each part In worksheet.TableDefinitionParts
                    Dim source As Table = Nothing
                    If Not _changedTables.TryGetValue(part, source) Then source = part.Table
                    If source Is Nothing OrElse part.Parts.Any() OrElse part.ExternalRelationships.Any() OrElse
                       source.ChildElements.Any(Function(child) Not (TypeOf child Is AutoFilter OrElse TypeOf child Is SortState OrElse
                                                         TypeOf child Is TableColumns OrElse TypeOf child Is TableStyleInfo)) Then
                        Throw UnsupportedOperation("Updating references in an extended or externally linked table")
                    End If
                    result.Add(New StructuralTable(worksheet, sheet.Name.Value, part, source))
                Next
            Next
            Return result
        End Function

        Private Shared Function GetStructuralTableNames(tables As IEnumerable(Of StructuralTable)) As HashSet(Of String)
            Dim names As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            For Each table In tables
                If table.Source.Name IsNot Nothing Then names.Add(table.Source.Name.Value)
                If table.Source.DisplayName IsNot Nothing Then names.Add(table.Source.DisplayName.Value)
            Next
            Return names
        End Function

        Private Function StageTableChanges(tables As List(Of StructuralTable), editedPart As WorksheetPart, editedName As String,
                                           shift As StructuralShift, newSheetName As String, tableNames As HashSet(Of String),
                                           fills As List(Of (Row As Integer, Column As Integer, Formula As String, Header As String)),
                                           Optional book As WorkbookPart = Nothing, Optional links As HashSet(Of Integer) = Nothing,
                                           Optional allowSpillReferences As Boolean = False,
                                           Optional updateFormulasAndReferences As Boolean = True) As Dictionary(Of TableDefinitionPart, Table)
            If shift IsNot Nothing Then
                For Each table In tables
                    If table.Worksheet Is editedPart Then shift.PlanTableShift(table)
                Next
            End If

            Dim changes As New Dictionary(Of TableDefinitionPart, Table)
            For Each table In tables
                Dim replacement = DirectCast(table.Source.CloneNode(True), Table)
                Dim changed = table.TargetFirstRow <> table.First.Row OrElse table.TargetLastRow <> table.Last.Row OrElse
                              table.TargetFirstColumn <> table.First.Column OrElse table.TargetLastColumn <> table.Last.Column OrElse
                              table.ClearsDataBody OrElse table.ConsumesPlaceholder
                If changed Then
                    replacement.Reference = table.FormatRange(table.TargetLastRow)
                    If table.ClearsDataBody Then replacement.InsertRow = True
                    If table.ConsumesPlaceholder Then replacement.InsertRow = Nothing
                    If table.RemovesTotalsRow Then
                        replacement.TotalsRowShown = False
                        replacement.TotalsRowCount = Nothing
                    ElseIf table.AddsTotalsRow Then
                        replacement.TotalsRowShown = True
                        replacement.TotalsRowCount = 1UI
                    End If
                    Dim filter = replacement.GetFirstChild(Of AutoFilter)()
                    Dim totalCount = If(table.RemovesTotalsRow, 0, If(table.AddsTotalsRow, 1, table.TotalsCount))
                    If Not table.TogglesTotalsRow Then
                        ShiftTableSortState(replacement.GetFirstChild(Of SortState)(), table, totalCount, shift)
                        ShiftTableSortState(filter?.GetFirstChild(Of SortState)(), table, totalCount, shift)
                    End If
                    If filter IsNot Nothing Then
                        filter.Reference = table.FormatRange(table.TargetLastRow - totalCount)
                    End If
                End If

                Dim columns = replacement.GetFirstChild(Of TableColumns)()?.Elements(Of TableColumn)().ToArray()
                If columns Is Nothing OrElse columns.Length <> table.Last.Column - table.First.Column + 1 Then
                    Throw New InvalidDataException("The table's columns do not match its range.")
                End If
                If table.ColumnEditOffset >= 0 Then
                    EditTableColumnFilters(replacement.GetFirstChild(Of AutoFilter)(), table, shift)
                    EditTableColumns(replacement.GetFirstChild(Of TableColumns)(), columns, table, shift, fills)
                    columns = replacement.GetFirstChild(Of TableColumns)().Elements(Of TableColumn)().ToArray()
                End If
                If table.TogglesTotalsRow Then ApplyExcelTableTotals(columns, shift.TableTotalsDefinitions)
                For columnIndex = 0 To columns.Length - 1
                    Dim column = columns(columnIndex)
                    Dim calculation = column.CalculatedColumnFormula
                    ' Excel keeps the template when deleting its first data row. The remaining cell formulas still move.
                    If calculation IsNot Nothing AndAlso Not table.RemovesFirstDataRow Then
                        Dim original = calculation.Text
                        Dim rewritten = If(updateFormulasAndReferences,
                            RewriteFormula(original, table.SheetName, editedName, shift, newSheetName, False, tableNames,
                                           formulaWorkbook:=book, structuralExternalLinks:=links, contextualTable:=table,
                                           allowSpillReferences:=allowSpillReferences), original)
                        If table.AddsDataRows Then
                            If calculation.GetAttributes().Any(Function(attribute) attribute.LocalName = "array" AndAlso
                                                               (attribute.Value = "1" OrElse attribute.Value = "true")) Then
                                Throw UnsupportedOperation("Extending an array calculated column")
                            End If
                            ' Excel takes the template at the leading edge and copies relative rows for the added cells.
                            Dim fillTemplate = If(shift.Start = table.FirstDataRow, original, rewritten)
                            Dim first = If(table.ConsumesPlaceholder, table.FirstDataRow, shift.Start)
                            For row = first To shift.Start + shift.Count - 1
                                Dim formula = RewriteFormula(fillTemplate, table.SheetName, editedName, Nothing, Nothing, False,
                                                             tableNames, copyRowOffset:=row - table.FirstDataRow, allowSpillReferences:=allowSpillReferences)
                                fills.Add((row, table.First.Column + columnIndex, formula, Nothing))
                                If updateFormulasAndReferences AndAlso row = table.FirstDataRow Then rewritten = formula
                            Next
                        End If
                        If rewritten <> original Then
                            calculation.Text = rewritten
                            changed = True
                        End If
                    End If

                    Dim totals = column.TotalsRowFormula
                    If table.RemovesTotalsRow AndAlso Not table.TogglesTotalsRow Then
                        column.TotalsRowLabel = Nothing
                        column.TotalsRowFunction = Nothing
                        column.TotalsRowFormula = Nothing
                    ElseIf totals IsNot Nothing AndAlso updateFormulasAndReferences Then
                        Dim text = RewriteFormula(totals.Text, table.SheetName, editedName, shift, newSheetName, False, tableNames,
                                                  formulaWorkbook:=book, structuralExternalLinks:=links, contextualTable:=table,
                                                  allowSpillReferences:=allowSpillReferences)
                        If text <> totals.Text Then
                            totals.Text = text
                            changed = True
                        End If
                    End If
                    If table.AddsTotalsRow Then
                        Dim content = ReadTotalCellContent(column)
                        If content.Formula IsNot Nothing OrElse content.Label IsNot Nothing Then
                            fills.Add((table.TargetLastRow, table.First.Column + columnIndex, content.Formula, content.Label))
                        End If
                    End If
                Next
                If changed Then changes.Add(table.Part, replacement)
            Next
            Return changes
        End Function

        Private Shared Sub EditTableColumns(definition As TableColumns, columns As TableColumn(), table As StructuralTable,
                                            shift As StructuralShift, fills As List(Of (Row As Integer, Column As Integer, Formula As String, Header As String)))
            If shift.Inserting Then
                Dim names As New HashSet(Of String)(columns.Select(Function(column) column.Name.Value), StringComparer.OrdinalIgnoreCase)
                Dim anchor = columns.ElementAtOrDefault(table.ColumnEditOffset)
                Dim id = columns.Max(Function(column) column.Id.Value)
                Dim number = 1
                Dim prefix = If(CultureInfo.CurrentUICulture.TwoLetterISOLanguageName = "de", "Spalte", "Column")
                For index = 0 To shift.Count - 1
                    Dim name As String
                    Do
                        name = prefix & number.ToString(CultureInfo.InvariantCulture)
                        number += 1
                    Loop Until names.Add(name)
                    id += 1UI
                    definition.InsertBefore(New TableColumn With {.Id = id, .Name = name}, anchor)
                    If table.HeaderCount > 0 Then fills.Add((table.First.Row, shift.Start + index, Nothing, name))
                Next
            Else
                For Each removed In columns.Skip(table.ColumnEditOffset).Take(shift.Count)
                    removed.Remove()
                Next
            End If
            definition.Count = CUInt(definition.ChildElements.Count)
        End Sub

        Private Sub EditTableColumnFilters(filter As AutoFilter, table As StructuralTable, shift As StructuralShift)
            If filter Is Nothing Then Return
            If filter.ChildElements.Any(Function(child) Not TypeOf child Is FilterColumn AndAlso Not TypeOf child Is SortState) Then
                Throw UnsupportedOperation("Shifting Excel table columns with extended filter settings")
            End If
            Dim columns = filter.Elements(Of FilterColumn)().ToArray()
            Dim deletedCriteria = False
            For Each column In columns
                If column.ColumnId Is Nothing OrElse column.ColumnId.Value > CUInt(table.Last.Column - table.First.Column) Then
                    Throw New InvalidDataException("A table filter references an invalid column.")
                End If
                If column.ChildElements.Any(Function(child) TypeOf child Is ExtensionList OrElse TypeOf child Is OpenXmlUnknownElement) Then
                    Throw UnsupportedOperation("Shifting Excel table columns with extended filter criteria")
                End If
                Dim offset = CInt(column.ColumnId.Value)
                If Not shift.Inserting AndAlso offset >= table.ColumnEditOffset AndAlso offset < table.ColumnEditOffset + shift.Count Then
                    deletedCriteria = deletedCriteria OrElse column.HasChildren
                    column.Remove()
                End If
            Next
            If deletedCriteria Then
                ' The surviving fields still point to their original cells while the filter is evaluated.
                Dim range = TableFilterRange(table.SheetName, table.Source)
                EnsureNoOtherFiltersInRange(table.Worksheet, range, table.Part)
                Dim matches = BuildFilterRowPredicate(range, filter, refreshThresholds:=True)
                Dim outline = OutlineHiddenRows(table.Worksheet, table.FirstDataRow, table.LastDataRow)
                Dim visibility As New List(Of (Index As Integer, Hidden As Boolean))
                Dim data = GetSheetData(table.Worksheet)
                For row = table.FirstDataRow To table.LastDataRow
                    Dim hidden = outline.Contains(row) OrElse Not matches(row)
                    If If(FindRow(data, row, False)?.Hidden?.Value, False) <> hidden Then visibility.Add((row, hidden))
                Next
                table.FilterVisibility = visibility
            End If
            For Each column In filter.Elements(Of FilterColumn)()
                If column.ColumnId.Value >= CUInt(table.ColumnEditOffset) Then
                    column.ColumnId = CUInt(CInt(column.ColumnId.Value) + If(shift.Inserting, shift.Count, -shift.Count))
                End If
            Next
        End Sub
        Private Sub ShiftTableSortState(state As SortState, table As StructuralTable, totalCount As Integer, shift As StructuralShift)
            If state Is Nothing Then Return
            If If(state.ColumnSort?.Value, False) OrElse state.ChildElements.Any(Function(child) Not TypeOf child Is SortCondition) Then
                Throw UnsupportedOperation("Shifting a table with extended or horizontal sort settings")
            End If
            Dim first = table.TargetFirstRow + table.HeaderCount
            Dim last = table.TargetLastRow - totalCount
            If table.ClearsDataBody OrElse first > last Then
                state.Remove()
                Return
            End If
            state.Reference = TableRowRectangle(first, last, table.TargetFirstColumn, table.TargetLastColumn)
            For Each key In state.Elements(Of SortCondition)().ToArray()
                Dim bounds = ReadStructuralRange(key.Reference?.Value, allowAbsolute:=True)
                If bounds.First.Column <> bounds.Last.Column OrElse bounds.First.Column < table.First.Column OrElse
                    bounds.First.Column > table.Last.Column Then Throw UnsupportedOperation("Shifting a table with sort keys outside its columns")
                Dim column = If(shift.Vertical, bounds.First.Column, shift.MoveIndex(bounds.First.Column))
                If column < 0 Then
                    key.Remove()
                Else
                    key.Reference = TableRowRectangle(first, last, column, column)
                End If
            Next
            If Not state.HasChildren Then state.Remove()
        End Sub

        Private Sub SaveChangedTables(source As WorkbookPart, target As WorkbookPart)
            For Each change In _changedTables
                Dim owner = change.Key.GetParentParts().OfType(Of WorksheetPart)().Single()
                Dim targetSheet = DirectCast(target.GetPartById(source.GetIdOfPart(owner)), WorksheetPart)
                Dim targetTable = DirectCast(targetSheet.GetPartById(owner.GetIdOfPart(change.Key)), TableDefinitionPart)
                Using stream = targetTable.GetStream(FileMode.Create, FileAccess.Write)
                    change.Value.Save(stream)
                End Using
            Next
        End Sub

    End Class

End Namespace
