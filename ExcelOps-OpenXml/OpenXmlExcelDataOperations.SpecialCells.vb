Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports OfficeExcel = DocumentFormat.OpenXml.Office.Excel
Imports Excel2010 = DocumentFormat.OpenXml.Office2010.Excel

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Selects cells of a specified type, returning nonoverlapping rectangular areas.</summary>
        ''' <param name="range">Worksheet rectangle to search. The last-used-cell option inspects the full worksheet.</param>
        ''' <param name="kind">Cell type or worksheet rule to select.</param>
        ''' <param name="valueTypes">Value types for constants or formula results. Other selections require All.</param>
        ''' <param name="calculationMode">How to obtain a missing formula result when selecting specific result types.</param>
        ''' <returns>Matching areas in worksheet order. An empty selection returns an empty list.</returns>
        Public Function FindSpecialCells(range As ExcelRange, kind As ExcelSpecialCellKind,
                                         Optional valueTypes As ExcelSpecialCellValueTypes = ExcelSpecialCellValueTypes.All,
                                         Optional calculationMode As FormulaCalculationMode = FormulaCalculationMode.UseCachedValueOnly) As IReadOnlyList(Of ExcelRange)
            ValidateFormattingRange(range)
            If valueTypes = 0 OrElse (valueTypes And Not ExcelSpecialCellValueTypes.All) <> 0 OrElse
                (valueTypes <> ExcelSpecialCellValueTypes.All AndAlso kind <> ExcelSpecialCellKind.Constants AndAlso kind <> ExcelSpecialCellKind.Formulas) Then
                Throw New ArgumentOutOfRangeException(NameOf(valueTypes))
            End If
            Using LockWorkbookOperation()
                Dim sheet = GetWorksheetPart(range.SheetName)
                If kind = ExcelSpecialCellKind.LastUsedCell Then
                    Dim last = LookupLastCell(range.SheetName)
                    Return Array.AsReadOnly({CellRectangle(range.SheetName, last.RowIndex, last.ColumnIndex, last.RowIndex, last.ColumnIndex)})
                End If
                Dim areas As IEnumerable(Of ExcelRange)
                Select Case kind
                    Case ExcelSpecialCellKind.Blanks, ExcelSpecialCellKind.Constants, ExcelSpecialCellKind.Formulas
                        areas = FindSpecialStoredCells(sheet, range, kind, valueTypes, calculationMode)
                    Case ExcelSpecialCellKind.Visible
                        areas = SelectionHiddenDimensions(sheet, range)
                    Case ExcelSpecialCellKind.Notes
                        Dim comments = sheet.WorksheetCommentsPart?.Comments
                        Dim notes = comments?.GetFirstChild(Of CommentList)()?.Elements(Of Comment)()
                        areas = If(notes, Enumerable.Empty(Of Comment)()).Where(Function(note) Not IsThreadedPlaceholder(comments, note)).
                            Select(Function(note) New ExcelRange(range.SheetName, note.Reference.Value))
                    Case ExcelSpecialCellKind.DataValidation, ExcelSpecialCellKind.SameDataValidation,
                         ExcelSpecialCellKind.ConditionalFormatting, ExcelSpecialCellKind.SameConditionalFormatting
                        areas = SelectionWorksheetRules(sheet.Worksheet, range, kind)
                    Case Else
                        Throw New ArgumentOutOfRangeException(NameOf(kind))
                End Select
                Return Array.AsReadOnly(CombineSelectionAreas(range, areas, invert:=kind = ExcelSpecialCellKind.Blanks OrElse kind = ExcelSpecialCellKind.Visible))
            End Using
        End Function

        Private Iterator Function FindSpecialStoredCells(sheet As WorksheetPart, range As ExcelRange, kind As ExcelSpecialCellKind,
                                                         valueTypes As ExcelSpecialCellValueTypes,
                                                         calculationMode As FormulaCalculationMode) As IEnumerable(Of ExcelRange)
            Dim data = GetSheetData(sheet)
            Dim arrays = ReadCalculatedArrayRanges(FormulaCellMetadata, data.Descendants(Of Cell)()).
                Where(Function(group) IntersectsRange(range, CellRectangle(range.SheetName, group.First.Row, group.First.Column,
                                                                               group.Last.Row, group.Last.Column))).ToArray()
            For Each group In arrays
                If kind = ExcelSpecialCellKind.Blanks OrElse
                   (kind = ExcelSpecialCellKind.Formulas AndAlso valueTypes = ExcelSpecialCellValueTypes.All AndAlso group.FixedSize) Then
                    Yield CellRectangle(range.SheetName, group.First.Row, group.First.Column, group.Last.Row, group.Last.Column)
                End If
            Next

            ' Calculating an uncached result can also write spill children to the sheet.
            Dim storedCells = EnumerateWorksheetCells(data).Where(Function(entry) CellIsInRange(entry.RowIndex, entry.ColumnIndex, range))
            If kind = ExcelSpecialCellKind.Formulas AndAlso valueTypes <> ExcelSpecialCellValueTypes.All Then storedCells = storedCells.ToArray()
            For Each entry In storedCells
                Dim cell = entry.Value
                Dim group = arrays.FirstOrDefault(Function(item) item.Contains(entry.RowIndex, entry.ColumnIndex))
                Dim formula = cell.CellFormula IsNot Nothing OrElse If(group?.FixedSize, False)
                If (kind = ExcelSpecialCellKind.Formulas AndAlso Not formula) OrElse
                   (kind = ExcelSpecialCellKind.Constants AndAlso (formula OrElse group IsNot Nothing)) Then Continue For
                Dim hasValue = SelectionHasStoredValue(cell)
                If Not formula AndAlso Not hasValue Then Continue For
                If valueTypes <> ExcelSpecialCellValueTypes.All Then
                    If formula AndAlso (Not hasValue OrElse IsMissingFormulaResult(cell)) Then
                        LookupCellValueAsObject(range.SheetName, entry.RowIndex, entry.ColumnIndex, calculationMode)
                        cell = GetCell(range.SheetName, entry.RowIndex, entry.ColumnIndex)
                    End If
                    If Not SelectionHasStoredValue(cell) OrElse (valueTypes And SelectionValueType(cell)) = 0 Then Continue For
                End If
                Yield CellRectangle(range.SheetName, entry.RowIndex, entry.ColumnIndex, entry.RowIndex, entry.ColumnIndex)
            Next
        End Function

        Private Shared Function SelectionHasStoredValue(cell As Cell) As Boolean
            Dim value = cell?.CellValue?.Text
            Return cell?.InlineString IsNot Nothing OrElse
                (value IsNot Nothing AndAlso (value.Length > 0 OrElse If(cell.DataType?.Value, CellValues.Number) = CellValues.String))
        End Function

        Private Shared Function SelectionValueType(cell As Cell) As ExcelSpecialCellValueTypes
            Dim stored = If(cell?.DataType?.Value, CellValues.Number)
            If stored = CellValues.Error Then Return ExcelSpecialCellValueTypes.Errors
            If stored = CellValues.Boolean Then Return ExcelSpecialCellValueTypes.Logical
            If stored = CellValues.Number OrElse stored = CellValues.Date Then Return ExcelSpecialCellValueTypes.Numbers
            Return ExcelSpecialCellValueTypes.Text
        End Function

        Private Shared Iterator Function SelectionHiddenDimensions(sheet As WorksheetPart, range As ExcelRange) As IEnumerable(Of ExcelRange)
            Dim first = range.AddressStart
            Dim last = range.AddressEnd
            For Each entry In EnumerateWorksheetRows(GetSheetData(sheet))
                If entry.Index < first.RowIndex OrElse entry.Index > last.RowIndex OrElse Not If(entry.Value.Hidden?.Value, False) Then Continue For
                Yield CellRectangle(range.SheetName, entry.Index, first.ColumnIndex, entry.Index, last.ColumnIndex)
            Next
            For Each column In sheet.Worksheet.Elements(Of Columns)().SelectMany(Function(group) group.Elements(Of Column)())
                If Not If(column.Hidden?.Value, False) OrElse column.Min Is Nothing OrElse column.Max Is Nothing Then Continue For
                Dim left = Math.Max(first.ColumnIndex, CInt(column.Min.Value) - 1)
                Dim right = Math.Min(last.ColumnIndex, CInt(column.Max.Value) - 1)
                If left <= right Then Yield CellRectangle(range.SheetName, first.RowIndex, left, last.RowIndex, right)
            Next
        End Function

        Private Shared Function SelectionWorksheetRules(sheet As Worksheet, range As ExcelRange, kind As ExcelSpecialCellKind) As IEnumerable(Of ExcelRange)
            Dim validation = kind = ExcelSpecialCellKind.DataValidation OrElse kind = ExcelSpecialCellKind.SameDataValidation
            Dim rules = ReadSelectionRules(sheet, range.SheetName, validation).ToArray()
            If kind = ExcelSpecialCellKind.DataValidation OrElse kind = ExcelSpecialCellKind.ConditionalFormatting Then
                Return rules.SelectMany(Function(rule) rule.Areas)
            End If
            Dim anchor = range.AddressStart
            Dim signatures = rules.Where(Function(rule) rule.Areas.Any(Function(area) CellIsInRange(anchor.RowIndex, anchor.ColumnIndex, area))).
                Select(Function(rule) rule.Signature).ToHashSet(StringComparer.Ordinal)
            Return rules.Where(Function(rule) signatures.Contains(rule.Signature)).SelectMany(Function(rule) rule.Areas)
        End Function

        Private Shared Iterator Function ReadSelectionRules(sheet As Worksheet, sheetName As String, validation As Boolean) As IEnumerable(Of (Signature As String, Areas As ExcelRange()))
            If validation Then
                For Each rule In sheet.Elements(Of DataValidations)().SelectMany(Function(group) group.Elements(Of DataValidation)())
                    Dim canonical = DirectCast(rule.CloneNode(True), DataValidation)
                    canonical.SequenceOfReferences = Nothing
                    Yield (canonical.OuterXml, SelectionRuleAreas(sheetName, rule.SequenceOfReferences?.InnerText))
                Next
                For Each rule In sheet.Descendants(Of Excel2010.DataValidation)()
                    Dim canonical = DirectCast(rule.CloneNode(True), Excel2010.DataValidation)
                    canonical.RemoveAllChildren(Of OfficeExcel.ReferenceSequence)()
                    Yield (canonical.OuterXml, SelectionRuleAreas(sheetName, rule.GetFirstChild(Of OfficeExcel.ReferenceSequence)()?.Text))
                Next
            Else
                For Each group In sheet.Elements(Of ConditionalFormatting)()
                    Dim signature = String.Concat(group.Elements(Of ConditionalFormattingRule)().Select(Function(rule) rule.OuterXml))
                    If signature.Length > 0 Then Yield (signature, SelectionRuleAreas(sheetName, group.SequenceOfReferences?.InnerText))
                Next
                For Each group In sheet.Descendants(Of Excel2010.ConditionalFormatting)()
                    Dim signature = String.Concat(group.Elements(Of Excel2010.ConditionalFormattingRule)().Select(Function(rule) rule.OuterXml))
                    If signature.Length > 0 Then Yield (signature, SelectionRuleAreas(sheetName, group.GetFirstChild(Of OfficeExcel.ReferenceSequence)()?.Text))
                Next
            End If
        End Function

        Private Shared Function SelectionRuleAreas(sheetName As String, reference As String) As ExcelRange()
            Return If(reference, "").Split({" "c, ChrW(9), ChrW(10), ChrW(13)}, StringSplitOptions.RemoveEmptyEntries).
                Select(Function(address) New ExcelRange(sheetName, address)).ToArray()
        End Function

        Private Shared Function CombineSelectionAreas(range As ExcelRange, areas As IEnumerable(Of ExcelRange), invert As Boolean) As ExcelRange()
            Dim first = range.AddressStart
            Dim last = range.AddressEnd
            Dim events As New SortedDictionary(Of Integer, List(Of (Left As Integer, Right As Integer, Change As Integer))) From {
                {first.RowIndex, New List(Of (Integer, Integer, Integer))},
                {last.RowIndex + 1, New List(Of (Integer, Integer, Integer))}
            }
            For Each area In areas
                Dim top = Math.Max(first.RowIndex, area.AddressStart.RowIndex)
                Dim bottom = Math.Min(last.RowIndex, area.AddressEnd.RowIndex)
                Dim left = Math.Max(first.ColumnIndex, area.AddressStart.ColumnIndex)
                Dim right = Math.Min(last.ColumnIndex, area.AddressEnd.ColumnIndex)
                If top > bottom OrElse left > right Then Continue For
                AddSelectionEvent(events, top, left, right, 1)
                AddSelectionEvent(events, bottom + 1, left, right, -1)
            Next
            Dim active As New Dictionary(Of (Left As Integer, Right As Integer), Integer)
            Dim started As New Dictionary(Of (Left As Integer, Right As Integer), Integer)
            Dim result As New List(Of ExcelRange)
            For Each band In events
                For Each change In band.Value
                    Dim span = (change.Left, change.Right)
                    Dim count As Integer
                    active.TryGetValue(span, count)
                    count += change.Change
                    If count = 0 Then
                        active.Remove(span)
                    Else
                        active(span) = count
                    End If
                Next
                Dim selected As New HashSet(Of (Left As Integer, Right As Integer))
                If band.Key <= last.RowIndex Then
                    selected.UnionWith(SelectionColumnSpans(active.Keys, first.ColumnIndex, last.ColumnIndex, invert))
                End If
                For Each span In started.Keys.ToArray()
                    If selected.Contains(span) Then Continue For
                    result.Add(CellRectangle(range.SheetName, started(span), span.Left, band.Key - 1, span.Right))
                    started.Remove(span)
                Next
                For Each span In selected
                    If Not started.ContainsKey(span) Then started.Add(span, band.Key)
                Next
            Next
            Return result.OrderBy(Function(area) area.AddressStart.RowIndex).ThenBy(Function(area) area.AddressStart.ColumnIndex).ToArray()
        End Function

        Private Shared Sub AddSelectionEvent(events As SortedDictionary(Of Integer, List(Of (Left As Integer, Right As Integer, Change As Integer))),
                                             row As Integer, left As Integer, right As Integer, change As Integer)
            Dim list As List(Of (Left As Integer, Right As Integer, Change As Integer)) = Nothing
            If Not events.TryGetValue(row, list) Then
                list = New List(Of (Integer, Integer, Integer))
                events.Add(row, list)
            End If
            list.Add((left, right, change))
        End Sub

        Private Shared Iterator Function SelectionColumnSpans(active As IEnumerable(Of (Left As Integer, Right As Integer)),
                                                              first As Integer, last As Integer,
                                                              invert As Boolean) As IEnumerable(Of (Left As Integer, Right As Integer))
            Dim cursor = first
            Dim start = -1
            Dim finish = -1
            For Each span In active.OrderBy(Function(item) item.Left).ThenBy(Function(item) item.Right)
                If invert Then
                    If cursor < span.Left Then Yield (cursor, span.Left - 1)
                    cursor = Math.Max(cursor, span.Right + 1)
                ElseIf start < 0 Then
                    start = span.Left
                    finish = span.Right
                ElseIf span.Left <= finish + 1 Then
                    finish = Math.Max(finish, span.Right)
                Else
                    Yield (start, finish)
                    start = span.Left
                    finish = span.Right
                End If
            Next
            If invert AndAlso cursor <= last Then Yield (cursor, last)
            If Not invert AndAlso start >= 0 Then Yield (start, finish)
        End Function

    End Class

End Namespace
