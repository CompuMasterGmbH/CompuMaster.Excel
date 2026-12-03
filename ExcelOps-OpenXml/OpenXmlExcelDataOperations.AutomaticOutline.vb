Imports System.Text.RegularExpressions
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared ReadOnly OutlineSummaryFormula As New Regex(
            "\A\s*(?:SUM\(\s*|SUBTOTAL\(\s*(?:10[1-9]|11[01]|[1-9]|1[01])\s*,\s*)(\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6})(?::(\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}))?\s*\)\s*\z",
            RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant)

        ''' <summary>Builds worksheet row and column outlines from adjacent summary formulas.</summary>
        ''' <param name="range">Rectangle containing both detail cells and summary formulas.</param>
        ''' <returns>The number of distinct row and column detail groups found.</returns>
        ''' <remarks>Supports SUM and SUBTOTAL with a single contiguous, local reference in the same row or column.
        ''' Uses the worksheet's summary placement. Replaces an axis outline when the range supplies groups on that axis.</remarks>
        Public Function ApplyAutomaticWorksheetOutline(range As ExcelRange) As Integer
            ValidateFormattingRange(range)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(range.SheetName)
                Dim sheet = part.Worksheet
                Dim settings = GetWorksheetOutlineSettings(range.SheetName)
                Dim rowGroups As New HashSet(Of (First As Integer, Last As Integer))
                Dim columnGroups As New HashSet(Of (First As Integer, Last As Integer))
                For Each entry In EnumerateWorksheetCells(GetSheetData(part))
                    If Not CellIsInRange(entry.RowIndex, entry.ColumnIndex, range) OrElse entry.Value.CellFormula Is Nothing Then Continue For
                    Dim match = OutlineSummaryFormula.Match(entry.Value.CellFormula.Text)
                    If Not match.Success Then Continue For
                    Dim finish As Integer
                    Dim first = ReadEndpoint(match.Groups(1).Value, 0, finish)
                    Dim last = If(match.Groups(2).Success, ReadEndpoint(match.Groups(2).Value, 0, finish), first)
                    If first Is Nothing OrElse last Is Nothing Then Continue For
                    If Not CellIsInRange(first.Row, first.Column, range) OrElse Not CellIsInRange(last.Row, last.Column, range) Then Continue For

                    Dim top = Math.Min(first.Row, last.Row)
                    Dim bottom = Math.Max(first.Row, last.Row)
                    Dim left = Math.Min(first.Column, last.Column)
                    Dim right = Math.Max(first.Column, last.Column)
                    If left = right AndAlso left = entry.ColumnIndex AndAlso
                       entry.RowIndex = If(settings.SummaryBelow, bottom + 1, top - 1) Then rowGroups.Add((top, bottom))
                    If top = bottom AndAlso top = entry.RowIndex AndAlso
                       entry.ColumnIndex = If(settings.SummaryRight, right + 1, left - 1) Then columnGroups.Add((left, right))
                Next
                Dim rows = GetFormulaOutlineLevels(rowGroups)
                Dim columns = GetFormulaOutlineLevels(columnGroups)
                If columns.Count > 0 AndAlso sheet.Elements(Of Columns)().Skip(1).Any() Then
                    Throw UnsupportedOperation("Building an outline with multiple column layout elements")
                End If
                If rows.Count > 0 Then ChangeOutline(range.SheetName, False, OutlineEdit.ApplyFormulaLevels, last:=rows.Keys.Max(), formulaLevels:=rows)
                If columns.Count > 0 Then ChangeOutline(range.SheetName, True, OutlineEdit.ApplyFormulaLevels, last:=columns.Keys.Max(), formulaLevels:=columns)
                Return rowGroups.Count + columnGroups.Count
            End Using
        End Function

        Private Function GetFormulaOutlineLevels(groups As IEnumerable(Of (First As Integer, Last As Integer))) As IReadOnlyDictionary(Of Integer, Integer)
            Dim result As New Dictionary(Of Integer, Integer)
            Dim pending As New Stack(Of (First As Integer, Last As Integer))
            For Each group In groups.OrderBy(Function(item) item.First).ThenByDescending(Function(item) item.Last)
                While pending.Count > 0 AndAlso group.First > pending.Peek().Last
                    pending.Pop()
                End While
                If pending.Count > 0 AndAlso group.Last > pending.Peek().Last Then
                    Throw UnsupportedOperation("Building an outline from crossing summary formulas")
                End If
                pending.Push(group)
                If pending.Count > 7 Then Throw UnsupportedOperation("Creating an outline deeper than seven detail levels")
                For index = group.First To group.Last
                    result(index) = pending.Count
                Next
            Next
            Return result
        End Function

    End Class

End Namespace
