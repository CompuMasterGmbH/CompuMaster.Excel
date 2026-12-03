Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Inserts nested subtotal rows and a grand total into an ordered worksheet range.</summary>
        ''' <param name="range">Rectangular range with a header row followed by detail records in group order.</param>
        ''' <param name="groupColumns">Distinct zero-based field positions ordered from the outer to the inner group.</param>
        ''' <param name="totalColumns">Distinct zero-based fields to aggregate.</param>
        ''' <param name="aggregation">Aggregation to use for all subtotal formulas.</param>
        ''' <param name="summaryBelow">Whether summary rows follow their details.</param>
        ''' <param name="pageBreaks">Whether to add manual page breaks between outer groups.</param>
        ''' <param name="excludeManuallyHiddenRows">Whether the formulas also ignore manually hidden rows.</param>
        ''' <returns>Number of inserted summary rows, including the grand total.</returns>
        ''' <remarks>Inserts whole rows and updates workbook references. Existing row outlines, worksheet tables and active filters
        ''' over the data need separate editing. Blank group keys contribute to their enclosing totals without their own subtotal.</remarks>
        Public Function AddWorksheetSubtotals(range As ExcelRange, groupColumns As IReadOnlyList(Of Integer),
                                              totalColumns As IReadOnlyList(Of Integer), aggregation As ExcelSubtotalFunction,
                                              Optional summaryBelow As Boolean = True, Optional pageBreaks As Boolean = False,
                                              Optional excludeManuallyHiddenRows As Boolean = False) As Integer
            ValidateFormattingRange(range)
            If groupColumns Is Nothing Then Throw New ArgumentNullException(NameOf(groupColumns))
            If totalColumns Is Nothing Then Throw New ArgumentNullException(NameOf(totalColumns))
            If Not [Enum].IsDefined(GetType(ExcelSubtotalFunction), aggregation) Then Throw New ArgumentOutOfRangeException(NameOf(aggregation))
            Dim first = range.AddressStart
            Dim last = range.AddressEnd
            Dim width = last.ColumnIndex - first.ColumnIndex + 1
            Dim groups = groupColumns.ToArray()
            Dim fields = totalColumns.ToArray()
            If groups.Length < 1 OrElse groups.Length > 6 OrElse groups.Distinct().Count() <> groups.Length OrElse
               groups.Any(Function(column) column < 0 OrElse column >= width) Then
                Throw New ArgumentException("Expected one to six distinct group columns within the range.", NameOf(groupColumns))
            End If
            If fields.Length = 0 OrElse fields.Distinct().Count() <> fields.Length OrElse
               fields.Any(Function(column) column < 0 OrElse column >= width OrElse groups.Contains(column)) Then
                Throw New ArgumentException("Expected distinct total columns outside the group columns.", NameOf(totalColumns))
            End If
            Dim firstDetail = first.RowIndex + 1
            Dim lastDetail = last.RowIndex
            If firstDetail > lastDetail Then Throw New ArgumentException("Expected a header followed by at least one detail row.", NameOf(range))

            WorkbookApplicationCallback.ThrowIfActive()
            SyncLock WorkbookSessionLock
                Using LockWorkbookOperation()
                    If If(WorkbookSession?.Snapshot().Length, 1) > 1 Then Throw UnsupportedOperation("Inserting worksheet subtotals in a multi-workbook session")
                    Dim part = GetWorksheetPart(range.SheetName)
                    Dim sheet = part.Worksheet
                    If If(sheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) OrElse
                       sheet.Descendants(Of Row)().Any(Function(row) If(row.OutlineLevel?.Value, CByte(0)) > 0 OrElse If(row.Collapsed?.Value, False)) OrElse
                       part.TableDefinitionParts.Any(Function(table) IntersectsRange(range, New ExcelRange(range.SheetName, CurrentTable(table).Reference.Value))) OrElse
                       FilterRowsOverlap(sheet.GetFirstChild(Of AutoFilter)(), range) OrElse
                       MergedCells(range.SheetName).Any(Function(item) IntersectsRange(range, item)) Then
                        Throw UnsupportedOperation("Inserting subtotals in protected sheets, existing row outlines, merges, tables, or filtered data")
                    End If
                    If EnumerateWorksheetCells(GetSheetData(part)).Any(Function(cell) cell.Value.CellFormula IsNot Nothing AndAlso
                        CellIsInRange(cell.RowIndex, cell.ColumnIndex, range) AndAlso
                        If(cell.Value.CellFormula.Text, "").TrimStart().StartsWith("SUBTOTAL(", StringComparison.OrdinalIgnoreCase)) Then
                        Throw UnsupportedOperation("Adding subtotals to existing subtotal formulas")
                    End If
                    Dim summaries = PlanWorksheetSubtotals(range, groups, firstDetail, lastDetail, summaryBelow)
                    If lastDetail + summaries.Length >= RowCount Then Throw UnsupportedOperation("Inserting subtotal rows beyond the worksheet")
                    Using prepared = Clone()
                        prepared.InsertWorksheetSubtotals(range.SheetName, first.ColumnIndex, groups(0), fields, summaries, firstDetail,
                                                          lastDetail, CInt(aggregation) + If(excludeManuallyHiddenRows, 100, 0), summaryBelow, pageBreaks)
                        Using changes As New StagedWorkbookChanges()
                            changes.AddFrom(Me, prepared)
                            changes.Apply()
                        End Using
                    End Using
                    Return summaries.Length
                End Using
            End SyncLock
        End Function

        Private NotInheritable Class WorksheetSubtotalRow
            Friend ReadOnly First As Integer
            Friend ReadOnly Last As Integer
            Friend ReadOnly Depth As Integer
            Friend ReadOnly Label As String
            Friend ReadOnly InsertBefore As Integer

            Friend Sub New(first As Integer, last As Integer, depth As Integer, label As String, summaryBelow As Boolean)
                Me.First = first
                Me.Last = last
                Me.Depth = depth
                Me.Label = label
                InsertBefore = If(summaryBelow, last + 1, first)
            End Sub
        End Class

        Private Function PlanWorksheetSubtotals(range As ExcelRange, groups As Integer(), first As Integer, last As Integer,
                                                summaryBelow As Boolean) As WorksheetSubtotalRow()
            Dim comparer = StringComparer.Create(LoadOptions.FormulaEvaluationCulture, ignoreCase:=True)
            Dim result As New List(Of WorksheetSubtotalRow) From {New WorksheetSubtotalRow(first, last, 0, "Grand Total", summaryBelow)}
            Dim previous(groups.Length - 1) As String
            Dim starts(groups.Length - 1) As Integer
            For row = first To last
                Dim fields(groups.Length - 1) As String
                Dim difference = groups.Length
                For index = 0 To groups.Length - 1
                    Dim value = If(LookupCellFormattedText(range.SheetName, row, range.AddressStart.ColumnIndex + groups(index)), "")
                    fields(index) = value
                    If Not comparer.Equals(previous(index), value) AndAlso difference = groups.Length Then difference = index
                Next
                For index = difference To groups.Length - 1
                    If Not String.IsNullOrEmpty(previous(index)) Then
                        result.Add(New WorksheetSubtotalRow(starts(index), row - 1, index + 1, previous(index) & " Total", summaryBelow))
                    End If
                    starts(index) = row
                Next
                previous = fields
            Next
            For index = 0 To groups.Length - 1
                If Not String.IsNullOrEmpty(previous(index)) Then
                    result.Add(New WorksheetSubtotalRow(starts(index), last, index + 1, previous(index) & " Total", summaryBelow))
                End If
            Next
            Return result.OrderBy(Function(item) item.InsertBefore).ThenBy(Function(item) If(summaryBelow, -item.Depth, item.Depth)).ToArray()
        End Function

        Private Sub InsertWorksheetSubtotals(sheetName As String, left As Integer, labelColumn As Integer, fields As Integer(),
                                              summaries As WorksheetSubtotalRow(), first As Integer, last As Integer, functionCode As Integer,
                                              summaryBelow As Boolean, pageBreaks As Boolean)
            Dim originalBreaks = GetWorksheetPrintSettings(sheetName).RowBreaks
            For Each group In summaries.GroupBy(Function(item) item.InsertBefore).OrderByDescending(Function(item) item.Key)
                AddRow(sheetName, group.Key, group.Count(), updateFormulasAndReferences:=True)
            Next
            Dim mapped(last - first) As Integer
            Dim offset = 0
            For row = first To last
                While offset < summaries.Length AndAlso summaries(offset).InsertBefore <= row
                    offset += 1
                End While
                mapped(row - first) = row + offset
            Next

            Dim printBreaks As New HashSet(Of Integer)(originalBreaks.Select(Function(break) break +
                summaries.Count(Function(item) item.InsertBefore <= break)).Where(Function(index) index < RowCount))
            Dim outline As New HashSet(Of (First As Integer, Last As Integer))
            For index = 0 To summaries.Length - 1
                Dim item = summaries(index)
                Dim target = item.InsertBefore + index
                Dim startRow = If(summaryBelow, mapped(item.First - first), target + 1)
                Dim endRow = If(summaryBelow, target - 1, mapped(item.Last - first))
                outline.Add((startRow, endRow))
                WriteCellValue(sheetName, target, left + labelColumn, item.Label)
                For Each field In fields
                    Dim column = left + field
                    Dim firstAddress = ExcelCell.LocalCellAddress(startRow, column)
                    Dim lastAddress = ExcelCell.LocalCellAddress(endRow, column)
                    Dim formula = String.Format(Globalization.CultureInfo.InvariantCulture, "SUBTOTAL({0},{1}:{2})", functionCode, firstAddress, lastAddress)
                    WriteCellFormula(sheetName, target, column, formula, False)
                Next
                If pageBreaks AndAlso item.Depth = 1 Then
                    If summaryBelow AndAlso item.Last < last Then printBreaks.Add(target + 1)
                    If Not summaryBelow AndAlso item.First > first Then printBreaks.Add(target)
                End If
            Next
            If pageBreaks AndAlso summaryBelow AndAlso last + summaries.Length + 1 < RowCount Then printBreaks.Add(last + summaries.Length + 1)
            If pageBreaks OrElse originalBreaks.Count > 0 Then
                SetWorksheetPrintSettings(sheetName, New ExcelWorksheetPrintSettings With {.RowBreaks = printBreaks.OrderBy(Function(index) index).ToArray()})
            End If
            SetWorksheetOutlineSettings(sheetName, summaryBelow:=summaryBelow)
            Dim levels = GetFormulaOutlineLevels(outline)
            ChangeOutline(sheetName, False, OutlineEdit.ApplyFormulaLevels, last:=levels.Keys.Max(), formulaLevels:=levels)
        End Sub

    End Class

End Namespace
