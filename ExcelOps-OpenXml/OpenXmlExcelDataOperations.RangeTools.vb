Imports System.IO
Imports System.Text
Imports System.Text.RegularExpressions
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports Microsoft.VisualBasic.FileIO

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Finds cells in a rectangular range by displayed text or stored formula.</summary>
        ''' <param name="range">Range to search in row order.</param>
        ''' <param name="searchText">Nonempty search text.</param>
        ''' <param name="matchEntireCell">Whether the match must cover the whole cell text.</param>
        ''' <param name="matchCase">Whether the search distinguishes letter case.</param>
        ''' <param name="searchFormulas">Whether formula cells are searched by formula text, including the leading equals sign.</param>
        ''' <param name="useWildcards">Whether to interpret asterisk and question mark as Excel wildcards and tilde as their escape.</param>
        ''' <returns>Addresses of matching cells. Empty cells and formulas with missing displayed results are skipped.</returns>
        Public Function FindRangeCells(range As ExcelRange, searchText As String, Optional matchEntireCell As Boolean = False,
                                       Optional matchCase As Boolean = False, Optional searchFormulas As Boolean = False,
                                       Optional useWildcards As Boolean = True) As IReadOnlyList(Of ExcelCell)
            ValidateFormattingRange(range)
            Dim pattern = RangeSearchPattern(searchText, matchEntireCell, matchCase, useWildcards)
            Dim found As New List(Of ExcelCell)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(range.SheetName)
                Dim data = GetSheetData(part)
                Dim groups As Dictionary(Of UInteger, SharedFormulaGroup) = Nothing
                For Each entry In EnumerateWorksheetCells(data)
                    If Not CellIsInRange(entry.RowIndex, entry.ColumnIndex, range) Then Continue For
                    Dim content As String
                    If searchFormulas AndAlso entry.Value.CellFormula IsNot Nothing Then
                        content = "=" & RangeFormulaText(data, range.SheetName, entry.RowIndex, entry.ColumnIndex, entry.Value.CellFormula, groups)
                    Else
                        If IsMissingFormulaResult(entry.Value) Then Continue For
                        content = LookupCellFormattedText(range.SheetName, entry.RowIndex, entry.ColumnIndex)
                    End If
                    If Not String.IsNullOrEmpty(content) AndAlso pattern.IsMatch(content) Then
                        found.Add(New ExcelCell(range.SheetName, entry.RowIndex, entry.ColumnIndex, ExcelCell.ValueTypes.All))
                    End If
                Next
            End Using
            Return found.AsReadOnly()
        End Function

        ''' <summary>Replaces matching parts of text constants in a rectangular range.</summary>
        ''' <param name="range">Range containing the text cells.</param>
        ''' <param name="searchText">Nonempty search text.</param>
        ''' <param name="replacementText">Literal replacement. An empty string removes the matched text.</param>
        ''' <param name="matchEntireCell">Whether the search must match the whole cell.</param>
        ''' <param name="matchCase">Whether the search distinguishes letter case.</param>
        ''' <param name="useWildcards">Whether to interpret Excel wildcard characters.</param>
        ''' <returns>The number of cells whose text changed.</returns>
        ''' <remarks>Retains cell styles. Formula cells and non-text values are excluded. Rich text and grouped formula outputs require separate editing.</remarks>
        Public Function ReplaceRangeText(range As ExcelRange, searchText As String, replacementText As String,
                                         Optional matchEntireCell As Boolean = False, Optional matchCase As Boolean = False,
                                         Optional useWildcards As Boolean = True) As Integer
            ValidateFormattingRange(range)
            If replacementText Is Nothing Then Throw New ArgumentNullException(NameOf(replacementText))
            Dim pattern = RangeSearchPattern(searchText, matchEntireCell, matchCase, useWildcards)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(range.SheetName)
                If If(part.Worksheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) Then Throw UnsupportedOperation("Replacing text in a protected worksheet")
                Dim strings = WorkbookPart.SharedStringTablePart?.SharedStringTable?.Elements(Of SharedStringItem)().ToArray()
                Dim pending As New List(Of (Row As Integer, Column As Integer, Payload As Cell))
                For Each entry In EnumerateWorksheetCells(GetSheetData(part))
                    If Not CellIsInRange(entry.RowIndex, entry.ColumnIndex, range) OrElse entry.Value.CellFormula IsNot Nothing Then Continue For
                    Dim kind = entry.Value.DataType?.Value
                    If kind <> CellValues.InlineString AndAlso kind <> CellValues.SharedString AndAlso kind <> CellValues.String Then Continue For
                    Dim original = TryCast(ReadCellValue(range.SheetName, entry.RowIndex, entry.ColumnIndex, entry.Value, strings), String)
                    If String.IsNullOrEmpty(original) Then Continue For
                    Dim replacement = pattern.Replace(original, Function(match) If(match.Length = 0, match.Value, replacementText))
                    If String.Equals(original, replacement, StringComparison.Ordinal) Then Continue For
                    Dim rich = If(kind = CellValues.SharedString,
                        If(strings Is Nothing, Nothing, DirectCast(strings(Integer.Parse(entry.Value.CellValue.Text, Globalization.CultureInfo.InvariantCulture)), DocumentFormat.OpenXml.OpenXmlCompositeElement)),
                        entry.Value.InlineString)
                    If If(rich?.Elements(Of Run)().Any(), False) OrElse
                       IsGroupedFormulaCell(part, range.SheetName, entry.RowIndex, entry.ColumnIndex, Nothing) Then
                        Throw UnsupportedOperation("Replacing rich text or grouped formula output")
                    End If
                    pending.Add((entry.RowIndex, entry.ColumnIndex, CreateCellPayload(replacement)))
                Next
                For Each item In pending
                    EditCell(range.SheetName, item.Row, item.Column, item.Payload, calculateOnEdit:=False)
                Next
                If _pendingCellEdits.Count > 0 Then
                    Dim calculation As New FormulaCalculation(Me)
                    calculation.RecalculateAfterEdit()
                End If
                Return pending.Count
            End Using
        End Function

        ''' <summary>Replaces matching parts of stored worksheet formulas.</summary>
        ''' <param name="range">Range containing the formulas.</param>
        ''' <param name="searchText">Nonempty search text. The formula includes its leading equals sign.</param>
        ''' <param name="replacementText">Literal replacement. An empty string removes the matched text.</param>
        ''' <param name="matchEntireCell">Whether the match must cover the entire formula.</param>
        ''' <param name="matchCase">Whether the search distinguishes letter case.</param>
        ''' <param name="useWildcards">Whether to interpret Excel wildcard characters.</param>
        ''' <returns>The number of formulas changed.</returns>
        ''' <remarks>Validates all replacement formulas against the workbook formula parser before editing.
        ''' Array formulas, data tables, and shared formula groups require separate editing.</remarks>
        Public Function ReplaceRangeFormulaText(range As ExcelRange, searchText As String, replacementText As String,
                                                Optional matchEntireCell As Boolean = False, Optional matchCase As Boolean = False,
                                                Optional useWildcards As Boolean = True) As Integer
            ValidateFormattingRange(range)
            If replacementText Is Nothing Then Throw New ArgumentNullException(NameOf(replacementText))
            Dim pattern = RangeSearchPattern(searchText, matchEntireCell, matchCase, useWildcards)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(range.SheetName)
                If If(part.Worksheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) Then Throw UnsupportedOperation("Replacing formulas in a protected worksheet")
                Dim data = GetSheetData(part)
                Dim groups As Dictionary(Of UInteger, SharedFormulaGroup) = Nothing
                Dim pending As New List(Of (Row As Integer, Column As Integer, Payload As Cell))
                For Each entry In EnumerateWorksheetCells(data)
                    If Not CellIsInRange(entry.RowIndex, entry.ColumnIndex, range) OrElse entry.Value.CellFormula Is Nothing Then Continue For
                    Dim original = "=" & RangeFormulaText(data, range.SheetName, entry.RowIndex, entry.ColumnIndex, entry.Value.CellFormula, groups)
                    Dim replacement = pattern.Replace(original, Function(match) If(match.Length = 0, match.Value, replacementText))
                    If String.Equals(original, replacement, StringComparison.Ordinal) Then Continue For
                    If replacement.Length < 2 OrElse replacement(0) <> "="c Then Throw New ArgumentException("Expected a complete Excel formula.", NameOf(replacementText))
                    If IsGroupedFormulaCell(part, range.SheetName, entry.RowIndex, entry.ColumnIndex, entry.Value.CellFormula) Then
                        Throw UnsupportedOperation("Replacing text in grouped formulas")
                    End If
                    Dim expression = replacement.Substring(1)
                    FormulaParser.Parse(expression)
                    pending.Add((entry.RowIndex, entry.ColumnIndex, New Cell With {.CellFormula = New CellFormula(expression)}))
                Next
                For Each item In pending
                    EditCell(range.SheetName, item.Row, item.Column, item.Payload, calculateOnEdit:=False)
                Next
                If _pendingCellEdits.Count > 0 Then
                    Dim calculation As New FormulaCalculation(Me)
                    calculation.RecalculateAfterEdit()
                End If
                Return pending.Count
            End Using
        End Function

        Private Function RangeFormulaText(data As SheetData, sheetName As String, row As Integer, column As Integer,
                                          formula As CellFormula, ByRef groups As Dictionary(Of UInteger, SharedFormulaGroup)) As String
            If If(formula.FormulaType?.Value, CellFormulaValues.Normal) <> CellFormulaValues.Shared Then Return formula.Text
            If groups Is Nothing Then groups = ReadSharedFormulaGroups(data.Descendants(Of Cell)())
            Return ResolveSharedFormulaText(formula, groups, sheetName, row, column, Nothing, allowSpillReferences:=True)
        End Function

        ''' <summary>Copies worksheet values to another rectangle in the workbook.</summary>
        ''' <param name="source">Rectangle to read.</param>
        ''' <param name="destination">Upper-left cell of the destination.</param>
        ''' <param name="calculationMode">Specifies how to obtain formula results.</param>
        ''' <param name="transpose">Whether to interchange rows and columns.</param>
        ''' <remarks>Reads the complete source before writing, so overlapping ranges are supported. Writes values and retains destination styles.</remarks>
        Public Sub PasteRangeValues(source As ExcelRange, destination As ExcelCell, calculationMode As FormulaCalculationMode,
                                    Optional transpose As Boolean = False)
            Using LockWorkbookOperation()
                Dim values = ReadRangeValues(source, calculationMode)
                Dim start = source.AddressStart
                For row = 0 To values.GetUpperBound(0)
                    For column = 0 To values.GetUpperBound(1)
                        Dim stored = GetCell(source.SheetName, start.RowIndex + row, start.ColumnIndex + column)
                        If stored?.DataType?.Value = CellValues.Error AndAlso TypeOf values(row, column) Is String Then
                            values(row, column) = New FormulaError(CStr(values(row, column)))
                        End If
                    Next
                Next
                If transpose Then
                    Dim rotated(values.GetUpperBound(1), values.GetUpperBound(0)) As Object
                    For row = 0 To values.GetUpperBound(0)
                        For column = 0 To values.GetUpperBound(1)
                            rotated(column, row) = values(row, column)
                        Next
                    Next
                    values = rotated
                End If
                WriteRangeValues(destination, values)
            End Using
        End Sub

        ''' <summary>Removes duplicate rows from a rectangular value range and compacts the remaining cells.</summary>
        ''' <param name="range">Range to compact, including the header when present.</param>
        ''' <param name="keyColumns">Distinct zero-based column offsets relative to the range.</param>
        ''' <param name="hasHeader">Whether to exclude the first row.</param>
        ''' <returns>The number of duplicate rows removed.</returns>
        ''' <remarks>Compares displayed key values without regard to case. Retains the first occurrence and moves its cell styles.
        ''' The operation keeps other worksheet cells and references at their original coordinates. Tables and formula cells require separate editing.</remarks>
        Public Function RemoveRangeDuplicates(range As ExcelRange, keyColumns As IReadOnlyList(Of Integer),
                                              Optional hasHeader As Boolean = True) As Integer
            ValidateFormattingRange(range)
            If keyColumns Is Nothing Then Throw New ArgumentNullException(NameOf(keyColumns))
            Dim keys = keyColumns.ToArray()
            Dim first = range.AddressStart
            Dim last = range.AddressEnd
            Dim width = last.ColumnIndex - first.ColumnIndex + 1
            If keys.Length = 0 OrElse keys.Distinct().Count() <> keys.Length OrElse keys.Any(Function(key) key < 0 OrElse key >= width) Then
                Throw New ArgumentException("Expected distinct key columns within the range.", NameOf(keyColumns))
            End If
            Dim start = first.RowIndex + If(hasHeader, 1, 0)
            If start >= last.RowIndex Then Return 0
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(range.SheetName)
                ValidateValueRangeMove(part, range, start, last.RowIndex, leftToRight:=False, operation:="Removing duplicates")
                Dim data = GetSheetData(part)
                Dim comparer = StringComparer.Create(LoadOptions.FormulaEvaluationCulture, ignoreCase:=True)
                Dim seen As New HashSet(Of String())(New DuplicateColumnsComparer(comparer))
                Dim keep As New List(Of (Index As Integer, Cells As Cell()))
                For index = start To last.RowIndex
                    Dim row = FindRow(data, index, False)
                    Dim copies(width - 1) As Cell
                    For offset = 0 To width - 1
                        Dim column = first.ColumnIndex + offset
                        Dim cell = FindCell(row, index, column, False)
                        If cell?.CellFormula IsNot Nothing OrElse IsGroupedFormulaCell(part, range.SheetName, index, column, cell?.CellFormula) Then
                            Throw UnsupportedOperation("Removing duplicates from a range containing formulas")
                        End If
                        If cell IsNot Nothing Then copies(offset) = DirectCast(cell.CloneNode(True), Cell)
                    Next
                    Dim keyRow = index
                    Dim displayed = keys.Select(Function(column) If(LookupCellFormattedText(range.SheetName, keyRow, first.ColumnIndex + column), "")).ToArray()
                    If seen.Add(displayed) Then keep.Add((index, copies))
                Next
                Dim removed = last.RowIndex - start + 1 - keep.Count
                If removed = 0 Then Return 0
                For target = start To last.RowIndex
                    Dim index = target - start
                    Dim hasRecord = index < keep.Count
                    If hasRecord AndAlso keep(index).Index = target Then Continue For
                    For offset = 0 To width - 1
                        WriteRangeCellCopy(data, target, first.ColumnIndex + offset, If(hasRecord, keep(index).Cells(offset), Nothing))
                    Next
                Next
                _changedSheets.Add(part)
                ResetCalculationDependencies()
                RecalculationRequired = True
                Return removed
            End Using
        End Function

        ''' <summary>Fills a worksheet range down from its first row.</summary>
        ''' <param name="range">Range including the source row and destination rows.</param>
        ''' <remarks>Copies explicit cell styles and ordinary formulas. Excel-style relative references follow each destination.</remarks>
        Public Sub FillRangeDown(range As ExcelRange)
            FillRangeFromEdge(range, leftToRight:=False)
        End Sub

        ''' <summary>Fills a worksheet range right from its first column.</summary>
        ''' <param name="range">Range including the source column and destination columns.</param>
        ''' <remarks>Copies explicit cell styles and ordinary formulas. Excel-style relative references follow each destination.</remarks>
        Public Sub FillRangeRight(range As ExcelRange)
            FillRangeFromEdge(range, leftToRight:=True)
        End Sub

        ''' <summary>Fills one row or column with a numeric arithmetic sequence.</summary>
        ''' <param name="range">Single-column or single-row range to fill.</param>
        ''' <param name="startValue">First value in the sequence.</param>
        ''' <param name="stepValue">Amount to add to each successive value.</param>
        ''' <remarks>Retains destination cell styles.</remarks>
        Public Sub FillRangeSeries(range As ExcelRange, startValue As Double, stepValue As Double)
            ValidateFormattingRange(range)
            Dim height = range.AddressEnd.RowIndex - range.AddressStart.RowIndex
            Dim width = range.AddressEnd.ColumnIndex - range.AddressStart.ColumnIndex
            If width > 0 AndAlso height > 0 Then Throw New ArgumentException("Expected a single row or column.", NameOf(range))
            Dim values(height, width) As Object
            For index = 0 To System.Math.Max(width, height)
                values(If(height > 0, index, 0), If(width > 0, index, 0)) = startValue + stepValue * index
            Next
            WriteRangeValues(range.AddressStart, values)
        End Sub

        ''' <summary>Splits a column of delimited text into worksheet fields.</summary>
        ''' <param name="source">Single-column source range containing text constants.</param>
        ''' <param name="destination">Upper-left cell of the output rectangle.</param>
        ''' <param name="delimiters">Nonempty separator strings. The parser recognizes quoted fields and doubled quotes.</param>
        ''' <returns>The number of output columns, or zero when every input cell is empty.</returns>
        ''' <remarks>Retains the result as text, including leading zeroes. Reads the source before writing and overwrites the output rectangle.</remarks>
        Public Function SplitRangeText(source As ExcelRange, destination As ExcelCell, delimiters As IReadOnlyList(Of String)) As Integer
            ValidateFormattingRange(source)
            ValidateAddress(destination)
            If source.AddressStart.ColumnIndex <> source.AddressEnd.ColumnIndex Then Throw New ArgumentException("Expected a single source column.", NameOf(source))
            If delimiters Is Nothing Then Throw New ArgumentNullException(NameOf(delimiters))
            Dim separators = delimiters.ToArray()
            If separators.Length = 0 OrElse separators.Any(Function(value) String.IsNullOrEmpty(value) OrElse
                value.IndexOfAny({ChrW(10), ChrW(13), """"c}) >= 0) Then
                Throw New ArgumentException("Expected delimiters without quotes or line breaks.", NameOf(delimiters))
            End If
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(source.SheetName)
                Dim results As New List(Of String())
                Dim width = 0
                For index = source.AddressStart.RowIndex To source.AddressEnd.RowIndex
                    Dim column = source.AddressStart.ColumnIndex
                    Dim cell = FindCell(FindRow(GetSheetData(part), index, False), index, column, False)
                    Dim value = ReadCellValue(source.SheetName, index, column, cell)
                    If cell?.CellFormula IsNot Nothing OrElse (value IsNot Nothing AndAlso Not TypeOf value Is String) Then
                        Throw UnsupportedOperation("Splitting a source column with formulas or non-text values")
                    End If
                    Dim fields = Array.Empty(Of String)()
                    If Not String.IsNullOrEmpty(TryCast(value, String)) Then
                        Using reader As New StringReader(CStr(value)), parser As New TextFieldParser(reader)
                            parser.SetDelimiters(separators)
                            parser.HasFieldsEnclosedInQuotes = True
                            parser.TrimWhiteSpace = False
                            fields = If(parser.ReadFields(), {CStr(value)})
                            If Not parser.EndOfData Then Throw UnsupportedOperation("Splitting a cell containing multiple delimited records")
                        End Using
                    End If
                    results.Add(fields)
                    width = System.Math.Max(width, fields.Length)
                Next
                If width = 0 Then Return 0
                Dim values(results.Count - 1, width - 1) As Object
                For row = 0 To results.Count - 1
                    For column = 0 To results(row).Length - 1
                        values(row, column) = results(row)(column)
                    Next
                Next
                WriteRangeValues(destination, values)
                Return width
            End Using
        End Function

        Private Sub FillRangeFromEdge(range As ExcelRange, leftToRight As Boolean)
            ValidateFormattingRange(range)
            Dim first = range.AddressStart
            Dim last = range.AddressEnd
            Dim start = If(leftToRight, first.ColumnIndex, first.RowIndex)
            Dim finish = If(leftToRight, last.ColumnIndex, last.RowIndex)
            Dim width = If(leftToRight, last.RowIndex - first.RowIndex, last.ColumnIndex - first.ColumnIndex)
            If start = finish Then Return
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(range.SheetName)
                ValidateValueRangeMove(part, range, start, finish, leftToRight, "Filling a range")
                Dim data = GetSheetData(part)
                Dim names = WorkbookPart.WorksheetParts.SelectMany(Function(item) item.TableDefinitionParts).
                    Select(Function(item) CurrentTable(item).DisplayName.Value).ToHashSet(StringComparer.OrdinalIgnoreCase)
                Dim template(width) As Cell
                Dim pending As New List(Of (Row As Integer, Column As Integer, Payload As Cell))
                For index = start To finish
                    For offset = 0 To width
                        Dim rowIndex = If(leftToRight, first.RowIndex + offset, index)
                        Dim column = If(leftToRight, index, first.ColumnIndex + offset)
                        Dim current = FindCell(FindRow(data, rowIndex, False), rowIndex, column, False)
                        If IsGroupedFormulaCell(part, range.SheetName, rowIndex, column, current?.CellFormula) Then
                            Throw UnsupportedOperation("Filling a range containing grouped formulas")
                        End If
                        If index = start Then
                            template(offset) = current
                            Continue For
                        End If
                        Dim replacement = DirectCast(template(offset)?.CloneNode(True), Cell)
                        Dim formula = replacement?.CellFormula
                        If formula IsNot Nothing Then
                            Dim delta = index - start
                            formula.Text = RewriteFormula(formula.Text, range.SheetName, range.SheetName, Nothing, Nothing, False, names,
                                copyRowOffset:=If(leftToRight, 0, delta), copyColumnOffset:=If(leftToRight, delta, 0), allowSpillReferences:=True)
                            replacement.CellValue = Nothing
                        End If
                        pending.Add((rowIndex, column, replacement))
                    Next
                Next
                For Each item In pending
                    WriteRangeCellCopy(data, item.Row, item.Column, item.Payload)
                Next
                UpdateDimension(part.Worksheet, range.SheetName, last.RowIndex, last.ColumnIndex)
                _changedSheets.Add(part)
                ResetCalculationDependencies()
                RecalculationRequired = True
            End Using
        End Sub

        Private Sub ValidateValueRangeMove(part As WorksheetPart, range As ExcelRange, first As Integer, last As Integer,
                                           leftToRight As Boolean, operation As String)
            ValidateAdvancedSortRange(part, range, first, last, leftToRight, allowUniformConditionalRules:=False, operation:=operation)
            If MergedCells(range.SheetName).Any(Function(item) IntersectsRange(range, item)) OrElse
               FilterRowsOverlap(part.Worksheet.GetFirstChild(Of AutoFilter)(), range) OrElse
               part.TableDefinitionParts.Any(Function(table) IntersectsRange(range, New ExcelRange(range.SheetName, CurrentTable(table).Reference.Value)) OrElse
                    FilterRowsOverlap(CurrentTable(table).GetFirstChild(Of AutoFilter)(), range)) Then
                Throw UnsupportedOperation(operation & " with merges, table data or active filters")
            End If
            RejectSortedAnnotations(part, range, operation)
        End Sub

        Private NotInheritable Class DuplicateColumnsComparer
            Implements IEqualityComparer(Of String())

            Private ReadOnly _text As StringComparer

            Friend Sub New(comparer As StringComparer)
                _text = comparer
            End Sub

            Private Function EqualColumns(left As String(), right As String()) As Boolean Implements IEqualityComparer(Of String()).Equals
                Return left.SequenceEqual(right, _text)
            End Function

            Private Function HashColumns(columns As String()) As Integer Implements IEqualityComparer(Of String()).GetHashCode
                Dim hash As Integer
                For Each value In columns
                    hash = (hash << 5) Xor _text.GetHashCode(value)
                Next
                Return hash
            End Function
        End Class

        Private Shared Function RangeSearchPattern(searchText As String, whole As Boolean, matchCase As Boolean, wildcards As Boolean) As Regex
            If String.IsNullOrEmpty(searchText) Then Throw New ArgumentException("Expected nonempty search text.", NameOf(searchText))
            Dim pattern As New StringBuilder(If(whole, "\A", ""))
            Dim index = 0
            While index < searchText.Length
                Dim character = searchText(index)
                If wildcards AndAlso character = "~"c AndAlso index + 1 < searchText.Length AndAlso "*?~".IndexOf(searchText(index + 1)) >= 0 Then
                    index += 1
                    pattern.Append(Regex.Escape(searchText(index).ToString()))
                ElseIf wildcards AndAlso character = "*"c Then
                    pattern.Append(".*")
                    While index + 1 < searchText.Length AndAlso searchText(index + 1) = "*"c
                        index += 1
                    End While
                ElseIf wildcards AndAlso character = "?"c Then
                    pattern.Append("."c)
                Else
                    pattern.Append(Regex.Escape(character.ToString()))
                End If
                index += 1
            End While
            If whole Then pattern.Append("\z")
            Dim options = RegexOptions.CultureInvariant Or RegexOptions.Singleline
            If Not matchCase Then options = options Or RegexOptions.IgnoreCase
            Return New Regex(pattern.ToString(), options, TimeSpan.FromMilliseconds(200))
        End Function

    End Class

End Namespace
