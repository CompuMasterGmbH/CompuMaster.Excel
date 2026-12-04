Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Pastes selected cell properties to another range in the same workbook.</summary>
        ''' <param name="source">Rectangle to copy.</param>
        ''' <param name="destination">Upper-left cell of the destination.</param>
        ''' <param name="mode">Cell properties to paste.</param>
        ''' <param name="calculationMode">How to obtain missing formula results in value modes.</param>
        ''' <param name="transpose">Whether to interchange rows and columns.</param>
        ''' <param name="skipBlanks">Whether empty source cells leave destination cells untouched.</param>
        ''' <remarks>Reads a source snapshot before writing. Formula modes preserve relative references as Excel does for supported references.
        ''' Transposing mixed-reference ranges or full-row or full-column references requires separate formula editing.
        ''' Formulas in arrays and data tables cannot be copied independently. Merged cells and protected destinations require separate editing.</remarks>
        Public Sub PasteRangeSpecial(source As ExcelRange, destination As ExcelCell, mode As ExcelRangePasteMode,
                                     Optional calculationMode As FormulaCalculationMode = FormulaCalculationMode.UseCachedValueOnly,
                                     Optional transpose As Boolean = False, Optional skipBlanks As Boolean = False)
            ValidateFormattingRange(source)
            ValidateAddress(destination)
            If Not [Enum].IsDefined(GetType(ExcelRangePasteMode), mode) Then Throw New ArgumentOutOfRangeException(NameOf(mode))
            Dim first = source.AddressStart
            Dim height = source.AddressEnd.RowIndex - first.RowIndex
            Dim width = source.AddressEnd.ColumnIndex - first.ColumnIndex
            Dim lastRow = destination.RowIndex + If(transpose, width, height)
            Dim lastColumn = destination.ColumnIndex + If(transpose, height, width)
            ValidateCoordinates(lastRow, lastColumn)
            Dim targetRange = CellRectangle(destination.SheetName, destination.RowIndex, destination.ColumnIndex, lastRow, lastColumn)
            Dim copyFormulas = mode = ExcelRangePasteMode.Formulas OrElse mode = ExcelRangePasteMode.FormulasAndNumberFormats
            Dim copyNumberFormats = mode = ExcelRangePasteMode.ValuesAndNumberFormats OrElse mode = ExcelRangePasteMode.FormulasAndNumberFormats
            Dim stylesOnly = mode = ExcelRangePasteMode.Formats
            Using LockWorkbookOperation()
                Dim sourcePart = GetWorksheetPart(first.SheetName)
                Dim targetPart = GetWorksheetPart(destination.SheetName)
                If If(targetPart.Worksheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) OrElse
                   MergedCells(first.SheetName).Any(Function(item) IntersectsRange(source, item)) OrElse
                   MergedCells(destination.SheetName).Any(Function(item) IntersectsRange(targetRange, item)) Then
                    Throw UnsupportedOperation("Pasting special with merged cells or a protected destination")
                End If
                If Not stylesOnly AndAlso targetPart.PivotTableParts.Any(Function(pivot)
                    Dim reference = pivot.PivotTableDefinition?.Location?.Reference?.Value
                    Return reference IsNot Nothing AndAlso IntersectsRange(targetRange, New ExcelRange(destination.SheetName, reference))
                End Function) Then Throw UnsupportedOperation("Pasting over a PivotTable report")
                Dim sourceData = GetSheetData(sourcePart)
                Dim targetData = GetSheetData(targetPart)
                Dim names = If(copyFormulas, WorkbookPart.WorksheetParts.SelectMany(Function(item) item.TableDefinitionParts).
                    Select(Function(item) CurrentTable(item).DisplayName.Value).ToHashSet(StringComparer.OrdinalIgnoreCase), Nothing)
                Dim sharedGroups As Dictionary(Of UInteger, SharedFormulaGroup) = Nothing
                Dim pending As New List(Of (Row As Integer, Column As Integer, Value As Cell, NumberFormat As String, StyleIndex As UInteger))
                For rowOffset = 0 To height
                    Dim row = first.RowIndex + rowOffset
                    For columnOffset = 0 To width
                        Dim column = first.ColumnIndex + columnOffset
                        Dim toRow = destination.RowIndex + If(transpose, columnOffset, rowOffset)
                        Dim toColumn = destination.ColumnIndex + If(transpose, rowOffset, columnOffset)
                        Dim sourceRow = FindRow(sourceData, row, False)
                        Dim stored = FindCell(sourceRow, row, column, False)
                        If Not stylesOnly AndAlso Not copyFormulas AndAlso HasMissingCachedFormulaResult(first.SheetName, row, column) Then
                            LookupCellValueAsObject(first.SheetName, row, column, calculationMode)
                            sourceRow = FindRow(sourceData, row, False)
                            stored = FindCell(sourceRow, row, column, False)
                        End If
                        If skipBlanks AndAlso stored?.CellFormula Is Nothing AndAlso Not SelectionHasStoredValue(stored) Then Continue For

                        Dim payload As Cell = Nothing
                        Dim styleIndex As UInteger = 0
                        Dim numberFormat As String = Nothing
                        If stylesOnly Then
                            styleIndex = WorksheetCellStyleIndex(sourcePart.Worksheet, sourceRow, stored, column)
                        Else
                            Dim target = FindCell(FindRow(targetData, toRow, False), toRow, toColumn, False)
                            If IsGroupedFormulaCell(targetPart, destination.SheetName, toRow, toColumn, target?.CellFormula) Then
                                Throw UnsupportedOperation("Pasting over a grouped formula")
                            End If
                            If copyFormulas AndAlso IsGroupedFormulaCell(sourcePart, first.SheetName, row, column, stored?.CellFormula, includeShared:=False) Then
                                Throw UnsupportedOperation("Pasting part of an array formula or data table")
                            End If
                            If copyFormulas AndAlso stored?.CellFormula IsNot Nothing Then
                                Dim expression = RangeFormulaText(sourceData, first.SheetName, row, column, stored.CellFormula, sharedGroups)
                                expression = TranslatePastedFormula(expression, first.SheetName, names, row, column, toRow, toColumn, transpose)
                                payload = New Cell With {.CellFormula = New CellFormula(expression)}
                            Else
                                payload = CopyPasteValue(stored)
                            End If
                            If copyNumberFormats Then numberFormat = LookupCellFormat(first.SheetName, row, column)
                        End If
                        pending.Add((toRow, toColumn, payload, numberFormat, styleIndex))
                    Next
                Next
                For Each entry In pending
                    If stylesOnly Then
                        Dim row = FindRow(targetData, entry.Row, True)
                        FindCell(row, entry.Row, entry.Column, True).StyleIndex = entry.StyleIndex
                        UpdateDimension(targetPart.Worksheet, destination.SheetName, entry.Row, entry.Column)
                    Else
                        EditCell(destination.SheetName, entry.Row, entry.Column, entry.Value,
                                 calculateOnEdit:=False, numberFormat:=entry.NumberFormat)
                    End If
                Next
                If stylesOnly AndAlso pending.Count > 0 Then _changedSheets.Add(targetPart)
                If _pendingCellEdits.Count > 0 Then
                    Dim calculation As New FormulaCalculation(Me)
                    calculation.RecalculateAfterEdit()
                End If
            End Using
        End Sub

        Private Function CopyPasteValue(stored As Cell) As Cell
            If Not SelectionHasStoredValue(stored) Then Return New Cell()
            If stored.ValueMetaIndex IsNot Nothing Then Throw UnsupportedOperation("Pasting a value with extended value metadata")
            If stored.CellFormula IsNot Nothing AndAlso If(stored.DataType?.Value, CellValues.Number) = CellValues.String Then
                Return CreateCellPayload(DecodeText(stored.CellValue.Text))
            End If
            Return New Cell With {
                .DataType = DirectCast(stored.DataType?.Clone(), DocumentFormat.OpenXml.EnumValue(Of CellValues)),
                .CellValue = DirectCast(stored.CellValue?.CloneNode(True), CellValue),
                .InlineString = DirectCast(stored.InlineString?.CloneNode(True), InlineString)
            }
        End Function

        Private Function TranslatePastedFormula(expression As String, sheetName As String, names As HashSet(Of String), row As Integer, column As Integer,
                                                targetRow As Integer, targetColumn As Integer, transpose As Boolean) As String
            If Not transpose Then
                Return RewriteFormula(expression, sheetName, sheetName, Nothing, Nothing, False, names,
                                      copyRowOffset:=targetRow - row, copyColumnOffset:=targetColumn - column, allowSpillReferences:=True)
            End If
            Return RewriteFormula(expression, sheetName, sheetName, Nothing, Nothing, False, names, allowSpillReferences:=True,
                transposeReference:=Function(first, last, separator)
                    If Not first.IsCell OrElse (last IsNot Nothing AndAlso
                       (first.IsAbsoluteOnAxis(True) <> last.IsAbsoluteOnAxis(True) OrElse first.IsAbsoluteOnAxis(False) <> last.IsAbsoluteOnAxis(False) OrElse
                        first.IsAbsoluteOnAxis(True) <> first.IsAbsoluteOnAxis(False))) Then
                        Throw UnsupportedOperation("Transposing full rows, full columns, or mixed-reference ranges")
                    End If
                    Dim fromAddress = TransposePastedCell(first, targetRow - column, targetColumn - row)
                    Dim toAddress = If(last Is Nothing, fromAddress, TransposePastedCell(last, targetRow - column, targetColumn - row))
                    If fromAddress Is Nothing OrElse toAddress Is Nothing Then Return "#REF!"
                    Return If(last Is Nothing, fromAddress, fromAddress & separator & toAddress)
                End Function)
        End Function

        Private Shared Function TransposePastedCell(endpoint As ReferenceEndpoint, rowOffset As Integer, columnOffset As Integer) As String
            If endpoint.IsAbsoluteOnAxis(True) OrElse endpoint.IsAbsoluteOnAxis(False) Then Return endpoint.ColumnText & endpoint.RowText
            Dim row = endpoint.Column + rowOffset
            Dim column = endpoint.Row + columnOffset
            If row < 0 OrElse row >= RowCount OrElse column < 0 OrElse column >= ColumnCount Then Return Nothing
            Return ExcelCell.LocalCellAddress(row, column)
        End Function

    End Class

End Namespace
