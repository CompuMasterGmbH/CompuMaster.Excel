Imports System.Globalization
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports ExcelNumberFormat
Imports Color = System.Drawing.Color

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Const MaximumWorksheetPreviewCells As Integer = 10000

        ''' <summary>Lists the visible worksheets available for a worksheet preview.</summary>
        ''' <returns>Worksheet names in workbook order. Chart sheets and hidden worksheets are excluded.</returns>
        Public Function GetWorksheetPreviewNames() As IReadOnlyList(Of String)
            Using LockWorkbookOperation()
                Return Array.AsReadOnly(WorkbookSheets().Where(Function(sheet) IsVisible(sheet) AndAlso
                    TypeOf WorkbookPart.GetPartById(sheet.Id.Value) Is WorksheetPart).Select(Function(sheet) sheet.Name.Value).ToArray())
            End Using
        End Function

        ''' <summary>Reads the used bounds and first view settings of a visible worksheet.</summary>
        ''' <param name="sheetName">The worksheet name.</param>
        ''' <returns>The used bounds, frozen panes, and gridline visibility.</returns>
        Public Function GetWorksheetPreviewInfo(sheetName As String) As OpenXmlWorksheetPreviewInfo
            Using LockWorkbookOperation()
                Dim part = GetPreviewWorksheetPart(sheetName)
                Dim used = FindLastUsedCoordinates(part)
                Dim view = GetWorksheetView(part, 0UI, False)
                Dim pane = view?.GetFirstChild(Of Pane)()
                Dim state = pane?.State?.Value
                Dim frozen = state = PaneStateValues.Frozen OrElse state = PaneStateValues.FrozenSplit
                Dim rows = If(frozen, CInt(If(pane?.VerticalSplit?.Value, 0)), 0)
                Dim columns = If(frozen, CInt(If(pane?.HorizontalSplit?.Value, 0)), 0)
                Return New OpenXmlWorksheetPreviewInfo(used.RowIndex + 1, used.ColumnIndex + 1, rows, columns, If(view?.ShowGridLines?.Value, True))
            End Using
        End Function

        ''' <summary>Reads the stored display data and geometry for a bounded worksheet viewport.</summary>
        ''' <param name="sheetName">The visible worksheet name.</param>
        ''' <param name="startRowIndex">The zero-based index of the first row.</param>
        ''' <param name="startColumnIndex">The zero-based index of the first column.</param>
        ''' <param name="rowCount">The positive number of rows to read.</param>
        ''' <param name="columnCount">The positive number of columns to read.</param>
        ''' <returns>Detached, sparse cell data with row heights, column widths, and merged ranges.</returns>
        ''' <remarks>Formats saved values using the current culture. Includes base styles and preserves formula errors.
        ''' Uses saved formula results and never calculates formulas or conditional rules.</remarks>
        ''' <exception cref="ArgumentOutOfRangeException">The rectangle exceeds the worksheet grid or contains more than 10,000 cells.</exception>
        Public Function ReadWorksheetPreview(sheetName As String, startRowIndex As Integer, startColumnIndex As Integer,
                                             rowCount As Integer, columnCount As Integer) As OpenXmlWorksheetPreview
            Return ReadWorksheetPreview(sheetName, startRowIndex, startColumnIndex, rowCount, columnCount, showConditionalFormatting:=False)
        End Function

        ''' <inheritdoc cref="ReadWorksheetPreview(String, Integer, Integer, Integer, Integer)"/>
        ''' <param name="showConditionalFormatting">Whether to apply classic cell value rules with literal operands.</param>
        ''' <remarks>Uses saved cell values only and respects rule priority and Stop If True. A cell retains its base
        ''' appearance if an applicable rule cannot be resolved in this mode.</remarks>
        Public Function ReadWorksheetPreview(sheetName As String, startRowIndex As Integer, startColumnIndex As Integer,
                                             rowCount As Integer, columnCount As Integer, showConditionalFormatting As Boolean) As OpenXmlWorksheetPreview
            If startRowIndex < 0 OrElse startRowIndex >= OpenXmlExcelDataOperations.RowCount Then Throw New ArgumentOutOfRangeException(NameOf(startRowIndex))
            If startColumnIndex < 0 OrElse startColumnIndex >= OpenXmlExcelDataOperations.ColumnCount Then Throw New ArgumentOutOfRangeException(NameOf(startColumnIndex))
            If rowCount <= 0 OrElse rowCount > OpenXmlExcelDataOperations.RowCount - startRowIndex Then Throw New ArgumentOutOfRangeException(NameOf(rowCount))
            If columnCount <= 0 OrElse columnCount > OpenXmlExcelDataOperations.ColumnCount - startColumnIndex OrElse
                CLng(rowCount) * columnCount > MaximumWorksheetPreviewCells Then Throw New ArgumentOutOfRangeException(NameOf(columnCount))

            Using LockWorkbookOperation()
                Dim part = GetPreviewWorksheetPart(sheetName)
                Dim worksheet = part.Worksheet
                Dim lastRowIndex = startRowIndex + rowCount - 1
                Dim lastColumnIndex = startColumnIndex + columnCount - 1
                Dim merges = worksheet.Elements(Of MergeCells)().SelectMany(Function(group) group.Elements(Of MergeCell)()).
                    Select(Function(merge) New ExcelRange(sheetName, merge.Reference.Value)).Where(
                        Function(range) range.AddressStart.RowIndex <= lastRowIndex AndAlso range.AddressEnd.RowIndex >= startRowIndex AndAlso
                            range.AddressStart.ColumnIndex <= lastColumnIndex AndAlso range.AddressEnd.ColumnIndex >= startColumnIndex).ToArray()
                Dim mergeAnchors = New HashSet(Of (Integer, Integer))(merges.Select(
                    Function(merge) (merge.AddressStart.RowIndex, merge.AddressStart.ColumnIndex)))
                Dim outsideAnchors = merges.Select(Function(merge) merge.AddressStart).Where(
                    Function(anchor) anchor.RowIndex < startRowIndex OrElse anchor.ColumnIndex < startColumnIndex).
                    ToLookup(Function(anchor) anchor.RowIndex, Function(anchor) anchor.ColumnIndex)

                Dim rows = New Dictionary(Of Integer, Row)()
                For Each entry In EnumerateWorksheetRows(GetSheetData(part))
                    If entry.Index > lastRowIndex Then Exit For
                    If entry.Index >= startRowIndex OrElse outsideAnchors.Contains(entry.Index) Then rows.Add(entry.Index, entry.Value)
                Next

                Dim columnLayouts = worksheet.Elements(Of Columns)().SelectMany(Function(group) group.Elements(Of Column)()).
                    Where(Function(column) column.Min IsNot Nothing AndAlso column.Max IsNot Nothing).ToArray()
                Dim viewportColumns = ReadPreviewColumns(columnLayouts, startColumnIndex, lastColumnIndex)
                Dim format = worksheet.SheetFormatProperties
                Dim rowHeights(rowCount - 1) As Double
                Dim columnWidths(columnCount - 1) As Double
                Dim defaultColumnWidth = DefaultChartColumnWidth(format)
                For offset = 0 To columnWidths.Length - 1
                    Dim layout = viewportColumns(offset)
                    columnWidths(offset) = If(If(layout?.Hidden?.Value, False), 0,
                        If(layout?.Width Is Nothing, defaultColumnWidth, ColumnWidthInPixels(layout.Width.Value, 7)))
                Next

                Dim pending As New List(Of (Row As Integer, Column As Integer, Cell As Cell, StyleIndex As UInteger))()
                For Each rowIndex In Enumerable.Range(startRowIndex, rowCount).Union(outsideAnchors.Select(Function(group) group.Key)).OrderBy(Function(key) key)
                    Dim row As Row = Nothing
                    rows.TryGetValue(rowIndex, row)
                    Dim columnsInRow As IEnumerable(Of Integer) = outsideAnchors(rowIndex)
                    If rowIndex >= startRowIndex Then
                        rowHeights(rowIndex - startRowIndex) = PreviewRowHeight(row, format)
                        columnsInRow = Enumerable.Range(startColumnIndex, columnCount).Union(columnsInRow)
                    End If
                    Dim targets = columnsInRow.OrderBy(Function(column) column).ToArray()
                    Dim cells = ReadPreviewRowCells(row, targets)
                    For Each columnIndex In targets
                        Dim cell As Cell = Nothing
                        cells.TryGetValue(columnIndex, cell)
                        Dim styleIndex = PreviewCellStyleIndex(worksheet, row, cell, columnIndex, startColumnIndex, viewportColumns)
                        If (cell IsNot Nothing AndAlso (cell.CellValue IsNot Nothing OrElse cell.InlineString IsNot Nothing OrElse cell.CellFormula IsNot Nothing)) OrElse
                            styleIndex <> 0UI OrElse mergeAnchors.Contains((rowIndex, columnIndex)) Then
                            pending.Add((rowIndex, columnIndex, cell, styleIndex))
                        End If
                    Next
                Next

                Dim rules As PreviewConditionalRule() = Array.Empty(Of PreviewConditionalRule)()
                If showConditionalFormatting AndAlso pending.Count <> 0 Then
                    rules = ReadPreviewConditionalRules(worksheet, sheetName,
                        Function(range) (range.AddressStart.RowIndex <= lastRowIndex AndAlso range.AddressEnd.RowIndex >= startRowIndex AndAlso
                            range.AddressStart.ColumnIndex <= lastColumnIndex AndAlso range.AddressEnd.ColumnIndex >= startColumnIndex) OrElse
                            outsideAnchors.Any(Function(group) group.Any(Function(column) CellIsInRange(group.Key, column, range))))
                End If
                Dim results = ReadPreviewCellValues(sheetName, pending, rules)
                Return New OpenXmlWorksheetPreview(results, merges, rowHeights, columnWidths)
            End Using
        End Function

        Private Function GetPreviewWorksheetPart(sheetName As String) As WorksheetPart
            Dim sheet = FindSheet(sheetName)
            Dim part = TryCast(WorkbookPart.GetPartById(sheet.Id.Value), WorksheetPart)
            If part Is Nothing OrElse Not IsVisible(sheet) Then Throw New ArgumentException("The selected sheet is not a visible worksheet.", NameOf(sheetName))
            Return part
        End Function

        Private Shared Function ReadPreviewColumns(layouts As Column(), first As Integer, last As Integer) As Column()
            Dim result(last - first) As Column
            For Each layout In layouts
                For index = Math.Max(first, CInt(layout.Min.Value) - 1) To Math.Min(last, CInt(layout.Max.Value) - 1)
                    If result(index - first) Is Nothing Then result(index - first) = layout
                Next
            Next
            Return result
        End Function

        Private Shared Function PreviewRowHeight(row As Row, format As SheetFormatProperties) As Double
            If If(row?.Hidden?.Value, row Is Nothing AndAlso If(format?.ZeroHeight?.Value, False)) Then Return 0
            Return If(row?.Height?.Value, If(format?.DefaultRowHeight?.Value, 15.0)) * 96.0 / 72.0
        End Function

        Private Shared Function ReadPreviewRowCells(row As Row, columns As Integer()) As Dictionary(Of Integer, Cell)
            Dim results As New Dictionary(Of Integer, Cell)()
            If row Is Nothing Then Return results
            Dim columnIndex = -1
            For Each cell In row.Elements(Of Cell)()
                columnIndex = If(cell.CellReference Is Nothing, columnIndex + 1,
                    New ExcelCell(Nothing, cell.CellReference.Value, ExcelCell.ValueTypes.All).ColumnIndex)
                If columnIndex > columns(columns.Length - 1) Then Exit For
                If Array.BinarySearch(columns, columnIndex) >= 0 Then results.Add(columnIndex, cell)
            Next
            Return results
        End Function

        Private Shared Function PreviewCellStyleIndex(worksheet As Worksheet, row As Row, cell As Cell, columnIndex As Integer,
                                                      firstColumnIndex As Integer, columns As Column()) As UInteger
            Dim offset = columnIndex - firstColumnIndex
            If offset < 0 OrElse offset >= columns.Length Then Return WorksheetCellStyleIndex(worksheet, row, cell, columnIndex)
            If cell?.StyleIndex IsNot Nothing Then Return cell.StyleIndex.Value
            If If(row?.CustomFormat?.Value, False) AndAlso row.StyleIndex IsNot Nothing Then Return row.StyleIndex.Value
            Return If(columns(offset)?.Style?.Value, 0UI)
        End Function

        Private Function ReadPreviewCellValues(sheetName As String,
                                               pending As List(Of (Row As Integer, Column As Integer, Cell As Cell, StyleIndex As UInteger)),
                                               rules As PreviewConditionalRule()) As OpenXmlWorksheetPreviewCell()
            If pending.Count = 0 Then Return Array.Empty(Of OpenXmlWorksheetPreviewCell)()
            Dim styles = CurrentStyles
            Dim palette = GetThemePalette()
            Dim styled As New Dictionary(Of UInteger, (Formatting As ExcelCellFormatting, Format As NumberFormat, Foreground As Color?, Background As Color?))()
            Dim sharedStringIndexes As New HashSet(Of Integer)(pending.Select(Function(item) PreviewSharedStringIndex(item.Cell)).
                Where(Function(index) index.HasValue).Select(Function(index) index.Value))
            Dim sharedStrings = ReadPreviewSharedStrings(sharedStringIndexes)
            Dim results(pending.Count - 1) As OpenXmlWorksheetPreviewCell

            For position = 0 To pending.Count - 1
                Dim entry = pending(position)
                Dim appearance As (Formatting As ExcelCellFormatting, Format As NumberFormat, Foreground As Color?, Background As Color?) = Nothing
                If Not styled.TryGetValue(entry.StyleIndex, appearance) Then
                    appearance = PreviewAppearance(ReadStoredCellFormatting(styles, entry.StyleIndex), palette)
                    styled.Add(entry.StyleIndex, appearance)
                End If
                Dim missing = IsMissingFormulaResult(entry.Cell)
                Dim text = String.Empty
                If Not missing Then
                    Dim sharedIndex = PreviewSharedStringIndex(entry.Cell)
                    Dim value = If(sharedIndex.HasValue, sharedStrings(sharedIndex.GetValueOrDefault()),
                        ReadCellValue(sheetName, entry.Row, entry.Column, entry.Cell))
                    Dim isError = entry.Cell?.DataType?.Value = CellValues.Error
                    If rules.Length <> 0 AndAlso value IsNot Nothing AndAlso Not isError.GetValueOrDefault() Then
                        Try
                            Dim conditional = ReadPreviewConditionalStyle(rules, entry.Row, entry.Column, value, styles, entry.StyleIndex)
                            If conditional IsNot Nothing Then appearance = PreviewAppearance(conditional, palette)
                        Catch ex As Exception When TypeOf ex Is FormatException OrElse TypeOf ex Is OverflowException OrElse TypeOf ex Is ArgumentException OrElse
                                                   TypeOf ex Is NotSupportedException OrElse TypeOf ex Is IO.InvalidDataException
                            ' An unreadable differential style leaves the base cell readable.
                        End Try
                    End If
                    text = If(isError, CStr(value), FormatCellValue(value, appearance.Format))
                End If
                results(position) = New OpenXmlWorksheetPreviewCell(entry.Row, entry.Column, If(text, String.Empty), entry.Cell?.CellFormula?.Text, missing,
                    appearance.Formatting, appearance.Foreground, appearance.Background)
            Next
            Return results
        End Function

        Private Shared Function PreviewSharedStringIndex(cell As Cell) As Integer?
            If cell Is Nothing OrElse If(cell.DataType?.Value, CellValues.Number) <> CellValues.SharedString OrElse
                cell.CellValue?.Text Is Nothing OrElse IsMissingFormulaResult(cell) Then Return Nothing
            Return Integer.Parse(cell.CellValue.Text, CultureInfo.InvariantCulture)
        End Function

        Private Function ReadPreviewSharedStrings(indexes As HashSet(Of Integer)) As Dictionary(Of Integer, String)
            Dim strings As New Dictionary(Of Integer, String)(indexes.Count)
            If indexes.Count = 0 Then Return strings
            Dim items = WorkbookPart.SharedStringTablePart?.SharedStringTable?.Elements(Of SharedStringItem)()
            If items IsNot Nothing Then
                Dim index = 0
                For Each item In items
                    If indexes.Remove(index) Then strings.Add(index, DecodeText(item))
                    If indexes.Count = 0 Then Exit For
                    index += 1
                Next
            End If
            If indexes.Count <> 0 Then Throw New FormatException("The cell refers to a missing shared string.")
            Return strings
        End Function

        Private Shared Function PreviewAppearance(formatting As ExcelCellFormatting, palette As String()) As (
            Formatting As ExcelCellFormatting, Format As NumberFormat, Foreground As Color?, Background As Color?)
            Return (formatting, New NumberFormat(formatting.NumberFormat),
                ResolvePreviewColor(formatting.FontStyleColor, palette), ResolvePreviewColor(formatting.FillStyleColor, palette))
        End Function

        Private Shared Function ResolvePreviewColor(styleColor As ExcelStyleColor, palette As String()) As Color?
            Dim css = CssDesignColor(styleColor, palette)
            If css Is Nothing Then Return Nothing
            Return Color.FromArgb(Integer.Parse(css.Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture) Or &HFF000000)
        End Function

    End Class

End Namespace
