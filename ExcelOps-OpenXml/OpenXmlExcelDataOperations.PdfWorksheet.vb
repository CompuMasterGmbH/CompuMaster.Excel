Imports System.Globalization
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports ExcelNumberFormat
Imports SkiaSharp

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private NotInheritable Partial Class PdfWorksheet
            Implements IDisposable

            Private ReadOnly _owner As OpenXmlExcelDataOperations
            Private ReadOnly _part As WorksheetPart
            Private ReadOnly _name As String
            Private ReadOnly _layout As WorksheetPrintLayout
            Private ReadOnly _settings As PdfExportSettings
            Private ReadOnly _styles As Stylesheet
            Private ReadOnly _palette As String()
            Private ReadOnly _indexedColors As String()
            Private ReadOnly _pivotStyles As ExportPivotStyle()
            Private ReadOnly _rows As Dictionary(Of Integer, Row)
            Private ReadOnly _cells As ILookup(Of Integer, (RowIndex As Integer, ColumnIndex As Integer, Value As Cell))
            Private ReadOnly _merges As ExcelRange()
            Private ReadOnly _columns As Column()
            Private ReadOnly _sharedStrings As SharedStringItem()
            Private ReadOnly _numberFormats As New Dictionary(Of UInteger, NumberFormat)
            Private ReadOnly _styleCache As New Dictionary(Of UInteger, PdfCellStyle)
            Private ReadOnly _valueCache As New Dictionary(Of (Row As Integer, Column As Integer), Object)
            Private ReadOnly _typefaces As New Dictionary(Of (Family As String, Bold As Boolean, Italic As Boolean), SKTypeface)
            Private ReadOnly _date1904 As Boolean
            Private ReadOnly _printOptions As PrintOptions

            Friend Sub New(owner As OpenXmlExcelDataOperations, part As WorksheetPart, name As String, layout As WorksheetPrintLayout, settings As PdfExportSettings)
                _owner = owner
                _part = part
                _name = name
                _layout = layout
                _settings = settings
                _styles = owner.CurrentStyles
                _palette = owner.GetThemePalette()
                _indexedColors = If(_styles?.Colors?.IndexedColors?.Elements(Of RgbColor)().Take(64).
                    Select(Function(item) item.Rgb?.Value).ToArray(), Array.Empty(Of String)())
                _pivotStyles = PivotExportStyles(part, name, _styles)
                Dim data = GetSheetData(part)
                _rows = EnumerateWorksheetRows(data).ToDictionary(Function(row) row.Index, Function(row) row.Value)
                _cells = EnumerateWorksheetCells(data).ToLookup(Function(cell) cell.RowIndex)
                _merges = owner.MergedCells(name).ToArray()
                _columns = part.Worksheet.Elements(Of Columns)().SelectMany(Function(group) group.Elements(Of Column)()).ToArray()
                _sharedStrings = owner.WorkbookPart.SharedStringTablePart?.SharedStringTable?.Elements(Of SharedStringItem)().ToArray()
                _date1904 = If(owner.WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False)
                _printOptions = part.Worksheet.GetFirstChild(Of PrintOptions)()
            End Sub

            Friend Iterator Function Pages() As IEnumerable(Of PlannedPdfPage)
                Dim sheetPage = 0
                For Each section In _layout.Sections
                    For Each page In section.Pages
                        Dim current = sheetPage
                        Dim bands = page
                        Yield New PlannedPdfPage(_layout.PaperWidth, _layout.PaperHeight,
                            Sub(canvas, index, total) DrawPage(canvas, bands, section.ScalePercent / 100.0, current, index, total))
                        sheetPage += 1
                    Next
                Next
            End Function

            Private Sub DrawPage(canvas As SKCanvas, page As OpenXmlPrintPagination.Page, scale As Double, sheetPage As Integer, index As Integer, total As Integer)
                LoadConditionalRules()
                Dim margins = _layout.Margins
                Dim width = _layout.PaperWidth - margins.Left - margins.Right
                Dim height = _layout.PaperHeight - margins.Top - margins.Bottom
                Dim rows = PageBands(page.Rows, page.RepeatedRows, _layout.RowPositions)
                Dim columns = PageBands(page.Columns, page.RepeatedColumns, _layout.ColumnPositions)
                Dim headings = If(_printOptions?.Headings?.Value, False)
                Dim headingWidth = If(headings, PrintedRowHeadingWidth, 0.0)
                Dim headingHeight = If(headings, PrintedColumnHeadingHeight, 0.0)
                Dim x = margins.Left
                Dim y = margins.Top
                Dim cellWidth = columns.Sum(Function(band) band.Length)
                Dim cellHeight = rows.Sum(Function(band) band.Length)
                Dim gridWidth = (headingWidth + cellWidth) * scale
                Dim gridHeight = (headingHeight + cellHeight) * scale
                If If(_printOptions?.HorizontalCentered?.Value, False) Then x += Math.Max(0, width - gridWidth) / 2
                If If(_printOptions?.VerticalCentered?.Value, False) Then y += Math.Max(0, height - gridHeight) / 2
                canvas.Save()
                canvas.ClipRect(SkRect(margins.Left, margins.Top, margins.Left + width, margins.Top + height))
                canvas.Translate(CSng(x), CSng(y))
                canvas.Scale(CSng(scale))
                If headings Then DrawHeadings(canvas, rows, columns, headingWidth, headingHeight)
                canvas.Translate(CSng(headingWidth), CSng(headingHeight))
                For Each row In rows
                    For Each column In columns
                        canvas.Save()
                        canvas.ClipRect(SkRect(column.Offset, row.Offset, column.Offset + column.Length, row.Offset + row.Length))
                        Dim left = _layout.ColumnPositions(column.Cells.First) - column.Offset
                        Dim top = _layout.RowPositions(row.Cells.First) - row.Offset
                        canvas.Translate(CSng(-left), CSng(-top))
                        ' Repeated titles share an internal edge with the data band.
                        DrawCells(canvas, row.Cells, column.Cells, SkRect(left, top, left + cellWidth, top + cellHeight))
                        DrawDrawings(canvas, row.Cells, column.Cells)
                        canvas.Restore()
                    Next
                Next
                canvas.Restore()
                DrawHeaderFooter(canvas, index, sheetPage, total, scale)
            End Sub

            Private Shared Function PageBands(content As OpenXmlPrintPagination.Band, repeated As OpenXmlPrintPagination.Band?, positions As Double()) As PdfPageBand()
                Dim band As New PdfPageBand(content, 0, positions)
                If Not repeated.HasValue Then Return {band}
                Dim title As New PdfPageBand(repeated.Value, 0, positions)
                Return {title, New PdfPageBand(content, title.Length, positions)}
            End Function

            Private Structure PdfPageBand
                Friend ReadOnly Cells As OpenXmlPrintPagination.Band
                Friend ReadOnly Offset As Double
                Friend ReadOnly Length As Double

                Friend Sub New(cells As OpenXmlPrintPagination.Band, offset As Double, positions As Double())
                    Me.Cells = cells
                    Me.Offset = offset
                    Me.Length = positions(cells.AfterLast) - positions(cells.First)
                End Sub
            End Structure

            Private Sub DrawHeadings(canvas As SKCanvas, rows As PdfPageBand(), columns As PdfPageBand(), headingWidth As Double, headingHeight As Double)
                Using font = CreateFont("Arial", 9, False, False), paint As New SKPaint With {.Color = SKColors.Black, .IsAntialias = True}
                    For Each band In rows
                        For index = band.Cells.First To band.Cells.AfterLast - 1
                            If _layout.RowPositions(index + 1) = _layout.RowPositions(index) Then Continue For
                            Dim top = headingHeight + band.Offset + _layout.RowPositions(index) - _layout.RowPositions(band.Cells.First)
                            canvas.DrawText((index + 1).ToString(CultureInfo.InvariantCulture), CSng(headingWidth - 3), CSng(top + 10), SKTextAlign.Right, font, paint)
                        Next
                    Next
                    For Each band In columns
                        For index = band.Cells.First To band.Cells.AfterLast - 1
                            Dim cellWidth = _layout.ColumnPositions(index + 1) - _layout.ColumnPositions(index)
                            If cellWidth = 0 Then Continue For
                            Dim center = headingWidth + band.Offset + _layout.ColumnPositions(index) - _layout.ColumnPositions(band.Cells.First) + cellWidth / 2
                            canvas.DrawText(ExcelCell.LocalCellAddress(0, index).TrimEnd("1"c), CSng(center), 11, SKTextAlign.Center, font, paint)
                        Next
                    Next
                End Using
            End Sub

            Private Sub DrawCells(canvas As SKCanvas, rows As OpenXmlPrintPagination.Band, columns As OpenXmlPrintPagination.Band, bounds As SKRect)
                Dim visibleMerges = _merges.Where(Function(merge) merge.AddressEnd.RowIndex >= rows.First AndAlso merge.AddressStart.RowIndex < rows.AfterLast AndAlso
                    merge.AddressEnd.ColumnIndex >= columns.First AndAlso merge.AddressStart.ColumnIndex < columns.AfterLast).ToArray()
                Dim text As New List(Of (Box As SKRect, Overflow As SKRect, Content As String, Value As Object, Style As PdfCellStyle))
                Dim gridlines = If(_printOptions?.GridLines?.Value, False)
                Dim borders As New Dictionary(Of SKRect, BorderPropertiesType)
                Dim spacers As New List(Of SKRect)
                Using paint As New SKPaint With {.IsAntialias = True}
                    For row = rows.First To rows.AfterLast - 1
                        If _layout.RowPositions(row) = _layout.RowPositions(row + 1) Then Continue For
                        Dim rowCells = _cells(row).ToDictionary(Function(cell) cell.ColumnIndex, Function(cell) cell.Value)
                        Dim rowFormat As Row = Nothing
                        _rows.TryGetValue(row, rowFormat)
                        Dim currentRow = row
                        Dim rowMerges = visibleMerges.Where(Function(merge) merge.AddressStart.RowIndex <= currentRow AndAlso merge.AddressEnd.RowIndex >= currentRow).ToArray()
                        For column = columns.First To columns.AfterLast - 1
                            If _layout.ColumnPositions(column) = _layout.ColumnPositions(column + 1) Then Continue For
                            Dim currentColumn = column
                            Dim merged = Array.Find(rowMerges, Function(merge) merge.AddressStart.ColumnIndex <= currentColumn AndAlso merge.AddressEnd.ColumnIndex >= currentColumn)
                            Dim cell As Cell = Nothing
                            rowCells.TryGetValue(column, cell)
                            Dim index = PrintStyleIndex(rowFormat, cell, column)
                            Dim style = ApplyPdfPivotStyle(CellStyle(index), row, column)
                            Dim box = SkRect(_layout.ColumnPositions(column), _layout.RowPositions(row), _layout.ColumnPositions(column + 1), _layout.RowPositions(row + 1))
                            If style.Fill.HasValue Then
                                paint.Color = style.Fill.Value
                                canvas.DrawRect(box, paint)
                            End If
                            If gridlines AndAlso merged Is Nothing AndAlso Not style.Fill.HasValue Then
                                paint.Color = New SKColor(192, 192, 192)
                                paint.StrokeWidth = 0.35F
                                canvas.DrawLine(box.Left, box.Bottom, box.Right, box.Bottom, paint)
                                canvas.DrawLine(box.Right, box.Top, box.Right, box.Bottom, paint)
                            End If
                            If cell Is Nothing AndAlso Not _hasConditionalRules Then
                                CollectCellBorders(borders, spacers, box, style.Border, merged Is Nothing)
                                Continue For
                            End If
                            Dim value = CellValue(row, column, cell)
                            Dim conditional = ConditionalCell(row, column, value, style)
                            If conditional.Fill.HasValue Then
                                paint.Color = conditional.Fill.Value
                                canvas.DrawRect(box, paint)
                            End If
                            CollectCellBorders(borders, spacers, box, conditional.Style.Border, merged Is Nothing AndAlso value Is Nothing)
                            DrawConditionalVisual(canvas, box, conditional, paint)
                            If value Is Nothing OrElse Not conditional.ShowValue Then Continue For
                            If merged IsNot Nothing Then
                                If merged.AddressStart.RowIndex <> row OrElse merged.AddressStart.ColumnIndex <> column Then Continue For
                                box = SkRect(box.Left, box.Top,
                                    _layout.ColumnPositions(Math.Min(_layout.ColumnPositions.Length - 1, merged.AddressEnd.ColumnIndex + 1)),
                                    _layout.RowPositions(Math.Min(_layout.RowPositions.Length - 1, merged.AddressEnd.RowIndex + 1)))
                            End If
                            Dim numberFormat = If(conditional.NumberFormat, GetCachedNumberFormat(_styles, index, _numberFormats))
                            Dim content = PrintCellText(value, numberFormat)
                            Dim overflow = box
                            If merged Is Nothing AndAlso TypeOf value Is String AndAlso CanOverflow(conditional.Style) Then
                                Dim nextColumn = column + 1
                                While nextColumn < columns.AfterLast AndAlso Not rowCells.ContainsKey(nextColumn)
                                    Dim targetColumn = nextColumn
                                    If Array.Exists(rowMerges, Function(merge) merge.AddressStart.ColumnIndex <= targetColumn AndAlso merge.AddressEnd.ColumnIndex >= targetColumn) Then Exit While
                                    nextColumn += 1
                                End While
                                overflow.Right = CSng(_layout.ColumnPositions(nextColumn))
                            End If
                            If conditional.Icon.HasValue Then box.Left += 12.0F
                            text.Add((box, overflow, content, value, conditional.Style))
                        Next
                    Next
                    ' A later cell can supply a stronger shared edge. Resolve those conflicts before collapsing spacers.
                    For Each spacer In spacers
                        CollapseSpacerBorders(borders, spacer, bounds)
                    Next
                    ' Paint each shared edge once, after neighboring fills can no longer cover it.
                    For Each edge In borders
                        DrawCellBorder(canvas, edge.Value, edge.Key, bounds, paint)
                    Next
                End Using
                For Each entry In text
                    DrawCellText(canvas, entry.Box, entry.Overflow, entry.Content, entry.Value, entry.Style)
                Next
            End Sub

            Private Function PrintCellText(value As Object, format As NumberFormat) As String
                If TypeOf value Is Boolean Then Return If(DirectCast(value, Boolean), "TRUE", "FALSE")
                If TypeOf value Is FormulaError Then Return DirectCast(value, FormulaError).Code
                If Not format.IsValid Then Return Convert.ToString(value, _settings.Culture)
                Return format.Format(value, _settings.Culture, _date1904)
            End Function

            Private Function CellValue(row As Integer, column As Integer, cell As Cell) As Object
                If cell Is Nothing Then Return Nothing
                Dim key = (row, column)
                Dim value As Object = Nothing
                If _valueCache.TryGetValue(key, value) Then Return value
                Try
                    If IsMissingFormulaResult(cell) AndAlso _settings.CalculationMode = FormulaCalculationMode.CalculateIfMissing Then
                        value = _owner.LookupCellValueAsObject(_name, row, column, _settings.CalculationMode)
                    Else
                        value = _owner.ReadCellValue(_name, row, column, cell, _sharedStrings)
                    End If
                Catch ex As MissingCalculatedCellValueException
                    _settings.Missing(ex)
                Catch ex As FeatureDisabledException
                    _settings.CalculationFailure(ex)
                Catch ex As NotSupportedException
                    _settings.CalculationFailure(ex)
                End Try
                _valueCache.Add(key, value)
                Return value
            End Function

            Private Function PrintStyleIndex(row As Row, cell As Cell, column As Integer) As UInteger
                If cell?.StyleIndex IsNot Nothing Then Return cell.StyleIndex.Value
                If If(row?.CustomFormat?.Value, False) AndAlso row.StyleIndex IsNot Nothing Then Return row.StyleIndex.Value
                Dim position = CUInt(column + 1)
                Return If(Array.Find(_columns, Function(entry) entry.Min.Value <= position AndAlso entry.Max.Value >= position)?.Style?.Value, 0UI)
            End Function

            Friend Sub Dispose() Implements IDisposable.Dispose
                DisposeDrawings()
                For Each picture In _headerPictures.Values
                    picture?.Image.Dispose()
                Next
                For Each typeface In _typefaces.Values
                    typeface.Dispose()
                Next
            End Sub
        End Class

        Private Shared Function SkRect(left As Double, top As Double, right As Double, bottom As Double) As SKRect
            Return New SKRect(CSng(left), CSng(top), CSng(right), CSng(bottom))
        End Function

    End Class

End Namespace
