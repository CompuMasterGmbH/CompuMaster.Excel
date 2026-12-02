Imports DocumentFormat.OpenXml.Spreadsheet
Imports Color = System.Drawing.Color
Imports Drawing = DocumentFormat.OpenXml.Drawing

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Reads the supported properties of the stored base style for a cell.</summary>
        ''' <param name="cell">The worksheet cell to inspect, including a cell with no stored value.</param>
        ''' <returns>A detached formatting description that can be used as a formatting patch.</returns>
        ''' <remarks>Includes inherited row, column and named-style properties. Conditional formatting is excluded.
        ''' Use CopyCellFormatting to transfer the complete stored record, including additional style properties.</remarks>
        Public Function GetCellFormatting(cell As ExcelCell) As ExcelCellFormatting
            ValidateAddress(cell)
            ValidateCoordinates(cell.RowIndex, cell.ColumnIndex)
            Using LockWorkbookOperation()
                Dim styles = CurrentStyles
                Dim index = GetStoredStyleIndex(cell)
                Dim format = GetCellFormat(styles, index)
                Dim named = styles?.CellStyleFormats?.Elements(Of CellFormat)().ElementAtOrDefault(CInt(If(format?.FormatId?.Value, 0UI)))
                Dim font = styles?.Fonts?.Elements(Of Font)().ElementAtOrDefault(StyleComponentId(format?.ApplyFont?.Value, format?.FontId?.Value, named?.FontId?.Value))
                Dim fill = styles?.Fills?.Elements(Of Fill)().ElementAtOrDefault(StyleComponentId(format?.ApplyFill?.Value, format?.FillId?.Value, named?.FillId?.Value))
                Dim border = styles?.Borders?.Elements(Of Border)().ElementAtOrDefault(StyleComponentId(format?.ApplyBorder?.Value, format?.BorderId?.Value, named?.BorderId?.Value))
                Dim alignment = If(If(format?.ApplyAlignment?.Value, True), If(format?.Alignment, named?.Alignment), named?.Alignment)
                Dim rotation = CInt(If(alignment?.TextRotation?.Value, 0UI))
                Dim pattern = fill?.PatternFill
                Dim result As New ExcelCellFormatting With {
                    .NumberFormat = If(If(format?.ApplyNumberFormat?.Value, True) AndAlso format?.NumberFormatId IsNot Nothing,
                                       NumberFormatCode(styles, index), WorkbookNumberFormatCode(styles, If(named?.NumberFormatId?.Value, 0UI))),
                    .FontName = font?.FontName?.Val?.Value,
                    .FontSize = font?.FontSize?.Val?.Value,
                    .FontStyleColor = If(ReadStyleColor(font?.Color), ExcelStyleColor.Automatic),
                    .Bold = font?.Bold IsNot Nothing AndAlso If(font.Bold.Val?.Value, True),
                    .Italic = font?.Italic IsNot Nothing AndAlso If(font.Italic.Val?.Value, True),
                    .Strikethrough = font?.Strike IsNot Nothing AndAlso If(font.Strike.Val?.Value, True),
                    .Underline = If(font?.Underline Is Nothing, ExcelFontUnderline.None,
                        If(ParseStyleEnum(Of ExcelFontUnderline)(font.Underline.Val?.InnerText), ExcelFontUnderline.Single)),
                    .HorizontalAlignment = ParseStyleEnum(Of ExcelHorizontalAlignment)(alignment?.Horizontal?.InnerText),
                    .VerticalAlignment = ParseStyleEnum(Of ExcelVerticalAlignment)(alignment?.Vertical?.InnerText),
                    .WrapText = If(alignment?.WrapText?.Value, False),
                    .ShrinkToFit = If(alignment?.ShrinkToFit?.Value, False),
                    .TextRotation = If(rotation > 90 AndAlso rotation <= 180, 90 - rotation, rotation),
                    .Indent = CInt(If(alignment?.Indent?.Value, 0UI)),
                    .LeftBorder = ReadStyleBorder(border?.LeftBorder),
                    .RightBorder = ReadStyleBorder(border?.RightBorder),
                    .TopBorder = ReadStyleBorder(border?.TopBorder),
                    .BottomBorder = ReadStyleBorder(border?.BottomBorder),
                    .DiagonalBorder = ReadStyleBorder(border?.DiagonalBorder),
                    .DiagonalUp = If(border?.DiagonalUp?.Value, False),
                    .DiagonalDown = If(border?.DiagonalDown?.Value, False)
                }
                If pattern?.PatternType?.Value = PatternValues.Solid Then
                    result.FillStyleColor = If(ReadStyleColor(pattern.ForegroundColor), ExcelStyleColor.Automatic)
                ElseIf fill Is Nothing OrElse pattern?.PatternType?.Value = PatternValues.None Then
                    result.FillColor = Color.Empty
                End If
                Return result
            End Using
        End Function

        ''' <summary>Copies one cell's stored style to a rectangular range.</summary>
        ''' <param name="source">The cell whose style is copied, including inherited formatting.</param>
        ''' <param name="destination">The receiving workbook, which may be this workbook.</param>
        ''' <param name="targetRange">The cells to format. Their values and formulas are retained.</param>
        ''' <param name="preserveThemeReferences">True to use the destination design palette for copied theme references. False preserves source colors when the themes differ.</param>
        Public Sub CopyCellFormatting(source As ExcelCell, destination As OpenXmlExcelDataOperations, targetRange As ExcelRange,
                                      Optional preserveThemeReferences As Boolean = False)
            ValidateAddress(source)
            ValidateCoordinates(source.RowIndex, source.ColumnIndex)
            If destination Is Nothing Then Throw New ArgumentNullException(NameOf(destination))
            ValidateFormattingRange(targetRange)

            Dim index As UInteger
            Dim styles As Stylesheet
            Dim theme As Drawing.Theme
            Dim palette As String()
            Using LockWorkbookOperation()
                index = GetStoredStyleIndex(source)
                styles = If(DirectCast(CurrentStyles?.CloneNode(True), Stylesheet), New Stylesheet())
                InitializeCellFormats(styles)
                theme = DirectCast(CurrentTheme?.CloneNode(True), Drawing.Theme)
                palette = If(preserveThemeReferences OrElse destination Is Me, Nothing, GetThemePalette())
            End Using
            destination.ApplyTransferredCellStyle(targetRange, styles, index, theme, palette)
        End Sub

        Private Function GetStoredStyleIndex(cell As ExcelCell) As UInteger
            Dim worksheet = GetWorksheetPart(cell.SheetName)
            Dim row = FindRow(GetSheetData(worksheet), cell.RowIndex, False)
            Return WorksheetCellStyleIndex(worksheet.Worksheet, row, FindCell(row, cell.RowIndex, cell.ColumnIndex, False), cell.ColumnIndex)
        End Function

        Private Sub ApplyTransferredCellStyle(targetRange As ExcelRange, sourceStyles As Stylesheet, sourceIndex As UInteger,
                                              sourceTheme As Drawing.Theme, sourcePalette As String())
            Using LockWorkbookOperation()
                Dim styles = If(DirectCast(CurrentStyles?.CloneNode(True), Stylesheet), New Stylesheet())
                InitializeCellFormats(styles)
                Dim materialize = sourcePalette IsNot Nothing AndAlso
                    Not String.Equals(sourceTheme?.OuterXml, CurrentTheme?.OuterXml, StringComparison.Ordinal)
                Dim transfer As New WorksheetStyleTransfer(sourceStyles, styles, If(materialize, sourcePalette, Nothing), sourceTheme)
                Dim targetIndex = transfer.MapCellFormat(sourceIndex)
                SetStoredCellStyle(targetRange, styles, targetIndex)
            End Using
        End Sub

        Private Shared Function StyleComponentId(apply As Boolean?, actual As UInteger?, inherited As UInteger?) As Integer
            Return CInt(If(If(apply, True), If(actual, If(inherited, 0UI)), If(inherited, 0UI)))
        End Function

        Private Shared Function ParseStyleEnum(Of T As Structure)(value As String) As T?
            Dim result As T
            If [Enum].TryParse(value, True, result) AndAlso [Enum].IsDefined(GetType(T), result) Then Return result
            Return Nothing
        End Function

        Private Shared Function ReadStyleBorder(edge As BorderPropertiesType) As ExcelCellBorder
            Dim style = If(ParseStyleEnum(Of ExcelBorderLineStyle)(edge?.Style?.InnerText), ExcelBorderLineStyle.None)
            Return ExcelCellBorder.FromStyleColor(style, ReadStyleColor(edge?.Color))
        End Function

    End Class

End Namespace
