Imports System.Globalization
Imports System.Text
Imports ClosedXML.Excel

Namespace ExcelOps

    Partial Public Class ClosedXmlExcelDataOperations

        ''' <inheritdoc/>
        Protected Overrides ReadOnly Property SupportsHtmlExport As Boolean
            Get
                Return True
            End Get
        End Property

        ''' <inheritdoc/>
        Protected Overrides ReadOnly Property DefaultHtmlExportResourceLimits As HtmlExportResourceLimits
            Get
                Return HtmlExportResourceLimits.Default
            End Get
        End Property

        ''' <inheritdoc/>
        Protected Overrides Sub ExportSheetToHtmlInternal(worksheetName As String, sb As StringBuilder, options As HtmlSheetExportOptions)
            Using output = CreateHtmlExportWriter(sb, options)
                RenderWorksheetHtml(worksheetName, output, options)
            End Using
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Function ShouldRenderHtmlWorksheetCharts(worksheetName As String, options As HtmlSheetExportOptions) As Boolean
            ValidateHtmlExportRange(options)
            Dim sheet = Worksheet(worksheetName)
            If (options.PictureOutputMode = HtmlPictureOutputMode.Embed OrElse options.PictureOutputMode = HtmlPictureOutputMode.Files) AndAlso
                sheet.Pictures.Any() Then
                Throw Unsupported("rendering pictures on worksheet '" & worksheetName & "' as HTML")
            End If
            If (options.ChartOutputMode = HtmlChartOutputMode.Embed OrElse options.ChartOutputMode = HtmlChartOutputMode.Files) AndAlso
                _worksheetsWithCharts.Contains(sheet.Name) Then
                Throw Unsupported("rendering charts on worksheet '" & worksheetName & "' as HTML")
            End If
            Return False
        End Function

        ''' <inheritdoc/>
        Protected Overrides Sub RenderWorksheetHtml(worksheetName As String, output As HtmlExportWriter, options As HtmlSheetExportOptions)
            ValidateHtmlExportRange(options)
            If options.RenderConditionalFormatting Then Throw Unsupported("rendering conditional formatting in HTML")

            Dim sheet = Worksheet(worksheetName)
            Dim range = sheet.RangeUsed(XLCellsUsedOptions.Contents Or XLCellsUsedOptions.NormalFormats Or XLCellsUsedOptions.MergedRanges)
            If range Is Nothing Then
                options.AppendEmptySheetHtml(output)
                Return
            End If
            Dim bounds = range.RangeAddress
            Dim firstRow = Math.Max(options.FirstRowIndex, bounds.FirstAddress.RowNumber - 1)
            Dim firstColumn = Math.Max(options.FirstColumnIndex, bounds.FirstAddress.ColumnNumber - 1)
            Dim lastRow = Math.Min(options.LastRowIndex.GetValueOrDefault(Integer.MaxValue), bounds.LastAddress.RowNumber - 1)
            Dim lastColumn = Math.Min(options.LastColumnIndex.GetValueOrDefault(Integer.MaxValue), bounds.LastAddress.ColumnNumber - 1)
            If lastRow < firstRow OrElse lastColumn < firstColumn Then
                options.AppendEmptySheetHtml(output)
                Return
            End If
            output.ReserveWorksheet(lastRow - firstRow + 1, lastColumn - firstColumn + 1)

            Dim mergeRows As New Dictionary(Of Integer, List(Of ExcelRange))
            For Each merge In MergedCells(worksheetName)
                Dim start = merge.AddressStart
                Dim finish = merge.AddressEnd
                If start.RowIndex > lastRow OrElse finish.RowIndex < firstRow OrElse
                    start.ColumnIndex > lastColumn OrElse finish.ColumnIndex < firstColumn Then Continue For
                If start.RowIndex < firstRow OrElse finish.RowIndex > lastRow OrElse
                    start.ColumnIndex < firstColumn OrElse finish.ColumnIndex > lastColumn Then
                    Throw New ArgumentException("The HTML export range partially intersects merged cells '" & merge.LocalAddress() & "' on worksheet '" & worksheetName & "'.", NameOf(options))
                End If
                For row = start.RowIndex To finish.RowIndex
                    Dim rowMerges As List(Of ExcelRange) = Nothing
                    If Not mergeRows.TryGetValue(row, rowMerges) Then
                        rowMerges = New List(Of ExcelRange)
                        mergeRows.Add(row, rowMerges)
                    End If
                    rowMerges.Add(merge)
                Next
            Next

            Dim headers As New HashSet(Of Integer)(If(options.EffectiveTableHeaderRowIndexes(), New List(Of Integer)))
            output.Append("<table class=""").AppendEncoded(options.TableCssClassName).Append(""">")
            For row = firstRow To lastRow
                options.CancellationToken.ThrowIfCancellationRequested()
                Dim rowMerges As List(Of ExcelRange) = Nothing
                mergeRows.TryGetValue(row, rowMerges)
                Dim mergesByColumn = rowMerges?.ToDictionary(Function(merge) merge.AddressStart.ColumnIndex)
                Dim tag = If(headers.Contains(row), "th", "td")
                output.Append("<tr>")
                Dim column = firstColumn
                While column <= lastColumn
                    Dim merge As ExcelRange = Nothing
                    If mergesByColumn IsNot Nothing Then mergesByColumn.TryGetValue(column, merge)
                    If merge Is Nothing OrElse merge.AddressStart.RowIndex = row Then
                        Dim cell = sheet.Cell(row + 1, column + 1)
                        Dim content = If(options.FormulaCalculationMode = FormulaCalculationMode.EngineDefault,
                            FormattedText(cell), ResolveHtmlCellText(worksheetName, row, column, options, Function() FormattedText(cell)))
                        output.Append("<").Append(tag)
                        If merge IsNot Nothing Then
                            output.Append(" rowspan=""").Append(merge.AddressEnd.RowIndex - row + 1).
                                Append(""" colspan=""").Append(merge.AddressEnd.ColumnIndex - column + 1).Append(""""c)
                        End If
                        Dim css = CssStyle(cell.Style)
                        If css.Length <> 0 Then output.Append(" style=""").AppendEncoded(css).Append(""""c)
                        output.Append(">").AppendEncoded(content).Append("</").Append(tag).Append(">")
                    End If
                    column = If(merge Is Nothing, column + 1, merge.AddressEnd.ColumnIndex + 1)
                End While
                output.Append("</tr>")
            Next
            output.Append("</table>")
        End Sub

        Private Shared Function CssStyle(style As IXLStyle) As String
            Dim css As New StringBuilder()
            If style.Font.Bold Then css.Append("font-weight:bold;")
            If style.Font.Italic Then css.Append("font-style:italic;")
            If style.Font.Strikethrough Then css.Append("text-decoration:line-through;")
            Select Case style.Alignment.Horizontal
                Case XLAlignmentHorizontalValues.Left
                    css.Append("text-align:left;")
                Case XLAlignmentHorizontalValues.Center, XLAlignmentHorizontalValues.CenterContinuous
                    css.Append("text-align:center;")
                Case XLAlignmentHorizontalValues.Right
                    css.Append("text-align:right;")
                Case XLAlignmentHorizontalValues.Justify
                    css.Append("text-align:justify;")
            End Select
            If style.Alignment.WrapText Then css.Append("white-space:pre-wrap;")
            AppendRgb(css, "color", style.Font.FontColor)
            If style.Fill.PatternType = XLFillPatternValues.Solid Then AppendRgb(css, "background-color", style.Fill.BackgroundColor)
            Return css.ToString()
        End Function

        Private Shared Sub AppendRgb(css As StringBuilder, propertyName As String, color As XLColor)
            If color.ColorType <> XLColorType.Color Then Return
            css.Append(propertyName).Append(":#").Append((color.Color.ToArgb() And &HFFFFFF).ToString("X6", CultureInfo.InvariantCulture)).Append(";"c)
        End Sub
    End Class

End Namespace
