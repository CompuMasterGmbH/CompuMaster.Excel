Imports System.Globalization
Imports System.Text
Imports System.Xml
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NumberFormat = ExcelNumberFormat.NumberFormat

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <inheritdoc/>
        Protected Overrides ReadOnly Property DefaultHtmlExportResourceLimits As HtmlExportResourceLimits
            Get
                Return HtmlExportResourceLimits.Default
            End Get
        End Property

        ''' <inheritdoc/>
        Protected Overrides Sub ExportSheetToHtmlInternal(worksheetName As String, sb As StringBuilder, options As HtmlSheetExportOptions)
            RenderWorksheetHtml(worksheetName, CreateHtmlExportWriter(sb, options), options)
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub RenderWorksheetHtml(worksheetName As String, output As HtmlExportWriter, options As HtmlSheetExportOptions)
            Using LockWorkbookOperation()
                ValidateHtmlExportRange(options)
                ExportWorksheetTableHtml(worksheetName, output, options, GetWorksheetPart(worksheetName))
            End Using
        End Sub

        Friend Overrides Sub RenderHtmlWorksheetGraphics(worksheetName As String, output As HtmlExportWriter, options As HtmlSheetExportOptions)
            ValidateHtmlExportRange(options)
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(worksheetName)
                If worksheet.DrawingsPart Is Nothing Then
                    ExportWorksheetTableHtml(worksheetName, output, options, worksheet)
                    Return
                End If
                Dim grid As New ChartGrid(worksheet)
                Dim viewport = grid.Rectangle(options.FirstRowIndex, options.LastRowIndex.GetValueOrDefault(RowCount - 1),
                                              options.FirstColumnIndex, options.LastColumnIndex.GetValueOrDefault(ColumnCount - 1))
                If viewport.Width <= 0 OrElse viewport.Height <= 0 Then
                    ExportWorksheetTableHtml(worksheetName, output, options, worksheet)
                    Return
                End If
                Dim media As New List(Of (Order As Integer, Bounds As ChartRectangle, Append As Action))
                If options.PictureOutputMode = HtmlPictureOutputMode.Embed OrElse options.PictureOutputMode = HtmlPictureOutputMode.Files Then
                    For Each picture In ReadWorksheetPictures(worksheet.DrawingsPart, grid, worksheetName, viewport)
                        Dim graphic As HtmlGraphic
                        Try
                            output.Media.BeginGraphic()
                            output.Media.CheckDimensions(picture.Bounds.Width, picture.Bounds.Height)
                            Using source = picture.Part.GetStream(IO.FileMode.Open, IO.FileAccess.Read)
                                graphic = output.Media.ReadGraphic(source, picture.Part.ContentType)
                            End Using
                        Catch ex As NotSupportedException
                            Throw New NotSupportedException($"Unable to export picture '{picture.Name}' on sheet '{worksheetName}': {ex.Message}", ex)
                        Catch ex As IO.InvalidDataException
                            Throw New IO.InvalidDataException($"Unable to export picture '{picture.Name}' on sheet '{worksheetName}': {ex.Message}", ex)
                        End Try
                        media.Add((picture.Order, picture.Bounds,
                            Sub() AppendAnchoredPicture(output, picture, graphic, viewport, options.PictureOutputMode = HtmlPictureOutputMode.Files)))
                    Next
                End If
                If options.ChartOutputMode = HtmlChartOutputMode.Embed OrElse options.ChartOutputMode = HtmlChartOutputMode.Files Then
                    RenderOpenXmlCharts(worksheet.DrawingsPart, grid, worksheetName, options.ChartRendering, viewport,
                        validateOnFirstChart:=True, htmlOptions:=options, htmlMedia:=output.Media,
                        onRendered:=Sub(chart, anchor, order, graphic)
                                        media.Add((order, anchor, Sub()
                                                                    AppendAnchoredChart(output, chart, graphic, anchor, viewport,
                                                                                        options.ChartOutputMode = HtmlChartOutputMode.Files)
                                                                End Sub))
                                    End Sub)
                End If
                If media.Count = 0 Then
                    ExportWorksheetTableHtml(worksheetName, output, options, worksheet)
                    Return
                End If
                Dim width = Math.Min(viewport.Right, media.Max(Function(item) item.Bounds.Right)) - viewport.X
                Dim height = Math.Min(viewport.Bottom, media.Max(Function(item) item.Bounds.Bottom)) - viewport.Y
                output.Append("<div class=""xlChartGrid"" style=""position:relative;display:flow-root;min-width:").
                    Append(CssPixels(width)).Append(";min-height:").Append(CssPixels(height)).AppendLine(""">")
                ExportWorksheetTableHtml(worksheetName, output, options, worksheet, grid, viewport)
                For Each item In media.OrderBy(Function(entry) entry.Order)
                    item.Append()
                Next
                output.AppendLine("</div>")
            End Using
        End Sub

        Friend Overrides Sub RenderHtmlChartSheet(sheetName As String, output As HtmlExportWriter, options As HtmlSheetExportOptions, separate As Boolean)
            Using LockWorkbookOperation()
                Dim graphic As HtmlGraphic = Nothing
                Dim charts = RenderOpenXmlCharts(GetChartSheetDrawing(sheetName), Nothing, sheetName, options.ChartRendering,
                    validateOnFirstChart:=True, htmlOptions:=options, htmlMedia:=output.Media,
                    onRendered:=Sub(image, anchor, order, asset) graphic = asset)
                If charts.Count <> 1 Then Throw New NotSupportedException($"Chart sheet '{sheetName}' must contain exactly one visible chart to be exported to HTML.")
                AppendHtmlChartSheetImage(output, charts(0).Image, graphic, separate)
            End Using
        End Sub

        Private Shared Sub AppendAnchoredChart(output As HtmlExportWriter, image As RenderedChart, graphic As HtmlGraphic,
                                               anchor As ChartRectangle, viewport As ChartRectangle, separate As Boolean)
            AppendGraphicSource(output, image.Name, graphic, "chart", separate)
            output.Append(""" style=""")
            AppendGraphicBox(output, anchor, viewport)
            output.AppendLine(""">")
        End Sub

        Private Shared Sub AppendAnchoredPicture(output As HtmlExportWriter, picture As WorksheetPicture, graphic As HtmlGraphic,
                                                 viewport As ChartRectangle, separate As Boolean)
            Dim anchor = picture.Anchor
            Dim bounds = picture.Bounds
            Dim crop = picture.Crop
            Dim transform = picture.Rotation <> 0 OrElse picture.FlipX OrElse picture.FlipY
            If Not transform AndAlso crop.Left = 0 AndAlso crop.Right = 0 AndAlso crop.Top = 0 AndAlso crop.Bottom = 0 Then
                AppendGraphicSource(output, picture.AlternativeText, graphic, "picture", separate)
                output.Append(""" style=""")
                AppendGraphicBox(output, anchor, viewport)
                output.AppendLine(""">")
                Return
            End If

            output.Append("<div style=""")
            AppendGraphicBox(output, bounds, viewport)
            output.Append("""><div style=""position:absolute;overflow:hidden;left:").Append(CssPixels(anchor.X - bounds.X)).
                Append(";top:").Append(CssPixels(anchor.Y - bounds.Y)).Append(";width:").Append(CssPixels(anchor.Width)).
                Append(";height:").Append(CssPixels(anchor.Height))
            If transform Then
                output.Append(";transform:rotate(").Append(picture.Rotation.ToString("0.#####", CultureInfo.InvariantCulture)).
                    Append("deg) scale(").Append(If(picture.FlipX, "-1", "1")).Append(",").Append(If(picture.FlipY, "-1", "1")).Append(")")
            End If
            output.Append(""">")
            AppendGraphicSource(output, picture.AlternativeText, graphic, "picture", separate)
            Dim width = anchor.Width / (1 - crop.Left - crop.Right)
            Dim height = anchor.Height / (1 - crop.Top - crop.Bottom)
            output.Append(""" style=""position:absolute;max-width:none;left:").Append(CssPixels(-crop.Left * width)).
                Append(";top:").Append(CssPixels(-crop.Top * height)).Append(";width:").Append(CssPixels(width)).
                Append(";height:").Append(CssPixels(height)).AppendLine("""></div></div>")
        End Sub

        Private Shared Sub AppendGraphicSource(output As HtmlExportWriter, alt As String, graphic As HtmlGraphic, kind As String, separate As Boolean)
            output.Append("<img src=""")
            output.AppendMarkup(Sub(builder) builder.Append(output.Media.SourceUrl(output, graphic, kind, separate)))
            output.Append(""" alt=""").AppendEncoded(alt)
        End Sub

        Private Shared Sub AppendGraphicBox(output As HtmlExportWriter, anchor As ChartRectangle, viewport As ChartRectangle)
            output.Append("position:absolute;left:").Append(CssPixels(anchor.X - viewport.X)).
                Append(";top:").Append(CssPixels(anchor.Y - viewport.Y)).
                Append(";width:").Append(CssPixels(anchor.Width)).Append(";height:").Append(CssPixels(anchor.Height))
            Dim top = Math.Max(0, viewport.Y - anchor.Y)
            Dim right = Math.Max(0, anchor.Right - viewport.Right)
            Dim bottom = Math.Max(0, anchor.Bottom - viewport.Bottom)
            Dim left = Math.Max(0, viewport.X - anchor.X)
            If top > 0 OrElse right > 0 OrElse bottom > 0 OrElse left > 0 Then
                output.Append(";clip-path:inset(").Append(CssPixels(top)).Append(" "c).Append(CssPixels(right)).
                    Append(" "c).Append(CssPixels(bottom)).Append(" "c).Append(CssPixels(left)).Append(")"c)
            End If
        End Sub

        Private Shared Function CssPixels(value As Double) As String
            Return value.ToString("0.###", CultureInfo.InvariantCulture) & "px"
        End Function

        Private Sub ExportWorksheetTableHtml(worksheetName As String, output As HtmlExportWriter, options As HtmlSheetExportOptions,
                                             part As DocumentFormat.OpenXml.Packaging.WorksheetPart,
                                             Optional grid As ChartGrid = Nothing, Optional viewport As ChartRectangle = Nothing)
            Dim headers = options.EffectiveTableHeaderRowIndexes()
            Dim data = GetSheetData(part)
            Dim merges = MergedCells(worksheetName)
            Dim cells = EnumerateWorksheetCells(data).ToList()
            If cells.Count = 0 AndAlso merges.Count = 0 Then
                If grid Is Nothing Then options.AppendEmptySheetHtml(output)
                Return
            End If
            Dim firstRow = If(cells.Count = 0, Integer.MaxValue, cells.Min(Function(c) c.RowIndex))
            Dim firstColumn = If(cells.Count = 0, Integer.MaxValue, cells.Min(Function(c) c.ColumnIndex))
            Dim lastRow = If(cells.Count = 0, -1, cells.Max(Function(c) c.RowIndex))
            Dim lastColumn = If(cells.Count = 0, -1, cells.Max(Function(c) c.ColumnIndex))
            For Each merge In merges
                firstRow = Math.Min(firstRow, merge.AddressStart.RowIndex)
                firstColumn = Math.Min(firstColumn, merge.AddressStart.ColumnIndex)
                lastRow = Math.Max(lastRow, merge.AddressEnd.RowIndex)
                lastColumn = Math.Max(lastColumn, merge.AddressEnd.ColumnIndex)
            Next
            firstRow = Math.Max(firstRow, options.FirstRowIndex)
            firstColumn = Math.Max(firstColumn, options.FirstColumnIndex)
            lastRow = Math.Min(lastRow, options.LastRowIndex.GetValueOrDefault(lastRow))
            lastColumn = Math.Min(lastColumn, options.LastColumnIndex.GetValueOrDefault(lastColumn))
            If firstRow > lastRow OrElse firstColumn > lastColumn Then
                If grid Is Nothing Then options.AppendEmptySheetHtml(output)
                Return
            End If
            output.ReserveWorksheet(lastRow - firstRow + 1, lastColumn - firstColumn + 1)
            Dim includedMerges = merges.Where(Function(m) m.AddressStart.RowIndex <= lastRow AndAlso m.AddressEnd.RowIndex >= firstRow AndAlso
                m.AddressStart.ColumnIndex <= lastColumn AndAlso m.AddressEnd.ColumnIndex >= firstColumn).ToList()
            For Each merge In includedMerges
                If merge.AddressStart.RowIndex < firstRow OrElse merge.AddressEnd.RowIndex > lastRow OrElse
                    merge.AddressStart.ColumnIndex < firstColumn OrElse merge.AddressEnd.ColumnIndex > lastColumn Then
                    Throw New ArgumentException("The HTML export range partially intersects merged cells '" & merge.LocalAddress() &
                        "' on worksheet '" & worksheetName & "'. Export the entire merged range or exclude it.", NameOf(options))
                End If
            Next

            Dim rows = cells.ToLookup(Function(c) c.RowIndex)
            Dim rowsByIndex = EnumerateWorksheetRows(data).ToDictionary(Function(item) item.Index, Function(item) item.Value)
            Dim stylesheet = CurrentStyles
            Dim palette = GetThemePalette()
            Dim pivotStyles = PivotExportStyles(part, worksheetName, stylesheet)
            Dim conditionalRules = If(options.RenderConditionalFormatting, ReadConditionalDisplayRules(part.Worksheet, worksheetName),
                                      Array.Empty(Of ConditionalDisplayRule)())
            Dim conditionalCalculation As FormulaCalculation = Nothing
            Dim styleCache As New Dictionary(Of UInteger, String)
            Dim formatCache As New Dictionary(Of UInteger, NumberFormat)
            output.Append("<table class=""").AppendEncoded(options.TableCssClassName).Append(""""c)
            If grid Is Nothing Then
                output.Append(">"c)
            Else
                Dim rectangle = grid.Rectangle(firstRow, lastRow, firstColumn, lastColumn)
                output.Append(" style=""table-layout:fixed;border-collapse:collapse;width:").Append(CssPixels(rectangle.Width)).
                    Append(";margin:").Append(CssPixels(rectangle.Y - viewport.Y)).Append(" 0 0 ").
                    Append(CssPixels(rectangle.X - viewport.X)).Append("""><colgroup>")
                For column = firstColumn To lastColumn
                    Dim width = (grid.Columns.Value(column + 1) - grid.Columns.Value(column)) / ChartRectangle.EmuPerPixel
                    output.Append("<col style=""width:").Append(CssPixels(width))
                    If width = 0 Then output.Append(";visibility:collapse")
                    output.Append(""">")
                Next
                output.Append("</colgroup>")
            End If
            For rowIndex = firstRow To lastRow
                Dim rowCells = rows(rowIndex).ToDictionary(Function(c) c.ColumnIndex, Function(c) c.Value)
                Dim row As Row = Nothing
                rowsByIndex.TryGetValue(rowIndex, row)
                Dim currentRow = rowIndex
                Dim rowMerges = includedMerges.Where(Function(m) m.AddressStart.RowIndex <= currentRow AndAlso m.AddressEnd.RowIndex >= currentRow).ToArray()
                Dim tag = If(headers IsNot Nothing AndAlso headers.Contains(rowIndex), "th", "td")
                If grid Is Nothing Then
                    output.Append("<tr>")
                Else
                    Dim height = (grid.Rows.Value(rowIndex + 1) - grid.Rows.Value(rowIndex)) / ChartRectangle.EmuPerPixel
                    output.Append("<tr style=""height:").Append(CssPixels(height))
                    If height = 0 Then output.Append(";display:none")
                    output.Append(""">")
                End If
                Dim columnIndex = firstColumn
                While columnIndex <= lastColumn
                    Dim merge = Array.Find(rowMerges, Function(m) m.AddressStart.ColumnIndex <= columnIndex AndAlso m.AddressEnd.ColumnIndex >= columnIndex)
                    If merge Is Nothing OrElse (merge.AddressStart.RowIndex = rowIndex AndAlso merge.AddressStart.ColumnIndex = columnIndex) Then
                        Dim cell As Cell = Nothing
                        rowCells.TryGetValue(columnIndex, cell)
                        Dim index = WorksheetCellStyleIndex(part.Worksheet, row, cell, columnIndex)
                        Dim format = GetCachedNumberFormat(stylesheet, index, formatCache)
                        Dim displayed As ExcelCellFormatting = Nothing
                        Dim conditional As ConditionalAppearance = Nothing
                        If conditionalRules.Length > 0 Then
                            Dim address As New ExcelCell(worksheetName, rowIndex, columnIndex, ExcelCell.ValueTypes.All)
                            conditional = ResolveConditionalAppearance(conditionalRules, address,
                                options.FormulaCalculationMode = FormulaCalculationMode.CalculateIfMissing, conditionalCalculation, palette)
                            If conditional.Styles.Count > 0 Then
                                displayed = New ExcelCellFormatting()
                                For matchIndex = conditional.Styles.Count - 1 To 0 Step -1
                                    OverlayRuleStyle(displayed, conditional.Styles(matchIndex))
                                Next
                                If displayed.NumberFormat IsNot Nothing Then format = New NumberFormat(displayed.NumberFormat)
                            End If
                        End If
                        Dim content As String
                        If IsMissingFormulaResult(cell) Then
                            Dim currentColumn = columnIndex
                            content = ResolveHtmlCellText(worksheetName, currentRow, currentColumn, options,
                                Function() ReadHtmlCellText(worksheetName, currentRow, currentColumn, cell, format))
                        Else
                            content = ReadHtmlCellText(worksheetName, currentRow, columnIndex, cell, format)
                        End If
                        If Not styleCache.ContainsKey(index) Then styleCache.Add(index, HtmlCellStyle(stylesheet, index, palette))
                        Dim cellCss = styleCache(index) & PivotHtmlCellStyle(pivotStyles, rowIndex, columnIndex, palette) &
                            ConditionalHtmlStyle(displayed, palette)
                        If conditional?.BarColor IsNot Nothing Then cellCss &= ConditionalDataBarCss(conditional)
                        If conditional IsNot Nothing AndAlso Not conditional.ShowValue Then content = ""
                        AppendHtmlCell(output, tag, merge, cellCss, content, ConditionalIconMarkup(conditional))
                    End If
                    columnIndex = If(merge Is Nothing, columnIndex + 1, merge.AddressEnd.ColumnIndex + 1)
                End While
                output.AppendLine("</tr>")
            Next
            output.AppendLine("</table>")
        End Sub

        Private Function ReadHtmlCellText(sheetName As String, rowIndex As Integer, columnIndex As Integer, cell As Cell, format As NumberFormat) As String
            Dim value = ReadCellValue(sheetName, rowIndex, columnIndex, cell)
            ' EPPlus 4 renders Boolean cells as 0/1 in its HTML tables.
            If TypeOf value Is Boolean Then value = If(DirectCast(value, Boolean), 1.0, 0.0)
            Return FormatCellValue(value, format)
        End Function

        Private Shared Sub AppendHtmlCell(output As HtmlExportWriter, tag As String, merge As ExcelRange, style As String, content As String, indicator As String)
            output.Append("<").Append(tag)
            If merge IsNot Nothing Then
                Dim rows = merge.AddressEnd.RowIndex - merge.AddressStart.RowIndex + 1
                Dim columns = merge.AddressEnd.ColumnIndex - merge.AddressStart.ColumnIndex + 1
                If rows > 1 Then output.Append(" rowspan=""").Append(rows).Append(""""c)
                If columns > 1 Then output.Append(" colspan=""").Append(columns).Append(""""c)
            End If
            output.Append(" style=""").Append(style).Append(""">")
            If indicator IsNot Nothing Then output.Append(indicator)
            output.AppendEncoded(If(String.IsNullOrEmpty(content), " ", content))
            output.Append("</").Append(tag).Append(">"c)
        End Sub

        Private Function GetThemePalette() As String()
            Dim part = WorkbookPart.ThemePart
            If part Is Nothing AndAlso _editedTheme Is Nothing Then Return ReadThemeColorPalette(Nothing)
            Dim xml As New XmlDocument With {.XmlResolver = Nothing}
            If _editedTheme IsNot Nothing Then
                xml.LoadXml(_editedTheme.OuterXml)
                Return ReadThemeColorPalette(xml)
            End If
            Using input = part.GetStream(IO.FileMode.Open, IO.FileAccess.Read),
                  reader = XmlReader.Create(input, PackageXmlReaderSettings())
                xml.Load(reader)
            End Using
            Return ReadThemeColorPalette(xml)
        End Function

        Private Shared Function HtmlCellStyle(stylesheet As Stylesheet, styleIndex As UInteger, palette As String()) As String
            Dim format = GetCellFormat(stylesheet, styleIndex)
            Dim alignment = format?.Alignment
            Dim css As New List(Of String)
            Dim horizontal = If(alignment?.Horizontal?.Value, HorizontalAlignmentValues.Left)
            If horizontal = HorizontalAlignmentValues.Center Then
                css.Add("text-align:center")
            ElseIf horizontal = HorizontalAlignmentValues.Right Then
                css.Add("text-align:right")
            ElseIf horizontal = HorizontalAlignmentValues.Justify Then
                css.Add("text-align:justify")
            Else
                css.Add("text-align:left")
            End If
            Dim font = stylesheet?.Fonts?.Elements(Of Font)().ElementAtOrDefault(CInt(If(format?.FontId?.Value, 0UI)))
            If font?.Bold IsNot Nothing AndAlso If(font.Bold.Val?.Value, True) Then css.Add("font-weight:bold")
            If font?.Italic IsNot Nothing AndAlso If(font.Italic.Val?.Value, True) Then css.Add("font-style:italic")
            If font?.Underline IsNot Nothing AndAlso If(font.Underline.Val?.Value, UnderlineValues.Single) <> UnderlineValues.None Then
                css.Add("text-decoration:underline")
            End If
            Dim foreground = ResolveColor(font?.Color, palette)
            If foreground IsNot Nothing Then css.Add("color:" & foreground)
            Dim fill = stylesheet?.Fills?.Elements(Of Fill)().ElementAtOrDefault(CInt(If(format?.FillId?.Value, 0UI)))?.PatternFill
            Dim pattern = If(fill?.PatternType?.Value, PatternValues.None)
            If pattern <> PatternValues.None Then
                Dim fillFront = ResolveColor(fill.ForegroundColor, palette)
                Dim fillBack = ResolveColor(fill.BackgroundColor, palette)
                Dim background = If(pattern = PatternValues.Solid, If(fillFront, fillBack), If(fillBack, fillFront))
                If background IsNot Nothing Then css.Add("background-color:" & background)
            End If
            If If(alignment?.WrapText?.Value, False) Then css.Add("white-space:pre-wrap")
            Return String.Join(";", css)
        End Function

        Private Shared Function ConditionalDataBarCss(appearance As ConditionalAppearance) As String
            If appearance.BarStart >= appearance.BarEnd Then Return ""
            Dim first = appearance.BarStart.ToString("0.####", CultureInfo.InvariantCulture) & "%"
            Dim last = appearance.BarEnd.ToString("0.####", CultureInfo.InvariantCulture) & "%"
            Return ";background-image:linear-gradient(to right,transparent " & first & "," & appearance.BarColor & " " &
                first & "," & appearance.BarColor & " " & last & ",transparent " & last & ")"
        End Function

        Private Shared Function ConditionalIconMarkup(appearance As ConditionalAppearance) As String
            Dim name = appearance?.IconSet
            If name Is Nothing Then Return Nothing
            Dim size = AscW(name(0)) - AscW("0"c)
            Dim index = appearance.IconIndex
            Dim color = If(index = 0, "#C00000", If(index = size - 1, "#008000", "#A86400"))
            Dim glyph = "&#9679;"
            If name.Contains("Arrows") Then
                glyph = If(size = 3, {"&#8595;", "&#8594;", "&#8593;"}(index),
                    If(size = 4, {"&#8595;", "&#8600;", "&#8599;", "&#8593;"}(index),
                       {"&#8595;", "&#8600;", "&#8594;", "&#8599;", "&#8593;"}(index)))
            ElseIf name.Contains("Flags") Then
                glyph = "&#9873;"
            ElseIf name.Contains("Symbols") Then
                glyph = {"&#10007;", "!", "&#10003;"}(index)
            ElseIf name.Contains("Signs") Then
                glyph = {"&#9670;", "&#9650;", "&#9679;"}(index)
            ElseIf name.Contains("Rating") Then
                glyph = New String("■"c, index + 1)
            ElseIf name.Contains("Quarters") Then
                glyph = {"&#9675;", "&#9684;", "&#9681;", "&#9685;", "&#9679;"}(index)
            End If
            If name.EndsWith("Gray", StringComparison.Ordinal) OrElse name.Contains("RedToBlack") OrElse name.Contains("Quarters") Then
                color = "#555555"
            End If
            Return "<span class=""excel-conditional-icon"" aria-hidden=""true"" style=""color:" & color & """>" & glyph & "</span> "
        End Function

        Private Shared Function PivotHtmlCellStyle(reports As ExportPivotStyle(), row As Integer, column As Integer, palette As String()) As String
            If reports.Length = 0 Then Return ""
            Dim style As ExcelCellFormatting = Nothing
            For Each format In PivotCellStyles(reports, row, column)
                If style Is Nothing Then style = New ExcelCellFormatting()
                OverlayRuleStyle(style, format)
            Next
            If style Is Nothing Then Return ""
            Dim css As New StringBuilder(ConditionalHtmlStyle(style, palette))
            For Each edge In {(PropertyName:="left", Border:=style.LeftBorder), (PropertyName:="right", Border:=style.RightBorder),
                             (PropertyName:="top", Border:=style.TopBorder), (PropertyName:="bottom", Border:=style.BottomBorder)}
                If edge.Border Is Nothing Then Continue For
                Dim line = edge.Border.Style
                Dim width = If(line = ExcelBorderLineStyle.Thick, 3, If(line.ToString().StartsWith("Medium", StringComparison.Ordinal), 2, 1))
                Dim pattern = "solid"
                If line = ExcelBorderLineStyle.None Then pattern = "none"
                If line = ExcelBorderLineStyle.Dotted Then pattern = "dotted"
                If line.ToString().Contains("Dash") Then pattern = "dashed"
                If line = ExcelBorderLineStyle.Double Then
                    pattern = "double"
                    width = 3
                End If
                css.Append(";border-").Append(edge.PropertyName).Append(":").Append(width.ToString(CultureInfo.InvariantCulture)).
                    Append("px ").Append(pattern).Append(" ").Append(If(CssDesignColor(edge.Border.StyleColor, palette), "#000000"))
            Next
            Return css.ToString()
        End Function

        Private Shared Function ConditionalHtmlStyle(style As ExcelCellFormatting, palette As String()) As String
            If style Is Nothing Then Return ""
            Dim css As New StringBuilder()
            If style.Bold.HasValue Then css.Append(";font-weight:").Append(If(style.Bold.Value, "bold", "normal"))
            If style.Italic.HasValue Then css.Append(";font-style:").Append(If(style.Italic.Value, "italic", "normal"))
            If style.Underline.HasValue OrElse style.Strikethrough.HasValue Then
                Dim decoration As New List(Of String)
                If style.Underline.HasValue AndAlso style.Underline.Value <> ExcelFontUnderline.None Then decoration.Add("underline")
                If style.Strikethrough.GetValueOrDefault() Then decoration.Add("line-through")
                css.Append(";text-decoration:").Append(If(decoration.Count = 0, "none", String.Join(" ", decoration)))
            End If
            If style.FontStyleColor IsNot Nothing Then
                css.Append(";color:").Append(If(ResolveColor(WriteStyleColor(New Color(), style.FontStyleColor), palette), "inherit"))
            End If
            If style.FillStyleColor IsNot Nothing Then
                css.Append(";background-color:").Append(If(ResolveColor(WriteStyleColor(New Color(), style.FillStyleColor), palette), "transparent"))
            ElseIf style.FillColor.HasValue Then
                css.Append(";background-color:transparent")
            End If
            Return css.ToString()
        End Function

        Private Shared Function ResolveColor(color As ColorType, palette As String()) As String
            If color Is Nothing Then Return Nothing
            Dim css As String = Nothing
            Dim rgb = color.Rgb?.Value
            If rgb IsNot Nothing AndAlso (rgb.Length = 6 OrElse rgb.Length = 8) Then
                Dim colorValue As UInteger
                If UInteger.TryParse(rgb.Substring(rgb.Length - 6), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, colorValue) Then
                    css = "#" & colorValue.ToString("X6", CultureInfo.InvariantCulture)
                End If
            ElseIf color.Theme IsNot Nothing AndAlso color.Theme.Value < CUInt(palette.Length) Then
                css = palette(CInt(color.Theme.Value))
            ElseIf color.Indexed IsNot Nothing AndAlso color.Indexed.Value > 0UI AndAlso color.Indexed.Value < 64UI Then
                css = IndexedColor(CInt(color.Indexed.Value))
            End If
            Return If(css Is Nothing, Nothing, ApplyTint(css, If(color.Tint?.Value, 0.0)))
        End Function

        Private Shared Function GetCellFormat(stylesheet As Stylesheet, styleIndex As UInteger) As CellFormat
            Return stylesheet?.CellFormats?.Elements(Of CellFormat)().ElementAtOrDefault(CInt(styleIndex))
        End Function

        Private Shared Function WorksheetCellStyleIndex(worksheet As Worksheet, row As Row, cell As Cell, columnIndex As Integer) As UInteger
            If cell?.StyleIndex IsNot Nothing Then Return cell.StyleIndex.Value
            If If(row?.CustomFormat?.Value, False) AndAlso row.StyleIndex IsNot Nothing Then Return row.StyleIndex.Value
            Dim number = CUInt(columnIndex + 1)
            Dim columnStyle = worksheet.Elements(Of Columns)().SelectMany(Function(group) group.Elements(Of Column)()).
                FirstOrDefault(Function(column) column.Min IsNot Nothing AndAlso column.Max IsNot Nothing AndAlso column.Min.Value <= number AndAlso column.Max.Value >= number)
            Return If(columnStyle?.Style?.Value, 0UI)
        End Function

        Private Shared Function NumberFormatCode(stylesheet As Stylesheet, styleIndex As UInteger) As String
            Return WorkbookNumberFormatCode(stylesheet, If(GetCellFormat(stylesheet, styleIndex)?.NumberFormatId?.Value, 0UI))
        End Function

        Private Shared Function WorkbookNumberFormatCode(stylesheet As Stylesheet, id As UInteger) As String
            Dim custom = stylesheet?.NumberingFormats?.Elements(Of NumberingFormat)().
                FirstOrDefault(Function(item) item.NumberFormatId IsNot Nothing AndAlso item.NumberFormatId.Value = id)?.FormatCode?.Value
            If custom IsNot Nothing Then Return custom
            Return ExcelNumberFormats.BuiltInFormatCode(id)
        End Function

        Private Shared Function GetCachedNumberFormat(stylesheet As Stylesheet, styleIndex As UInteger, cache As Dictionary(Of UInteger, NumberFormat)) As NumberFormat
            Dim format As NumberFormat = Nothing
            If Not cache.TryGetValue(styleIndex, format) Then
                format = New NumberFormat(NumberFormatCode(stylesheet, styleIndex))
                cache.Add(styleIndex, format)
            End If
            Return format
        End Function

        Private Function FormatCellValue(value As Object, format As NumberFormat) As String
            Dim culture = CultureInfo.CurrentCulture
            If value Is Nothing Then Return String.Empty
            If Not format.IsValid OrElse TypeOf value Is Boolean Then Return Convert.ToString(value, culture)
            Return format.Format(value, culture, If(WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False))
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellFormat(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            Using LockWorkbookOperation()
                ValidateCoordinates(rowIndex, columnIndex)
                Dim part = GetWorksheetPart(sheetName)
                Dim row = FindRow(GetSheetData(part), rowIndex, False)
                Dim cell = FindCell(row, rowIndex, columnIndex, False)
                Return NumberFormatCode(CurrentStyles, WorksheetCellStyleIndex(part.Worksheet, row, cell, columnIndex))
            End Using
        End Function

        ''' <inheritdoc/>
        Public Overrides Function LookupCellFormattedText(sheetName As String, rowIndex As Integer, columnIndex As Integer) As String
            Using LockWorkbookOperation()
                Dim value = ReadCellValue(sheetName, rowIndex, columnIndex, GetCell(sheetName, rowIndex, columnIndex))
                Return FormatCellValue(value, New NumberFormat(LookupCellFormat(sheetName, rowIndex, columnIndex)))
            End Using
        End Function

        Private Shared Iterator Function EnumerateWorksheetRows(data As SheetData) As IEnumerable(Of (Index As Integer, Value As Row))
            Dim rowIndex = -1
            For Each row In data.Elements(Of Row)()
                rowIndex = If(row.RowIndex Is Nothing, rowIndex + 1, CInt(row.RowIndex.Value) - 1)
                Yield (rowIndex, row)
            Next
        End Function

        Private Shared Iterator Function EnumerateWorksheetCells(data As SheetData) As IEnumerable(Of (RowIndex As Integer, ColumnIndex As Integer, Value As Cell))
            For Each row In EnumerateWorksheetRows(data)
                Dim columnIndex As Integer = -1
                For Each cell In row.Value.Elements(Of Cell)()
                    columnIndex = If(cell.CellReference Is Nothing, columnIndex + 1,
                        New ExcelCell(Nothing, cell.CellReference.Value, ExcelCell.ValueTypes.All).ColumnIndex)
                    Yield (row.Index, columnIndex, cell)
                Next
            Next
        End Function

        ''' <inheritdoc/>
        Protected Overrides Function MergedCells(sheetName As String) As List(Of ExcelRange)
            Using LockWorkbookOperation()
                Return GetWorksheetPart(sheetName).Worksheet.Elements(Of MergeCells)().
                    SelectMany(Function(element) element.Elements(Of MergeCell)()).
                    Select(Function(merge) New ExcelRange(sheetName, merge.Reference.Value)).ToList()
            End Using
        End Function

        ''' <inheritdoc/>
        Public Overrides Function IsMergedCell(sheetName As String, rowIndex As Integer, columnIndex As Integer) As Boolean
            Using LockWorkbookOperation()
                ValidateCoordinates(rowIndex, columnIndex)
                Return MergedCells(sheetName).Any(Function(m) rowIndex >= m.AddressStart.RowIndex AndAlso rowIndex <= m.AddressEnd.RowIndex AndAlso
                    columnIndex >= m.AddressStart.ColumnIndex AndAlso columnIndex <= m.AddressEnd.ColumnIndex)
            End Using
        End Function

    End Class

End Namespace
