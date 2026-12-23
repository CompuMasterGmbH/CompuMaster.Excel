Imports System.Globalization
Imports System.Text.RegularExpressions
Imports DocumentFormat.OpenXml.Spreadsheet
Imports DocumentFormat.OpenXml.Packaging
Imports SkiaSharp

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations
        Private Const PrintedRowHeadingWidth As Double = 26.0
        Private Const PrintedColumnHeadingHeight As Double = 15.0
        Private Const ReferencePdfPointsPerDot As Double = 72.0 / 600.0

        Friend NotInheritable Class WorksheetPrintLayout
            Friend ReadOnly PaperWidth As Double
            Friend ReadOnly PaperHeight As Double
            Friend ReadOnly Margins As (Left As Double, Top As Double, Right As Double, Bottom As Double, Header As Double, Footer As Double)
            Friend ReadOnly Sections As IReadOnlyList(Of OpenXmlPrintPagination)
            Friend ReadOnly DigitAdvance As Double?
            Friend ReadOnly QuantizedColumns As Boolean
            Friend ReadOnly PrintPointsFromPixels As Func(Of Long, Double)
            Friend ReadOnly RowPositions As Double()
            Friend ReadOnly RowScale As Double
            Friend ReadOnly ColumnPositions As Double()
            Private ReadOnly _headerFooter As HeaderFooter

            Friend Sub New(paper As (Width As Double, Height As Double),
                           margins As (Left As Double, Top As Double, Right As Double, Bottom As Double, Header As Double, Footer As Double),
                           sections As IReadOnlyList(Of OpenXmlPrintPagination), headerFooter As HeaderFooter, rows As Double(), rowScale As Double,
                           columns As Double(), digitAdvance As Double?, quantizedColumns As Boolean, printPointsFromPixels As Func(Of Long, Double))
                PaperWidth = paper.Width
                PaperHeight = paper.Height
                Me.Margins = margins
                Me.Sections = sections
                _headerFooter = headerFooter
                Me.DigitAdvance = digitAdvance
                Me.QuantizedColumns = quantizedColumns
                Me.PrintPointsFromPixels = printPointsFromPixels
                Me.RowScale = rowScale
                RowPositions = PrintPositions(rows)
                ColumnPositions = PrintPositions(columns)
            End Sub

            Friend Function HeaderFooterForPage(pageIndex As Integer) As (Header As String, Footer As String, PictureSuffix As String)
                If _headerFooter Is Nothing Then Return (String.Empty, String.Empty, String.Empty)
                If pageIndex = 0 AndAlso If(_headerFooter.DifferentFirst?.Value, False) Then
                    Return (If(_headerFooter.FirstHeader?.Text, String.Empty), If(_headerFooter.FirstFooter?.Text, String.Empty), "FIRST")
                End If
                If pageIndex Mod 2 = 1 AndAlso If(_headerFooter.DifferentOddEven?.Value, False) Then
                    Return (If(_headerFooter.EvenHeader?.Text, String.Empty), If(_headerFooter.EvenFooter?.Text, String.Empty), "EVEN")
                End If
                Return (If(_headerFooter.OddHeader?.Text, String.Empty), If(_headerFooter.OddFooter?.Text, String.Empty), String.Empty)
            End Function
        End Class

        Friend Function PlanWorksheetPrinting(sheetName As String, Optional ignorePrintAreas As Boolean = False,
                                             Optional reportDiagnostic As Action(Of String) = Nothing) As WorksheetPrintLayout
            SyncLock WorkbookSaveLock
                Dim worksheet = GetWorksheetPart(sheetName)
                Dim sheet = worksheet.Worksheet
                Dim sheetIndex = WorkbookSheets().FindIndex(Function(entry) String.Equals(entry.Name?.Value, sheetName, StringComparison.OrdinalIgnoreCase))
                Dim areaName = If(ignorePrintAreas, Nothing, LookupPrintName(sheetIndex, "_xlnm.Print_Area"))
                Dim normal = NormalPrintFont(CurrentStyles)
                Dim metric = ReadPrintColumnMetric(normal, sheetName, reportDiagnostic)
                Dim rowScale = 1.0
                Dim digitAdvance = metric.Advance
                Dim fit = If(sheet.GetFirstChild(Of SheetProperties)()?.GetFirstChild(Of PageSetupProperties)()?.FitToPage?.Value, False)
                If fit AndAlso Not metric.UsesThemeFont AndAlso digitAdvance.HasValue Then
                    ' Fit-to-page uses the printer digit width before choosing a whole percentage.
                    Dim dots = ReferencePdfDigitDots(digitAdvance.Value, metric.FontSize)
                    If dots > 0 Then digitAdvance = dots * ReferencePdfPointsPerDot
                    ' Excel prints 15 saved points as 121 dots at 600 DPI for these 10 pt Normal fonts.
                    Dim family = normal.FontName.Val.Value
                    If metric.FontSize = 10 AndAlso (String.Equals(family, "Arial", StringComparison.OrdinalIgnoreCase) OrElse
                        String.Equals(family, "Helvetica", StringComparison.OrdinalIgnoreCase)) Then
                        rowScale = 121 * ReferencePdfPointsPerDot / 15
                    End If
                End If
                Dim areas As ExcelRange()
                If String.IsNullOrWhiteSpace(areaName) Then
                    Dim last = ReadPrintLastCell(sheetName, worksheet, digitAdvance, rowScale)
                    areas = {New ExcelRange(New ExcelCell(sheetName, 0, 0, ExcelCell.ValueTypes.All), last)}
                Else
                    areas = SplitPrintReferences(areaName, sheetName).Select(Function(text) New ExcelRange(sheetName, text.Replace("$", String.Empty))).ToArray()
                End If
                Dim titles = ReadPrintTitles(LookupPrintName(sheetIndex, "_xlnm.Print_Titles"), sheetName)
                Dim rows = ReadPrintRowSizes(sheet, areas.Max(Function(area) area.AddressEnd.RowIndex) + 1, titles.Rows, rowScale)
                Dim columnCount = areas.Max(Function(area) area.AddressEnd.ColumnIndex) + 1
                Dim pixelColumns = ReadPrintColumnSizes(sheet, columnCount, titles.Columns, digitAdvance, quantized:=True)
                Dim printedColumns = ReadPrintColumnSizes(sheet, columnCount, titles.Columns, digitAdvance)
                Dim rowBreaks = sheet.GetFirstChild(Of RowBreaks)()?.Elements(Of Break)().
                    Where(Function(item) If(item.ManualPageBreak?.Value, False)).Select(Function(item) CInt(item.Id.Value)).ToArray()
                Dim columnBreaks = sheet.GetFirstChild(Of ColumnBreaks)()?.Elements(Of Break)().
                    Where(Function(item) If(item.ManualPageBreak?.Value, False)).Select(Function(item) CInt(item.Id.Value)).ToArray()
                Dim setup = sheet.GetFirstChild(Of PageSetup)()
                Dim paper = ReadPrintPaper(If(setup?.PaperSize?.Value, 1UI), If(setup?.Orientation?.Value, OrientationValues.Portrait) = OrientationValues.Landscape)
                Dim settings = sheet.GetFirstChild(Of PageMargins)()
                Dim margins = (Left:=72.0 * If(settings?.Left?.Value, 0.7),
                               Top:=72.0 * If(settings?.Top?.Value, 0.75),
                               Right:=72.0 * If(settings?.Right?.Value, 0.7),
                               Bottom:=72.0 * If(settings?.Bottom?.Value, 0.75),
                               Header:=72.0 * If(settings?.Header?.Value, 0.3),
                               Footer:=72.0 * If(settings?.Footer?.Value, 0.3))
                Dim fitWidth As Integer? = If(fit, CInt(If(setup?.FitToWidth?.Value, 1UI)), CType(Nothing, Integer?))
                Dim fitHeight As Integer? = If(fit, CInt(If(setup?.FitToHeight?.Value, 1UI)), CType(Nothing, Integer?))
                Dim scalePercent = CInt(If(setup?.Scale?.Value, 100UI))
                Dim printPointsFromPixels As Func(Of Long, Double) = Nothing
                If Not fit AndAlso Not metric.UsesThemeFont AndAlso digitAdvance.HasValue AndAlso scalePercent >= 10 AndAlso scalePercent <= 400 Then
                    printPointsFromPixels = ReferencePdfColumnConversion(digitAdvance.Value, metric.FontSize, scalePercent)
                End If
                ' Theme font substitution can change the reference print metric, so retain the XLSX pixel estimate for those fonts.
                Dim paginationColumns = If(metric.UsesThemeFont, pixelColumns, printedColumns)
                If printPointsFromPixels IsNot Nothing Then
                    paginationColumns = ReadPrintColumnSizes(sheet, columnCount, titles.Columns, digitAdvance, quantized:=True,
                                                            pointsFromPixels:=printPointsFromPixels)
                End If
                Dim headings = If(sheet.GetFirstChild(Of PrintOptions)()?.Headings?.Value, False)
                Dim headingWidth = If(headings, PrintedRowHeadingWidth, 0.0)
                Dim printableWidth = paper.Width - margins.Left - margins.Right
                Dim printedPositions = PrintPositions(printedColumns)
                Dim pixelPositions = PrintPositions(pixelColumns)
                Dim paginationPositions = PrintPositions(paginationColumns)
                Dim plans As New List(Of OpenXmlPrintPagination)
                Dim quantized = False
                For Each area In areas
                    Dim rowAxis As New OpenXmlPrintPagination.Axis(rows, New OpenXmlPrintPagination.Band(area.AddressStart.RowIndex, area.AddressEnd.RowIndex + 1),
                                                                  titles.Rows, If(rowBreaks, Array.Empty(Of Integer)()), If(headings, PrintedColumnHeadingHeight, 0.0))
                    Dim columnAxis As New OpenXmlPrintPagination.Axis(paginationColumns, New OpenXmlPrintPagination.Band(area.AddressStart.ColumnIndex, area.AddressEnd.ColumnIndex + 1),
                                                                     titles.Columns, If(columnBreaks, Array.Empty(Of Integer)()), headingWidth)
                    Dim plan = OpenXmlPrintPagination.Plan(rowAxis, columnAxis, printableWidth,
                                                         paper.Height - margins.Top - margins.Bottom, scalePercent,
                                                         fitWidth, fitHeight, If(setup?.PageOrder?.Value, PageOrderValues.DownThenOver) = PageOrderValues.OverThenDown)
                    plans.Add(plan)
                    Dim horizontalBands = plan.Pages.Select(Function(page) page.Columns.First).Distinct().Count()
                    If horizontalBands > 1 AndAlso If(columnBreaks?.Length, 0) = 0 Then
                        Dim band = columnAxis.Content
                        Dim scale = plan.ScalePercent / 100.0
                        reportDiagnostic?.Invoke(String.Format(CultureInfo.InvariantCulture,
                            "Sheet '{0}' splits columns {1} through {2} into {3} horizontal bands at {4}% zoom. " &
                            "The printable width is {5:F2} pt. The full range including headings is {6:F2} pt with the XLSX pixel metric " &
                            "and {7:F2} pt with the unrounded Normal-font metric. The page plan uses {8:F2} pt.",
                            sheetName, band.First + 1, band.AfterLast, horizontalBands, plan.ScalePercent, printableWidth,
                            (headingWidth + PrintBandWidth(pixelPositions, band)) * scale, (headingWidth + PrintBandWidth(printedPositions, band)) * scale,
                            (headingWidth + PrintBandWidth(paginationPositions, band)) * scale))
                    End If
                    ' Keep subpixel geometry when it fits. At the boundary, render on the grid that fits the planned band.
                    If paginationColumns Is printedColumns OrElse Not digitAdvance.HasValue Then Continue For
                    For Each page In plan.Pages
                        Dim pointWidth = (headingWidth + PrintBandWidth(printedPositions, page.Columns) +
                            PrintBandWidth(printedPositions, page.RepeatedColumns)) * plan.ScalePercent / 100.0
                        Dim plannedWidth = (headingWidth + PrintBandWidth(paginationPositions, page.Columns) +
                            PrintBandWidth(paginationPositions, page.RepeatedColumns)) * plan.ScalePercent / 100.0
                        If pointWidth <= printableWidth + 0.001 OrElse plannedWidth > printableWidth + 0.001 Then Continue For
                        quantized = True
                        reportDiagnostic?.Invoke(String.Format(CultureInfo.InvariantCulture,
                            "Sheet '{0}' uses the pagination geometry for columns {1} through {2}. " &
                            "At {3}% zoom the band uses {4:F2} pt of {5:F2} pt printable width. The unrounded Normal-font metric gives {6:F2} pt.",
                            sheetName, page.Columns.First + 1, page.Columns.AfterLast, plan.ScalePercent, plannedWidth, printableWidth, pointWidth))
                        Exit For
                    Next
                Next
                Return New WorksheetPrintLayout(paper, margins, plans, TryCast(sheet.GetFirstChild(Of HeaderFooter)()?.CloneNode(True), HeaderFooter),
                                                rows, rowScale, If(quantized, paginationColumns, printedColumns), digitAdvance, quantized,
                                                If(quantized, printPointsFromPixels, Nothing))
            End SyncLock
        End Function

        Private Shared Function PrintBandWidth(positions As Double(), band As OpenXmlPrintPagination.Band?) As Double
            If Not band.HasValue Then Return 0
            Return positions(band.Value.AfterLast) - positions(band.Value.First)
        End Function

        Private Function ReadPrintLastCell(sheetName As String, worksheet As WorksheetPart, digitAdvance As Double?, rowScale As Double) As ExcelCell
            Dim last = LookupLastCell(sheetName)
            Dim drawing = worksheet.DrawingsPart
            If drawing Is Nothing Then Return last
            Dim grid = CreatePrintDrawingGrid(worksheet, digitAdvance, rowScale)
            Dim row = last.RowIndex
            Dim column = last.ColumnIndex
            For Each anchor In ReadWorksheetDrawing(drawing).Elements()
                Dim bounds = ReadChartAnchor(anchor, grid)
                If Not bounds.HasValue Then Continue For
                row = Math.Max(row, PrintAnchorEndCell(bounds.Value.Bottom, grid.Rows.Value))
                column = Math.Max(column, PrintAnchorEndCell(bounds.Value.Right, grid.Columns.Value))
            Next
            Return New ExcelCell(sheetName, row, column, ExcelCell.ValueTypes.All)
        End Function

        Private Shared Function CreatePrintDrawingGrid(worksheet As WorksheetPart, digitAdvance As Double?, rowScale As Double,
                                                       Optional quantized As Boolean = False,
                                                       Optional pointsFromPixels As Func(Of Long, Double) = Nothing) As ChartGrid
            Return New ChartGrid(worksheet, useExactRowPoints:=True, rowScale:=rowScale,
                readColumnPositions:=Function()
                                         Dim sizes = ReadPrintColumnSizes(worksheet.Worksheet, ColumnCount, Nothing, digitAdvance, quantized, pointsFromPixels)
                                         Return PrintPositions(sizes).Select(Function(point) CLng(Math.Round(point * 12700))).ToArray()
                                     End Function)
        End Function

        Private Shared Function PrintAnchorEndCell(pixel As Double, positions As Long()) As Integer
            Dim coordinate = CLng(Math.Round(pixel * ChartRectangle.EmuPerPixel))
            Dim first = 0
            Dim last = positions.Length - 1
            While first < last
                Dim middle = first + (last - first) \ 2
                If positions(middle) < coordinate Then
                    first = middle + 1
                Else
                    last = middle
                End If
            End While
            Return Math.Max(0, first - 1)
        End Function

        Private Shared Function PrintPositions(sizes As Double()) As Double()
            Dim positions(sizes.Length) As Double
            For index = 0 To sizes.Length - 1
                positions(index + 1) = positions(index) + sizes(index)
            Next
            Return positions
        End Function

        Private Function LookupPrintName(sheetIndex As Integer, name As String) As String
            Return WorkbookPart.Workbook.GetFirstChild(Of DefinedNames)()?.Elements(Of DefinedName)().
                FirstOrDefault(Function(item) If(item.LocalSheetId?.Value, UInteger.MaxValue) = CUInt(sheetIndex) AndAlso String.Equals(item.Name?.Value, name, StringComparison.OrdinalIgnoreCase))?.Text
        End Function

        Private Shared Iterator Function SplitPrintReferences(value As String, sheetName As String) As IEnumerable(Of String)
            For Each match As Match In Regex.Matches(value, "(?:'(?:[^']|'')*'|[^',])+")
                Dim reference = match.Value.Trim()
                Dim separator = If(reference.EndsWith("#REF!", StringComparison.OrdinalIgnoreCase),
                                   reference.LastIndexOf("!"c, reference.Length - 2), reference.LastIndexOf("!"c))
                If separator >= 0 Then
                    Dim name = reference.Substring(0, separator).Trim("'"c).Replace("''", "'")
                    If Not String.Equals(name, sheetName, StringComparison.OrdinalIgnoreCase) Then
                        Throw New NotSupportedException("The print definition references another worksheet.")
                    End If
                    reference = reference.Substring(separator + 1)
                End If
                Yield reference
            Next
        End Function

        Private Shared Function ReadPrintTitles(value As String, sheetName As String) As (Rows As OpenXmlPrintPagination.Band?, Columns As OpenXmlPrintPagination.Band?)
            Dim rows As OpenXmlPrintPagination.Band? = Nothing
            Dim columns As OpenXmlPrintPagination.Band? = Nothing
            If String.IsNullOrWhiteSpace(value) Then Return (rows, columns)
            Dim references = SplitPrintReferences(value, sheetName).ToArray()
            ' Excel disables the entire print-title definition when a deleted band leaves a #REF! component.
            If references.Any(Function(reference) String.Equals(reference, "#REF!", StringComparison.OrdinalIgnoreCase)) Then Return (rows, columns)
            For Each reference In references
                Dim rowsMatch = Regex.Match(reference, "^\$?([1-9][0-9]*):\$?([1-9][0-9]*)$")
                Dim columnsMatch = Regex.Match(reference, "^\$?([A-Z]{1,3}):\$?([A-Z]{1,3})$", RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant)
                If rowsMatch.Success AndAlso Not rows.HasValue Then
                    Dim first = Integer.Parse(rowsMatch.Groups(1).Value, CultureInfo.InvariantCulture)
                    Dim last = Integer.Parse(rowsMatch.Groups(2).Value, CultureInfo.InvariantCulture)
                    If first > last OrElse last > RowCount Then Throw New NotSupportedException("The print title rows are outside the worksheet.")
                    rows = New OpenXmlPrintPagination.Band(first - 1, last)
                ElseIf columnsMatch.Success AndAlso Not columns.HasValue Then
                    Dim first = New ExcelCell(sheetName, columnsMatch.Groups(1).Value & "1", ExcelCell.ValueTypes.All).ColumnIndex
                    Dim last = New ExcelCell(sheetName, columnsMatch.Groups(2).Value & "1", ExcelCell.ValueTypes.All).ColumnIndex
                    If first > last OrElse last >= ColumnCount Then Throw New NotSupportedException("The print title columns are outside the worksheet.")
                    columns = New OpenXmlPrintPagination.Band(first, last + 1)
                Else
                    Throw New NotSupportedException("The worksheet has a print title definition outside the supported scope.")
                End If
            Next
            Return (rows, columns)
        End Function

        Private Shared Function ReadPrintRowSizes(sheet As Worksheet, count As Integer, titles As OpenXmlPrintPagination.Band?, rowScale As Double) As Double()
            count = Math.Max(count, If(titles?.AfterLast, 0))
            Dim format = sheet.GetFirstChild(Of SheetFormatProperties)()
            Dim defaultHeight = If(If(format?.ZeroHeight?.Value, False), 0.0, If(format?.DefaultRowHeight?.Value, 15.0))
            Dim sizes = Enumerable.Repeat(defaultHeight * rowScale, count).ToArray()
            For Each row In EnumerateWorksheetRows(sheet.GetFirstChild(Of SheetData)())
                If row.Index < count Then sizes(row.Index) = If(If(row.Value.Hidden?.Value, False), 0.0, If(row.Value.Height?.Value, defaultHeight) * rowScale)
            Next
            Return sizes
        End Function

        Private Shared Function ReadPrintColumnSizes(sheet As Worksheet, count As Integer, titles As OpenXmlPrintPagination.Band?,
                                                     digitAdvance As Double?, Optional quantized As Boolean = False,
                                                     Optional pointsFromPixels As Func(Of Long, Double) = Nothing) As Double()
            count = Math.Max(count, If(titles?.AfterLast, 0))
            Dim format = sheet.GetFirstChild(Of SheetFormatProperties)()
            Dim digitWidthInPixels = If(digitAdvance.HasValue, ScreenDigitWidth(digitAdvance.GetValueOrDefault()), 7)
            Dim pixelWidthInPoints = If(pointsFromPixels, Function(pixels As Long) pixels * 0.75)
            Dim widthInPoints As Func(Of Double, Double) =
                Function(width) If(quantized OrElse Not digitAdvance.HasValue, pixelWidthInPoints(ColumnWidthInPixels(width, digitWidthInPixels)), width * digitAdvance.Value)
            Dim defaultWidth = If(format?.DefaultColumnWidth Is Nothing,
                pixelWidthInPoints(DefaultChartColumnWidth(format, digitWidthInPixels)), widthInPoints(format.DefaultColumnWidth.Value))
            Dim sizes = Enumerable.Repeat(defaultWidth, count).ToArray()
            Dim columnSettings = sheet.GetFirstChild(Of Columns)()
            If columnSettings IsNot Nothing Then
                For Each column In columnSettings.Elements(Of Column)()
                    Dim width = If(If(column.Hidden?.Value, False), 0.0,
                                   If(column.Width Is Nothing, defaultWidth, widthInPoints(column.Width.Value)))
                    For index = CInt(column.Min.Value) - 1 To Math.Min(count, CInt(column.Max.Value)) - 1
                        sizes(index) = width
                    Next
                Next
            End If
            Return sizes
        End Function

        Private Shared Function ScreenDigitWidth(digitAdvance As Double) As Integer
            Return Math.Max(1, CInt(Math.Round(digitAdvance / 0.75, MidpointRounding.AwayFromZero)))
        End Function

        Private Shared Function ReferencePdfDigitDots(digitAdvance As Double, fontSize As Double) As Double
            Dim fontSizeInDots = Math.Round(fontSize / ReferencePdfPointsPerDot, MidpointRounding.AwayFromZero)
            Return Math.Round(fontSizeInDots * digitAdvance / fontSize, MidpointRounding.AwayFromZero)
        End Function

        Private Shared Function ReferencePdfColumnConversion(digitAdvance As Double, fontSize As Double, scalePercent As Integer) As Func(Of Long, Double)
            Dim screenDigitPixels = ScreenDigitWidth(digitAdvance)
            Dim digitDots = ReferencePdfDigitDots(digitAdvance, fontSize)
            If digitDots < 1 Then Return Nothing
            Dim scale = scalePercent / 100.0
            ' Match the reference PDF's 600 DPI grid. The measured column widths include one dot beyond the rounded character width.
            ' Round at the requested zoom, then return unscaled points so pagination and rendering share the same scale.
            Return Function(pixels) If(pixels <= 0, 0.0,
                (Math.Round(pixels * digitDots / screenDigitPixels * scale, MidpointRounding.AwayFromZero) + 1.0) * ReferencePdfPointsPerDot / scale)
        End Function

        Private Shared Function MatchPrintTypeface(family As String, style As SKFontStyle) As SKTypeface
            Dim fonts = SKFontManager.Default
            Dim face = fonts.MatchFamily(family, style)
            If String.Equals(family, "Helvetica", StringComparison.OrdinalIgnoreCase) AndAlso
                Not String.Equals(face?.FamilyName, family, StringComparison.OrdinalIgnoreCase) Then
                face?.Dispose()
                For Each alternative In {"Arial", "Liberation Sans"}
                    Dim replacement = fonts.MatchFamily(alternative, style)
                    If String.Equals(replacement?.FamilyName, alternative, StringComparison.OrdinalIgnoreCase) Then Return replacement
                    replacement?.Dispose()
                Next
                Return Nothing
            End If
            Return face
        End Function

        Private Shared Function NormalPrintFont(styles As Stylesheet) As Font
            Dim normal = styles?.CellStyles?.Elements(Of CellStyle)().FirstOrDefault(Function(style) If(style.BuiltinId?.Value, UInteger.MaxValue) = 0UI)
            Dim normalFormat = styles?.CellStyleFormats?.Elements(Of CellFormat)().ElementAtOrDefault(CInt(If(normal?.FormatId?.Value, 0UI)))
            Return styles?.Fonts?.Elements(Of Font)().ElementAtOrDefault(CInt(If(normalFormat?.FontId?.Value, 0UI)))
        End Function

        Private Shared Function ReadPrintColumnMetric(font As Font, sheetName As String, reportDiagnostic As Action(Of String)) As (Advance As Double?, UsesThemeFont As Boolean, FontSize As Double)
            Dim scheme = font?.FontScheme?.Val?.Value
            Dim usesTheme = scheme.HasValue AndAlso (scheme.Value = FontSchemeValues.Major OrElse scheme.Value = FontSchemeValues.Minor)
            Dim fontSize = Math.Max(1, Math.Min(409, If(font?.FontSize?.Val?.Value, 11.0)))
            Dim family = font?.FontName?.Val?.Value
            If String.IsNullOrEmpty(family) Then Return (Nothing, usesTheme, fontSize)
            Using face = MatchPrintTypeface(family, SKFontStyle.Normal)
                If face Is Nothing OrElse (Not String.Equals(face.FamilyName, family, StringComparison.OrdinalIgnoreCase) AndAlso
                    Not String.Equals(family, "Helvetica", StringComparison.OrdinalIgnoreCase)) Then
                    reportDiagnostic?.Invoke($"Sheet '{sheetName}' uses the fallback column-width metric because Normal font '{family}' is unavailable.")
                    Return (Nothing, usesTheme, fontSize)
                End If
                If Not String.Equals(face.FamilyName, family, StringComparison.OrdinalIgnoreCase) Then
                    reportDiagnostic?.Invoke($"Sheet '{sheetName}' uses '{face.FamilyName}' for the Normal font '{family}' print metrics.")
                End If
                Using digitFont As New SKFont(face, CSng(fontSize)) With {
                    .LinearMetrics = True, .Subpixel = True, .Hinting = SKFontHinting.None}
                    Dim advance = "0123456789".Max(Function(digit) digitFont.MeasureText(digit.ToString()))
                    Return (If(advance > 0, CType(advance, Double?), Nothing), usesTheme, fontSize)
                End Using
            End Using
        End Function

        Private Shared Function ReadPrintPaper(code As UInteger, landscape As Boolean) As (Width As Double, Height As Double)
            Dim paper As (Width As Double, Height As Double)
            Select Case code
                Case 1UI : paper = (612.0, 792.0)
                Case 5UI : paper = (612.0, 1008.0)
                Case 8UI : paper = (297.0 * 72.0 / 25.4, 420.0 * 72.0 / 25.4)
                Case 9UI : paper = (210.0 * 72.0 / 25.4, 297.0 * 72.0 / 25.4)
                Case 11UI : paper = (148.0 * 72.0 / 25.4, 210.0 * 72.0 / 25.4)
                Case Else : Throw New NotSupportedException($"Paper size {code} is outside the supported print layout scope.")
            End Select
            Return If(landscape, (paper.Height, paper.Width), paper)
        End Function

    End Class

End Namespace
