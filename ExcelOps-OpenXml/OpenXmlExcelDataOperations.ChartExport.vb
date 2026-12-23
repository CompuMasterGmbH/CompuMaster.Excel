Imports System.Globalization
Imports System.IO
Imports System.Text.RegularExpressions
Imports System.Xml
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations
        Private Shared ReadOnly DrawingNamespace As XNamespace = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
        Private Shared ReadOnly RelationshipNamespace As XNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        Private Shared ReadOnly ChartCellReference As New Regex(
            "\A(?:(?<sheet>'(?:[^']|'')+'|[^'!\[\]]+)!)?(?<first>\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6})(?::(?<last>\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}))?\z",
            RegexOptions.CultureInvariant)

        ''' <inheritdoc/>
        ''' <remarks>Supports SVG from the Open XML renderer for supported chart types.</remarks>
        Public Overrides Function ExportWorksheetCharts(worksheetName As String, Optional options As ChartExportOptions = Nothing) As IReadOnlyList(Of RenderedChart)
            ValidateOpenXmlChartExport(options)
            Using LockWorkbookOperation()
                Dim sheet = GetWorksheetPart(worksheetName)
                Return RenderOpenXmlCharts(sheet.DrawingsPart, New ChartGrid(sheet), worksheetName, options).
                    Select(Function(item) item.Image).ToArray()
            End Using
        End Function

        ''' <inheritdoc/>
        ''' <remarks>Supports SVG from the Open XML renderer for supported chart types.</remarks>
        Public Overrides Function ExportChartSheet(chartSheetName As String, Optional options As ChartExportOptions = Nothing) As RenderedChart
            ValidateOpenXmlChartExport(options)
            Using LockWorkbookOperation()
                Dim charts = RenderOpenXmlCharts(GetChartSheetDrawing(chartSheetName), Nothing, chartSheetName, options)
                If charts.Count <> 1 Then Throw New NotSupportedException("A chart sheet must contain exactly one chart to be exported.")
                Return charts(0).Image
            End Using
        End Function

        Private Function GetChartSheetDrawing(chartSheetName As String) As DrawingsPart
            Dim sheet = FindSheet(chartSheetName)
            Dim part = TryCast(WorkbookPart.GetPartById(sheet.Id.Value), ChartsheetPart)
            If part Is Nothing Then Throw New ArgumentException("The selected sheet is not a chart sheet.", NameOf(chartSheetName))
            Return part.DrawingsPart
        End Function

        Private Shared Sub ValidateOpenXmlChartExport(options As ChartExportOptions)
            If options Is Nothing Then Return
            If options.Backend <> ChartRenderBackend.EngineDefault AndAlso options.Backend <> ChartRenderBackend.OpenXmlSvg Then
                Throw New NotSupportedException($"The Open XML engine cannot use chart backend '{options.Backend}'.")
            End If
            Dim format = ChartFormat(options)
            If format <> "svg" AndAlso (options.RasterEncoder Is Nothing OrElse Not options.RasterEncoder.SupportsFormat(format)) Then
                Throw New NotSupportedException($"The Open XML backend requires a compatible raster encoder for format '{options.Format}'.")
            End If
        End Sub

        Private Shared Function ChartFormat(options As ChartExportOptions) As String
            Dim format = If(options?.Format?.Trim(), "svg").ToLowerInvariant()
            Return If(format.StartsWith(".", StringComparison.Ordinal), format.Substring(1), format)
        End Function

        Private Function RenderOpenXmlCharts(drawing As DrawingsPart, grid As ChartGrid, sheetName As String,
                                             options As ChartExportOptions, Optional viewport As ChartRectangle? = Nothing,
                                             Optional validateOnFirstChart As Boolean = False,
                                             Optional htmlOptions As HtmlSheetExportOptions = Nothing,
                                             Optional htmlMedia As HtmlExportMedia = Nothing,
                                             Optional onRendered As Action(Of RenderedChart, ChartRectangle, Integer, HtmlGraphic) = Nothing,
                                             Optional onUnsupported As Action(Of String, Exception) = Nothing,
                                             Optional readValue As Func(Of String, Integer, Integer, Cell, Object) = Nothing) As List(Of (Image As RenderedChart, Anchor As ChartRectangle, Order As Integer))
            Dim result As New List(Of (Image As RenderedChart, Anchor As ChartRectangle, Order As Integer))
            If drawing Is Nothing Then Return result
            Dim root = ReadWorksheetDrawing(drawing)
            Dim format = ChartFormat(options)
            Dim palette As String() = Nothing
            Dim scheme = CurrentTheme?.ThemeElements?.FontScheme
            Dim font = scheme?.MinorFont?.LatinFont?.Typeface?.Value
            Dim majorFont = scheme?.MajorFont?.LatinFont?.Typeface?.Value
            Dim date1904 = If(WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False)
            Dim order = 0
            For Each anchor In root.Elements()
                order += 1
                If Not anchor.Descendants().Any(AddressOf IsChartLink) Then Continue For
                Dim properties = anchor.Descendants(DrawingNamespace + "cNvPr").FirstOrDefault()
                Dim name = If(CStr(properties?.Attribute("name")), If(grid Is Nothing, sheetName, $"Chart {result.Count + 1}"))
                Try
                    Dim bounds = ReadChartAnchor(anchor, grid)
                    If Not bounds.HasValue Then Continue For
                    For Each frame In ReadChartFrames(anchor, bounds.Value)
                        Dim placement = frame.Placement
                        Dim rectangle = placement.Bounds
                        If viewport.HasValue AndAlso Not rectangle.Intersects(viewport.Value) Then Continue For
                        Dim frameProperties = frame.Frame.Descendants(DrawingNamespace + "cNvPr").FirstOrDefault()
                        name = If(CStr(frameProperties?.Attribute("name")), If(grid Is Nothing, sheetName, $"Chart {result.Count + 1}"))
                        If htmlMedia IsNot Nothing AndAlso If(CType(frameProperties?.Attribute("hidden"), Boolean?), False) Then Continue For
                        If validateOnFirstChart Then
                            ValidateOpenXmlChartExport(options)
                            validateOnFirstChart = False
                        End If
                        If htmlMedia IsNot Nothing Then
                            htmlMedia.BeginGraphic()
                            htmlMedia.CheckDimensions(rectangle.Width, rectangle.Height)
                            htmlMedia.CheckDimensions(placement.Width, placement.Height)
                            HtmlImageHeader.ExtensionForMediaType(HtmlChartMediaType(format), allowSvg:=True)
                        End If
                        Dim charts = frame.Frame.Descendants().Where(AddressOf IsChartLink).ToArray()
                        Dim extendedLinks = charts.Where(Function(item) item.Name.Namespace = OpenXmlExtendedChart.ChartExNamespace).ToArray()
                        Dim selected = If(extendedLinks.Length > 0, extendedLinks, charts)
                        If selected.Length <> 1 Then Throw New NotSupportedException("Multiple chart frames in the same drawing anchor are not supported.")
                        Dim relationship = CStr(selected(0).Attribute(RelationshipNamespace + "id"))
                        Dim related As OpenXmlPart = Nothing
                        If relationship Is Nothing OrElse Not drawing.TryGetPartById(relationship, related) Then
                            Throw New InvalidDataException("The chart drawing has no valid chart relationship.")
                        End If
                        Dim classicPart = TryCast(related, ChartPart)
                        Dim extendedPart = TryCast(related, ExtendedChartPart)
                        If classicPart Is Nothing AndAlso extendedPart Is Nothing Then Throw New InvalidDataException("The relationship target is not a chart part.")
                        Dim chartSpace As XElement
                        Using reader = XmlReader.Create(New StringReader(If(classicPart?.ChartSpace?.OuterXml, extendedPart?.ChartSpace?.OuterXml)), ChartXmlSettings())
                            chartSpace = XElement.Load(reader)
                        End Using
                        Dim pivotChart = classicPart IsNot Nothing AndAlso chartSpace.Element(OpenXmlChartModel.ChartNamespace + "pivotSource") IsNot Nothing
                        If If(options?.UseCurrentWorksheetValues, False) AndAlso Not pivotChart Then
                            IgnoreSavedChartReferences(chartSpace, classicPart IsNot Nothing)
                        End If
                        If palette Is Nothing Then palette = GetThemePalette()
                        Dim referenceSheet = If(grid Is Nothing, Nothing, sheetName)
                        Dim svg As Byte()
                        Dim title As String
                        If classicPart IsNot Nothing Then
                            Dim model = New OpenXmlChartModel(chartSpace, palette, Function(formula) ReadChartReference(formula, referenceSheet, htmlOptions, readValue),
                                                              Function(id) ReadEmbeddedChartPicture(classicPart, id, htmlMedia))
                            svg = OpenXmlChartSvg.Render(model, name, placement.Width, placement.Height, If(font, "Calibri"), date1904, majorFont)
                            title = model.Title
                        Else
                            Dim model = New OpenXmlExtendedChart(chartSpace, Function(formula, levelRows) ReadExtendedChartReference(formula, referenceSheet, levelRows, htmlOptions, readValue),
                                                                 options?.MapRegionSource)
                            svg = model.Render(name, placement.Width, placement.Height, If(font, "Calibri"), palette)
                            title = model.Title
                        End If
                        Dim image As New RenderedChart(placement.Apply(svg), "image/svg+xml", "svg", If(String.IsNullOrEmpty(title), name, title))
                        If format <> "svg" Then image = options.RasterEncoder.Encode(image, format, rectangle.Width, rectangle.Height)
                        If htmlMedia IsNot Nothing Then
                            If Not String.Equals(image.MediaType, HtmlChartMediaType(format), StringComparison.OrdinalIgnoreCase) Then
                                Throw New NotSupportedException($"The chart renderer returned unexpected image type '{image.MediaType}' for '{format}'.")
                            End If
                            onRendered(image, rectangle, order, htmlMedia.ReadChart(image, requireSvg:=(format = "svg")))
                        End If
                        result.Add((image, rectangle, order))
                    Next
                Catch ex As NotSupportedException
                    Dim message = $"Unable to render chart '{name}' on sheet '{sheetName}': {ex.Message}"
                    If onUnsupported Is Nothing Then Throw New NotSupportedException(message, ex)
                    onUnsupported(message, ex)
                Catch ex As InvalidDataException When htmlMedia IsNot Nothing
                    Throw New InvalidDataException($"Unable to render chart '{name}' on sheet '{sheetName}': {ex.Message}", ex)
                End Try
            Next
            Return result
        End Function

        Private Shared Function HtmlChartMediaType(format As String) As String
            Select Case format
                Case "svg" : Return "image/svg+xml"
                Case "jpg", "jpeg" : Return "image/jpeg"
                Case Else : Return "image/" & format
            End Select
        End Function

        Private Shared Function ReadEmbeddedChartPicture(chart As ChartPart, id As String, htmlMedia As HtmlExportMedia) As String
            Dim part As OpenXmlPart = Nothing
            If Not chart.TryGetPartById(id, part) Then Return Nothing
            Dim picture = TryCast(part, ImagePart)
            If picture Is Nothing Then Return Nothing
            Dim mediaType = picture.ContentType.ToLowerInvariant()
            If htmlMedia IsNot Nothing Then
                htmlMedia.BeginGraphic()
                Using source = picture.GetStream(FileMode.Open, FileAccess.Read)
                    Return htmlMedia.ReadGraphic(source, mediaType).ToDataUrl()
                End Using
            End If
            Select Case mediaType
                Case "image/png", "image/jpeg", "image/gif", "image/webp"
                    Using source = picture.GetStream(FileMode.Open, FileAccess.Read), output As New MemoryStream()
                        source.CopyTo(output)
                        If output.Length = 0 Then Return Nothing
                        Return "data:" & mediaType & ";base64," & Convert.ToBase64String(output.GetBuffer(), 0, CInt(output.Length))
                    End Using
                Case Else
                    Return Nothing
            End Select
        End Function
        Private Shared Sub IgnoreSavedChartReferences(chartSpace As XElement, classic As Boolean)
            ' Apply the preference only to linked data in the detached rendering model.
            If classic Then
                Dim chart = OpenXmlChartModel.ChartNamespace
                If chartSpace.Descendants(chart + "multiLvlStrRef").Any() Then
                    Throw New NotSupportedException("Reading current worksheet values for classic multi-level chart categories is not supported.")
                End If
                For Each reference In chartSpace.Descendants().Where(
                    Function(item) (item.Name = chart + "numRef" OrElse item.Name = chart + "strRef") AndAlso
                        Not String.IsNullOrWhiteSpace(item.Element(chart + "f")?.Value))
                    For Each cache In reference.Elements().Where(Function(item) item.Name = chart + "numCache" OrElse item.Name = chart + "strCache")
                        cache.AddAnnotation(OpenXmlChartModel.PreferLinkedValues.Instance)
                    Next
                Next
            Else
                Dim chart = OpenXmlExtendedChart.ChartExNamespace
                For Each dimension In chartSpace.Descendants().Where(
                    Function(item) (item.Name = chart + "numDim" OrElse item.Name = chart + "strDim") AndAlso
                        Not String.IsNullOrWhiteSpace(item.Element(chart + "f")?.Value))
                    dimension.Elements(chart + "level").Remove()
                Next
            End If
        End Sub

        Friend Shared Function ApplyChartTint(color As String, tint As Double) As String
            Return ApplyTint(color, Math.Min(1, Math.Max(-1, tint)))
        End Function

        Private Shared Function ChartXmlSettings() As XmlReaderSettings
            Return New XmlReaderSettings With {.DtdProcessing = DtdProcessing.Prohibit, .XmlResolver = Nothing}
        End Function

        Private Shared Function ReadChartAnchor(anchor As XElement, grid As ChartGrid) As ChartRectangle?
            Dim extent = anchor.Element(DrawingNamespace + "ext")
            Dim width = If(CType(extent?.Attribute("cx"), Long?), 0L)
            Dim height = If(CType(extent?.Attribute("cy"), Long?), 0L)
            Dim position = anchor.Element(DrawingNamespace + "pos")
            Dim x = If(CType(position?.Attribute("x"), Long?), 0L)
            Dim y = If(CType(position?.Attribute("y"), Long?), 0L)
            Dim marker = anchor.Element(DrawingNamespace + "from")
            If marker IsNot Nothing AndAlso grid IsNot Nothing Then
                x = ReadChartMarker(marker, "col", grid.Columns.Value)
                y = ReadChartMarker(marker, "row", grid.Rows.Value)
                Dim finish = anchor.Element(DrawingNamespace + "to")
                If finish IsNot Nothing Then
                    width = ReadChartMarker(finish, "col", grid.Columns.Value) - x
                    height = ReadChartMarker(finish, "row", grid.Rows.Value) - y
                    ' Hidden rows or columns can collapse an otherwise valid two-cell chart anchor.
                    If (width = 0 AndAlso height >= 0) OrElse (height = 0 AndAlso width >= 0) Then Return Nothing
                End If
            End If
            If width <= 0 OrElse height <= 0 Then
                If grid Is Nothing Then Return New ChartRectangle(0, 0, 960, 540)
                Throw New NotSupportedException("The drawing anchor does not define a positive chart size.")
            End If
            Return ChartRectangle.FromEmu(x, y, width, height)
        End Function

        Private NotInheritable Class ChartGrid
            Friend ReadOnly Rows As Lazy(Of Long())
            Friend ReadOnly Columns As Lazy(Of Long())

            Friend Sub New(worksheet As WorksheetPart, Optional useExactRowPoints As Boolean = False,
                           Optional readColumnPositions As Func(Of Long()) = Nothing, Optional rowScale As Double = 1)
                Dim format = worksheet.Worksheet.GetFirstChild(Of SheetFormatProperties)()
                Rows = New Lazy(Of Long())(Function() ReadChartRowPositions(GetSheetData(worksheet), format, useExactRowPoints, rowScale))
                Columns = New Lazy(Of Long())(If(readColumnPositions, Function() ReadChartColumnPositions(
                    worksheet.Worksheet.GetFirstChild(Of Columns)(), DefaultChartColumnWidth(format), 7)))
            End Sub

            Friend Function Rectangle(firstRow As Integer, lastRow As Integer, firstColumn As Integer, lastColumn As Integer) As ChartRectangle
                Dim x = Columns.Value(firstColumn)
                Dim y = Rows.Value(firstRow)
                Return ChartRectangle.FromEmu(x, y, Columns.Value(lastColumn + 1) - x, Rows.Value(lastRow + 1) - y)
            End Function
        End Class

        Private Structure ChartRectangle
            Friend Const EmuPerPixel As Double = 9525
            Friend ReadOnly X As Double
            Friend ReadOnly Y As Double
            Friend ReadOnly Width As Double
            Friend ReadOnly Height As Double

            Friend Sub New(x As Double, y As Double, width As Double, height As Double)
                Me.X = x
                Me.Y = y
                Me.Width = width
                Me.Height = height
            End Sub

            Friend Shared Function FromEmu(x As Long, y As Long, width As Long, height As Long) As ChartRectangle
                Return New ChartRectangle(x / EmuPerPixel, y / EmuPerPixel, width / EmuPerPixel, height / EmuPerPixel)
            End Function

            Friend ReadOnly Property Right As Double
                Get
                    Return X + Width
                End Get
            End Property

            Friend ReadOnly Property Bottom As Double
                Get
                    Return Y + Height
                End Get
            End Property

            Friend Function Intersects(other As ChartRectangle) As Boolean
                Return X < other.Right AndAlso Right > other.X AndAlso Y < other.Bottom AndAlso Bottom > other.Y
            End Function
        End Structure

        Private Shared Function ReadChartMarker(marker As XElement, coordinate As String, positions As Long()) As Long
            Dim index = CType(marker?.Element(DrawingNamespace + coordinate), Integer?)
            If Not index.HasValue OrElse index.Value < 0 OrElse index.Value >= positions.Length Then
                Throw New InvalidDataException("The chart drawing contains an invalid " & coordinate & " marker.")
            End If
            If index.Value < positions.Length - 1 AndAlso positions(index.Value) = positions(index.Value + 1) Then
                ' A hidden cell contributes neither its size nor the stored offset inside it.
                Return positions(index.Value)
            End If
            Return positions(index.Value) + If(CType(marker.Element(DrawingNamespace + (coordinate & "Off")), Long?), 0L)
        End Function

        Private Function ReadChartReference(formula As String, defaultSheet As String, htmlOptions As HtmlSheetExportOptions,
                                            readValue As Func(Of String, Integer, Integer, Cell, Object)) As String()
            Return ReadChartReferenceLevels(formula, defaultSheet, False, False, htmlOptions, readValue).Single()
        End Function

        Private Function ReadExtendedChartReference(formula As String, defaultSheet As String, rowsAreLevels As Boolean,
                                                    htmlOptions As HtmlSheetExportOptions, readValue As Func(Of String, Integer, Integer, Cell, Object)) As String()()
            Dim current = formula.Trim().TrimStart("="c)
            Dim names = WorkbookPart.Workbook.DefinedNames
            Dim visited As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            While Not ChartCellReference.IsMatch(current) AndAlso names IsNot Nothing
                If Not visited.Add(current) Then Throw New NotSupportedException("The chart data reference contains a circular defined name.")
                Dim localId As UInteger? = Nothing
                If defaultSheet IsNot Nothing Then localId = CUInt(WorkbookSheets().IndexOf(FindSheet(defaultSheet)))
                Dim definitions = names.Elements(Of DefinedName)().Where(Function(item) String.Equals(item.Name?.Value, current, StringComparison.OrdinalIgnoreCase))
                Dim definition = If(definitions.FirstOrDefault(Function(item) localId.HasValue AndAlso item.LocalSheetId IsNot Nothing AndAlso item.LocalSheetId.Value = localId.Value),
                                    definitions.FirstOrDefault(Function(item) item.LocalSheetId Is Nothing))
                If definition Is Nothing Then Exit While
                current = definition.Text.Trim().TrimStart("="c)
            End While
            Return ReadChartReferenceLevels(current, defaultSheet, True, rowsAreLevels, htmlOptions, readValue)
        End Function

        Private Function ReadChartReferenceLevels(formula As String, defaultSheet As String, allowRectangle As Boolean, rowsAreLevels As Boolean,
                                                  htmlOptions As HtmlSheetExportOptions, readValue As Func(Of String, Integer, Integer, Cell, Object)) As String()()
            Dim reference = ChartCellReference.Match(formula.Trim())
            If Not reference.Success Then Throw New NotSupportedException($"Chart data reference '{formula}' requires a saved chart cache.")
            Dim sheet = If(reference.Groups("sheet").Success, reference.Groups("sheet").Value, defaultSheet)
            If sheet Is Nothing Then Throw New NotSupportedException("A chart sheet data reference must identify a worksheet.")
            If sheet.StartsWith("'", StringComparison.Ordinal) Then sheet = sheet.Substring(1, sheet.Length - 2).Replace("''", "'")
            If sheet.StartsWith("[", StringComparison.Ordinal) Then Throw New NotSupportedException("External chart references require a saved chart cache.")
            Dim first = ChartCellCoordinates(reference.Groups("first").Value)
            Dim last = If(reference.Groups("last").Success, ChartCellCoordinates(reference.Groups("last").Value), first)
            If first.Row > last.Row OrElse first.Column > last.Column Then Throw New NotSupportedException($"Chart data reference '{formula}' is reversed.")
            Dim rows = last.Row - first.Row + 1
            Dim columns = last.Column - first.Column + 1
            If rows > 1 AndAlso columns > 1 AndAlso Not allowRectangle Then
                Throw New NotSupportedException($"Chart data reference '{formula}' must be a single row or column.")
            End If
            ' Chart data uses at most the row count of an XLSX worksheet.
            If CLng(rows) * columns > RowCount Then Throw New NotSupportedException("The chart data range exceeds the worksheet row limit.")
            rowsAreLevels = rows > 1 AndAlso columns > 1 AndAlso rowsAreLevels OrElse rows = 1
            Dim levelCount = If(rowsAreLevels, rows, columns)
            Dim pointCount = If(rowsAreLevels, columns, rows)
            Dim levels(levelCount - 1)() As String
            For level = 0 To levelCount - 1
                Dim points(pointCount - 1) As String
                For point = 0 To pointCount - 1
                    Dim row = first.Row + If(rowsAreLevels, level, point)
                    Dim column = first.Column + If(rowsAreLevels, point, level)
                    Dim cell = GetCell(sheet, row, column)
                    If htmlOptions IsNot Nothing AndAlso IsMissingFormulaResult(cell) Then
                        points(point) = ResolveHtmlCellText(sheet, row, column, htmlOptions,
                            Function() ReadChartPoint(sheet, row, column, GetCell(sheet, row, column)))
                    Else
                        points(point) = ReadChartPoint(sheet, row, column, cell, readValue)
                    End If
                Next
                levels(level) = points
            Next
            Return levels
        End Function

        Private Function ReadChartPoint(sheet As String, row As Integer, column As Integer, cell As Cell,
                                        Optional readValue As Func(Of String, Integer, Integer, Cell, Object) = Nothing) As String
            Dim value = If(readValue Is Nothing, ReadCellValue(sheet, row, column, cell), readValue(sheet, row, column, cell))
            If TypeOf value Is DateTime Then value = DirectCast(value, DateTime).ToOADate()
            Return If(value Is Nothing, Nothing, Convert.ToString(value, CultureInfo.InvariantCulture))
        End Function

        Private Shared Function ChartCellCoordinates(address As String) As (Row As Integer, Column As Integer)
            Dim clean = address.Replace("$", "").ToUpperInvariant()
            Dim column = 0
            Dim i = 0
            While i < clean.Length AndAlso clean(i) >= "A"c AndAlso clean(i) <= "Z"c
                column = column * 26 + AscW(clean(i)) - AscW("A"c) + 1
                i += 1
            End While
            Dim row = Integer.Parse(clean.Substring(i), CultureInfo.InvariantCulture)
            If row > RowCount OrElse column > ColumnCount Then Throw New InvalidDataException("A chart reference exceeds worksheet bounds.")
            Return (row - 1, column - 1)
        End Function
    End Class

End Namespace
