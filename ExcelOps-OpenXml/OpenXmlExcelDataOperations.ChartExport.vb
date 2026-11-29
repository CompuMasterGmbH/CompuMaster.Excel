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
                Return RenderOpenXmlCharts(sheet.DrawingsPart, New ChartGrid(sheet), worksheetName).
                    Select(Function(item) item.Image).ToArray()
            End Using
        End Function

        ''' <inheritdoc/>
        ''' <remarks>Supports SVG from the Open XML renderer for supported chart types.</remarks>
        Public Overrides Function ExportChartSheet(chartSheetName As String, Optional options As ChartExportOptions = Nothing) As RenderedChart
            ValidateOpenXmlChartExport(options)
            Using LockWorkbookOperation()
                Dim sheet = FindSheet(chartSheetName)
                Dim part = TryCast(WorkbookPart.GetPartById(sheet.Id.Value), ChartsheetPart)
                If part Is Nothing Then Throw New ArgumentException("The selected sheet is not a chart sheet.", NameOf(chartSheetName))
                Dim charts = RenderOpenXmlCharts(part.DrawingsPart, Nothing, chartSheetName)
                If charts.Count <> 1 Then Throw New NotSupportedException("A chart sheet must contain exactly one chart to be exported.")
                Return charts(0).Image
            End Using
        End Function

        Private Shared Sub ValidateOpenXmlChartExport(options As ChartExportOptions)
            If options Is Nothing Then Return
            If options.Backend <> ChartRenderBackend.EngineDefault AndAlso options.Backend <> ChartRenderBackend.OpenXmlSvg Then
                Throw New NotSupportedException($"The Open XML engine cannot use chart backend '{options.Backend}'.")
            End If
            Dim format = options.Format?.Trim()
            If format IsNot Nothing AndAlso Not String.Equals(format, "svg", StringComparison.OrdinalIgnoreCase) AndAlso
                Not String.Equals(format, ".svg", StringComparison.OrdinalIgnoreCase) Then
                Throw New NotSupportedException($"The Open XML SVG backend cannot render format '{options.Format}'.")
            End If
        End Sub

        Private Function RenderOpenXmlCharts(drawing As DrawingsPart, grid As ChartGrid, sheetName As String,
                                             Optional viewport As ChartRectangle? = Nothing) As List(Of (Image As RenderedChart, Anchor As ChartRectangle))
            Dim result As New List(Of (Image As RenderedChart, Anchor As ChartRectangle))
            If drawing Is Nothing Then Return result
            ' Use the live drawing tree so structural changes are visible before the workbook is saved.
            Dim root As XElement
            Using reader = XmlReader.Create(New StringReader(drawing.WorksheetDrawing.OuterXml), ChartXmlSettings())
                root = XElement.Load(reader)
            End Using
            Dim palette As String() = Nothing
            Dim font = WorkbookPart.ThemePart?.Theme?.ThemeElements?.FontScheme?.MinorFont?.LatinFont?.Typeface?.Value
            Dim date1904 = If(WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False)
            For Each anchor In root.Elements()
                Dim charts = anchor.Descendants().Where(Function(node) node.Name = OpenXmlChartModel.ChartNamespace + "chart" OrElse
                    (node.Name.LocalName = "chart" AndAlso node.Name.NamespaceName.StartsWith("http://schemas.microsoft.com/office/drawing/", StringComparison.Ordinal))).ToArray()
                If charts.Length = 0 Then Continue For
                Dim properties = anchor.Descendants(DrawingNamespace + "cNvPr").FirstOrDefault()
                Dim name = If(CStr(properties?.Attribute("name")), If(grid Is Nothing, sheetName, $"Chart {result.Count + 1}"))
                Try
                    Dim rectangle = ReadChartAnchor(anchor, grid)
                    If viewport.HasValue AndAlso Not rectangle.Intersects(viewport.Value) Then Continue For
                    If charts.Length <> 1 OrElse charts(0).Name.Namespace <> OpenXmlChartModel.ChartNamespace Then
                        Throw New NotSupportedException("Extended charts and chart fallback alternatives are not supported.")
                    End If
                    Dim relationship = CStr(charts(0).Attribute(RelationshipNamespace + "id"))
                    Dim related As OpenXmlPart = Nothing
                    If relationship Is Nothing OrElse Not drawing.TryGetPartById(relationship, related) OrElse Not TypeOf related Is ChartPart Then
                        Throw New InvalidDataException("The chart drawing has no valid chart relationship.")
                    End If
                    Dim chart = DirectCast(related, ChartPart)
                    Dim chartSpace As XElement
                    Using reader = XmlReader.Create(New StringReader(chart.ChartSpace.OuterXml), ChartXmlSettings())
                        chartSpace = XElement.Load(reader)
                    End Using
                    If palette Is Nothing Then palette = GetThemePalette()
                    Dim model = New OpenXmlChartModel(chartSpace, palette,
                        Function(formula) ReadChartReference(formula, If(grid Is Nothing, Nothing, sheetName)))
                    Dim svg = OpenXmlChartSvg.Render(model, name, rectangle.Width, rectangle.Height, If(font, "Calibri"), date1904)
                    Dim image As New RenderedChart(svg, "image/svg+xml", "svg", If(String.IsNullOrEmpty(model.Title), name, model.Title))
                    result.Add((image, rectangle))
                Catch ex As NotSupportedException
                    Throw New NotSupportedException($"Unable to render chart '{name}' on sheet '{sheetName}': {ex.Message}", ex)
                End Try
            Next
            Return result
        End Function

        Friend Shared Function ApplyChartTint(color As String, tint As Double) As String
            Return ApplyTint(color, Math.Min(1, Math.Max(-1, tint)))
        End Function

        Private Shared Function ChartXmlSettings() As XmlReaderSettings
            Return New XmlReaderSettings With {.DtdProcessing = DtdProcessing.Prohibit, .XmlResolver = Nothing}
        End Function

        Private Shared Function ReadChartAnchor(anchor As XElement, grid As ChartGrid) As ChartRectangle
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

            Friend Sub New(worksheet As WorksheetPart)
                Dim format = worksheet.Worksheet.GetFirstChild(Of SheetFormatProperties)()
                Rows = New Lazy(Of Long())(Function() ReadChartRowPositions(GetSheetData(worksheet), format))
                Columns = New Lazy(Of Long())(Function() ReadChartColumnPositions(
                    worksheet.Worksheet.GetFirstChild(Of Columns)(), DefaultChartColumnWidth(format), 7))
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
            Return positions(index.Value) + If(CType(marker.Element(DrawingNamespace + (coordinate & "Off")), Long?), 0L)
        End Function

        Private Function ReadChartReference(formula As String, defaultSheet As String) As String()
            Dim reference = ChartCellReference.Match(formula.Trim())
            If Not reference.Success Then Throw New NotSupportedException($"Chart data reference '{formula}' requires a saved chart cache.")
            Dim sheet = If(reference.Groups("sheet").Success, reference.Groups("sheet").Value, defaultSheet)
            If sheet Is Nothing Then Throw New NotSupportedException("A chart sheet data reference must identify a worksheet.")
            If sheet.StartsWith("'", StringComparison.Ordinal) Then sheet = sheet.Substring(1, sheet.Length - 2).Replace("''", "'")
            If sheet.StartsWith("[", StringComparison.Ordinal) Then Throw New NotSupportedException("External chart references require a saved chart cache.")
            Dim first = ChartCellCoordinates(reference.Groups("first").Value)
            Dim last = If(reference.Groups("last").Success, ChartCellCoordinates(reference.Groups("last").Value), first)
            If first.Row > last.Row OrElse first.Column > last.Column OrElse (first.Row <> last.Row AndAlso first.Column <> last.Column) Then
                Throw New NotSupportedException($"Chart data reference '{formula}' must be a single row or column.")
            End If
            Dim points As New List(Of String)
            For row = first.Row To last.Row
                For column = first.Column To last.Column
                    Dim cell = GetCell(sheet, row, column)
                    Dim value = ReadCellValue(sheet, row, column, cell)
                    If TypeOf value Is DateTime Then value = DirectCast(value, DateTime).ToOADate()
                    points.Add(If(value Is Nothing, Nothing, Convert.ToString(value, CultureInfo.InvariantCulture)))
                Next
            Next
            Return points.ToArray()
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
