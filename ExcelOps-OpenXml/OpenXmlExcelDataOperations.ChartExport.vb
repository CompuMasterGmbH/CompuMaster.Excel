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
            SyncLock WorkbookSaveLock
                Dim sheet = GetWorksheetPart(worksheetName)
                Return RenderOpenXmlCharts(sheet.DrawingsPart, sheet, worksheetName)
            End SyncLock
        End Function

        ''' <inheritdoc/>
        ''' <remarks>Supports SVG from the Open XML renderer for supported chart types.</remarks>
        Public Overrides Function ExportChartSheet(chartSheetName As String, Optional options As ChartExportOptions = Nothing) As RenderedChart
            ValidateOpenXmlChartExport(options)
            SyncLock WorkbookSaveLock
                Dim sheet = FindSheet(chartSheetName)
                Dim part = TryCast(WorkbookPart.GetPartById(sheet.Id.Value), ChartsheetPart)
                If part Is Nothing Then Throw New ArgumentException("The selected sheet is not a chart sheet.", NameOf(chartSheetName))
                Dim charts = RenderOpenXmlCharts(part.DrawingsPart, Nothing, chartSheetName)
                If charts.Count <> 1 Then Throw New NotSupportedException("A chart sheet must contain exactly one chart to be exported.")
                Return charts(0)
            End SyncLock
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

        Private Function RenderOpenXmlCharts(drawing As DrawingsPart, worksheet As WorksheetPart, sheetName As String) As List(Of RenderedChart)
            Dim result As New List(Of RenderedChart)
            If drawing Is Nothing Then Return result
            ' Use the live drawing tree so structural changes are visible before the workbook is saved.
            Dim root As XElement
            Using reader = XmlReader.Create(New StringReader(drawing.WorksheetDrawing.OuterXml), ChartXmlSettings())
                root = XElement.Load(reader)
            End Using
            Dim rowPositions As Long() = Nothing
            Dim columnPositions As Long() = Nothing
            Dim palette As String() = Nothing
            For Each anchor In root.Elements()
                Dim charts = anchor.Descendants().Where(Function(node) node.Name = OpenXmlChartModel.ChartNamespace + "chart" OrElse
                    (node.Name.LocalName = "chart" AndAlso node.Name.NamespaceName.StartsWith("http://schemas.microsoft.com/office/drawing/", StringComparison.Ordinal))).ToArray()
                If charts.Length = 0 Then Continue For
                Dim properties = anchor.Descendants(DrawingNamespace + "cNvPr").FirstOrDefault()
                Dim name = If(CStr(properties?.Attribute("name")), If(worksheet Is Nothing, sheetName, $"Chart {result.Count + 1}"))
                Try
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
                    Dim size = ChartAnchorSize(anchor, worksheet, rowPositions, columnPositions)
                    If palette Is Nothing Then palette = GetThemePalette()
                    Dim model = New OpenXmlChartModel(chartSpace, palette,
                        Function(formula) ReadChartReference(formula, If(worksheet Is Nothing, Nothing, sheetName)))
                    Dim font = WorkbookPart.ThemePart?.Theme?.ThemeElements?.FontScheme?.MinorFont?.LatinFont?.Typeface?.Value
                    Dim svg = OpenXmlChartSvg.Render(model, name, size.Width, size.Height, If(font, "Calibri"),
                                                     If(WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False))
                    result.Add(New RenderedChart(svg, "image/svg+xml", "svg", If(String.IsNullOrEmpty(model.Title), name, model.Title)))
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

        Private Function ChartAnchorSize(anchor As XElement, worksheet As WorksheetPart, ByRef rows As Long(), ByRef columns As Long()) As (Width As Double, Height As Double)
            Const emusPerPixel As Double = 9525.0
            Dim extent = anchor.Element(DrawingNamespace + "ext")
            Dim width = If(CType(extent?.Attribute("cx"), Long?), 0L)
            Dim height = If(CType(extent?.Attribute("cy"), Long?), 0L)
            If anchor.Name = DrawingNamespace + "twoCellAnchor" AndAlso worksheet IsNot Nothing Then
                If rows Is Nothing Then
                    Dim format = worksheet.Worksheet.GetFirstChild(Of SheetFormatProperties)()
                    rows = ReadChartRowPositions(GetSheetData(worksheet), format)
                    columns = ReadChartColumnPositions(worksheet.Worksheet.GetFirstChild(Of Columns)(), DefaultChartColumnWidth(format), 7)
                End If
                Dim start = anchor.Element(DrawingNamespace + "from")
                Dim finish = anchor.Element(DrawingNamespace + "to")
                width = ReadChartMarker(finish, "col", columns) - ReadChartMarker(start, "col", columns)
                height = ReadChartMarker(finish, "row", rows) - ReadChartMarker(start, "row", rows)
            End If
            If width <= 0 OrElse height <= 0 Then
                If worksheet Is Nothing Then Return (960, 540)
                Throw New NotSupportedException("The drawing anchor does not define a positive chart size.")
            End If
            Return (width / emusPerPixel, height / emusPerPixel)
        End Function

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
