Imports System.IO
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports SkiaSharp
Imports Svg.Skia

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Function PlanPdfChartSheet(part As ChartsheetPart, name As String, settings As PdfExportSettings) As PlannedPdfPage
            Dim setup = part.Chartsheet.ChartSheetPageSetup
            Dim paper = ReadPrintPaper(If(setup?.PaperSize?.Value, 1UI), If(setup?.Orientation?.Value, OrientationValues.Landscape) = OrientationValues.Landscape)
            Dim margins = part.Chartsheet.PageMargins
            Dim left = 72 * If(margins?.Left?.Value, 0.7)
            Dim right = 72 * If(margins?.Right?.Value, 0.7)
            Dim top = 72 * If(margins?.Top?.Value, 0.75)
            Dim bottom = 72 * If(margins?.Bottom?.Value, 0.75)
            Return New PlannedPdfPage(paper.Width, paper.Height,
                Sub(canvas, pageIndex, total)
                    Dim header = part.Chartsheet.HeaderFooter
                    If header IsNot Nothing AndAlso header.ChildElements.Any(Function(item) Not String.IsNullOrEmpty(item.InnerText)) Then
                        settings.Unsupported($"Chart sheet '{name}' contains a header or footer.")
                    End If
                    Dim charts = RenderOpenXmlCharts(part.DrawingsPart, Nothing, name, PdfChartOptions(settings),
                        onUnsupported:=AddressOf settings.Unsupported, readValue:=Function(sheet, row, column, cell) ReadPdfChartValue(settings, sheet, row, column, cell))
                    If charts.Count <> 1 Then
                        settings.Unsupported($"Chart sheet '{name}' requires exactly one supported chart.")
                        Return
                    End If
                    Dim chart = charts(0)
                    Dim width = paper.Width - left - right
                    Dim height = paper.Height - top - bottom
                    Dim scale = Math.Min(width / chart.Anchor.Width, height / chart.Anchor.Height)
                    If scale <= 0 OrElse Double.IsNaN(scale) Then Throw New InvalidDataException($"Chart sheet '{name}' has invalid print margins.")
                    Dim x = left + (width - chart.Anchor.Width * scale) / 2
                    Dim y = top + (height - chart.Anchor.Height * scale) / 2
                    Using svg = LoadPdfChart(chart.Image, name, settings)
                        If svg IsNot Nothing Then DrawPdfChart(canvas, svg, x, y, scale)
                    End Using
                End Sub)
        End Function

        Private Shared Function PdfChartOptions(settings As PdfExportSettings) As ChartExportOptions
            Return New ChartExportOptions With {.UseCurrentWorksheetValues = settings.CalculationMode = FormulaCalculationMode.CalculateIfMissing}
        End Function

        Private Function ReadPdfChartValue(settings As PdfExportSettings, sheet As String, row As Integer, column As Integer, cell As Cell) As Object
            Try
                If IsMissingFormulaResult(cell) AndAlso settings.CalculationMode = FormulaCalculationMode.CalculateIfMissing Then
                    Return LookupCellValueAsObject(sheet, row, column, settings.CalculationMode)
                End If
                Return ReadCellValue(sheet, row, column, cell)
            Catch ex As MissingCalculatedCellValueException
                settings.Missing(ex)
                Return Nothing
            Catch ex As FeatureDisabledException
                settings.CalculationFailure(ex)
                Return Nothing
            End Try
        End Function

        Private Shared Function LoadPdfChart(chart As RenderedChart, sheet As String, settings As PdfExportSettings) As SKSvg
            Dim svg As New SKSvg()
            Try
                Using stream = chart.OpenRead()
                    If svg.Load(stream) IsNot Nothing Then Return svg
                End Using
            Catch
                svg.Dispose()
                Throw
            End Try
            svg.Dispose()
            settings.Unsupported($"Skia could not render chart '{chart.Name}' on sheet '{sheet}'.")
            Return Nothing
        End Function

        Private Shared Sub DrawPdfChart(canvas As SKCanvas, svg As SKSvg, x As Double, y As Double, scale As Double)
            canvas.Save()
            canvas.Translate(CSng(x), CSng(y))
            canvas.Scale(CSng(scale))
            canvas.DrawPicture(svg.Picture)
            canvas.Restore()
        End Sub

        Private NotInheritable Partial Class PdfWorksheet
            Private ReadOnly _drawings As New Dictionary(Of (FirstRow As Integer, AfterRow As Integer, FirstColumn As Integer, AfterColumn As Integer), List(Of PdfDrawing))
            Private _drawingGrid As ChartGrid

            Private Sub DrawDrawings(canvas As SKCanvas, rows As OpenXmlPrintPagination.Band, columns As OpenXmlPrintPagination.Band)
                Dim drawingPart = _part.DrawingsPart
                If drawingPart Is Nothing Then Return
                Dim key = (rows.First, rows.AfterLast, columns.First, columns.AfterLast)
                Dim drawings As List(Of PdfDrawing) = Nothing
                If Not _drawings.TryGetValue(key, drawings) Then
                    If _drawingGrid Is Nothing Then
                        _drawingGrid = CreatePrintDrawingGrid(_part, _layout.DigitAdvance, _layout.RowScale, _layout.QuantizedColumns, _layout.PrintPointsFromPixels)
                    End If
                    Const pointsPerPixel As Double = 0.75
                    Dim left = _layout.ColumnPositions(columns.First)
                    Dim top = _layout.RowPositions(rows.First)
                    Dim viewport As New ChartRectangle(left / pointsPerPixel, top / pointsPerPixel,
                        (_layout.ColumnPositions(columns.AfterLast) - left) / pointsPerPixel,
                        (_layout.RowPositions(rows.AfterLast) - top) / pointsPerPixel)
                    drawings = New List(Of PdfDrawing)
                    _drawings.Add(key, drawings)
                    For Each chart In _owner.RenderOpenXmlCharts(drawingPart, _drawingGrid, _name, PdfChartOptions(_settings), viewport,
                            onUnsupported:=AddressOf _settings.Unsupported,
                            readValue:=Function(sheet, row, column, cell) _owner.ReadPdfChartValue(_settings, sheet, row, column, cell))
                        Dim svg = LoadPdfChart(chart.Image, _name, _settings)
                        If svg IsNot Nothing Then
                            Dim placement = chart.Anchor
                            drawings.Add(New PdfDrawing(chart.Order, svg,
                                Sub(target) DrawPdfChart(target, svg, placement.X * pointsPerPixel, placement.Y * pointsPerPixel, pointsPerPixel)))
                        End If
                    Next
                    ReadPdfPictures(drawingPart, viewport, drawings)
                End If
                For Each drawing In drawings.OrderBy(Function(item) item.Order)
                    drawing.Draw(canvas)
                Next
            End Sub

            Private Sub ReadPdfPictures(drawingPart As DrawingsPart, viewport As ChartRectangle, drawings As List(Of PdfDrawing))
                For Each anchor In ReadWorksheetDrawing(drawingPart).Elements()
                    If anchor.Descendants(DrawingNamespace + "pic").Any() OrElse anchor.Descendants().Any(AddressOf IsChartLink) Then Continue For
                    Dim unsupported = ReadChartAnchor(anchor, _drawingGrid)
                    If unsupported.HasValue AndAlso unsupported.Value.Intersects(viewport) Then
                        _settings.Unsupported($"Sheet '{_name}' contains an unsupported drawing object.")
                    End If
                Next
                For Each picture In ReadWorksheetPictures(drawingPart, _drawingGrid, _name, viewport, AddressOf _settings.Unsupported)
                    ReadPdfPicture(picture, drawings)
                Next
            End Sub

            Private Sub ReadPdfPicture(picture As WorksheetPicture, drawings As List(Of PdfDrawing))
                Dim image = ReadPdfImage(picture.Part, picture.Name)
                If image Is Nothing Then Return
                Dim crop = picture.Crop
                Dim source = SkRect(crop.Left * image.Width, crop.Top * image.Height, (1 - crop.Right) * image.Width, (1 - crop.Bottom) * image.Height)
                Dim placement = picture.Anchor
                Dim destination = SkRect(placement.X * 0.75, placement.Y * 0.75, placement.Right * 0.75, placement.Bottom * 0.75)
                drawings.Add(New PdfDrawing(picture.Order, image,
                    Sub(canvas)
                        canvas.Save()
                        canvas.RotateDegrees(CSng(picture.Rotation), destination.MidX, destination.MidY)
                        canvas.Scale(If(picture.FlipX, -1.0F, 1.0F), If(picture.FlipY, -1.0F, 1.0F), destination.MidX, destination.MidY)
                        canvas.DrawImage(image, source, destination, New SKSamplingOptions(SKFilterMode.Linear))
                        canvas.Restore()
                    End Sub))
            End Sub

            Private Function ReadPdfImage(part As ImagePart, name As String) As SKImage
                Const maximumImageSize As Long = 32L * 1024 * 1024
                Using input = part.GetStream(FileMode.Open, FileAccess.Read), encoded As New MemoryStream()
                    If input.CanSeek AndAlso input.Length > maximumImageSize Then
                        _settings.Unsupported($"Picture '{name}' on sheet '{_name}' exceeds the encoded image limit.")
                        Return Nothing
                    End If
                    Dim buffer(8191) As Byte
                    Dim count = input.Read(buffer, 0, buffer.Length)
                    While count > 0
                        If encoded.Length + count > maximumImageSize Then
                            _settings.Unsupported($"Picture '{name}' on sheet '{_name}' exceeds the encoded image limit.")
                            Return Nothing
                        End If
                        encoded.Write(buffer, 0, count)
                        count = input.Read(buffer, 0, buffer.Length)
                    End While
                    Using data = SKData.CreateCopy(encoded.ToArray()), codec = SKCodec.Create(data)
                        If codec Is Nothing OrElse CLng(codec.Info.Width) * codec.Info.Height > maximumImageSize Then
                            _settings.Unsupported($"Picture '{name}' on sheet '{_name}' is unsupported or exceeds the decoded image limit.")
                            Return Nothing
                        End If
                        Dim image = SKImage.FromEncodedData(data)
                        If image Is Nothing Then
                            _settings.Unsupported($"Skia could not read picture '{name}' on sheet '{_name}'.")
                        End If
                        Return image
                    End Using
                End Using
            End Function

            Private Sub DisposeDrawings()
                For Each drawings In _drawings.Values
                    For Each drawing In drawings
                        drawing.Resource.Dispose()
                    Next
                Next
            End Sub
        End Class

        Private NotInheritable Class PdfDrawing
            Friend ReadOnly Order As Integer
            Friend ReadOnly Resource As IDisposable
            Friend ReadOnly Draw As Action(Of SKCanvas)

            Friend Sub New(order As Integer, resource As IDisposable, draw As Action(Of SKCanvas))
                Me.Order = order
                Me.Resource = resource
                Me.Draw = draw
            End Sub
        End Class

    End Class

End Namespace
