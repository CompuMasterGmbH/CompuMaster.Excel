Imports System.Drawing
Imports System.Runtime.InteropServices

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <inheritdoc/>
        ''' <remarks>Requires Windows and a PNG encoder configured through <see cref="ExcelDataOperationsOptions.LegacyChartRasterEncoder"/>.
        ''' The caller owns the returned image and can use it after closing the workbook.</remarks>
        Public Overrides Function ExportChartSheetImage(chartSheetName As String) As Image
            If Not RuntimeInformation.IsOSPlatform(OSPlatform.Windows) Then
                Throw New PlatformNotSupportedException("Chart sheet image export requires Windows. Use ExportChartSheet for encoded chart images.")
            End If
            Return DecodeLegacyChartImage(ExportChartSheet(chartSheetName, CreateLegacyChartExportOptions()))
        End Function

        ''' <inheritdoc/>
        ''' <remarks>Requires Windows. For renderable charts, configure a PNG encoder through <see cref="ExcelDataOperationsOptions.LegacyChartRasterEncoder"/>.
        ''' Returns an empty array when the worksheet has no renderable charts. The caller owns each returned image and can use it after closing the workbook.</remarks>
        Public Overrides Function ExportChartImage(workSheetName As String) As Image()
            If Not RuntimeInformation.IsOSPlatform(OSPlatform.Windows) Then
                Throw New PlatformNotSupportedException("Worksheet chart image export requires Windows. Use ExportWorksheetCharts for encoded chart images.")
            End If
            Dim charts As RenderedChart()
            Using LockWorkbookOperation()
                Dim sheet = GetWorksheetPart(workSheetName)
                charts = RenderOpenXmlCharts(sheet.DrawingsPart, New ChartGrid(sheet), workSheetName, CreateLegacyChartExportOptions(),
                                             validateOnFirstChart:=True).Select(Function(item) item.Image).ToArray()
            End Using

            Dim images As New List(Of Image)(charts.Length)
            Try
                For Each chart In charts
                    images.Add(DecodeLegacyChartImage(chart))
                Next
                Return images.ToArray()
            Catch
                For Each image In images
                    DirectCast(image, IDisposable).Dispose()
                Next
                Throw
            End Try
        End Function

        Private Function CreateLegacyChartExportOptions() As ChartExportOptions
            Return New ChartExportOptions With {.Format = "png", .RasterEncoder = LoadOptions.LegacyChartRasterEncoder}
        End Function

        Private Shared Function DecodeLegacyChartImage(chart As RenderedChart) As Image
            If Not RuntimeInformation.IsOSPlatform(OSPlatform.Windows) Then Throw New PlatformNotSupportedException()
            Using stream = chart.OpenRead()
                Using decoded = Image.FromStream(stream, useEmbeddedColorManagement:=False, validateImageData:=True)
                    Return New Bitmap(decoded)
                End Using
            End Using
        End Function

    End Class

End Namespace
