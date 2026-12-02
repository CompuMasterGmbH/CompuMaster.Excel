Option Explicit On
Option Strict On

Imports System.Net
Imports System.Text

Namespace ExcelOps

    Partial Public MustInherit Class ExcelDataOperationsBase
        Private Shared Sub ValidateHtmlGraphicOptions(options As HtmlSheetExportOptions)
            If Not [Enum].IsDefined(GetType(HtmlPictureOutputMode), options.PictureOutputMode) Then
                Throw New ArgumentOutOfRangeException(NameOf(options), options.PictureOutputMode, "Unknown HTML picture output mode.")
            End If
            If Not [Enum].IsDefined(GetType(HtmlChartOutputMode), options.ChartOutputMode) Then
                Throw New ArgumentOutOfRangeException(NameOf(options), options.ChartOutputMode, "Unknown HTML chart output mode.")
            End If
            Dim workbook = TryCast(options, HtmlWorkbookExportOptions)
            If workbook IsNot Nothing AndAlso Not [Enum].IsDefined(GetType(HtmlChartOutputMode), workbook.ChartSheetOutputMode) Then
                Throw New ArgumentOutOfRangeException(NameOf(options), workbook.ChartSheetOutputMode, "Unknown HTML chart sheet output mode.")
            End If
        End Sub

        Private Sub AppendHtmlSheetContent(sheetName As String, output As HtmlExportWriter, options As HtmlSheetExportOptions)
            If SheetType(sheetName) = ExcelSheetTypes.ChartSheet Then
                Dim workbook = TryCast(options, HtmlWorkbookExportOptions)
                Dim mode = If(workbook Is Nothing, options.ChartOutputMode, workbook.ChartSheetOutputMode)
                If mode = HtmlChartOutputMode.Omit Then
                    options.AppendEmptySheetHtml(output)
                Else
                    RenderHtmlChartSheet(sheetName, output, options, mode = HtmlChartOutputMode.Files)
                End If
                Return
            End If
            Dim hasPictures = options.PictureOutputMode = HtmlPictureOutputMode.Embed OrElse options.PictureOutputMode = HtmlPictureOutputMode.Files
            Dim hasCharts = options.ChartOutputMode = HtmlChartOutputMode.Embed OrElse options.ChartOutputMode = HtmlChartOutputMode.Files
            If hasPictures OrElse hasCharts Then
                RenderHtmlWorksheetGraphics(sheetName, output, options)
            Else
                RenderWorksheetHtmlCore(sheetName, output, options)
            End If
        End Sub

        Friend Overridable Sub RenderHtmlChartSheet(sheetName As String, output As HtmlExportWriter,
                                                  options As HtmlSheetExportOptions, separate As Boolean)
            Try
                output.Media.BeginGraphic()
                Dim image = ExportChartSheet(sheetName, options.ChartRendering)
                Dim graphic = output.Media.ReadChart(image)
                AppendHtmlChartSheetImage(output, image, graphic, separate)
            Catch ex As NotSupportedException
                Throw New NotSupportedException($"Unable to export chart sheet '{sheetName}' as HTML in {EngineName}: {ex.Message}", ex)
            End Try
        End Sub

        Friend Shared Sub AppendHtmlChartSheetImage(output As HtmlExportWriter, image As RenderedChart, graphic As HtmlGraphic, separate As Boolean)
            output.AppendLine("<div class=""xlCharts"">")
            output.Append("<img src=""")
            output.AppendMarkup(Sub(builder) builder.Append(output.Media.SourceUrl(output, graphic, "chart", separate)))
            output.Append(""" alt=""").AppendEncoded(image.Name).AppendLine(""">")
            output.AppendLine("</div>")
        End Sub

        Friend Overridable Sub RenderHtmlWorksheetGraphics(worksheetName As String, output As HtmlExportWriter, options As HtmlSheetExportOptions)
            If Not ShouldRenderHtmlWorksheetCharts(worksheetName, options) Then
                RenderWorksheetHtmlCore(worksheetName, output, options)
                Return
            End If
            Dim imageSource As Func(Of RenderedChart, String) =
                Function(chart)
                    output.Media.BeginGraphic()
                    Return output.Media.SourceUrl(output, output.Media.ReadChart(chart), "chart", options.ChartOutputMode = HtmlChartOutputMode.Files)
                End Function
            Try
                output.AppendMarkup(Sub(builder) ExportWorksheetWithChartsToHtml(worksheetName, builder, options, imageSource))
            Catch ex As NotSupportedException
                Throw New NotSupportedException($"Unable to export charts on worksheet '{worksheetName}' as HTML in {EngineName}: {ex.Message}", ex)
            End Try
        End Sub

        ''' <summary>Checks whether the requested worksheet graphics can be included and the chart renderer should run.</summary>
        ''' <param name="worksheetName">The requested worksheet.</param>
        ''' <param name="options">The worksheet HTML options.</param>
        ''' <returns>Whether to use <see cref="ExportWorksheetWithChartsToHtml"/> to include charts.</returns>
        ''' <exception cref="NotSupportedException">The requested worksheet graphics cannot be exported.</exception>
        Protected Overridable Function ShouldRenderHtmlWorksheetCharts(worksheetName As String, options As HtmlSheetExportOptions) As Boolean
            If options.PictureOutputMode = HtmlPictureOutputMode.Embed OrElse options.PictureOutputMode = HtmlPictureOutputMode.Files Then
                Throw New NotSupportedException($"The {EngineName} engine cannot export pictures from worksheet '{worksheetName}' to HTML.")
            End If
            Return options.ChartOutputMode = HtmlChartOutputMode.Embed OrElse options.ChartOutputMode = HtmlChartOutputMode.Files
        End Function

        ''' <summary>Appends the worksheet cells and chart images to an HTML export.</summary>
        ''' <param name="worksheetName">The worksheet name.</param>
        ''' <param name="output">The destination for the worksheet markup.</param>
        ''' <param name="options">The requested HTML and chart rendering options.</param>
        ''' <param name="imageSource">Registers an image and returns its HTML source URL.</param>
        Protected Overridable Sub ExportWorksheetWithChartsToHtml(worksheetName As String, output As StringBuilder,
                                                                  options As HtmlSheetExportOptions, imageSource As Func(Of RenderedChart, String))
            Dim charts = ExportWorksheetCharts(worksheetName, options.ChartRendering)
            ExportSheetToHtmlInternal(worksheetName, output, options)
            AppendChartImages(output, charts, imageSource)
        End Sub

        Private Shared Sub AppendChartImages(output As StringBuilder, charts As IReadOnlyList(Of RenderedChart), imageSource As Func(Of RenderedChart, String))
            If charts.Count = 0 Then Return
            output.AppendLine("<div class=""xlCharts"">")
            For Each chart In charts
                output.Append("<img src=""").Append(WebUtility.HtmlEncode(imageSource(chart))).
                    Append(""" alt=""").Append(WebUtility.HtmlEncode(chart.Name)).AppendLine(""">")
            Next
            output.AppendLine("</div>")
        End Sub

    End Class

End Namespace
