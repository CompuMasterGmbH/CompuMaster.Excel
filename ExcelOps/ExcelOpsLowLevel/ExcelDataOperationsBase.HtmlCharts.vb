Option Explicit On
Option Strict On

Imports System.Globalization
Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Threading.Tasks

Namespace ExcelOps

    Partial Public MustInherit Class ExcelDataOperationsBase
        Private Shared Sub ValidateHtmlChartOptions(options As HtmlSheetExportOptions, chartFiles As HtmlChartFiles)
            Select Case options.ChartOutputMode
                Case HtmlChartOutputMode.EngineDefault, HtmlChartOutputMode.Omit
                    If options.ChartRendering IsNot Nothing Then
                        Throw New ArgumentException("Choose Embed or Files to configure a chart rendering backend or format.", NameOf(options))
                    End If
                Case HtmlChartOutputMode.Files
                    If chartFiles Is Nothing Then Throw New ArgumentException("ChartOutputMode.Files requires an HTML export overload with a file name.", NameOf(options))
                Case HtmlChartOutputMode.Embed
                Case Else
                    Throw New ArgumentOutOfRangeException(NameOf(options), options.ChartOutputMode, "Unknown HTML chart output mode.")
            End Select
        End Sub

        Private Sub AppendHtmlSheetContent(sheetName As String, output As HtmlExportWriter, options As HtmlSheetExportOptions, chartFiles As HtmlChartFiles)
            If options.ChartOutputMode = HtmlChartOutputMode.EngineDefault Then
                RenderWorksheetHtmlCore(sheetName, output, options)
                Return
            End If
            Dim isChartSheet = SheetType(sheetName) = ExcelSheetTypes.ChartSheet
            If options.ChartOutputMode = HtmlChartOutputMode.Omit Then
                If isChartSheet Then
                    options.AppendEmptySheetHtml(output)
                Else
                    RenderWorksheetHtmlCore(sheetName, output, options)
                End If
                Return
            End If

            Dim imageSource As Func(Of RenderedChart, String) =
                Function(chart) If(chartFiles Is Nothing, chart.DataUrl(), chartFiles.Add(chart))
            If isChartSheet Then
                output.AppendMarkup(Sub(builder) AppendChartImages(builder, {ExportChartSheet(sheetName, options.ChartRendering)}, imageSource))
            Else
                RenderHtmlWorksheetWithCharts(sheetName, output, options, imageSource)
            End If
        End Sub

        Friend Overridable Sub RenderHtmlWorksheetWithCharts(worksheetName As String, output As HtmlExportWriter,
                                                            options As HtmlSheetExportOptions, imageSource As Func(Of RenderedChart, String))
            output.AppendMarkup(Sub(builder) ExportWorksheetWithChartsToHtml(worksheetName, builder, options, imageSource))
        End Sub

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

        Private NotInheritable Class HtmlChartFiles
            Private ReadOnly _folderName As String = "charts-" & Guid.NewGuid().ToString("N")
            Private ReadOnly _images As New List(Of (Name As String, Chart As RenderedChart))

            Friend Shared Function ForOptions(options As HtmlSheetExportOptions) As HtmlChartFiles
                Return If(options?.ChartOutputMode = HtmlChartOutputMode.Files, New HtmlChartFiles(), Nothing)
            End Function

            Friend Function Add(chart As RenderedChart) As String
                Dim name = "chart-" & (_images.Count + 1).ToString("D4", CultureInfo.InvariantCulture) & "." & chart.FileExtension
                _images.Add((name, chart))
                Return _folderName & "/" & name
            End Function

            Friend Async Function WriteAsync(fileName As String, html As StringBuilder, useAsync As Boolean) As Task
                Dim path = IO.Path.GetFullPath(fileName)
                Dim destination = IO.Path.GetDirectoryName(path)
                Dim imageDirectory = IO.Path.Combine(destination, _folderName)
                Dim temporaryHtml = IO.Path.Combine(destination, _folderName & ".tmp")
                Dim committed = False
                Try
                    If _images.Count > 0 Then
                        Directory.CreateDirectory(imageDirectory)
                        For Each image In _images
                            Using source = image.Chart.OpenRead(),
                                  target As New FileStream(IO.Path.Combine(imageDirectory, image.Name), FileMode.CreateNew, FileAccess.Write)
                                source.CopyTo(target)
                            End Using
                        Next
                    End If
                    If useAsync Then
                        Await WriteHtmlFileAsync(temporaryHtml, html).ConfigureAwait(False)
                    Else
                        File.WriteAllText(temporaryHtml, html.ToString(), New UTF8Encoding(encoderShouldEmitUTF8Identifier:=True))
                    End If
                    If File.Exists(path) Then
                        File.Replace(temporaryHtml, path, Nothing)
                    Else
                        File.Move(temporaryHtml, path)
                    End If
                    committed = True
                Finally
                    If Not committed Then
                        File.Delete(temporaryHtml)
                        If Directory.Exists(imageDirectory) Then
                            For Each image In _images
                                File.Delete(IO.Path.Combine(imageDirectory, image.Name))
                            Next
                            Directory.Delete(imageDirectory)
                        End If
                    End If
                End Try
            End Function
        End Class
    End Class

End Namespace
