Imports System.Globalization
Imports System.IO
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports SkiaSharp

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <inheritdoc/>
        Public Overrides Sub ExportSheetToPdf(sheetName As String, filePath As String, Optional fromPageIndex As Integer? = Nothing,
                                              Optional toPageIndex As Integer? = Nothing, Optional ignorePrintAreas As Boolean = False)
            WritePdfFile(filePath, Sub(output) ExportSheetToPdfStream(sheetName, output, FilePdfOptions(fromPageIndex, toPageIndex, ignorePrintAreas)))
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub ExportWorkbookToPdf(filePath As String, Optional fromPageIndex As Integer? = Nothing,
                                                 Optional toPageIndex As Integer? = Nothing, Optional ignorePrintAreas As Boolean = False)
            WritePdfFile(filePath, Sub(output) ExportWorkbookToPdfStream(output, FilePdfOptions(fromPageIndex, toPageIndex, ignorePrintAreas)))
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub ExportSheetsToPdf(sheetNames As IEnumerable(Of String), filePath As String, Optional options As ExcelPdfExportOptions = Nothing)
            WritePdfFile(filePath, Sub(output) ExportSheetsToPdfStream(sheetNames, output, options))
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub ExportWorkbookToPdfStream(output As Stream, Optional options As ExcelPdfExportOptions = Nothing)
            Using LockWorkbookOperation()
                Dim names = WorkbookSheets().Where(Function(sheet) If(sheet.State?.Value, SheetStateValues.Visible) = SheetStateValues.Visible).
                    Select(Function(sheet) sheet.Name.Value).ToArray()
                ExportPdf(names, output, New PdfExportSettings(options))
            End Using
        End Sub

        ''' <inheritdoc/>
        Public Overrides Sub ExportSheetsToPdfStream(sheetNames As IEnumerable(Of String), output As Stream, Optional options As ExcelPdfExportOptions = Nothing)
            If sheetNames Is Nothing Then Throw New ArgumentNullException(NameOf(sheetNames))
            Dim names = sheetNames.ToArray()
            Using LockWorkbookOperation()
                ExportPdf(names, output, New PdfExportSettings(options))
            End Using
        End Sub

        Private Shared Function FilePdfOptions(fromPage As Integer?, toPage As Integer?, ignorePrintAreas As Boolean) As ExcelPdfExportOptions
            Return New ExcelPdfExportOptions With {.FromPageIndex = fromPage, .ToPageIndex = toPage, .IgnorePrintAreas = ignorePrintAreas}
        End Function

        Private Shared Sub WritePdfFile(filePath As String, write As Action(Of Stream))
            If String.IsNullOrWhiteSpace(filePath) Then Throw New ArgumentException("A PDF destination path is required.", NameOf(filePath))
            Dim destination = Path.GetFullPath(filePath)
            Dim temporary = Path.Combine(Path.GetDirectoryName(destination), Path.GetRandomFileName())
            Using stream = New FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None)
                Try
                    write(stream)
                    stream.Close()
                    If File.Exists(destination) Then
                        File.Replace(temporary, destination, Nothing)
                    Else
                        File.Move(temporary, destination)
                    End If
                Finally
                    stream.Close()
                    If File.Exists(temporary) Then File.Delete(temporary)
                End Try
            End Using
        End Sub

        Private Sub ExportPdf(names As String(), output As Stream, settings As PdfExportSettings)
            If output Is Nothing Then Throw New ArgumentNullException(NameOf(output))
            If Not output.CanWrite Then Throw New ArgumentException("The PDF destination must be writable.", NameOf(output))
            If names.Length = 0 Then Throw New ArgumentException("Select at least one sheet to export.", NameOf(names))
            Dim pages As New List(Of PlannedPdfPage)
            Dim sheets As New Dictionary(Of String, PdfWorksheet)(StringComparer.OrdinalIgnoreCase)
            Try
                For Each requestedName In names
                    Dim sheet = FindSheet(requestedName)
                    Dim name = sheet.Name.Value
                    Dim part = WorkbookPart.GetPartById(sheet.Id.Value)
                    If TypeOf part Is WorksheetPart Then
                        Dim worksheet As PdfWorksheet = Nothing
                        If Not sheets.TryGetValue(name, worksheet) Then
                            worksheet = New PdfWorksheet(Me, DirectCast(part, WorksheetPart), name, PlanWorksheetPrinting(name, settings.IgnorePrintAreas, AddressOf settings.Report), settings)
                            sheets.Add(name, worksheet)
                        End If
                        pages.AddRange(worksheet.Pages())
                    ElseIf TypeOf part Is ChartsheetPart Then
                        pages.Add(PlanPdfChartSheet(DirectCast(part, ChartsheetPart), name, settings))
                    Else
                        settings.Unsupported($"Sheet '{name}' is not a worksheet or chart sheet.")
                    End If
                    If pages.Count > OpenXmlPrintPagination.MaximumPageCount Then Throw New NotSupportedException("The PDF page count exceeds the Open XML export limit.")
                Next
                If pages.Count = 0 Then Throw New InvalidOperationException("The selected sheets have no printable pages.")
                Dim last = Math.Min(settings.LastPage, pages.Count - 1)
                If settings.FirstPage > last Then Throw New ArgumentOutOfRangeException(NameOf(ExcelPdfExportOptions.FromPageIndex), "The first page is outside the selected output.")
                ' Render before publishing so a fidelity error does not leave a partial PDF in the caller's stream.
                Using buffer As New MemoryStream(), document = SKDocument.CreatePdf(buffer)
                    If document Is Nothing Then Throw New InvalidOperationException("Skia could not create the PDF document.")
                    For index = settings.FirstPage To last
                        Dim page = pages(index)
                        Dim canvas = document.BeginPage(CSng(page.Width), CSng(page.Height))
                        page.Draw(canvas, index, pages.Count)
                        document.EndPage()
                    Next
                    document.Close()
                    buffer.Position = 0
                    buffer.CopyTo(output)
                End Using
            Finally
                For Each worksheet In sheets.Values
                    worksheet.Dispose()
                Next
            End Try
        End Sub

        Private NotInheritable Class PlannedPdfPage
            Friend ReadOnly Width As Double
            Friend ReadOnly Height As Double
            Friend ReadOnly Draw As Action(Of SKCanvas, Integer, Integer)

            Friend Sub New(width As Double, height As Double, draw As Action(Of SKCanvas, Integer, Integer))
                Me.Width = width
                Me.Height = height
                Me.Draw = draw
            End Sub
        End Class

        Private NotInheritable Class PdfExportSettings
            Friend ReadOnly FirstPage As Integer
            Friend ReadOnly LastPage As Integer
            Friend ReadOnly IgnorePrintAreas As Boolean
            Friend ReadOnly CalculationMode As FormulaCalculationMode
            Friend ReadOnly Culture As CultureInfo
            Friend ReadOnly Timestamp As DateTime = DateTime.Now
            Private ReadOnly _receiver As Action(Of String)
            Private ReadOnly _reported As New HashSet(Of String)(StringComparer.Ordinal)

            Friend Sub New(options As ExcelPdfExportOptions)
                options = If(options, New ExcelPdfExportOptions())
                FirstPage = If(options.FromPageIndex, 0)
                LastPage = If(options.ToPageIndex, Integer.MaxValue)
                If FirstPage < 0 Then Throw New ArgumentOutOfRangeException(NameOf(options.FromPageIndex))
                If LastPage < FirstPage Then Throw New ArgumentOutOfRangeException(NameOf(options.ToPageIndex))
                CalculationMode = options.FormulaCalculationMode
                If CalculationMode <> FormulaCalculationMode.UseCachedValueOnly AndAlso CalculationMode <> FormulaCalculationMode.CalculateIfMissing Then
                    Throw New ArgumentOutOfRangeException(NameOf(options.FormulaCalculationMode))
                End If
                IgnorePrintAreas = options.IgnorePrintAreas
                Culture = CultureInfo.ReadOnly(DirectCast(If(options.Culture, CultureInfo.CurrentCulture).Clone(), CultureInfo))
                _receiver = options.ReportDiagnostic
            End Sub

            Friend Sub Report(message As String)
                If _receiver IsNot Nothing AndAlso _reported.Add(message) Then _receiver(message)
            End Sub

            Friend Sub Unsupported(message As String, Optional cause As Exception = Nothing)
                If _receiver Is Nothing Then Throw New NotSupportedException(message, cause)
                Report(message)
            End Sub

            Friend Sub CalculationFailure(cause As Exception)
                If _receiver Is Nothing Then System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(cause).Throw()
                Report(cause.Message)
            End Sub

            Friend Sub Missing(cause As MissingCalculatedCellValueException)
                If _receiver Is Nothing Then Throw cause
                Report(cause.Message)
            End Sub
        End Class

    End Class

End Namespace
