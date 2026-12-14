Imports System.Globalization
Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework
Imports UglyToad.PdfPig
Imports ChartXml = DocumentFormat.OpenXml.Drawing.Charts
Imports NativeExcel = Microsoft.Office.Interop.Excel

Namespace ExcelOpsTests.Engines

    Partial Public Class MsExcelOpsTest

        <Test>
        Public Sub OpenXmlPdfExport_MatchesExcelForEmbeddedPrintHeaderAndFooterPictures()
            CompareSavedWorksheetPdfs("header-footer-pictures", ChartDataSheet,
                Sub(pathToWorkbook, directory)
                    Dim excel = CreateChartWorkbook()
                    Try
                        Dim sheet = DirectCast(excel.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                        excel.Workbook.Styles.Item("Normal").Font.Name = "Arial"
                        sheet.Range("A1:G77").ClearContents()
                        sheet.Range("A1:G24").RowHeight = 16
                        sheet.Range("A1").Value2 = "FirstMarker"
                        sheet.Range("A13").Value2 = "SecondMarker"
                        Dim setup = sheet.PageSetup
                        setup.PaperSize = NativeExcel.XlPaperSize.xlPaperA4
                        setup.Zoom = 100
                        setup.PrintArea = "$A$1:$G$24"
                        setup.TopMargin = 82
                        setup.BottomMargin = 82
                        setup.HeaderMargin = 24
                        setup.FooterMargin = 22
                        Dim picture = Path.Combine(directory, "synthetic-header-footer.png")
                        WriteSyntheticPdfPicture(picture)
                        setup.LeftHeader = "PictureHeader"
                        setup.CenterHeaderPicture.Filename = picture
                        CallByName(setup.CenterHeaderPicture, "LockAspectRatio", CallType.Let, 0)
                        setup.CenterHeaderPicture.Width = 72
                        setup.CenterHeaderPicture.Height = 36
                        setup.CenterHeader = "&G"
                        setup.LeftFooter = "Page &P of &N"
                        setup.RightFooterPicture.Filename = picture
                        CallByName(setup.RightFooterPicture, "LockAspectRatio", CallType.Let, 0)
                        setup.RightFooterPicture.Width = 48
                        setup.RightFooterPicture.Height = 24
                        setup.RightFooter = "&G"
                        sheet.HPageBreaks.Add(sheet.Range("A13"))
                        excel.SaveAs(pathToWorkbook, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                    Finally
                        excel.Close()
                    End Try
                End Sub,
                Sub(expected, actual, diagnostics)
                    Assert.That(expected.NumberOfPages, [Is].EqualTo(2))
                    Assert.That(actual.NumberOfPages, [Is].EqualTo(expected.NumberOfPages))
                    Assert.That(diagnostics, [Is].Empty)
                    For pageNumber = 1 To expected.NumberOfPages
                        Dim nativePage = expected.GetPage(pageNumber)
                        Dim openXmlPage = actual.GetPage(pageNumber)
                        Dim referenceImages = nativePage.GetImages().OrderByDescending(Function(image) image.Bounds.Top).ToArray()
                        Dim renderedImages = openXmlPage.GetImages().OrderByDescending(Function(image) image.Bounds.Top).ToArray()
                        Assert.That(referenceImages, Has.Length.EqualTo(2))
                        Assert.That(renderedImages, Has.Length.EqualTo(2))
                        For index = 0 To referenceImages.Length - 1
                            Dim reference = referenceImages(index).Bounds
                            Dim rendered = renderedImages(index).Bounds
                            Assert.That(rendered.Left, [Is].EqualTo(reference.Left).Within(1.5), "picture left")
                            Assert.That(openXmlPage.Height - rendered.Top, [Is].EqualTo(nativePage.Height - reference.Top).Within(2), "picture top")
                            Assert.That(rendered.Width, [Is].EqualTo(reference.Width).Within(2), "picture width")
                            Assert.That(rendered.Height, [Is].EqualTo(reference.Height).Within(2), "picture height")
                        Next
                        For Each page In {nativePage, openXmlPage}
                            Dim words = page.GetWords().Select(Function(word) word.Text).ToArray()
                            Assert.That(words, Does.Contain("PictureHeader").And.Contain("Page").And.Contain("of").And.Contain(pageNumber.ToString(CultureInfo.InvariantCulture)))
                        Next
                    Next
                End Sub)
        End Sub

        <TestCase("Layout10", 3)>
        <TestCase("Layout11", 6)>
        Public Sub OpenXmlPdfExport_MatchesExcelAtTheArialPrintableWidthBoundary(sheetName As String, pages As Integer)
            CompareSavedWorksheetPdfs("arial-width-boundary-" & sheetName, sheetName,
                Sub(pathToWorkbook, directory)
                    File.Copy(TestEnvironment.FullPathOfExistingTestFile("test_data", "OpenXmlPdfArialPageBoundary.xlsx"), pathToWorkbook, True)
                End Sub,
                Sub(expected, actual, diagnostics)
                    Assert.That(expected.NumberOfPages, [Is].EqualTo(pages))
                    Assert.That(actual.NumberOfPages, [Is].EqualTo(expected.NumberOfPages), String.Join(Environment.NewLine, diagnostics))
                    If pages = 3 Then Assert.That(diagnostics.Any(Function(message) message.Contains("printable width")), [Is].True)
                    For pageNumber = 1 To expected.NumberOfPages
                        Dim nativeWords = expected.GetPage(pageNumber).GetWords().Select(Function(word) word.Text).ToArray()
                        Dim openXmlWords = actual.GetPage(pageNumber).GetWords().Select(Function(word) word.Text).ToArray()
                        Assert.That(openXmlWords.Contains("LEFT"), [Is].EqualTo(nativeWords.Contains("LEFT")), $"page {pageNumber}, column A")
                        Assert.That(openXmlWords.Any(Function(word) word.StartsWith("RIGH", StringComparison.Ordinal)),
                                    [Is].EqualTo(nativeWords.Any(Function(word) word.StartsWith("RIGH", StringComparison.Ordinal))),
                                    $"page {pageNumber}, column G")
                    Next
                End Sub)
        End Sub

        <TestCaseSource(GetType(OpenXmlPdfExportTest), NameOf(OpenXmlPdfExportTest.PrinterWidthCases))>
        Public Sub OpenXmlPdfExport_MatchesExcelAtThePrinterGridBoundary(fontSize As Integer, zoom As Integer, printableWidth As Double, pages As Integer)
            Dim caseName = FormattableString.Invariant($"printer-grid-{fontSize}-{zoom}-{printableWidth}")
            CompareSavedWorksheetPdfs(caseName, "Width",
                Sub(pathToWorkbook, directory)
                    Using output = File.Create(pathToWorkbook)
                        OpenXmlPdfExportTest.WritePrinterWidthWorkbook(output, fontSize, zoom, printableWidth)
                    End Using
                End Sub,
                Sub(expected, actual, diagnostics)
                    Assert.That(expected.NumberOfPages, [Is].EqualTo(pages))
                    Assert.That(actual.NumberOfPages, [Is].EqualTo(pages), String.Join(Environment.NewLine, diagnostics))
                    For pageNumber = 1 To pages
                        Dim nativeWords = expected.GetPage(pageNumber).GetWords().Select(Function(word) word.Text)
                        Dim openXmlWords = actual.GetPage(pageNumber).GetWords().Select(Function(word) word.Text)
                        Assert.That(openXmlWords, [Is].EquivalentTo(nativeWords), $"page {pageNumber}")
                    Next
                End Sub)
        End Sub

        <Test>
        Public Sub OpenXmlPdfExport_MatchesExcelWithAnExplicitArialNormalFont()
            CompareSavedWorksheetPdfs("explicit-arial-width-boundary", ChartDataSheet,
                Sub(pathToWorkbook, directory)
                    Dim excel = CreateChartWorkbook()
                    Try
                        Dim normal = excel.Workbook.Styles.Item("Normal").Font
                        normal.Name = "Arial"
                        normal.Size = 11
                        Dim sheet = DirectCast(excel.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                        Dim range = sheet.Range("A1:G77")
                        range.ClearContents()
                        range.ColumnWidth = 10
                        range.RowHeight = 16
                        For Each row In {"1", "55", "57", "77"}
                            sheet.Range("A" & row).Value2 = "Left" & row
                            sheet.Range("G" & row).Value2 = "Right" & row
                        Next
                        Dim setup = sheet.PageSetup
                        setup.PaperSize = NativeExcel.XlPaperSize.xlPaperA4
                        setup.Orientation = NativeExcel.XlPageOrientation.xlPortrait
                        setup.Zoom = 100
                        setup.PrintArea = "$A$1:$G$77"
                        setup.LeftMargin = 70.866
                        setup.RightMargin = 70.866
                        setup.TopMargin = 104.88
                        setup.BottomMargin = 76.535
                        sheet.HPageBreaks.Add(sheet.Range("A57"))
                        excel.SaveAs(pathToWorkbook, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                    Finally
                        excel.Close()
                    End Try
                End Sub,
                Sub(expected, actual, diagnostics)
                    Assert.That(expected.NumberOfPages, [Is].EqualTo(6))
                    Assert.That(actual.NumberOfPages, [Is].EqualTo(expected.NumberOfPages))
                    Assert.That(diagnostics.Any(Function(message) message.Contains("horizontal bands")), [Is].True)
                    For pageNumber = 1 To expected.NumberOfPages
                        Dim nativeWords = expected.GetPage(pageNumber).GetWords().Select(Function(word) word.Text)
                        Dim openXmlWords = actual.GetPage(pageNumber).GetWords().Select(Function(word) word.Text)
                        Assert.That(openXmlWords, [Is].EquivalentTo(nativeWords), $"page {pageNumber}")
                    Next
                End Sub)
        End Sub

        <TestCase(False)>
        <TestCase(True)>
        Public Sub OpenXmlPdfExport_MatchesExcelValueAxisMajorUnits(explicitMajorUnit As Boolean)
            CompareSavedWorksheetPdfs(If(explicitMajorUnit, "explicit-value-axis", "automatic-value-axis"), "PrintParity",
                Sub(pathToWorkbook, directory)
                    File.Copy(TestEnvironment.FullPathOfExistingTestFile("test_data", "OpenXmlPdfAutomaticValueAxis.xlsx"), pathToWorkbook, True)
                    Using document = SpreadsheetDocument.Open(pathToWorkbook, True)
                        Dim sheet = document.WorkbookPart.WorksheetParts.Single()
                        sheet.Worksheet.GetFirstChild(Of HeaderFooter)().Remove()
                        If explicitMajorUnit Then
                            Dim axis = sheet.DrawingsPart.ChartParts.Single().ChartSpace.Descendants(Of ChartXml.ValueAxis)().Single()
                            axis.AddChild(New ChartXml.MajorUnit With {.Val = 20})
                        End If
                    End Using
                End Sub,
                Sub(expected, actual, diagnostics)
                    Assert.That(diagnostics, [Is].Empty)
                    Assert.That(actual.NumberOfPages, [Is].EqualTo(expected.NumberOfPages))
                    Dim expectedLabels = If(explicitMajorUnit, {0, 20, 40}, {0, 10, 20, 30, 40})
                    Assert.That(OpenXmlPdfExportTest.ReadPdfNumericLabels(expected.GetPage(1)), [Is].EqualTo(expectedLabels))
                    Assert.That(OpenXmlPdfExportTest.ReadPdfNumericLabels(actual.GetPage(1)), [Is].EqualTo(expectedLabels))
                End Sub)
        End Sub

        Private Sub CompareSavedWorksheetPdfs(caseName As String, sheetName As String, prepare As Action(Of String, String),
                                              compare As Action(Of PdfDocument, PdfDocument, IReadOnlyList(Of String)))
            Dim retainAt = Environment.GetEnvironmentVariable("COMPUMASTER_EXCEL_PDF_REFERENCE_PATH")
            Dim retain = Not String.IsNullOrEmpty(retainAt)
            Dim directory = If(retain, System.IO.Directory.CreateDirectory(Path.Combine(retainAt, caseName)).FullName, CreateChartTestDirectory())
            Dim pathToWorkbook = Path.Combine(directory, "fixture.xlsx")
            Dim referencePath = Path.Combine(directory, "excel.pdf")
            Dim actualPath = Path.Combine(directory, "openxml.pdf")
            Dim excel As MsExcelDataOperations = Nothing
            Try
                prepare(pathToWorkbook, directory)
                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
                excel = CreateInstance(pathToWorkbook, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                excel.ExportSheetToPdf(sheetName, referencePath)
                excel.Close()
                Dim diagnostics As New List(Of String)
                Using openXml As New OpenXmlExcelDataOperations(pathToWorkbook, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options),
                      output = File.Create(actualPath)
                    openXml.ExportSheetToPdfStream(sheetName, output, New ExcelPdfExportOptions With {
                        .Culture = CultureInfo.InvariantCulture, .ReportDiagnostic = AddressOf diagnostics.Add})
                End Using
                Using expected = PdfDocument.Open(referencePath), actual = PdfDocument.Open(actualPath)
                    compare(expected, actual, diagnostics)
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                If Not retain Then System.IO.Directory.Delete(directory, True)
            End Try
        End Sub

    End Class

End Namespace
