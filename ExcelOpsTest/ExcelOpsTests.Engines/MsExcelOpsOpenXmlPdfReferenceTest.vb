Imports System.Globalization
Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports NUnit.Framework
Imports SkiaSharp
Imports UglyToad.PdfPig
Imports UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor
Imports NativeExcel = Microsoft.Office.Interop.Excel

Namespace ExcelOpsTests.Engines

    Partial Public Class MsExcelOpsTest

        <Test>
        Public Sub OpenXmlPdfExport_AlignsWithExcelForTheMixedPrintFixture()
            Dim directoryPath = Environment.GetEnvironmentVariable("COMPUMASTER_EXCEL_PDF_REFERENCE_PATH")
            Dim retain = Not String.IsNullOrEmpty(directoryPath)
            If retain Then
                directoryPath = Path.GetFullPath(directoryPath)
                Directory.CreateDirectory(directoryPath)
            Else
                directoryPath = CreateChartTestDirectory()
            End If
            Dim source = Path.Combine(directoryPath, "mixed-print-layout.xlsx")
            Dim picture = Path.Combine(directoryPath, "synthetic-swatches.png")
            Dim excelPdf = Path.Combine(directoryPath, "excel-reference.pdf")
            Dim openXmlPdf = Path.Combine(directoryPath, "openxml-result.pdf")
            Dim workbook As MsExcelDataOperations = Nothing
            Try
                workbook = CreateChartWorkbook()
                Dim sheet = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                TestContext.Progress.WriteLine($"Microsoft Excel {sheet.Application.Version}, build {sheet.Application.Build}.")
                Dim normal = workbook.Workbook.Styles.Item("Normal")
                normal.Font.Name = "Arial"
                normal.Font.Size = 11
                Dim culture = DirectCast(CultureInfo.GetCultureInfo("en-US").Clone(), CultureInfo)
                culture.NumberFormat.NumberDecimalSeparator = CStr(sheet.Application.International(NativeExcel.XlApplicationInternational.xlDecimalSeparator))
                Dim body = sheet.Range("A1:F36")
                body.Font.Name = "Arial"
                body.Font.Size = 11
                body.RowHeight = 18
                body.ColumnWidth = 12
                sheet.Range("A:A").ColumnWidth = 20
                sheet.Range("A1:C1").Merge()
                sheet.Range("A1").Value2 = "PrintTitle"
                sheet.Range("A1").Font.Bold = True
                sheet.Range("A1:C1").Interior.Color = &HE8DDD1
                sheet.Range("A3").Value2 = "PageOneMarker"
                sheet.Range("A21").Value2 = "PageTwoMarker"
                sheet.Range("A22").Value2 = "HiddenMarker"
                sheet.Range("A22").EntireRow.Hidden = True
                sheet.Range("A4").Value2 = "Period"
                sheet.Range("B4").Value2 = "Amount"
                sheet.Range("A5").Value2 = 46000
                sheet.Range("A5").NumberFormat = "yyyy-mm-dd"
                sheet.Range("A7").Value2 = "Wrapped description"
                sheet.Range("A7").WrapText = True
                sheet.Range("A7").RowHeight = 32
                sheet.Range("B5").Value2 = 0.125
                sheet.Range("B5").NumberFormat = "0.0%"
                sheet.Range("B6").Value2 = 0.5
                sheet.Range("B7").Value2 = 1.0
                sheet.Range("A4:B7").Borders.LineStyle = NativeExcel.XlLineStyle.xlContinuous
                Dim scale = DirectCast(sheet.Range("B5:B7").FormatConditions.AddColorScale(2), NativeExcel.ColorScale)
                scale.ColorScaleCriteria(1).FormatColor.Color = &HCCD3FF
                scale.ColorScaleCriteria(2).FormatColor.Color = &HBBE7C8
                Dim bar = DirectCast(sheet.Range("C3:C5").FormatConditions.AddDatabar(), NativeExcel.Databar)
                CallByName(bar.BarColor, "Color", CallType.Let, &HC57731)

                WriteSyntheticPdfPicture(picture)
                Dim pictureAnchor = sheet.Range("D4")
                Dim shape = CallByName(sheet.Shapes, "AddPicture", CallType.Method, picture, 0, -1,
                                       CSng(pictureAnchor.Left), CSng(pictureAnchor.Top), 90.0F, 54.0F)
                CallByName(CallByName(shape, "PictureFormat", CallType.Get), "CropLeft", CallType.Let, 8.0F)
                AddPdfReferenceChart(sheet, "C10", "FirstChart", NativeExcel.XlChartType.xlColumnClustered)
                AddPdfReferenceChart(sheet, "C20", "BoundaryChart", NativeExcel.XlChartType.xlLineMarkers)
                Dim chartSheet = AddReferenceChartSheet(workbook.Workbook, sheet)
                ConfigureReferenceChart(chartSheet, NativeExcel.XlChartType.xlColumnClustered)
                chartSheet.ChartTitle.Text = "StandaloneChart"
                UsePdfReferenceChartFonts(chartSheet)

                Dim setup = sheet.PageSetup
                setup.PaperSize = NativeExcel.XlPaperSize.xlPaperA4
                setup.Orientation = NativeExcel.XlPageOrientation.xlPortrait
                setup.Zoom = 100
                setup.LeftMargin = 36
                setup.RightMargin = 36
                setup.TopMargin = 54
                setup.BottomMargin = 54
                setup.CenterHeader = "&""Arial,Regular""&11ReferenceHeader"
                setup.RightFooter = "&""Arial,Regular""&11Page &P of &N"
                setup.PrintTitleRows = "$1:$2"
                setup.PrintArea = "$A$3:$F$36"
                sheet.HPageBreaks.Add(sheet.Range("A21"))
                workbook.SaveAs(source, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                sheet.Activate()
                sheet.Range("A1").Select()
                workbook.ExportSheetToPdf(ChartDataSheet, excelPdf)
                workbook.Close()

                Dim messages As New List(Of String)
                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
                Using openXml As New OpenXmlExcelDataOperations(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    Using output = File.Create(openXmlPdf)
                        openXml.ExportSheetToPdfStream(ChartDataSheet, output, New ExcelPdfExportOptions With {
                            .Culture = culture, .ReportDiagnostic = AddressOf messages.Add})
                    End Using
                    Using output As New MemoryStream()
                        openXml.ExportSheetToPdfStream(ChartViewSheet, output)
                        Using pdf = PdfDocument.Open(output.ToArray())
                            Assert.That(pdf.NumberOfPages, [Is].EqualTo(1))
                            Assert.That(ContentOrderTextExtractor.GetText(pdf.GetPage(1)), Does.Contain("StandaloneChart"))
                        End Using
                    End Using
                End Using
                For Each message In messages
                    TestContext.Progress.WriteLine(message)
                Next
                Using expected = PdfDocument.Open(excelPdf), actual = PdfDocument.Open(openXmlPdf)
                    Assert.That(expected.NumberOfPages, [Is].EqualTo(2))
                    Assert.That(actual.NumberOfPages, [Is].EqualTo(expected.NumberOfPages))
                    For number = 1 To expected.NumberOfPages
                        Dim baseline = expected.GetPage(number)
                        Dim rendered = actual.GetPage(number)
                        Assert.That(rendered.Width, [Is].EqualTo(baseline.Width).Within(1))
                        Assert.That(rendered.Height, [Is].EqualTo(baseline.Height).Within(1))
                        Dim pageMarker = If(number = 1, "PageOneMarker", "PageTwoMarker")
                        For Each token In {"PrintTitle", "ReferenceHeader", pageMarker}
                            Dim referenceWord = baseline.GetWords().Single(Function(word) word.Text = token)
                            Dim actualWord = rendered.GetWords().Single(Function(word) word.Text = token)
                            Dim dx = Math.Abs(actualWord.BoundingBox.Left - referenceWord.BoundingBox.Left)
                            Dim dy = Math.Abs(actualWord.BoundingBox.Bottom - referenceWord.BoundingBox.Bottom)
                            TestContext.Progress.WriteLine($"Page {number} {token}: delta x={dx:F2} pt, y={dy:F2} pt.")
                            Assert.That(dx, [Is].LessThanOrEqualTo(3), token)
                            Assert.That(dy, [Is].LessThanOrEqualTo(4), token)
                        Next
                        Dim text = ContentOrderTextExtractor.GetText(rendered)
                        Assert.That(text, Does.Not.Contain("HiddenMarker").And.Not.Contain(If(number = 1, "PageTwoMarker", "PageOneMarker")))
                        If number = 1 Then
                            Assert.That(text, Does.Contain("FirstChart").And.Contain("12" & culture.NumberFormat.NumberDecimalSeparator & "5%"))
                            Dim referenceImage = baseline.GetImages().Single().Bounds
                            Dim renderedImage = rendered.GetImages().Single().Bounds
                            Assert.That(renderedImage.Left, [Is].EqualTo(referenceImage.Left).Within(1.5), "cropped picture left")
                            Assert.That(renderedImage.Width, [Is].EqualTo(referenceImage.Width).Within(1), "cropped picture width")
                            Assert.That(rendered.Height - renderedImage.Top,
                                        [Is].EqualTo(baseline.Height - referenceImage.Top).Within(3), "cropped picture top")
                            Assert.That(renderedImage.Height, [Is].EqualTo(referenceImage.Height).Within(3), "cropped picture height")
                        End If
                    Next
                End Using
            Finally
                If workbook IsNot Nothing AndAlso Not workbook.IsClosed Then workbook.Close()
                If Not retain Then Directory.Delete(directoryPath, True)
            End Try
        End Sub

        Private Shared Sub AddPdfReferenceChart(sheet As NativeExcel.Worksheet, address As String, title As String, type As NativeExcel.XlChartType)
            Dim anchor = sheet.Range(address)
            Dim chartObject = DirectCast(sheet.ChartObjects(), NativeExcel.ChartObjects).Add(CDbl(anchor.Left), CDbl(anchor.Top), 180, 122)
            chartObject.Placement = NativeExcel.XlPlacement.xlMoveAndSize
            ConfigureReferenceChart(chartObject.Chart, type)
            chartObject.Chart.ChartTitle.Text = title
            UsePdfReferenceChartFonts(chartObject.Chart)
        End Sub

        Private Shared Sub UsePdfReferenceChartFonts(chart As NativeExcel.Chart)
            chart.ChartArea.Font.Name = "Arial"
            chart.ChartTitle.Font.Name = "Arial"
            If chart.HasLegend Then chart.Legend.Font.Name = "Arial"
            DirectCast(chart.Axes(NativeExcel.XlAxisType.xlCategory), NativeExcel.Axis).TickLabels.Font.Name = "Arial"
            DirectCast(chart.Axes(NativeExcel.XlAxisType.xlValue), NativeExcel.Axis).TickLabels.Font.Name = "Arial"
        End Sub

        Private Shared Sub WriteSyntheticPdfPicture(path As String)
            Using picture = SKSurface.Create(New SKImageInfo(90, 54)), paint As New SKPaint()
                picture.Canvas.Clear(New SKColor(52, 124, 191))
                paint.Color = New SKColor(247, 185, 73)
                picture.Canvas.DrawRect(45, 0, 45, 54, paint)
                Using image = picture.Snapshot(), encoded = image.Encode(SKEncodedImageFormat.Png, 100), output = File.Create(path)
                    encoded.SaveTo(output)
                End Using
            End Using
        End Sub

    End Class

End Namespace
