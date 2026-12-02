Imports System.Globalization
Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports NUnit.Framework
Imports UglyToad.PdfPig
Imports NativeExcel = Microsoft.Office.Interop.Excel

Namespace ExcelOpsTests.Engines

    Partial Public Class MsExcelOpsTest

        <TestCase(75, False, False)>
        <TestCase(125, True, True)>
        Public Sub OpenXmlPdfExport_ComparesFixedZoomAndPictureGeometryWithExcel(zoom As Integer, landscape As Boolean, center As Boolean)
            Dim directoryPath = CreateChartTestDirectory()
            Dim source = Path.Combine(directoryPath, "picture-print.xlsx")
            Dim pixels = Path.Combine(directoryPath, "synthetic-swatches.png")
            Dim reference = Path.Combine(directoryPath, "excel.pdf")
            Dim workbook As MsExcelDataOperations = Nothing
            Try
                workbook = CreateChartWorkbook()
                Dim sheet = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                Dim normal = workbook.Workbook.Styles.Item("Normal")
                normal.Font.Name = "Arial"
                normal.Font.Size = 11
                Dim body = sheet.Range("A1:F12")
                body.Font.Name = "Arial"
                body.Font.Size = 11
                body.RowHeight = 18
                body.ColumnWidth = 12
                sheet.Range("A1").Value2 = "ZoomMarker"
                sheet.Range("F12").Value2 = "EndMarker"
                sheet.Range("E3").Value2 = "HiddenColumn"
                sheet.Range("B6").Value2 = "HiddenRow"
                sheet.Range("E:E").EntireColumn.Hidden = True
                sheet.Range("A6").EntireRow.Hidden = True

                Dim setup = sheet.PageSetup
                setup.PaperSize = NativeExcel.XlPaperSize.xlPaperA4
                setup.Orientation = If(landscape, NativeExcel.XlPageOrientation.xlLandscape, NativeExcel.XlPageOrientation.xlPortrait)
                setup.Zoom = zoom
                setup.LeftMargin = 44
                setup.RightMargin = 64
                setup.TopMargin = 61
                setup.BottomMargin = 73
                setup.CenterHorizontally = center
                setup.CenterVertically = center
                setup.PrintArea = "$A$1:$F$12"
                setup.CenterHeader = "&""Arial,Regular""&11ZoomHeader"
                setup.ScaleWithDocHeaderFooter = Not center

                WriteSyntheticPdfPicture(pixels)
                Dim anchor = sheet.Range("C4")
                Dim picture = CallByName(sheet.Shapes, "AddPicture", CallType.Method, pixels, 0, -1,
                    CSng(CDbl(anchor.Left) + 6), CSng(CDbl(anchor.Top) + 9), 72.0F, 36.0F)
                CallByName(picture, "Placement", CallType.Let, NativeExcel.XlPlacement.xlMoveAndSize)
                workbook.SaveAs(source, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                sheet.Activate()
                sheet.Range("A1").Select()
                workbook.ExportSheetToPdf(ChartDataSheet, reference)
                workbook.Close()

                Dim loadOptions As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
                Using openXml As New OpenXmlExcelDataOperations(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile, loadOptions),
                    output As New MemoryStream(), expected = PdfDocument.Open(reference)
                    openXml.ExportSheetToPdfStream(ChartDataSheet, output, New ExcelPdfExportOptions With {.Culture = CultureInfo.InvariantCulture})
                    Using actual = PdfDocument.Open(output.ToArray())
                        Assert.That(expected.NumberOfPages, [Is].EqualTo(1))
                        Assert.That(actual.NumberOfPages, [Is].EqualTo(1))
                        Dim excelPage = expected.GetPage(1)
                        Dim openXmlPage = actual.GetPage(1)
                        Dim referencePicture = excelPage.GetImages().Single().Bounds
                        Dim renderedPicture = openXmlPage.GetImages().Single().Bounds
                        TestContext.Progress.WriteLine($"Zoom {zoom}%, Excel image x={referencePicture.Left:F2}, top={excelPage.Height - referencePicture.Top:F2}, w={referencePicture.Width:F2}, h={referencePicture.Height:F2} pt.")
                        TestContext.Progress.WriteLine($"Zoom {zoom}%, Open XML image x={renderedPicture.Left:F2}, top={openXmlPage.Height - renderedPicture.Top:F2}, w={renderedPicture.Width:F2}, h={renderedPicture.Height:F2} pt.")
                        Assert.Multiple(Sub()
                                            Assert.That(openXmlPage.Width, [Is].EqualTo(excelPage.Width).Within(1))
                                            Assert.That(openXmlPage.Height, [Is].EqualTo(excelPage.Height).Within(1))
                                            Assert.That(renderedPicture.Left, [Is].EqualTo(referencePicture.Left).Within(1.5), "picture left")
                                            Assert.That(openXmlPage.Height - renderedPicture.Top, [Is].EqualTo(excelPage.Height - referencePicture.Top).Within(2.5), "picture top")
                                            Assert.That(renderedPicture.Width, [Is].EqualTo(referencePicture.Width).Within(0.25), "picture width")
                                            Assert.That(renderedPicture.Height, [Is].EqualTo(referencePicture.Height).Within(2.0), "picture height")
                                            For Each marker In {"ZoomMarker", "ZoomHeader"}
                                                Dim baseline = excelPage.GetWords().Single(Function(word) word.Text = marker).Letters(0)
                                                Dim rendered = openXmlPage.GetWords().Single(Function(word) word.Text = marker).Letters(0)
                                                Assert.That(rendered.PointSize, [Is].EqualTo(baseline.PointSize).Within(0.35), marker & " font size")
                                            Next
                                            Dim words = openXmlPage.GetWords().Select(Function(word) word.Text).ToArray()
                                            Assert.That(words, Does.Contain("EndMarker").And.Not.Contain("HiddenRow").And.Not.Contain("HiddenColumn"))
                                        End Sub)
                    End Using
                End Using
            Finally
                If workbook IsNot Nothing AndAlso Not workbook.IsClosed Then workbook.Close()
                Directory.Delete(directoryPath, True)
            End Try
        End Sub

        <TestCase(False)>
        <TestCase(True)>
        Public Sub OpenXmlPdfExport_MatchesExcelPageOrderAndRepeatedTitles(overThenDown As Boolean)
            Dim directoryPath = CreateChartTestDirectory()
            Dim source = Path.Combine(directoryPath, "page-order.xlsx")
            Dim reference = Path.Combine(directoryPath, "excel.pdf")
            Dim workbook As MsExcelDataOperations = Nothing
            Try
                workbook = CreateChartWorkbook()
                Dim sheet = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                sheet.Range("A1:H24").ClearContents()
                sheet.Range("A1:H24").ColumnWidth = 12
                sheet.Range("A1:H24").RowHeight = 18
                sheet.Range("A1").Value2 = "TitleCorner"
                sheet.Range("F1").Value2 = "RightTitle"
                sheet.Range("A14").Value2 = "BottomTitle"
                sheet.Range("B2").Value2 = "UpperLeft"
                sheet.Range("F2").Value2 = "UpperRight"
                sheet.Range("B14").Value2 = "LowerLeft"
                sheet.Range("F14").Value2 = "LowerRight"

                Dim setup = sheet.PageSetup
                setup.PaperSize = NativeExcel.XlPaperSize.xlPaperA4
                setup.Orientation = NativeExcel.XlPageOrientation.xlPortrait
                setup.Zoom = 100
                setup.PrintArea = "$A$1:$H$24"
                setup.PrintTitleRows = "$1:$1"
                setup.PrintTitleColumns = "$A:$A"
                setup.Order = If(overThenDown, NativeExcel.XlOrder.xlOverThenDown, NativeExcel.XlOrder.xlDownThenOver)
                sheet.HPageBreaks.Add(sheet.Range("A13"))
                sheet.VPageBreaks.Add(sheet.Range("E1"))
                workbook.SaveAs(source, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                workbook.ExportSheetToPdf(ChartDataSheet, reference)
                workbook.Close()

                Dim loadOptions As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
                Using openXml As New OpenXmlExcelDataOperations(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile, loadOptions),
                    output As New MemoryStream(), expected = PdfDocument.Open(reference)
                    openXml.ExportSheetToPdfStream(ChartDataSheet, output)
                    Using actual = PdfDocument.Open(output.ToArray())
                        Assert.That(expected.NumberOfPages, [Is].EqualTo(4))
                        Assert.That(actual.NumberOfPages, [Is].EqualTo(4))
                        Dim markers = If(overThenDown, {"UpperLeft", "UpperRight", "LowerLeft", "LowerRight"},
                            {"UpperLeft", "LowerLeft", "UpperRight", "LowerRight"})
                        For page = 1 To markers.Length
                            For Each document In {expected, actual}
                                Dim words = document.GetPage(page).GetWords().Select(Function(word) word.Text).ToArray()
                                Assert.That(words.Intersect(markers).ToArray(), [Is].EqualTo({markers(page - 1)}), $"Page {page} order")
                                Assert.That(words, Does.Contain("TitleCorner"), $"Page {page} title corner")
                                If markers(page - 1).EndsWith("Right", StringComparison.Ordinal) Then
                                    Assert.That(words, Does.Contain("RightTitle"), $"Page {page} repeated title row")
                                End If
                                If markers(page - 1).StartsWith("Lower", StringComparison.Ordinal) Then
                                    Assert.That(words, Does.Contain("BottomTitle"), $"Page {page} repeated title column")
                                End If
                            Next
                        Next
                    End Using
                End Using
            Finally
                If workbook IsNot Nothing AndAlso Not workbook.IsClosed Then workbook.Close()
                Directory.Delete(directoryPath, True)
            End Try
        End Sub

        <Test>
        Public Sub OpenXmlPdfExport_MatchesExcelFitWidthWithUnlimitedHeight()
            Dim directoryPath = CreateChartTestDirectory()
            Dim source = Path.Combine(directoryPath, "fit-width.xlsx")
            Dim reference = Path.Combine(directoryPath, "excel.pdf")
            Dim workbook As MsExcelDataOperations = Nothing
            Try
                workbook = CreateChartWorkbook()
                Dim sheet = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                sheet.Range("A1:M180").ColumnWidth = 12
                sheet.Range("A1:M180").RowHeight = 18
                sheet.Range("M1").Value2 = "RightEdge"
                sheet.Range("A60").Value2 = "MiddleOne"
                sheet.Range("A120").Value2 = "MiddleTwo"
                sheet.Range("M180").Value2 = "LastPage"
                Dim setup = sheet.PageSetup
                setup.PaperSize = NativeExcel.XlPaperSize.xlPaperA4
                setup.Orientation = NativeExcel.XlPageOrientation.xlPortrait
                setup.LeftMargin = 36
                setup.RightMargin = 36
                setup.TopMargin = 54
                setup.BottomMargin = 54
                setup.PrintArea = "$A$1:$M$180"
                setup.Zoom = False
                setup.FitToPagesWide = 1
                setup.FitToPagesTall = False
                workbook.SaveAs(source, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                workbook.ExportSheetToPdf(ChartDataSheet, reference)
                workbook.Close()

                Dim loadOptions As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
                Using openXml As New OpenXmlExcelDataOperations(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile, loadOptions),
                    output As New MemoryStream(), expected = PdfDocument.Open(reference)
                    openXml.ExportSheetToPdfStream(ChartDataSheet, output)
                    Using actual = PdfDocument.Open(output.ToArray())
                        Assert.That(expected.NumberOfPages, [Is].GreaterThan(1))
                        Assert.That(actual.NumberOfPages, [Is].EqualTo(expected.NumberOfPages))
                        For Each document In {expected, actual}
                            Assert.That(document.GetPage(1).GetWords().Select(Function(word) word.Text), Does.Contain("RightEdge"))
                            Assert.That(document.GetPage(document.NumberOfPages).GetWords().Select(Function(word) word.Text), Does.Contain("LastPage"))
                        Next
                    End Using
                End Using
            Finally
                If workbook IsNot Nothing AndAlso Not workbook.IsClosed Then workbook.Close()
                Directory.Delete(directoryPath, True)
            End Try
        End Sub

    End Class

End Namespace
