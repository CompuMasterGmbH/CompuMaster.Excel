Imports System.Globalization
Imports System.IO
Imports System.Text.RegularExpressions
Imports CompuMaster.Excel.ExcelOps
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework
Imports UglyToad.PdfPig
Imports PdfPage = UglyToad.PdfPig.Content.Page
Imports UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor
Imports NativeExcel = Microsoft.Office.Interop.Excel

Namespace ExcelOpsTests.Engines

    Partial Public Class MsExcelOpsTest

        <TestCase(False, False)>
        <TestCase(True, False)>
        <TestCase(True, True)>
        Public Sub OpenXmlPdfExport_HeaderAndFooterFieldsMatchExcel(customSetup As Boolean, wholeWorkbook As Boolean)
            Dim directoryPath = Path.Combine(Path.GetTempPath(), "PdfHdr-" & Guid.NewGuid().ToString("N").Substring(0, 8))
            Directory.CreateDirectory(directoryPath)
            Dim source = Path.Combine(directoryPath, If(customSetup, "RenamedFields.xlsx", "HeaderFields.xlsx"))
            Dim reference = Path.Combine(directoryPath, "excel.pdf")
            Dim workbook As MsExcelDataOperations = Nothing
            Try
                workbook = CreateChartWorkbook()
                Dim sheet = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                Dim sheetName = If(customSetup, "Renamed Data", ChartDataSheet)
                sheet.Name = sheetName
                sheet.Range("A1").Value2 = "FirstBody"
                sheet.Range("A11").Value2 = "SecondBody"
                sheet.Range("A21").Value2 = "ThirdBody"
                Dim setup = sheet.PageSetup
                setup.PaperSize = NativeExcel.XlPaperSize.xlPaperA4
                setup.Zoom = 100
                setup.LeftMargin = If(customSetup, 48, 36)
                setup.RightMargin = If(customSetup, 66, 36)
                setup.TopMargin = If(customSetup, 78, 62)
                setup.BottomMargin = If(customSetup, 85, 62)
                setup.HeaderMargin = If(customSetup, 28, 24)
                setup.FooterMargin = If(customSetup, 34, 24)
                setup.PrintArea = "$A$1:$G$24"
                If customSetup Then setup.FirstPageNumber = 8
                sheet.HPageBreaks.Add(sheet.Range("A11"))
                sheet.HPageBreaks.Add(sheet.Range("A21"))
                If wholeWorkbook Then
                    Dim preceding = DirectCast(workbook.Workbook.Worksheets.Add(Before:=sheet), NativeExcel.Worksheet)
                    preceding.Name = "Preceding"
                    preceding.Range("A1").Value2 = "PrecedingBody"
                End If
                workbook.SaveAs(source, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                workbook.Close()

                Using document = SpreadsheetDocument.Open(source, True)
                    Dim book = document.WorkbookPart
                    Dim definition = book.Workbook.Sheets.Elements(Of Sheet)().Single(Function(item) item.Name.Value = sheetName)
                    Dim part = DirectCast(book.GetPartById(definition.Id.Value), WorksheetPart)
                    part.Worksheet.GetFirstChild(Of HeaderFooter)()?.Remove()
                    part.Worksheet.AddChild(New HeaderFooter(
                        New OddHeader(PdfHeaderFields("Odd")), New OddFooter(PdfFooterFields("Odd")),
                        New EvenHeader(PdfHeaderFields("Even")), New EvenFooter(PdfFooterFields("Even")),
                        New FirstHeader(PdfHeaderFields("First")), New FirstFooter(PdfFooterFields("First"))) With {
                            .DifferentFirst = True, .DifferentOddEven = True})
                End Using

                workbook = CreateInstance(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile,
                    New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))

                Dim start = DateTime.Now
                If wholeWorkbook Then
                    workbook.ExportWorkbookToPdf(reference)
                Else
                    workbook.ExportSheetToPdf(sheetName, reference)
                End If
                workbook.Close()
                Using openXml As New OpenXmlExcelDataOperations(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile,
                    New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}),
                    output As New MemoryStream()
                    Dim options As New ExcelPdfExportOptions With {.Culture = CultureInfo.CurrentCulture}
                    If wholeWorkbook Then
                        openXml.ExportWorkbookToPdfStream(output, options)
                    Else
                        openXml.ExportSheetToPdfStream(sheetName, output, options)
                    End If
                    Dim finish = DateTime.Now
                    Using expected = PdfDocument.Open(reference), actual = PdfDocument.Open(output.ToArray())
                        Dim totalPages = If(wholeWorkbook, 4, 3)
                        Assert.That(expected.NumberOfPages, [Is].EqualTo(totalPages), "Excel reference page count")
                        Assert.That(actual.NumberOfPages, [Is].EqualTo(totalPages), "Open XML page count")
                        For index = totalPages - 2 To totalPages
                            Dim excelPage = expected.GetPage(index)
                            Dim openXmlPage = actual.GetPage(index)
                            ComparePdfHeaderFooterPage(excelPage, openXmlPage, start, finish, index)
                        Next
                    End Using
                End Using
            Finally
                If workbook IsNot Nothing AndAlso Not workbook.IsClosed Then workbook.Close()
                Directory.Delete(directoryPath, True)
            End Try
        End Sub

        Private Const HeaderFooterFont As String = "&""Arial,Regular""&09"
        Private Const PageNumberFields As String = "{P=&P} {N=&N} {Up=&P+2} {Down=&P-1}"
        Private Const ClockFields As String = "{Date=&D} {Time=&T}"
        Private Const FontSamples As String = "&12&BStyledBold&B &IStyledItalic&I &B&IStyledBoth&I&B &""Courier New,Regular""&10&K305090StyledColor"

        Private Shared Function PdfHeaderFields(label As String) As String
            Return "&L" & HeaderFooterFont & label & "Header " & PageNumberFields &
                "&C" & HeaderFooterFont & "{Sheet=&A} {Literal=&&}" & vbLf & FontSamples &
                "&R" & HeaderFooterFont & ClockFields
        End Function

        Private Shared Function PdfFooterFields(label As String) As String
            Return "&L" & HeaderFooterFont & label & "Footer " & PageNumberFields &
                "&C" & HeaderFooterFont & "{File=&F}" & vbLf & "{Path=&Z}" &
                "&R" & HeaderFooterFont & ClockFields
        End Function

        Private Shared Sub ComparePdfHeaderFooterPage(excelPage As PdfPage, openXmlPage As PdfPage, start As DateTime, finish As DateTime, number As Integer)
            Dim expectedText = ContentOrderTextExtractor.GetText(excelPage)
            Dim actualText = ContentOrderTextExtractor.GetText(openXmlPage)
            Dim expectedFields = ReadPdfHeaderFooterFields(expectedText)
            Dim actualFields = ReadPdfHeaderFooterFields(actualText)
            Assert.Multiple(Sub()
                                For Each kind In {"P", "N", "Up", "Down", "Sheet", "Literal", "Path", "File", "Date", "Time"}
                                    Dim count = If(kind = "P" OrElse kind = "N" OrElse kind = "Up" OrElse kind = "Down" OrElse kind = "Date" OrElse kind = "Time", 2, 1)
                                    Dim expected = expectedFields(kind).ToArray()
                                    Dim actual = actualFields(kind).ToArray()
                                    Assert.That(expected, Has.Length.EqualTo(count), $"Excel page {number}, {kind}")
                                    Assert.That(actual, Has.Length.EqualTo(count), $"Open XML page {number}, {kind}")
                                    Dim clockFormat = If(kind = "Time", "t", If(kind = "Date", "d", Nothing))
                                    If clockFormat IsNot Nothing AndAlso start.ToString(clockFormat) <> finish.ToString(clockFormat) Then
                                        Dim boundaryValues = {start.ToString(clockFormat), finish.ToString(clockFormat)}
                                        Assert.That(expected.Concat(actual), [Is].SubsetOf(boundaryValues), $"Page {number}, clock boundary")
                                    Else
                                        Assert.That(actual, [Is].EqualTo(expected), $"Page {number}, {kind}")
                                    End If
                                Next

                                For Each suffix In {"Header", "Footer"}
                                    Dim reference = excelPage.GetWords().Single(Function(word) word.Text.EndsWith(suffix, StringComparison.Ordinal))
                                    Dim rendered = openXmlPage.GetWords().Single(Function(word) word.Text.EndsWith(suffix, StringComparison.Ordinal))
                                    Assert.That(rendered.Text, [Is].EqualTo(reference.Text), $"Page {number}, {suffix} variant")
                                    Assert.That(rendered.BoundingBox.Left, [Is].EqualTo(reference.BoundingBox.Left).Within(3), $"Page {number}, {suffix} x")
                                    Assert.That(rendered.BoundingBox.Bottom, [Is].EqualTo(reference.BoundingBox.Bottom).Within(4), $"Page {number}, {suffix} y")
                                Next
                                ComparePdfHeaderFonts(excelPage, openXmlPage, number)
                                Dim excelHeaderRight = excelPage.GetWords().Where(Function(word) word.BoundingBox.Bottom > excelPage.Height - 58).
                                    Max(Function(word) word.BoundingBox.Right)
                                Dim openXmlHeaderRight = openXmlPage.GetWords().Where(Function(word) word.BoundingBox.Bottom > openXmlPage.Height - 58).
                                    Max(Function(word) word.BoundingBox.Right)
                                Assert.That(openXmlHeaderRight, [Is].EqualTo(excelHeaderRight).Within(3), $"Page {number}, header right edge")
                                Dim excelBody = excelPage.GetWords().Single(Function(word) word.Text.EndsWith("Body", StringComparison.Ordinal))
                                Dim openXmlBody = openXmlPage.GetWords().Single(Function(word) word.Text = excelBody.Text)
                                Assert.That(openXmlBody.BoundingBox.Left, [Is].EqualTo(excelBody.BoundingBox.Left).Within(3), $"Page {number}, body x")
                                Assert.That(openXmlBody.BoundingBox.Bottom, [Is].EqualTo(excelBody.BoundingBox.Bottom).Within(4), $"Page {number}, body y")
                            End Sub)
        End Sub

        Private Shared Sub ComparePdfHeaderFonts(excelPage As PdfPage, openXmlPage As PdfPage, number As Integer)
            For Each sample In {"StyledBold", "StyledItalic", "StyledBoth", "StyledColor"}
                Dim reference = excelPage.GetWords().Single(Function(word) word.Text = sample).Letters(0)
                Dim rendered = openXmlPage.GetWords().Single(Function(word) word.Text = sample).Letters(0)
                Dim label = $"Page {number}, {sample}"
                Assert.That(Regex.Replace(rendered.FontName, "^[A-Z]{6}\+", ""), [Is].EqualTo(Regex.Replace(reference.FontName, "^[A-Z]{6}\+", "")), label & " font")
                Assert.That(rendered.PointSize, [Is].EqualTo(reference.PointSize).Within(0.25), label & " size")
                Dim expectedColor = reference.Color.ToRGBValues()
                Dim actualColor = rendered.Color.ToRGBValues()
                Assert.That(actualColor.Item1, [Is].EqualTo(expectedColor.Item1).Within(0.01), label & " red")
                Assert.That(actualColor.Item2, [Is].EqualTo(expectedColor.Item2).Within(0.01), label & " green")
                Assert.That(actualColor.Item3, [Is].EqualTo(expectedColor.Item3).Within(0.01), label & " blue")
            Next
        End Sub

        Private Shared Function ReadPdfHeaderFooterFields(text As String) As ILookup(Of String, String)
            Return Regex.Matches(text, "\{(?<field>[A-Za-z]+)=(?<value>[^{}]*)\}").Cast(Of Match)().
                ToLookup(Function(match) match.Groups("field").Value,
                         Function(match) Regex.Replace(match.Groups("value").Value, "\s+", " ").Trim(), StringComparer.Ordinal)
        End Function

    End Class

End Namespace
