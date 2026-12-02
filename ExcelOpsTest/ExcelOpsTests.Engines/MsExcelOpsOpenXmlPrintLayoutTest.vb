Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports NUnit.Framework
Imports NativeExcel = Microsoft.Office.Interop.Excel

Namespace ExcelOpsTests.Engines

    Partial Public Class MsExcelOpsTest

        <TestCase(False, 2)>
        <TestCase(True, 1)>
        Public Sub OpenXmlPrintLayout_AgreesWithNativeExcelPageCount(fitToPage As Boolean, expectedPages As Integer)
            Dim directoryPath = CreateChartTestDirectory()
            Dim source = Path.Combine(directoryPath, "print-layout.xlsx")
            Dim pdf = Path.Combine(directoryPath, "excel-reference.pdf")
            Dim workbook As MsExcelDataOperations = Nothing
            Try
                workbook = CreateChartWorkbook()
                Dim sheet = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                Dim settings = sheet.PageSetup
                settings.PaperSize = NativeExcel.XlPaperSize.xlPaperA4
                settings.Orientation = NativeExcel.XlPageOrientation.xlPortrait
                settings.LeftMargin = 36
                settings.RightMargin = 36
                settings.TopMargin = 54
                settings.BottomMargin = 54
                settings.CenterHeader = "Synthetic page header"
                settings.RightFooter = "Page &P of &N"
                settings.PrintTitleRows = "$1:$2"
                settings.PrintTitleColumns = "$A:$A"
                settings.PrintArea = "$A$3:$C$42"
                sheet.Range("A1:C42").RowHeight = 15
                For number = 1 To 42
                    sheet.Range("A" & number).Value2 = "Row " & number
                    sheet.Range("B" & number).Value2 = CDbl(number)
                Next
                settings.Zoom = 100
                sheet.HPageBreaks.Add(sheet.Range("A21"))
                If fitToPage Then
                    settings.Zoom = False
                    settings.FitToPagesWide = 1
                    settings.FitToPagesTall = 1
                End If

                workbook.SaveAs(source, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                workbook.ExportWorkbookToPdf(pdf)
                workbook.Close()
                Assert.That(CountPdfPages(pdf), [Is].EqualTo(expectedPages))
                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
                Using editor As New OpenXmlExcelDataOperations(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    Dim layout = editor.PlanWorksheetPrinting(ChartDataSheet)
                    Dim plan = layout.Sections.Single()
                    Assert.That(plan.Pages.Count, [Is].EqualTo(expectedPages))
                    Assert.That(layout.PaperWidth, [Is].EqualTo(595.28).Within(0.1))
                    Assert.That(layout.PaperHeight, [Is].EqualTo(841.89).Within(0.1))
                    Assert.That(layout.Margins.Left, [Is].EqualTo(36).Within(0.1))
                    Assert.That(plan.Pages(0).Rows.First, [Is].EqualTo(2))
                    Assert.That(plan.Pages(0).RepeatedRows.Value.AfterLast, [Is].EqualTo(2))
                    If Not fitToPage Then Assert.That(plan.Pages(1).Rows.First, [Is].EqualTo(20))
                    Assert.That(layout.HeaderFooterForPage(0).Header, Does.Contain("Synthetic page header"))
                    Assert.That(layout.HeaderFooterForPage(0).Footer, Does.Contain("Page &P of &N"))
                End Using
            Finally
                If workbook IsNot Nothing AndAlso Not workbook.IsClosed Then workbook.Close()
                Directory.Delete(directoryPath, True)
            End Try
        End Sub

        <Test>
        Public Sub OpenXmlPrintLayout_MatchesExcelForDisjointPrintAreasAndRepeatedColumns()
            Dim directoryPath = CreateChartTestDirectory()
            Dim source = Path.Combine(directoryPath, "disjoint-print-areas.xlsx")
            Dim pdf = Path.Combine(directoryPath, "excel-reference.pdf")
            Dim workbook As MsExcelDataOperations = Nothing
            Try
                workbook = CreateChartWorkbook()
                Dim sheet = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                Dim settings = sheet.PageSetup
                settings.PaperSize = NativeExcel.XlPaperSize.xlPaperA4
                settings.Orientation = NativeExcel.XlPageOrientation.xlLandscape
                settings.Zoom = 100
                settings.PrintArea = "$B$3:$D$5,$G$3:$H$5"
                settings.PrintTitleColumns = "$A:$A"
                sheet.Range("A3:H5").Value2 = "Synthetic data"
                sheet.VPageBreaks.Add(sheet.Range("D3"))

                workbook.SaveAs(source, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                workbook.ExportWorkbookToPdf(pdf)
                workbook.Close()
                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
                Using editor As New OpenXmlExcelDataOperations(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    Dim layout = editor.PlanWorksheetPrinting(ChartDataSheet)
                    Assert.That(layout.PaperWidth, [Is].EqualTo(841.89).Within(0.1))
                    Assert.That(layout.PaperHeight, [Is].EqualTo(595.28).Within(0.1))
                    Assert.That(layout.Sections.Select(Function(section) section.Pages.Count), [Is].EqualTo({2, 1}))
                    Dim pages = layout.Sections.SelectMany(Function(section) section.Pages).ToArray()
                    Assert.That(CountPdfPages(pdf), [Is].EqualTo(pages.Length))
                    Assert.That(pages.Select(Function(page) page.Columns.First), [Is].EqualTo({1, 3, 6}))
                    Assert.That(pages.Select(Function(page) page.RepeatedColumns.Value.AfterLast), [Is].EqualTo({1, 1, 1}))
                End Using
            Finally
                If workbook IsNot Nothing AndAlso Not workbook.IsClosed Then workbook.Close()
                Directory.Delete(directoryPath, True)
            End Try
        End Sub

        <Test>
        Public Sub OpenXmlPrintLayout_DisablesAllTitlesAfterExcelDeletesOneBand()
            Dim directoryPath = CreateChartTestDirectory()
            Dim source = Path.Combine(directoryPath, "deleted-print-title.xlsx")
            Dim baseline = Path.Combine(directoryPath, "excel-baseline.pdf")
            Dim reference = Path.Combine(directoryPath, "excel-reference.pdf")
            Dim actual = Path.Combine(directoryPath, "openxml-result.pdf")
            Dim workbook As MsExcelDataOperations = Nothing
            Try
                workbook = CreateChartWorkbook()
                Dim sheet = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                Dim settings = sheet.PageSetup
                settings.PaperSize = NativeExcel.XlPaperSize.xlPaperA4
                settings.Zoom = 100
                settings.PrintTitleRows = "$1:$1"
                settings.PrintTitleColumns = "$A:$A"
                settings.PrintArea = "$B$2:$E$8"
                sheet.Range("A:E").ColumnWidth = 18
                sheet.Range("A1").Value2 = "DeletedTitle"
                sheet.Range("A2").Value2 = "ColumnTitle"
                sheet.Range("B2").Value2 = "FirstMarker"
                sheet.Range("D2").Value2 = "SecondMarker"
                sheet.VPageBreaks.Add(sheet.Range("D2"))
                workbook.ExportSheetToPdf(ChartDataSheet, baseline)
                Using pdf = UglyToad.PdfPig.PdfDocument.Open(baseline)
                    Assert.That(pdf.NumberOfPages, [Is].EqualTo(2))
                    Assert.That(pdf.GetPage(1).Text, Does.Contain("ColumnTitle"))
                    Assert.That(pdf.GetPage(2).Text, Does.Contain("ColumnTitle"))
                End Using
                sheet.Range("A1").EntireRow.Delete()

                workbook.SaveAs(source, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                workbook.ExportSheetToPdf(ChartDataSheet, reference)
                workbook.Close()
                Using document = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(source, False)
                    Dim names = document.WorkbookPart.Workbook.DefinedNames.Elements(Of DocumentFormat.OpenXml.Spreadsheet.DefinedName)()
                    Assert.That(names.Single(Function(name) name.Name.Value = "_xlnm.Print_Titles").Text,
                                Does.Contain("#REF!").And.Contain("$A:$A"))
                End Using
                AssertDeletedTitlePdf(reference)
                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
                Using editor As New OpenXmlExcelDataOperations(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                    editor.ExportSheetToPdf(ChartDataSheet, actual)
                End Using
                AssertDeletedTitlePdf(actual)
            Finally
                If workbook IsNot Nothing AndAlso Not workbook.IsClosed Then workbook.Close()
                Directory.Delete(directoryPath, True)
            End Try
        End Sub

        Private Shared Sub AssertDeletedTitlePdf(path As String)
            Using pdf = UglyToad.PdfPig.PdfDocument.Open(path)
                Assert.That(pdf.NumberOfPages, [Is].EqualTo(2), path)
                Assert.That(pdf.GetPage(1).Text, Does.Contain("FirstMarker").And.Not.Contain("ColumnTitle").And.Not.Contain("DeletedTitle"), path)
                Assert.That(pdf.GetPage(2).Text, Does.Contain("SecondMarker").And.Not.Contain("ColumnTitle").And.Not.Contain("DeletedTitle"), path)
            End Using
        End Sub

    End Class

End Namespace
