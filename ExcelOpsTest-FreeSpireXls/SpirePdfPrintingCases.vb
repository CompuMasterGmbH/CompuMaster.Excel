Imports System.IO
Imports System.Runtime.InteropServices
Imports System.Threading
Imports CompuMaster.Excel.ExcelOps
Imports NUnit.Framework
Imports Spire.Xls

Namespace Global.CompuMaster.Excel.Testing

    Friend Module SpirePdfPrintingCases

        Private Const VirtualPrinter As String = "Microsoft Print to PDF"

        Friend Sub VerifyPdfExports(operations As ExcelDataOperationsBase, book As Workbook)
            RequireWindows()
            Dim directoryPath = CreateOutputDirectory()
            Try
                Dim first = PopulateWorkbook(operations, book)
                Dim activeIndex = book.ActiveSheetIndex
                Dim selectedTab = book.SelectedTab
                Dim originalArea = first.PageSetup.PrintArea
                Dim workbookPath = Path.Combine(directoryPath, "workbook.pdf")
                Dim worksheetPath = Path.Combine(directoryPath, "worksheet.pdf")
                Dim pagePath = Path.Combine(directoryPath, "page-two.pdf")
                Dim expandedPath = Path.Combine(directoryPath, "entire-worksheet.pdf")

                operations.ExportWorkbookToPdf(workbookPath)
                operations.ExportSheetToPdf(first.Name, worksheetPath)
                operations.ExportWorkbookToPdf(pagePath, fromPageIndex:=1, toPageIndex:=1)
                operations.ExportSheetToPdf(first.Name, expandedPath, ignorePrintAreas:=True)

                Assert.That(CountPages(workbookPath), [Is].GreaterThanOrEqualTo(2))
                Assert.That(CountPages(worksheetPath), [Is].EqualTo(1))
                Assert.That(CountPages(pagePath), [Is].EqualTo(1))
                Assert.That(CountPages(expandedPath), [Is].GreaterThan(1))
                Assert.That(first.PageSetup.PrintArea, [Is].EqualTo(originalArea))
                Assert.That(book.ActiveSheetIndex, [Is].EqualTo(activeIndex))
                Assert.That(book.SelectedTab, [Is].EqualTo(selectedTab))
                Assert.Throws(Of ArgumentException)(Sub() operations.ExportSheetToPdf("Missing worksheet", worksheetPath))
                Assert.Throws(Of ArgumentOutOfRangeException)(Sub() operations.ExportWorkbookToPdf(pagePath, fromPageIndex:=99))
            Finally
                Directory.Delete(directoryPath, True)
            End Try
        End Sub

        Friend Sub VerifyVirtualPrinting(operations As ExcelDataOperationsBase, book As Workbook)
            If Not RuntimeInformation.IsOSPlatform(OSPlatform.Windows) Then Assert.Ignore("Requires the Windows virtual PDF printer.")
            Dim printer As New System.Drawing.Printing.PrinterSettings With {.PrinterName = VirtualPrinter}
            If Not printer.IsValid Then Assert.Ignore("The Microsoft Print to PDF printer is unavailable.")
            Dim directoryPath = CreateOutputDirectory()
            Try
                Dim first = PopulateWorkbook(operations, book)
                Dim worksheetPath = Path.Combine(directoryPath, "printed-sheet.pdf")
                Dim pagePath = Path.Combine(directoryPath, "printed-workbook-page.pdf")
                operations.PrintSheet(first.Name, printerName:=VirtualPrinter, printToFilePath:=worksheetPath)
                operations.PrintWorkbook(printerName:=VirtualPrinter, fromPageIndex:=1, toPageIndex:=1, printToFilePath:=pagePath)
                Assert.That(CountPages(worksheetPath), [Is].EqualTo(1))
                Assert.That(CountPages(pagePath), [Is].EqualTo(1))
            Finally
                Directory.Delete(directoryPath, True)
            End Try
        End Sub

        Private Sub RequireWindows()
            If Not RuntimeInformation.IsOSPlatform(OSPlatform.Windows) Then Assert.Ignore("Spire PDF output is verified with the Windows package runtime.")
        End Sub

        Private Function PopulateWorkbook(operations As ExcelDataOperationsBase, book As Workbook) As Worksheet
            Dim first = book.Worksheets(0)
            operations.AddSheet("Second printed sheet")
            operations.WriteCellValue(first.Name, 0, 0, "First printed sheet")
            operations.WriteCellValue(first.Name, 130, 0, "Outside the print area")
            operations.WriteCellValue("Second printed sheet", 0, 0, "Second printed sheet")
            first.PageSetup.PrintArea = "$A$1:$C$4"
            Return first
        End Function

        Private Function CreateOutputDirectory() As String
            Return Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "SpirePrinting-" & Guid.NewGuid().ToString("N"))).FullName
        End Function

        Private Function CountPages(path As String) As Integer
            Dim count = 0
            Dim ready = SpinWait.SpinUntil(
                Function()
                    Try
                        Using document As New Spire.Pdf.PdfDocument(path)
                            count = document.Pages.Count
                            Return count > 0
                        End Using
                    Catch ex As IOException
                        Return False
                    End Try
                End Function, TimeSpan.FromSeconds(15))
            Assert.That(ready, [Is].True, "Expected a completed PDF file at " & path)
            Return count
        End Function

    End Module

End Namespace
