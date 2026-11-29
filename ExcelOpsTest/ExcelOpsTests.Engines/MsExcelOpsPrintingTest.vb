Imports System.IO
Imports System.Runtime.InteropServices
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Threading
Imports CompuMaster.Excel.ExcelOps
Imports Microsoft.Win32
Imports NUnit.Framework
Imports NativeExcel = Microsoft.Office.Interop.Excel

Namespace ExcelOpsTests.Engines

    Partial Public Class MsExcelOpsTest

        <Test>
        Public Sub PdfExport_UsesWorkbookAndSheetPrintAreasAndPageRanges()
            Dim directoryPath = CreateChartTestDirectory()
            Dim workbook = CreateChartWorkbook()
            Dim operations As ExcelDataOperationsBase = workbook
            Try
                Dim sheet = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                AddPrintableSheet(workbook, sheet)
                Dim workbookPath = Path.Combine(directoryPath, "workbook.pdf")
                Dim sheetPath = Path.Combine(directoryPath, "worksheet.pdf")
                Dim pagePath = Path.Combine(directoryPath, "page-two.pdf")
                Dim fullSheetPath = Path.Combine(directoryPath, "without-print-area.pdf")
                Dim chartPath = Path.Combine(directoryPath, "chart.pdf")

                Assert.Throws(Of ArgumentOutOfRangeException)(Sub() operations.ExportWorkbookToPdf(workbookPath, fromPageIndex:=-1))
                Assert.Throws(Of ArgumentException)(Sub() operations.ExportSheetToPdf(ChartDataSheet, sheetPath, fromPageIndex:=1, toPageIndex:=0))
                Assert.Throws(Of ArgumentException)(Sub() operations.ExportSheetToPdf("Missing sheet", sheetPath))
                Assert.Throws(Of ArgumentOutOfRangeException)(Sub() operations.PrintWorkbook(copies:=0))

                workbook.SelectSheet(ChartDashboardSheet)
                operations.ExportWorkbookToPdf(workbookPath)
                operations.ExportSheetToPdf(ChartDataSheet, sheetPath)
                operations.ExportWorkbookToPdf(pagePath, fromPageIndex:=1, toPageIndex:=1)
                operations.ExportSheetToPdf(ChartDataSheet, fullSheetPath, ignorePrintAreas:=True)
                Assert.That(DirectCast(workbook.Workbook.ActiveSheet, NativeExcel.Worksheet).Name, [Is].EqualTo(ChartDashboardSheet))
                Dim chart = AddReferenceChartSheet(workbook.Workbook, sheet)
                ConfigureReferenceChart(chart, NativeExcel.XlChartType.xlColumnClustered)
                operations.ExportSheetToPdf(ChartViewSheet, chartPath)

                Assert.That(CountPdfPages(workbookPath), [Is].EqualTo(2))
                Assert.That(CountPdfPages(sheetPath), [Is].EqualTo(1))
                Assert.That(CountPdfPages(pagePath), [Is].EqualTo(1))
                Assert.That(CountPdfPages(fullSheetPath), [Is].GreaterThan(1))
                Assert.That(CountPdfPages(chartPath), [Is].EqualTo(1))
            Finally
                If Not workbook.IsClosed Then workbook.Close()
                Directory.Delete(directoryPath, True)
            End Try
        End Sub

        <Test, Explicit("Requires the local Microsoft Print to PDF virtual printer. Produces files only.")>
        Public Sub ExcelPrint_VirtualPdfDriverPrintsWorkbookAndWorksheet()
            Dim directoryPath = CreateChartTestDirectory()
            Dim workbook = CreateChartWorkbook()
            Dim operations As ExcelDataOperationsBase = workbook
            Try
                Dim sheet = DirectCast(workbook.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                AddPrintableSheet(workbook, sheet)
                Dim printer = SelectVirtualPdfPrinter(workbook.Workbook.Application)
                Dim workbookPath = Path.Combine(directoryPath, "printed-workbook.pdf")
                Dim sheetPath = Path.Combine(directoryPath, "printed-worksheet.pdf")
                Dim pagePath = Path.Combine(directoryPath, "printed-page-two.pdf")
                Dim chartPath = Path.Combine(directoryPath, "printed-chart.pdf")
                operations.PrintWorkbook(printerName:=printer, printToFilePath:=workbookPath)
                operations.PrintWorkbook(printerName:=printer, fromPageIndex:=1, toPageIndex:=1, printToFilePath:=pagePath)
                operations.PrintSheet(ChartDataSheet, printToFilePath:=sheetPath)
                Dim chart = AddReferenceChartSheet(workbook.Workbook, sheet)
                ConfigureReferenceChart(chart, NativeExcel.XlChartType.xlColumnClustered)
                operations.PrintSheet(ChartViewSheet, printerName:=printer, printToFilePath:=chartPath)
                Assert.That(CountPdfPages(workbookPath), [Is].EqualTo(2))
                Assert.That(CountPdfPages(sheetPath), [Is].EqualTo(1))
                Assert.That(CountPdfPages(pagePath), [Is].EqualTo(1))
                Assert.That(CountPdfPages(chartPath), [Is].EqualTo(1))
            Finally
                If Not workbook.IsClosed Then workbook.Close()
                Directory.Delete(directoryPath, True)
            End Try
        End Sub

        Private Shared Sub AddPrintableSheet(workbook As MsExcelDataOperations, sheet As NativeExcel.Worksheet)
            sheet.PageSetup.PrintArea = "$B$2:$F$5"
            sheet.Range("A160").Value2 = "Outside the print area"
            workbook.AddSheet(ChartDashboardSheet)
            Dim other = DirectCast(workbook.Workbook.Worksheets.Item(ChartDashboardSheet), NativeExcel.Worksheet)
            other.Range("A1").Value2 = "Second printed sheet"
        End Sub

        Private Shared Function SelectVirtualPdfPrinter(application As NativeExcel.Application) As String
            Const name As String = "Microsoft Print to PDF"
            Using devices = Registry.CurrentUser.OpenSubKey("Software\Microsoft\Windows NT\CurrentVersion\Devices")
                Dim registration = TryCast(devices?.GetValue(name), String)
                If String.IsNullOrEmpty(registration) Then Assert.Ignore("Microsoft Print to PDF is unavailable.")
                Dim port = registration.Split(","c).Last()
                For Each separator In {" on ", " auf "}
                    Try
                        application.ActivePrinter = name & separator & port
                    Catch ex As COMException
                        Continue For
                    End Try
                    If application.ActivePrinter.StartsWith(name, StringComparison.OrdinalIgnoreCase) Then Return application.ActivePrinter
                Next
            End Using
            Assert.Fail("Excel could not select the Microsoft Print to PDF virtual printer.")
            Return Nothing
        End Function

        Private Shared Function CountPdfPages(filePath As String) As Integer
            Dim contents As String = Nothing
            Dim ready = SpinWait.SpinUntil(
                Function()
                    Try
                        contents = Encoding.ASCII.GetString(File.ReadAllBytes(filePath))
                        Return contents.TrimEnd().EndsWith("%%EOF", StringComparison.Ordinal)
                    Catch ex As IOException
                        Return False
                    End Try
                End Function, TimeSpan.FromSeconds(15))
            Assert.That(ready, [Is].True, "Expected a completed PDF file at " & filePath)
            Assert.That(contents, Does.StartWith("%PDF-"))
            Return Regex.Matches(contents, "/Type\s*/Page\b").Count
        End Function

    End Class

End Namespace
