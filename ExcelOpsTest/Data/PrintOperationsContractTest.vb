Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports NUnit.Framework

<TestFixture>
Public Class PrintOperationsContractTest

    <Test>
    Public Sub PdfExportAndPrintingReportUnsupportedOperations()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), ExcelDataOperationsBase.OpenMode.CreateFile, options)
            Dim operations As ExcelDataOperationsBase = workbook
            Dim sheetName = operations.SheetNames()(0)
            Dim path = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".pdf")

            Assert.Throws(Of NotSupportedException)(Sub() operations.ExportWorkbookToPdf(path))
            Assert.Throws(Of NotSupportedException)(Sub() operations.ExportSheetToPdf(sheetName, path))
            Assert.Throws(Of NotSupportedException)(Sub() operations.PrintWorkbook(printToFilePath:=path))
            Assert.Throws(Of NotSupportedException)(Sub() operations.PrintSheet(sheetName, printToFilePath:=path))
            Assert.That(File.Exists(path), [Is].False)
        End Using
    End Sub

End Class
