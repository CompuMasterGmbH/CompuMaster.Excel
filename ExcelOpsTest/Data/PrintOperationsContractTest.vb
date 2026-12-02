Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports NUnit.Framework

<TestFixture>
Public Class PrintOperationsContractTest

    <Test>
    Public Sub EngineWithoutPdfSupportReportsUnsupportedOperations()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim workbook As ExcelDataOperationsBase = New EpplusFreeExcelDataOperations(DirectCast(Nothing, String), ExcelDataOperationsBase.OpenMode.CreateFile, options)
        Try
            Using output As New MemoryStream()
                Dim sheetName = workbook.SheetNames()(0)
                Dim path = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".pdf")
                Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportWorkbookToPdf(path))
                Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportSheetToPdf(sheetName, path))
                Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportSheetsToPdf({sheetName}, path))
                Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportWorkbookToPdfStream(output))
                Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportSheetToPdfStream(sheetName, output))
                Assert.That(output.Length, [Is].Zero)
                Assert.That(File.Exists(path), [Is].False)
            End Using
        Finally
            workbook.Close()
        End Try
    End Sub

    <Test>
    Public Sub OpenXmlReportsUnsupportedPrinterDriverOperations()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using engine As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), ExcelDataOperationsBase.OpenMode.CreateFile, options)
            Dim workbook As ExcelDataOperationsBase = engine
            Dim sheetName = workbook.SheetNames()(0)
            Dim path = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".pdf")
            Assert.Throws(Of NotSupportedException)(Sub() workbook.PrintWorkbook(printerName:="Unsupported test driver", printToFilePath:=path))
            Assert.Throws(Of NotSupportedException)(Sub() workbook.PrintSheet(sheetName, printerName:="Unsupported test driver", printToFilePath:=path))
            Assert.That(File.Exists(path), [Is].False)
        End Using
    End Sub

End Class
