Option Strict On
Option Explicit On

Imports System.IO
Imports System.Text
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports NUnit.Framework

Namespace Data

    Public Class UnsupportedHtmlExportTest

        <Test>
        Public Sub RejectsUnsupportedExcelOpsHtmlExport()
            Dim workbook As New MsExcelDataOperations(OpenMode.Uninitialized)
            Verify(workbook)
        End Sub

        Public Shared Sub Verify(workbook As ExcelDataOperationsBase)
            Const sheetName As String = "Grid"
            Const sentinel As String = "existing output"
            Dim sheetOptions As New HtmlSheetExportOptions()
            Dim workbookOptions As New HtmlWorkbookExportOptions() With {
                .ExportWorkSheets = False,
                .ExportChartSheets = False
            }
            Dim expectedMessage = workbook.EngineName & " does not support ExcelOps HTML export."

            Dim failure = Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportSheetToHtml(sheetName, sheetOptions))
            Assert.That(failure.Message, [Is].EqualTo(expectedMessage))
            failure = Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportWorkbookToHtml(workbookOptions))
            Assert.That(failure.Message, [Is].EqualTo(expectedMessage))

            Dim builder As New StringBuilder(sentinel)
            Assert.Throws(Of NotSupportedException)(
                Sub() workbook.ExportSheetToHtml(sheetName, "grid", True, builder, sheetOptions, HtmlDocumentExportParts.FullHtmlDocument))
            Assert.That(builder.ToString(), [Is].EqualTo(sentinel))

            Dim folder = Path.Combine(Path.GetTempPath(), "unsupported-html-export-" & Guid.NewGuid().ToString("N"))
            Directory.CreateDirectory(folder)
            Try
                Dim existingFile = Path.Combine(folder, "existing.html")
                Dim newFile = Path.Combine(folder, "new.html")
                File.WriteAllText(existingFile, sentinel)

                sheetOptions.ChartOutputMode = HtmlChartOutputMode.Files
                workbookOptions.ChartOutputMode = HtmlChartOutputMode.Files
                Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportSheetToHtml(sheetName, existingFile, sheetOptions))
                Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportWorkbookToHtml(newFile, workbookOptions))
                failure = Assert.ThrowsAsync(Of NotSupportedException)(Function() workbook.ExportSheetToHtmlFileAsync(sheetName, newFile, sheetOptions))
                Assert.That(failure.Message, [Is].EqualTo(expectedMessage))
                failure = Assert.ThrowsAsync(Of NotSupportedException)(Function() workbook.ExportWorkbookToHtmlFileAsync(existingFile, workbookOptions))
                Assert.That(failure.Message, [Is].EqualTo(expectedMessage))

                Assert.That(File.ReadAllText(existingFile), [Is].EqualTo(sentinel))
                Assert.That(Directory.GetFileSystemEntries(folder), [Is].EqualTo({existingFile}))
            Finally
                Directory.Delete(folder, recursive:=True)
            End Try
        End Sub

    End Class

End Namespace
