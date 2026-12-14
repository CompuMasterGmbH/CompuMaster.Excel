Imports CompuMaster.Excel.ExcelOps
Imports NUnit.Framework
Imports CompuMaster.Excel.Testing
Imports NUnit.Framework.Legacy

Namespace ExcelOpsTests.Engines

    Public Class FreeSpireXlsOpsTest
        Inherits CompuMaster.Excel.Test.ExcelOpsTests.Engines.ExcelOpsTestBase(Of ExcelOps.FreeSpireXlsDataOperations)

        <TestCase(".xls")>
        <TestCase(".xlsb")>
        <TestCase(".ods")>
        Public Sub SpireNativeWorkbookFormatsRoundTrip(extension As String)
            VerifyLegacyWorkbookFormat(extension)
        End Sub

        <Test>
        Public Sub MacroEnabledTemplatePreservesVbaFromBytes()
            VerifyVbaTemplateFromBytes()
        End Sub

        Public Overrides ReadOnly Property ExpectedEngineName As String = "FreeSpire.Xls"

        <Test>
        Public Sub PreservesCustomDocumentPropertiesAcrossSaveAndReload()
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Dim openWorkbook As Func(Of String, ExcelDataOperationsBase) =
                Function(path) CreateInstance(path, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
            WorkbookCustomPropertyCases.VerifyCustomPropertyRoundTrip(openWorkbook, openWorkbook)
        End Sub

        Protected Overrides Function _CreateInstance(file As String, mode As ExcelOps.ExcelDataOperationsBase.OpenMode, options As ExcelOps.ExcelDataOperationsOptions) As ExcelOps.FreeSpireXlsDataOperations
            Return New ExcelOps.FreeSpireXlsDataOperations(file, mode, options)
        End Function

        Protected Overrides Function _CreateInstanceUninitialized() As ExcelOps.FreeSpireXlsDataOperations
            Return New ExcelOps.FreeSpireXlsDataOperations(ExcelDataOperationsBase.OpenMode.Uninitialized)
        End Function

        <Test>
        Public Sub RejectsUnsupportedExcelOpsHtmlExport()
            CompuMaster.Excel.Test.Data.UnsupportedHtmlExportTest.Verify(CreateInstanceUninitialized())
        End Sub

        <Test>
        Public Sub SpirePdf_ExportsWorkbookAndWorksheet()
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
            Dim workbook = CreateInstance(Nothing, ExcelDataOperationsBase.OpenMode.CreateFile, options)
            Try
                SpirePdfPrintingCases.VerifyPdfExports(workbook, workbook.Workbook)
            Finally
                workbook.Close()
            End Try
        End Sub

        <Test, Explicit("Requires the Microsoft Print to PDF virtual printer. Produces files only.")>
        Public Sub SpirePrint_PrintsWorkbookAndWorksheetToFiles()
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
            Dim workbook = CreateInstance(Nothing, ExcelDataOperationsBase.OpenMode.CreateFile, options)
            Try
                SpirePdfPrintingCases.VerifyVirtualPrinting(workbook, workbook.Workbook)
            Finally
                workbook.Close()
            End Try
        End Sub

        <Test> Public Overrides Sub CopySheetContent()
            ClassicAssert.Throws(Of NotSupportedException)(Sub() MyBase.CopySheetContent())
        End Sub

        Protected Overrides Sub TestInCultureContext_AssignCurrentThreadCulture()
            MyBase.TestInCultureContext_AssignCurrentThreadCulture()
        End Sub

        Protected Overrides Function _CreateInstance(data() As Byte, options As ExcelOps.ExcelDataOperationsOptions) As ExcelOps.FreeSpireXlsDataOperations
            Return New ExcelOps.FreeSpireXlsDataOperations(data, options)
        End Function

        ''' <inheritdoc/>
        Protected Overrides Function ReadFormulaReferenceResult(workbook As ExcelDataOperationsBase, address As ExcelCell) As Object
            Return DirectCast(workbook, FreeSpireXlsDataOperations).Workbook.Worksheets(address.SheetName).
                Range(address.RowIndex + 1, address.ColumnIndex + 1).FormulaValue
        End Function

        Protected Overrides Function _CreateInstance(data As IO.Stream, options As ExcelOps.ExcelDataOperationsOptions) As ExcelOps.FreeSpireXlsDataOperations
            Return New ExcelOps.FreeSpireXlsDataOperations(data, options)
        End Function

    End Class

End Namespace
