Imports CompuMaster.Excel.ExcelOps
Imports NUnit.Framework
Imports CompuMaster.Excel.Testing
Imports NUnit.Framework.Legacy

Namespace ExcelOpsTests.Engines

    Public Class SpireXlsOpsTest
        Inherits CompuMaster.Excel.Test.ExcelOpsTests.Engines.ExcelOpsTestBase(Of ExcelOps.SpireXlsDataOperations)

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

        Public Overrides ReadOnly Property ExpectedEngineName As String = "Spire.Xls"

        Public Sub New()
            ExcelOps.SpireXlsDataOperations.AllowInstancingForNonLicencedContextForTestingPurposesOnly = True
        End Sub

        <Test>
        Public Sub PreservesCustomDocumentPropertiesAcrossSaveAndReload()
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Dim openWorkbook As Func(Of String, ExcelDataOperationsBase) =
                Function(path) CreateInstance(path, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
            WorkbookCustomPropertyCases.VerifyCustomPropertyRoundTrip(openWorkbook, openWorkbook, allowSpireEvaluationSheet:=True)
        End Sub

        Protected Overrides Function _CreateInstance(file As String, mode As ExcelOps.ExcelDataOperationsBase.OpenMode, options As ExcelOps.ExcelDataOperationsOptions) As ExcelOps.SpireXlsDataOperations
            Return New ExcelOps.SpireXlsDataOperations(file, mode, options)
        End Function

        Protected Overrides Function _CreateInstanceUninitialized() As ExcelOps.SpireXlsDataOperations
            Return New ExcelOps.SpireXlsDataOperations(ExcelDataOperationsBase.OpenMode.Uninitialized)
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

        <SetUp>
        Public Sub Setup()
            ExcelOps.SpireXlsDataOperations.AllowInstancingForNonLicencedContextForTestingPurposesOnly = True
        End Sub

        <Test>
        Public Sub IsLicensedContext()
            'Simulation: license assigned
            ExcelOps.SpireXlsDataOperations.AllowInstancingForNonLicencedContextForTestingPurposesOnly = True
            ClassicAssert.NotNull(Me.CreateInstanceUninitialized)
            ClassicAssert.NotNull(Me.CreateInstance(Nothing, ExcelOps.ExcelDataOperationsBase.OpenMode.CreateFile, New ExcelOps.ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.DefaultBehaviourOnCreateFile)))

            'No license assigned -> instancing must fail
            ExcelOps.SpireXlsDataOperations.AllowInstancingForNonLicencedContextForTestingPurposesOnly = False
            ClassicAssert.Throws(Of System.ComponentModel.LicenseException)(Sub() Me.CreateInstanceUninitialized())
            ClassicAssert.Throws(Of System.ComponentModel.LicenseException)(Sub() Me.CreateInstance(Nothing, ExcelOps.ExcelDataOperationsBase.OpenMode.CreateFile, New ExcelOps.ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.DefaultBehaviourOnCreateFile)))
        End Sub

        <Test>
        Public Sub Utils_IsLicensedContext()
            ClassicAssert.False(CompuMaster.Excel.ExcelOps.Utils.IsLicensedContext)
        End Sub

        Protected Overrides Function _CreateInstance(data() As Byte, options As ExcelOps.ExcelDataOperationsOptions) As ExcelOps.SpireXlsDataOperations
            Return New ExcelOps.SpireXlsDataOperations(data, options)
        End Function

        ''' <inheritdoc/>
        Protected Overrides Function ReadFormulaReferenceResult(workbook As ExcelDataOperationsBase, address As ExcelCell) As Object
            Return DirectCast(workbook, SpireXlsDataOperations).Workbook.Worksheets(address.SheetName).
                Range(address.RowIndex + 1, address.ColumnIndex + 1).FormulaValue
        End Function

        Protected Overrides Function _CreateInstance(data As IO.Stream, options As ExcelOps.ExcelDataOperationsOptions) As ExcelOps.SpireXlsDataOperations
            Return New ExcelOps.SpireXlsDataOperations(data, options)
        End Function

    End Class

End Namespace
