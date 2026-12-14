Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports NUnit.Framework
Imports Operations = CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase

<TestFixture>
Public Class WorkbookCustomPropertyTest

    <TestCase("EPPlus 4")>
    <TestCase("EPPlus 8")>
    <TestCase("ClosedXML")>
    Public Sub ExchangesCustomDocumentPropertiesWithOpenXml(engine As String)
        WorkbookCustomPropertyCases.VerifyCustomPropertyRoundTrip(AddressOf OpenXml, Function(path) OpenOther(path, engine))
    End Sub

    <Test>
    Public Sub CreatesCustomPropertiesInANewOpenXmlWorkbook()
        Dim path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), Operations.OpenMode.CreateFile, Options())
                Assert.That(workbook.GetCustomPropertyNames(), [Is].Empty)
                workbook.SetCustomPropertyValue("Sample.Culture", String.Empty)
                Assert.That(workbook.HasUnsavedChanges, [Is].True)
                workbook.SaveCopyAs(path, Operations.SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using
            Using package As New CompuMaster.Epplus4.ExcelPackage(New FileInfo(path))
                Assert.That(package.Workbook.Properties.GetCustomPropertyValue("Sample.Culture"), [Is].EqualTo(String.Empty))
            End Using
        Finally
            File.Delete(path)
        End Try
    End Sub

    <Test>
    Public Sub ReadsPropertiesWrittenWithTheNativeEpplusApi()
        Dim path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using package As New CompuMaster.Epplus4.ExcelPackage(New FileInfo(path))
                package.Workbook.Worksheets.Add("Legacy")
                package.Workbook.Properties.SetCustomPropertyValue("Sample.Culture", String.Empty)
                package.Workbook.Properties.SetCustomPropertyValue("Sample.Count", 7)
                package.Save()
            End Using
            Using workbook As New OpenXmlExcelDataOperations(path, Operations.OpenMode.OpenExistingFile, Options())
                Assert.That(workbook.GetCustomPropertyNames(), [Is].EquivalentTo({"Sample.Culture", "Sample.Count"}))
                Assert.That(workbook.GetCustomPropertyValue("Sample.Culture"), [Is].EqualTo(String.Empty))
                Assert.That(workbook.GetCustomPropertyValue("Sample.Missing"), [Is].Null)
                Assert.That(workbook.GetCustomPropertyValue("Sample.Count"), [Is].TypeOf(Of Integer)().And.EqualTo(7))
            End Using
        Finally
            File.Delete(path)
        End Try
    End Sub

    Private Shared Function OpenXml(path As String) As Operations
        Return New OpenXmlExcelDataOperations(path, Operations.OpenMode.OpenExistingFile, Options())
    End Function

    Private Shared Function OpenOther(path As String, engine As String) As Operations
        Select Case engine
            Case "EPPlus 4"
                Return New EpplusFreeExcelDataOperations(path, Operations.OpenMode.OpenExistingFile, Options())
            Case "EPPlus 8"
                EpplusPolyformExcelDataOperations.LicenseContext = New EpplusPolyformExcelDataOperations.EpplusLicenseActivator(
                    OfficeOpenXml.EPPlusLicenseType.NonCommercialPersonal, "Unit Testing ExcelDataOperations")
                Return New EpplusPolyformExcelDataOperations(path, Operations.OpenMode.OpenExistingFile, Options())
            Case "ClosedXML"
                Return New ClosedXmlExcelDataOperations(path, Operations.OpenMode.OpenExistingFile, Options())
            Case Else
                Throw New ArgumentOutOfRangeException(NameOf(engine))
        End Select
    End Function

    Private Shared Function Options() As ExcelDataOperationsOptions
        Return New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
    End Function
End Class
