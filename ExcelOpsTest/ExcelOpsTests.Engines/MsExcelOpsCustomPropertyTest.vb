Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports NUnit.Framework
Imports Operations = CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase

Namespace ExcelOpsTests.Engines

    Partial Public Class MsExcelOpsTest

        <Test>
        Public Sub ExchangesCustomDocumentPropertiesBetweenExcelAndOpenXml()
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            WorkbookCustomPropertyCases.VerifyCustomPropertyRoundTrip(
                Function(path) New OpenXmlExcelDataOperations(path, Operations.OpenMode.OpenExistingFile, options),
                Function(path) CreateInstance(path, Operations.OpenMode.OpenExistingFile, options))
        End Sub

        <Test>
        Public Sub ReadsPropertiesWrittenWithTheNativeExcelApi()
            Dim folder = CreateChartTestDirectory()
            Dim path = System.IO.Path.Combine(folder, "excel-properties.xlsx")
            Dim excel As MsExcelDataOperations = Nothing
            Try
                excel = CreateChartWorkbook()
                Dim properties = excel.Workbook.CustomDocumentProperties
                CallByName(properties, "Add", CallType.Method, "Sample.Culture", False, 4, String.Empty)
                CallByName(properties, "Add", CallType.Method, "Sample.Ready", False, 2, True)
                excel.SaveAs(path, False, Operations.SaveOptionsForDisabledCalculationEngines.NoReset)
                excel.Close()

                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
                Using workbook As New OpenXmlExcelDataOperations(path, Operations.OpenMode.OpenExistingFile, options)
                    Assert.That(workbook.GetCustomPropertyNames(), [Is].EquivalentTo({"Sample.Culture", "Sample.Ready"}))
                    Assert.That(workbook.GetCustomPropertyValue("Sample.Culture"), [Is].EqualTo(String.Empty))
                    Assert.That(workbook.GetCustomPropertyValue("Sample.Missing"), [Is].Null)
                    Assert.That(workbook.GetCustomPropertyValue("Sample.Ready"), [Is].TypeOf(Of Boolean)().And.EqualTo(True))
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                Directory.Delete(folder, True)
            End Try
        End Sub

    End Class
End Namespace
