Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports NUnit.Framework

Namespace ExcelOpsTests.Engines
    Partial Public Class MsExcelOpsTest

        <Test>
        Public Sub SharedFormula_InteriorAnchorMatchesExcelValues()
            Dim directory = CreateChartTestDirectory()
            Dim workbookPath = Path.Combine(directory, "shared-anchor.xlsx")
            Dim reference As MsExcelDataOperations = Nothing
            Try
                Using openXml = OpenXmlExcelOpsTest.OpenSharedAnchorFixture("excel")
                    openXml.SaveCopyAs(workbookPath, False, SaveOptionsForDisabledCalculationEngines.NoReset)
                    openXml.RecalculateAll()
                    reference = CreateInstance(workbookPath, OpenMode.OpenExistingFile,
                        New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                    reference.RecalculateAll()
                    For row = 1 To 2
                        For column = 1 To 2
                            Dim calculated = openXml.LookupCellValue(Of Double)("Inputs", row, column, FormulaCalculationMode.UseCachedValueOnly)
                            Dim expected = reference.LookupCellValue(Of Double)("Inputs", row, column, FormulaCalculationMode.EngineDefault)
                            Assert.That(calculated, [Is].EqualTo(expected))
                        Next
                    Next
                End Using
            Finally
                If reference IsNot Nothing AndAlso Not reference.IsClosed Then reference.Close()
                IO.Directory.Delete(directory, True)
            End Try
        End Sub

    End Class
End Namespace
