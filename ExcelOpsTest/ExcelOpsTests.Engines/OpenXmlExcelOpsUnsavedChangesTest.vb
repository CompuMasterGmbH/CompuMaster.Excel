Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports NUnit.Framework

<TestFixture>
Public Class OpenXmlExcelOpsUnsavedChangesTest

    ''' <summary>Verifies that only a successful save of the open workbook clears pending changes.</summary>
    <Test>
    Public Sub SaveCopyAndFailedSaveKeepTheOpenWorkbookDirty()
        Dim folder = Path.Combine(TestContext.CurrentContext.WorkDirectory, "OpenXml-unsaved-" & Guid.NewGuid().ToString("N"))
        Directory.CreateDirectory(folder)
        Dim current = Path.Combine(folder, "Current.xlsx")
        Dim copy = Path.Combine(folder, "Copy.xlsx")
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableInitialCalculation = True
        }
        Try
            Using book As New OpenXmlExcelDataOperations(Nothing, ExcelDataOperationsBase.OpenMode.CreateFile, options)
                Dim operations As ExcelDataOperationsBase = book
                Assert.That(operations.HasUnsavedChanges, [Is].False)

                book.WriteCellValue("Sheet1", 0, 0, "Draft")
                Assert.That(operations.HasUnsavedChanges, [Is].True)
                operations.SaveCopyAs(copy, recalculateWorkbook:=False, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                Assert.That(operations.HasUnsavedChanges, [Is].True)
                Assert.That(Sub() operations.SaveAs(Path.Combine(folder, "Unsupported.txt"), recalculateWorkbook:=False,
                    ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset), Throws.TypeOf(Of NotSupportedException)())
                Assert.That(operations.HasUnsavedChanges, [Is].True)

                operations.SaveAs(current, recalculateWorkbook:=False, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                Assert.That(operations.HasUnsavedChanges, [Is].False)

                book.WriteCellValue("Sheet1", 1, 0, "Second edit to the same part")
                Assert.That(operations.HasUnsavedChanges, [Is].True)
                operations.SaveCopyAs(current, recalculateWorkbook:=False,
                    ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                Assert.That(operations.HasUnsavedChanges, [Is].True)
                Using saved As New OpenXmlExcelDataOperations(current, ExcelDataOperationsBase.OpenMode.OpenExistingFile,
                            New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                    Assert.That(saved.LookupCellValue(Of String)("Sheet1", 1, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("Second edit to the same part"))
                End Using
                operations.AutoCalculationEnabledWorkbookSetting = False
                operations.AutoCalculationResetToEnabledForAllSavedWorkbooks = True
                operations.Save(recalculateWorkbook:=False, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
                Assert.That(operations.HasUnsavedChanges, [Is].False)
                Assert.That(operations.AutoCalculationEnabledWorkbookSetting, [Is].False)

                book.AddSheet("Details")
                Assert.That(operations.HasUnsavedChanges, [Is].True)
                operations.Close()
                Assert.That(operations.HasUnsavedChanges, [Is].Null)
            End Using
        Finally
            File.Delete(copy)
            File.Delete(current)
            Directory.Delete(folder)
        End Try
    End Sub

End Class
