Imports CompuMaster.Excel.ExcelOps
Imports NUnit.Framework
Imports NUnit.Framework.Legacy

Namespace ExcelOpsTests.Engines

    Public Class EpplusFreeFixCalcsEditionOpsTest
        Inherits ExcelOpsTestBase(Of ExcelOps.EpplusFreeExcelDataOperations)

        Public Overrides ReadOnly Property ExpectedEngineName As String = "Epplus 4 (LGPL)"

        Protected Overrides Function _CreateInstance(file As String, mode As ExcelOps.ExcelDataOperationsBase.OpenMode, options As ExcelOps.ExcelDataOperationsOptions) As ExcelOps.EpplusFreeExcelDataOperations
            'disableCalculationEngine not required since always disabled calc-module by engine
            Return New ExcelOps.EpplusFreeExcelDataOperations(file, mode, options)
        End Function

        Protected Overrides Function _CreateInstanceUninitialized() As ExcelOps.EpplusFreeExcelDataOperations
            Return New ExcelOps.EpplusFreeExcelDataOperations(ExcelDataOperationsBase.OpenMode.Uninitialized)
        End Function

        <Test> Public Overrides Sub CopySheetContent()
            ClassicAssert.Throws(Of NotSupportedException)(Sub() MyBase.CopySheetContent())
        End Sub

        <TestCase(True)>
        <TestCase(False)>
        Public Sub StructuralChanges_FixCalcsRejectsNonemptyPartialCellShifts(updateReferences As Boolean)
            Dim workbook = Me.CreateInstance(Nothing, ExcelDataOperationsBase.OpenMode.CreateFile,
                New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.DefaultBehaviourOnCreateFile))
            Try
                Dim sheetName = workbook.SheetNames()(0)
                workbook.WriteCellValue(sheetName, 1, 1, 22)
                workbook.AddCells(sheetName, 1, 1, 0, 1, ExcelDataOperationsBase.CellInsertShiftDirection.ShiftCellsRight, updateReferences)
                workbook.RemoveCells(sheetName, 1, 1, 1, 0, ExcelDataOperationsBase.CellRemoveShiftDirection.ShiftCellsUp, updateReferences)
                Assert.Throws(Of NotSupportedException)(Sub() workbook.AddCells(sheetName, 1, 1, 1, 1,
                    ExcelDataOperationsBase.CellInsertShiftDirection.ShiftCellsRight, updateReferences))
                Assert.Throws(Of NotSupportedException)(Sub() workbook.RemoveCells(sheetName, 1, 1, 1, 1,
                    ExcelDataOperationsBase.CellRemoveShiftDirection.ShiftCellsUp, updateReferences))
                Assert.That(workbook.LookupCellValue(Of Integer)(sheetName, 1, 1, FormulaCalculationMode.EngineDefault), [Is].EqualTo(22))
            Finally
                workbook.Close()
            End Try
        End Sub

        ' The older engine can write malformed worksheets after editing a prefixed workbook.
        <Test>
        Public Sub StructuralChanges_DefaultGuardsPrefixedSpreadsheetML()
            Dim source = IO.Path.Combine(IO.Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
            Try
                DatabaseReferenceCoverage.CreateFixture(source, includeCachedResults:=True)
                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
                Dim workbook = Me.CreateInstance(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
                Try
                    Dim failure = Assert.Throws(Of StructuralReferenceCompatibilityException)(Sub() workbook.AddRow("Records", 4, 1, True))
                    Assert.That(failure.Message, Does.Contain("prefixed SpreadsheetML namespace"))
                Finally
                    workbook.Close()
                End Try
            Finally
                IO.File.Delete(source)
            End Try
        End Sub

        Protected Overrides Function _CreateInstance(data() As Byte, options As ExcelOps.ExcelDataOperationsOptions) As ExcelOps.EpplusFreeExcelDataOperations
            'disableCalculationEngine not required since always disabled calc-module by engine
            Return New ExcelOps.EpplusFreeExcelDataOperations(data, options)
        End Function

        Protected Overrides Function _CreateInstance(data As IO.Stream, options As ExcelOps.ExcelDataOperationsOptions) As ExcelOps.EpplusFreeExcelDataOperations
            'disableCalculationEngine not required since always disabled calc-module by engine
            Return New ExcelOps.EpplusFreeExcelDataOperations(data, options)
        End Function

    End Class

End Namespace
