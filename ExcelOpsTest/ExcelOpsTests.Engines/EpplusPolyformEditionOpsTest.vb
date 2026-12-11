Imports CompuMaster.Excel.ExcelOps
Imports System.IO
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports NUnit.Framework
Imports NUnit.Framework.Legacy

Namespace ExcelOpsTests.Engines

    Public Class EpplusPolyformEditionOpsTest
        Inherits ExcelOpsTestBase(Of ExcelOps.EpplusPolyformExcelDataOperations)

        <TestCase(".xltx")>
        <TestCase(".xltm")>
        Public Sub EncryptedTemplateUsesDestinationFormat(extension As String)
            WorkbookFormatCases.EncryptedTemplateRoundTrip(
                Function(path, options) CreateInstance(path, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options), extension)
        End Sub

        <TestCase(False)>
        <TestCase(True)>
        Public Sub TemplateDeclaredAsDefaultXmlTypeCanBeSavedAsWorkbook(openFromBytes As Boolean)
            WorkbookFormatCases.RoundTrip(
                Function(path, options) If(openFromBytes, CreateInstance(IO.File.ReadAllBytes(path), options),
                    CreateInstance(path, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)),
                ".xltx", ".xlsx", "SaveAs", False, useDefaultContentType:=True)
        End Sub

        Public Sub New()
            AssignLicenseContext()
        End Sub

        Friend Shared Sub AssignLicenseContext()
            ExcelOps.EpplusPolyformExcelDataOperations.LicenseContext = New EpplusPolyformExcelDataOperations.EpplusLicenseActivator(OfficeOpenXml.EPPlusLicenseType.NonCommercialPersonal, "Unit Testing ExcelDataOperations")
        End Sub

        Public Overrides ReadOnly Property ExpectedEngineName As String = "Epplus (Polyform license edition)"

        Protected Overrides Function _CreateInstance(file As String, mode As ExcelOps.ExcelDataOperationsBase.OpenMode, options As ExcelOps.ExcelDataOperationsOptions) As ExcelOps.EpplusPolyformExcelDataOperations
            Return New ExcelOps.EpplusPolyformExcelDataOperations(file, mode, options)
        End Function

        Protected Overrides Function _CreateInstanceUninitialized() As ExcelOps.EpplusPolyformExcelDataOperations
            Return New ExcelOps.EpplusPolyformExcelDataOperations(ExcelDataOperationsBase.OpenMode.Uninitialized)
        End Function

        <Test> Public Overrides Sub CopySheetContent()
            ClassicAssert.Throws(Of NotSupportedException)(Sub() MyBase.CopySheetContent())
        End Sub

        ' Both directions preserve print titles and update direct references across a save and reload.
        <TestCase(True, True, "B3", "B3")>
        <TestCase(True, False, "C2", "C2")>
        <TestCase(False, True, "#REF!", "B2")>
        <TestCase(False, False, "#REF!", "B2")>
        Public Sub StructuralChanges_PolyformPartialShiftRoundTrip(inserting As Boolean, vertical As Boolean,
                                                                   referencedAddress As String, movedAddress As String)
            Dim output = Path.Combine(Path.GetTempPath(), "PolyformStructuralEdit-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Try
                Dim workbook = Me.CreateInstance(Nothing, OpenMode.CreateFile,
                    New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.DefaultBehaviourOnCreateFile))
                Try
                    workbook.CalculationModuleDisabled = True
                    workbook.AddSheet("Data")
                    workbook.AddSheet("Check")
                    Dim data = workbook.Workbook.Worksheets("Data")
                    data.Cells("B2").Value = 22
                    Dim adjacent = If(vertical, "B3", "C2")
                    data.Cells(adjacent).Value = 31
                    data.Cells("D4").Formula = "B2"
                    workbook.Workbook.Worksheets("Check").Cells("A1").Formula = "Data!B2"
                    workbook.Workbook.Names.Add("Input", data.Cells(If(inserting, "B2", adjacent)))
                    data.PrinterSettings.RepeatRows = data.Cells("1:2")
                    data.PrinterSettings.RepeatColumns = data.Cells("A:B")
                    If inserting Then
                        workbook.AddCells("Data", 1, 1, 1, 1, If(vertical, CellInsertShiftDirection.ShiftCellsDown, CellInsertShiftDirection.ShiftCellsRight), True)
                    Else
                        workbook.RemoveCells("Data", 1, 1, 1, 1, If(vertical, CellRemoveShiftDirection.ShiftCellsUp, CellRemoveShiftDirection.ShiftCellsLeft), True)
                    End If
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                Finally
                    workbook.Close()
                End Try
                Using reopened As New OfficeOpenXml.ExcelPackage(New FileInfo(output))
                    Dim data = reopened.Workbook.Worksheets("Data")
                    Assert.That(data.Cells("D4").Formula, [Is].EqualTo(referencedAddress))
                    Assert.That(reopened.Workbook.Worksheets("Check").Cells("A1").Formula, [Is].EqualTo("Data!" & referencedAddress))
                    Assert.That(data.Cells(movedAddress).GetValue(Of Integer)(), [Is].EqualTo(If(inserting, 22, 31)))
                    Dim definedName = reopened.Workbook.Names("Input")
                    Assert.That(definedName.Worksheet.Name, [Is].EqualTo("Data"))
                    Assert.That(definedName.Start.Address, [Is].EqualTo(movedAddress))
                    Assert.That(data.PrinterSettings.RepeatRows.Address, [Is].EqualTo("$1:$2"))
                    Assert.That(data.PrinterSettings.RepeatColumns.Address, [Is].EqualTo("$A:$B"))
                End Using
            Finally
                File.Delete(output)
            End Try
        End Sub

        <Test>
        Public Sub StructuralChanges_PolyformRejectsUnsupportedModeAndInvalidSizes()
            Dim workbook = Me.CreateInstance(Nothing, OpenMode.CreateFile,
                New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.DefaultBehaviourOnCreateFile))
            Try
                Dim sheetName = workbook.SheetNames()(0)
                workbook.WriteCellValue(sheetName, 1, 1, 22)
                workbook.AddCells(sheetName, 1, 1, 0, 1, CellInsertShiftDirection.ShiftCellsDown, True)
                workbook.RemoveCells(sheetName, 1, 1, 1, 0, CellRemoveShiftDirection.ShiftCellsLeft, False)
                Assert.Throws(Of NotSupportedException)(Sub() workbook.AddCells(sheetName, 1, 1, 1, 1, CellInsertShiftDirection.ShiftCellsDown, False))
                Assert.Throws(Of NotSupportedException)(Sub() workbook.RemoveCells(sheetName, 1, 1, 1, 1, CellRemoveShiftDirection.ShiftCellsLeft, False))
                Assert.That(Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.AddCells(sheetName, 1, 1, -1, 0,
                    CellInsertShiftDirection.ShiftCellsDown, True)).ParamName, [Is].EqualTo("rows"))
                Assert.That(Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.RemoveCells(sheetName, 1, 16383, 1, 2,
                    CellRemoveShiftDirection.ShiftCellsLeft, True)).ParamName, [Is].EqualTo("columns"))
                Assert.That(workbook.LookupCellValue(Of Integer)(sheetName, 1, 1, FormulaCalculationMode.EngineDefault), [Is].EqualTo(22))
            Finally
                workbook.Close()
            End Try
        End Sub

        <Test>
        Public Sub StructuralChanges_PolyformGuardsTableFilterDifferences()
            Dim source = TestEnvironment.FullPathOfExistingTestFile("test_data", StructuralReferenceCoverage.FixtureName)
            Dim workbook = Me.CreateInstance(source, OpenMode.OpenExistingFile,
                New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
            Try
                Dim table = workbook.Workbook.Worksheets("Data").Tables("Sales")
                Dim initialFilter = table.AutoFilter.Address.Address
                Dim failure = Assert.Throws(Of StructuralReferenceCompatibilityException)(
                    Sub() workbook.AddCells("Data", 4, 1, 1, 3, CellInsertShiftDirection.ShiftCellsDown, True))
                Assert.That(failure.Message, Does.Contain("filter range"))
                Assert.That(table.Address.Address, [Is].EqualTo("B3:D7"))
                Assert.That(table.AutoFilter.Address.Address, [Is].EqualTo(initialFilter))
            Finally
                workbook.Close()
            End Try
        End Sub

        Protected Overrides Function _CreateInstance(data() As Byte, options As ExcelOps.ExcelDataOperationsOptions) As ExcelOps.EpplusPolyformExcelDataOperations
            Return New ExcelOps.EpplusPolyformExcelDataOperations(data, options)
        End Function

        Protected Overrides Function _CreateInstance(data As IO.Stream, options As ExcelOps.ExcelDataOperationsOptions) As ExcelOps.EpplusPolyformExcelDataOperations
            Return New ExcelOps.EpplusPolyformExcelDataOperations(data, options)
        End Function

    End Class

End Namespace
