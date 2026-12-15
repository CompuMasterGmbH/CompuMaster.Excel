Imports System.IO
Imports ClosedXML.Excel
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions
Imports DocumentFormat.OpenXml.Packaging
Imports NUnit.Framework

<TestFixture>
Public Class ClosedXmlExcelOpsTest

    <Test>
    Public Sub LookupLastCellIncludesFormattingOutsideTheContentBounds()
        ExcelOpsTests.Engines.ExcelOpsTestBase(Of ClosedXmlExcelDataOperations).VerifyLastCellIncludesFormatting(
            Function(path, options) New ClosedXmlExcelDataOperations(path, OpenMode.OpenExistingFile, options))
    End Sub

    <TestCaseSource(GetType(WorkbookFormatCases), NameOf(WorkbookFormatCases.RoundTrips))>
    Public Sub WorkbookFormatsRoundTrip(sourceExtension As String, targetExtension As String, operation As String, hasVba As Boolean)
        WorkbookFormatCases.RoundTrip(Function(path, options) New ClosedXmlExcelDataOperations(path, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options),
                                      sourceExtension, targetExtension, operation, hasVba)
    End Sub


    Private _directory As String

    <SetUp>
    Public Sub CreateTestDirectory()
        _directory = Path.Combine(Path.GetTempPath(), "ExcelOps-ClosedXml-" & Guid.NewGuid().ToString("N"))
        Directory.CreateDirectory(_directory)
    End Sub

    <TearDown>
    Public Sub RemoveTestDirectory()
        For Each filePath As String In Directory.EnumerateFiles(_directory)
            File.Delete(filePath)
        Next
        Directory.Delete(_directory)
    End Sub

    ' Exercise the normal ExcelOps API and ensure SaveCopyAs leaves the source file untouched.
    <Test>
    Public Sub SaveCopyRoundTripsValuesAndFormulaCaches()
        Dim source = Path.Combine(_directory, "source.xlsx")
        Dim copy = Path.Combine(_directory, "copy.xlsx")
        Using native As New XLWorkbook()
            native.AddWorksheet("Data").Cell("B2").FormulaA1 = "2+3"
            native.SaveAs(source, validate:=False, evaluateFormulae:=True)
        End Using
        Dim original = File.ReadAllBytes(source)
        Dim readOnlyOptions As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {.DisableCalculationEngine = True}
        Using engine As New ClosedXmlExcelDataOperations(source, OpenMode.OpenExistingFile, readOnlyOptions)
            Dim workbook As ExcelDataOperationsBase = engine
            Assert.That(workbook.LookupCellValue(Of Integer)("Data", 1, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(5))
            workbook.WriteCellValue("Data", 0, 0, "edit")
            workbook.WriteCellFormula("Data", 2, 1, "8+9", immediatelyCalculateCellValue:=False)
            workbook.SaveCopyAs(copy, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)

            Assert.That(workbook.FilePath, [Is].EqualTo(source))
            Assert.That(workbook.ReadOnly, [Is].True)
            Assert.Throws(Of ArgumentException)(
                Sub() workbook.SaveCopyAs(Path.Combine(_directory, ".", "source.xlsx"), SaveOptionsForDisabledCalculationEngines.NoReset))
        End Using
        Assert.That(File.ReadAllBytes(source), [Is].EqualTo(original))

        Using input = New MemoryStream(File.ReadAllBytes(copy)),
              engine As New ClosedXmlExcelDataOperations(input, readOnlyOptions)
            Dim workbook As ExcelDataOperationsBase = engine
            Assert.That(input.CanRead, [Is].True)
            Assert.That(workbook.LookupCellValue(Of String)("Data", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("edit"))
            Assert.That(workbook.LookupCellValue(Of Integer)("Data", 1, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(5))
            Assert.That(workbook.HasMissingCachedFormulaResult("Data", 2, 1), [Is].True)
            Assert.Throws(Of FeatureDisabledException)(
                Sub() workbook.LookupCellValue(Of Integer)("Data", 2, 1, FormulaCalculationMode.CalculateIfMissing))
        End Using
    End Sub

    ' Row and column shifts must update references before the workbook is saved.
    <Test>
    Public Sub StructuralEditsUpdateReferencesAndRejectTheAlternateMode()
        Using engine = NewWorkbook()
            Dim workbook As ExcelDataOperationsBase = engine
            workbook.AddSheet("Results")
            workbook.WriteCellValue("Sheet1", 1, 1, 12)
            workbook.WriteCellFormula("Results", 0, 0, "Sheet1!B2*2", immediatelyCalculateCellValue:=False)
            Assert.That(workbook.HasMissingCachedFormulaResult("Results", 0, 0), [Is].True)
            Assert.That(workbook.LookupCellValue(Of Integer)("Results", 0, 0, FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(24))

            Assert.Throws(Of NotSupportedException)(Sub() workbook.AddRow("Sheet1", 0, 1, updateFormulasAndReferences:=False))
            workbook.AddRow("Sheet1", 0, 1, updateFormulasAndReferences:=True)
            workbook.AddColumn("Sheet1", 0, 1, updateFormulasAndReferences:=True)
            Assert.That(workbook.LookupCellFormula("Results", 0, 0), [Is].EqualTo("Sheet1!C3*2"))
            workbook.AddCells("Sheet1", 2, 1, 1, 2, CellInsertShiftDirection.ShiftCellsRight, updateFormulasAndReferences:=True)
            Assert.That(workbook.LookupCellFormula("Results", 0, 0), [Is].EqualTo("Sheet1!E3*2"))
            workbook.RemoveCells("Sheet1", 2, 1, 1, 2, CellRemoveShiftDirection.ShiftCellsLeft, updateFormulasAndReferences:=True)
            Assert.That(workbook.LookupCellFormula("Results", 0, 0), [Is].EqualTo("Sheet1!C3*2"))
            workbook.RenameWorksheet("Sheet1", "New data", updateFormulasAndReferences:=True)
            Assert.That(workbook.LookupCellFormula("Results", 0, 0), [Is].EqualTo("'New data'!C3*2"))
            workbook.RecalculateAll()
            Assert.That(workbook.LookupCellValue(Of Integer)("Results", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(24))
        End Using
    End Sub

    ' Export through the shared ExcelOps entry point and exercise merge, encoding, and cache rules.
    <Test>
    Public Sub HtmlExportHonorsHeadersMergesAndMissingFormulaPolicy()
        Using engine = NewWorkbook()
            Dim workbook As ExcelDataOperationsBase = engine
            workbook.WriteCellValue("Sheet1", 0, 0, "<title>&")
            workbook.MergeCells("Sheet1", 0, 0, 0, 1)
            workbook.WriteCellFormula("Sheet1", 1, 0, "6*7", immediatelyCalculateCellValue:=False)
            Dim options As New HtmlSheetExportOptions With {.TableHeaderRowIndexes = New List(Of Integer) From {0}}
            Assert.Throws(Of MissingCalculatedCellValueException)(
                Sub() workbook.ExportSheetToHtml("Sheet1", options, HtmlDocumentExportParts.TableOnly))
            options.MissingFormulaResultText = "<missing>"
            Dim html = workbook.ExportSheetToHtml("Sheet1", options, HtmlDocumentExportParts.TableOnly).ToString()
            Assert.That(html, Does.Contain("<th rowspan=""1"" colspan=""2"""))
            Assert.That(html, Does.Contain("&lt;title&gt;&amp;"))
            Assert.That(html, Does.Contain("&lt;missing&gt;"))
            options.FormulaCalculationMode = FormulaCalculationMode.CalculateIfMissing
            Assert.That(workbook.ExportSheetToHtml("Sheet1", options).ToString(), Does.Contain(">42</td>"))
            options.FirstColumnIndex = 1
            Assert.Throws(Of ArgumentException)(Sub() workbook.ExportSheetToHtml("Sheet1", options))
        End Using
    End Sub

    ' Sheet visibility, protection, and content copies work through the base class.
    <Test>
    Public Sub SheetStateAndContentCopyUseTheBaseApi()
        Using source = NewWorkbook(), destination = NewWorkbook()
            Dim workbook As ExcelDataOperationsBase = source
            workbook.AddSheet("Data", "Sheet1")
            workbook.SelectSheet(0)
            Assert.That(workbook.SelectedSheetName(), [Is].EqualTo("Data"))
            workbook.HideSheet("Data", stronglyHide:=True)
            Assert.That(workbook.SelectedSheetName(), [Is].EqualTo("Sheet1"))
            workbook.UnhideSheet("Data")
            workbook.ProtectSheet("Data", ProtectionLevel.Standard)
            Assert.Throws(Of WriteIntoLockedCellException)(Sub() workbook.WriteCellValue("Data", 0, 0, "protected"))
            workbook.UnprotectSheet("Data")
            workbook.WriteCellValue("Data", 2, 3, "copied")
            workbook.CopySheetContent("Data", destination, "Copy", CopySheetOption.TargetSheetMustNotExist)
            Assert.That(destination.LookupCellValue(Of String)("Copy", 2, 3, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("copied"))
            workbook.CopySheetContent("Data", destination, "Explicit default", CopySheetOption.TargetSheetMustNotExist, CopySheetContentFormulaMode.EngineDefault)
            Assert.That(destination.LookupCellValue(Of String)("Explicit default", 2, 3, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("copied"))
            Assert.Throws(Of NotSupportedException)(
                Sub() workbook.CopySheetContent("Data", destination, "Unsupported", CopySheetOption.TargetSheetMustNotExist, CopySheetContentFormulaMode.ExcelCompatible))
            Assert.That(destination.SheetNames(), Does.Not.Contain("Unsupported"))
            workbook.RemoveSheet("Data")
            Assert.That(workbook.SheetNames(), [Is].EqualTo({"Sheet1"}))
        End Using
    End Sub

    ' Native sheet copying keeps cell formulas verbatim only when explicitly requested.
    <Test>
    Public Sub WholeSheetCopySupportsPositionAndExplicitFormulaPreservation()
        Using source = NewWorkbook(), destination = NewWorkbook()
            source.AddSheet("Data")
            source.WriteCellValue("Data", 0, 0, 3)
            Dim result = source.CopySheet("Data", destination, 0)
            Assert.That(result.TargetSheetName, [Is].EqualTo("Data"))
            Assert.That(result.TargetSheetIndex, [Is].Zero)
            source.WriteCellFormula("Data", 0, 1, "Data!A1+1", immediatelyCalculateCellValue:=True)

            Assert.Throws(Of NotSupportedException)(Sub() source.CopySheet("Data", destination))
            Assert.That(destination.SheetNames(), [Is].EqualTo({"Data", "Sheet1"}))
            result = source.CopySheet("Data", destination, 1, CopyWorksheetFormulaMode.PreserveFormulas)
            Assert.That(result.TargetSheetName, [Is].EqualTo("Data (2)"))
            Assert.That(destination.SheetNames(), [Is].EqualTo({"Data", "Data (2)", "Sheet1"}))
            Assert.That(destination.LookupCellFormula("Data (2)", 0, 1), [Is].EqualTo("Data!A1+1"))
            Assert.That(destination.HasMissingCachedFormulaResult("Data (2)", 0, 1), [Is].True)
        End Using
    End Sub

    ' Explicitly resetting caches changes the saved file while leaving the live workbook intact.
    <Test>
    Public Sub SaveAsAndReloadRespectCacheResetAndManualCalculation()
        Dim source = Path.Combine(_directory, "workbook.xlsx")
        Using workbook = NewWorkbook()
            workbook.AutoCalculationResetToEnabledForAllSavedWorkbooks = False
            workbook.AutoCalculationEnabledWorkbookSetting = False
            workbook.WriteCellFormula("Sheet1", 0, 0, "20+22", immediatelyCalculateCellValue:=True)
            workbook.SaveAs(source, recalculateWorkbook:=False,
                            SaveOptionsForDisabledCalculationEngines.AlwaysResetCalculatedValuesForForcedCellRecalculation)
            Assert.That(workbook.HasMissingCachedFormulaResult("Sheet1", 0, 0), [Is].False)
            Assert.That(workbook.FilePath, [Is].EqualTo(source))
            workbook.ReloadFromFile()
            Assert.That(workbook.AutoCalculationEnabledWorkbookSetting, [Is].False)
            Assert.That(workbook.HasMissingCachedFormulaResult("Sheet1", 0, 0), [Is].True)
            Assert.That(workbook.LookupCellValue(Of Integer)("Sheet1", 0, 0, FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(42))
            workbook.Save(False, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using workbook As New ClosedXmlExcelDataOperations(source, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            Assert.That(workbook.LookupCellValue(Of Integer)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(42))
        End Using
    End Sub

    ' Verify that VBA copying and explicit removal affect the package part, without running a macro.
    <Test>
    Public Sub MacroEnabledCopiesPreserveVbaUntilExplicitRemoval()
        Dim fixture = Path.Combine(TestContext.CurrentContext.TestDirectory, "test_data", "VbaProject.xlsm")
        Dim macroCopy = Path.Combine(_directory, "macro-copy.xlsm")
        Dim plainCopy = Path.Combine(_directory, "plain-copy.xlsx")
        Dim noReset = SaveOptionsForDisabledCalculationEngines.NoReset
        Using workbook As New ClosedXmlExcelDataOperations(fixture, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            Assert.That(workbook.HasVbaProject, [Is].True)
            Assert.Throws(Of NotSupportedException)(Sub() workbook.SaveCopyAs(plainCopy, False, noReset))
            workbook.SaveCopyAs(macroCopy, False, noReset)
            workbook.RemoveVbaProject()
            Assert.That(workbook.HasVbaProject, [Is].False)
            workbook.SaveCopyAs(plainCopy, False, noReset)
        End Using
        Using source = SpreadsheetDocument.Open(fixture, False), copy = SpreadsheetDocument.Open(macroCopy, False),
              plain = SpreadsheetDocument.Open(plainCopy, False)
            Dim original = source.WorkbookPart.VbaProjectPart
            Dim saved = copy.WorkbookPart.VbaProjectPart
            Assert.That(saved, [Is].Not.Null)
            Using originalData = original.GetStream(), savedData = saved.GetStream(),
                  originalBytes As New MemoryStream(), savedBytes As New MemoryStream()
                originalData.CopyTo(originalBytes)
                savedData.CopyTo(savedBytes)
                Assert.That(savedBytes.ToArray(), [Is].EqualTo(originalBytes.ToArray()))
            End Using
            Assert.That(plain.WorkbookPart.VbaProjectPart, [Is].Null)
        End Using
    End Sub

    ' Chart sheets can be enumerated. Features that would need a chart renderer or reference updater fail explicitly.
    <Test>
    Public Sub ChartSheetsRemainVisibleToEnumeration()
        Dim fixture = Path.Combine(TestContext.CurrentContext.TestDirectory, "test_data", "ChartSheet01.xlsx")
        Using workbook As New ClosedXmlExcelDataOperations(fixture, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            Dim chart = workbook.ChartSheetNames().Single()
            Assert.That(workbook.SheetNames(), Does.Contain(chart))
            Assert.That(workbook.WorkSheetNames(), Does.Not.Contain(chart))
            Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportChartSheet(chart))
            Assert.Throws(Of NotSupportedException)(Sub() workbook.AddRow(workbook.WorkSheetNames()(0), 0, 1, updateFormulasAndReferences:=True))
        End Using
    End Sub

    ' The saved cache must distinguish an empty string, a Boolean and an Excel error from a missing result.
    <Test>
    Public Sub SaveAsPreservesTypedFormulaCaches()
        Dim source = Path.Combine(_directory, "formula-types.xlsx")
        Using workbook = NewWorkbook()
            workbook.WriteCellFormula("Sheet1", 0, 0, """""", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula("Sheet1", 0, 1, "1=2", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula("Sheet1", 0, 2, "1/0", immediatelyCalculateCellValue:=False)
            workbook.WriteCellFormula("Sheet1", 0, 3, """_x0041_""", immediatelyCalculateCellValue:=False)
            workbook.RecalculateAll()
            workbook.SaveAs(source, False, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using workbook As New ClosedXmlExcelDataOperations(source, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            Assert.That(workbook.LookupCellValue(Of String)("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].Empty)
            Assert.That(workbook.LookupCellValue(Of Boolean)("Sheet1", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].False)
            Assert.That(workbook.LookupCellErrorValue("Sheet1", 0, 2), [Is].EqualTo("#DIV/0!"))
            Assert.That(workbook.LookupCellValue(Of String)("Sheet1", 0, 3, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("_x0041_"))
        End Using
    End Sub

    Private Shared Function NewWorkbook() As ClosedXmlExcelDataOperations
        Return New ClosedXmlExcelDataOperations(CStr(Nothing), OpenMode.CreateFile,
                                                New ExcelDataOperationsOptions(WriteProtectionMode.DefaultBehaviourOnCreateFile))
    End Function
End Class
