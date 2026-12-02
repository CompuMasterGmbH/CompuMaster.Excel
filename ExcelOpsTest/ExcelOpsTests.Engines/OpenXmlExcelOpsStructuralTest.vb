Imports System.IO
Imports System.IO.Compression
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions
Imports CompuMaster.Excel.Test.ExcelOpsTests.Engines
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports DocumentFormat.OpenXml.Validation
Imports NUnit.Framework
Imports ChartXml = DocumentFormat.OpenXml.Drawing.Charts

Partial Public Class OpenXmlExcelOpsTest

    Private Const DataSheet As String = "O'Brien Data"
    Private Const DataQualifier As String = "'O''Brien Data'!"

    <Test>
    Public Sub EmbeddedChartPlacementReferenceMatchesExcel(<Values(True, False)> vertical As Boolean,
        <Values("DeleteBefore", "DeleteAfter", "DeleteInside", "DeleteAll", "InsertBefore", "InsertInside", "InsertAfter")> operation As String)
        Dim source = TestEnvironment.FullPathOfExistingTestFile("test_data", EmbeddedChartReferenceCoverage.FixtureName)
        Dim output = Path.Combine(_directory, "chart-placement.xlsx")
        Using workbook As New OpenXmlExcelDataOperations(source, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            Assert.That(EmbeddedChartReferenceCoverage.CompareWithExcel(workbook, output, vertical, operation), [Is].Empty)
        End Using
        If operation = "DeleteAll" Then
            Using document = SpreadsheetDocument.Open(output, False)
                Dim placement = StructuralReferenceCoverage.WorksheetFor(document.WorkbookPart, "Dashboard").DrawingsPart
                Assert.That(placement.ChartParts.Count(), [Is].EqualTo(3), "Excel retains the collapsed chart on this worksheet.")
            End Using
        End If
    End Sub

    <Test>
    Public Sub CopyingAWorksheetAfterAnUnsavedChartDeletionTransfersOnlyItsSurvivingCharts()
        Dim source = Path.Combine(_directory, "blank-chart-placement.xlsx")
        File.Copy(TestEnvironment.FullPathOfExistingTestFile("test_data", EmbeddedChartReferenceCoverage.FixtureName), source)
        Using document = SpreadsheetDocument.Open(source, True)
            Dim worksheet = StructuralReferenceCoverage.WorksheetFor(document.WorkbookPart, "Dashboard").Worksheet
            worksheet.GetFirstChild(Of SheetData)().RemoveAllChildren(Of Row)()
            worksheet.SheetDimension.Reference = "A1"
        End Using
        Dim output = Path.Combine(_directory, "copied-chart-placement.xlsx")
        Using original As New OpenXmlExcelDataOperations(source, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly)),
              destination As New OpenXmlExcelDataOperations(Nothing, OpenMode.CreateFile, New ExcelDataOperationsOptions(WriteProtectionMode.DefaultBehaviourOnCreateFile))
            original.RemoveRows("Dashboard", 2, 6, True)
            original.CopySheet("Dashboard", destination, CopyWorksheetFormulaMode.PreserveFormulas)
            destination.SaveAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using document = SpreadsheetDocument.Open(output, False)
            Dim drawing = StructuralReferenceCoverage.WorksheetFor(document.WorkbookPart, "Dashboard").DrawingsPart
            Assert.That(drawing.WorksheetDrawing.ChildElements.Count, [Is].EqualTo(2))
            Assert.That(drawing.ChartParts.Count(), [Is].EqualTo(2))
        End Using
    End Sub

    <Test>
    Public Sub EmbeddedChartPlacementRequiresOptInForAnUnverifiedColumnWidth()
        Dim source = Path.Combine(_directory, "unverified-chart-font.xlsx")
        Dim output = Path.Combine(_directory, "unverified-chart-font-edited.xlsx")
        File.Copy(TestEnvironment.FullPathOfExistingTestFile("test_data", EmbeddedChartReferenceCoverage.FixtureName), source)
        Using document = SpreadsheetDocument.Open(source, True)
            document.WorkbookPart.WorkbookStylesPart.Stylesheet.Fonts.Elements(Of Font)().First().FontName.Val = "Arial"
        End Using
        Dim options As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly)
        Using workbook As New OpenXmlExcelDataOperations(source, OpenMode.OpenExistingFile, options)
            Dim failure = Assert.Throws(Of StructuralReferenceCompatibilityException)(Sub() workbook.AddColumn("Dashboard", 3, 1, True))
            Assert.That(failure.Message, Does.Contain("Normal font"))
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Assert.That(HashFile(output), [Is].EqualTo(HashFile(source)))
        options.AllowKnownStructuralReferenceDifferences = True
        Using workbook As New OpenXmlExcelDataOperations(source, OpenMode.OpenExistingFile, options)
            Assert.DoesNotThrow(Sub() workbook.AddColumn("Dashboard", 3, 1, True))
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using document = SpreadsheetDocument.Open(output, False)
            Assert.That(StructuralReferenceCoverage.WorksheetFor(document.WorkbookPart, "Dashboard").DrawingsPart.ChartParts.Count(),
                        [Is].EqualTo(3))
        End Using
    End Sub

    ' The reference strings cover whole-row and whole-column insertions and deletions as Excel stores them.
    <Test>
    Public Sub ShiftsRowsAndColumnsAndUpdatesReferencesAcrossSheets()
        Dim source = Path.Combine(_directory, "structure.xlsx")
        Dim output = Path.Combine(_directory, "structure-edited.xlsx")
        CreateStructuralWorkbook(source,
            {ValueCell("A1", 5), ValueCell("B2", 2), ValueCell("C3", 3), FormulaCell("E4", "SUM($B2:C$3)+A1"), ValueCell("A6", 9)},
            {FormulaCell("A1", "SUM(" & DataQualifier & "$B$2:$C$3)"),
             FormulaCell("A2", DataQualifier & "A1+" & DataQualifier & "$C$3"),
             FormulaCell("A3", "A1+SUM(" & DataQualifier & "$B:$C," & DataQualifier & "$2:$3)"),
             FormulaCell("A4", "LOG10 (100)+1E3+" & DataQualifier & "A1+N(""" & DataQualifier & "C3 """"literal"""""")")},
            New DefinedName(DataQualifier & "$B$2:$C$3") With {.Name = "DataBlock"},
            New DefinedName("$B$2") With {.Name = "LocalInput", .LocalSheetId = 0UI})

        Using workbook As New OpenXmlExcelDataOperations(source, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            workbook.AddRow(DataSheet, 2, 2, True)
            workbook.AddColumn(DataSheet, 2, 1, True)
            Assert.That(workbook.LookupCellFormula(DataSheet, 5, 5), [Is].EqualTo("SUM($B2:D$5)+A1"))
            Assert.That(workbook.LookupCellFormula("Check", 0, 0), [Is].EqualTo("SUM(" & DataQualifier & "$B$2:$D$5)"))
            Assert.That(workbook.LookupCellFormula("Check", 2, 0), [Is].EqualTo("A1+SUM(" & DataQualifier & "$B:$D," & DataQualifier & "$2:$5)"))

            workbook.RemoveRows(DataSheet, 0, 1, True)
            workbook.RemoveColumns(DataSheet, 3, 1, True)
            Assert.That(workbook.LookupCellFormula(DataSheet, 4, 4), [Is].EqualTo("SUM($B1:C$4)+#REF!"))
            Assert.That(workbook.LookupCellFormula("Check", 1, 0), [Is].EqualTo(DataQualifier & "#REF!+" & DataQualifier & "#REF!"))
            Assert.That(workbook.LookupCellFormula("Check", 2, 0), [Is].EqualTo("A1+SUM(" & DataQualifier & "$B:$C," & DataQualifier & "$1:$4)"))
            Assert.That(workbook.LookupCellFormula("Check", 3, 0), [Is].EqualTo(
                "LOG10 (100)+1E3+" & DataQualifier & "#REF!+N(""" & DataQualifier & "C3 """"literal"""""")"))
            Assert.That(workbook.LookupCellValue(Of Integer)(DataSheet, 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(2))
            Assert.That(workbook.LookupCellValue(Of Integer)(DataSheet, 6, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(9))
            Assert.Throws(Of MissingCalculatedCellValueException)(Sub() workbook.LookupCellValueAsObject("Check", 0, 0, FormulaCalculationMode.UseCachedValueOnly))
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using

        Using document = SpreadsheetDocument.Open(output, False)
            Dim workbook = document.WorkbookPart.Workbook
            Assert.That(workbook.DefinedNames.Elements(Of DefinedName)().Select(Function(item) item.Text),
                        [Is].EqualTo({DataQualifier & "$B$1:$C$4", "$B$1"}))
            Assert.That(workbook.CalculationProperties.CalculationMode.Value, [Is].EqualTo(CalculateModeValues.Manual))
            Assert.That(workbook.CalculationProperties.FullCalculationOnLoad.Value, [Is].True)
            Assert.That(document.WorkbookPart.CalculationChainPart, [Is].Null)
            Dim dataPart = DirectCast(document.WorkbookPart.GetPartById("rIdData"), WorksheetPart)
            Assert.That(dataPart.Worksheet.SheetDimension.Reference.Value, [Is].EqualTo("A1:E7"))
            Assert.That(dataPart.Worksheet.Descendants(Of Cell)().Where(Function(cell) cell.CellFormula IsNot Nothing).
                        Select(Function(cell) cell.CellValue), [Is].All.Null)
            Assert.That(New OpenXmlValidator().Validate(document).Select(Function(item) item.Description), [Is].Empty)
        End Using
        Using workbook As New OpenXmlExcelDataOperations(output, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            Assert.That(workbook.LookupCellFormula(DataSheet, 4, 4), [Is].EqualTo("SUM($B1:C$4)+#REF!"))
            Assert.Throws(Of MissingCalculatedCellValueException)(Sub() workbook.LookupCellValueAsObject("Check", 2, 0, FormulaCalculationMode.UseCachedValueOnly))
        End Using
        Using before = ZipFile.OpenRead(source), after = ZipFile.OpenRead(output)
            For Each entry In before.Entries.Where(Function(item) item.FullName.Contains("sheet3") OrElse item.FullName.StartsWith("docProps/", StringComparison.Ordinal) OrElse item.FullName.StartsWith("xl/drawings/", StringComparison.Ordinal) OrElse item.FullName.StartsWith("xl/media/", StringComparison.Ordinal))
                Assert.That(ReadBytes(after.GetEntry(entry.FullName).Open()), [Is].EqualTo(ReadBytes(entry.Open())), entry.FullName)
            Next
        End Using
    End Sub

    ' Excel accepts leading zeros in row references and clips ranges that cross the grid edge.
    <Test>
    Public Sub HandlesReferenceSpellingAndTheWorksheetBoundary()
        Dim source = Path.Combine(_directory, "reference-boundary.xlsx")
        CreateStructuralWorkbook(source, {ValueCell("A1", 5)},
            {FormulaCell("A1", DataQualifier & "$A$0000001"),
             FormulaCell("A2", DataQualifier & "B1048576"),
             FormulaCell("A3", "SUM(" & DataQualifier & "B1048575:B1048576)"),
             FormulaCell("A4", "SUM(" & DataQualifier & "B1048574:B1048576)")})
        Using workbook As New OpenXmlExcelDataOperations(source, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            workbook.AddRow(DataSheet, 0, 1, True)
            Assert.That(workbook.LookupCellFormula("Check", 0, 0), [Is].EqualTo(DataQualifier & "$A$2"))
            Assert.That(workbook.LookupCellFormula("Check", 1, 0), [Is].EqualTo(DataQualifier & "#REF!"))
            Assert.That(workbook.LookupCellFormula("Check", 2, 0), [Is].EqualTo("SUM(" & DataQualifier & "B1048576:B1048576)"))
            Assert.That(workbook.LookupCellFormula("Check", 3, 0), [Is].EqualTo("SUM(" & DataQualifier & "B1048575:B1048576)"))
        End Using
    End Sub

    ' Excel leaves references spanning outside a partial shift's strip intact.
    <TestCase(True)>
    <TestCase(False)>
    Public Sub UpdatesOnlyRangesEntirelyInsideTheShiftedStrip(vertical As Boolean)
        Dim source = Path.Combine(_directory, "cell-shift.xlsx")
        Dim output = Path.Combine(_directory, "cell-shift-edited.xlsx")
        Dim range = If(vertical, "$B2:B$4", "B$2:$D2")
        Dim movedRange = If(vertical, "$B3:B$5", "C$2:$E2")
        Dim shortenedRange = If(vertical, "$B3:B$4", "C$2:$D2")
        Dim firstMovedAddress = If(vertical, "$B3", "C$2")
        Dim removedAddress = If(vertical, "$B2", "B$2")
        Dim initialFormulaAddress = If(vertical, "B4", "D2")
        Dim movedFormulaAddress = If(vertical, "B5", "E2")
        Dim unaffectedAddress = If(vertical, "C2", "B3")
        CreateStructuralWorkbook(source, {ValueCell("B2", 2), FormulaCell(initialFormulaAddress, removedAddress & "+A1"), ValueCell(unaffectedAddress, 19)},
            {FormulaCell("A1", "SUM(" & DataQualifier & range & ")"),
             FormulaCell("A2", "SUM(" & DataQualifier & "A1:C3)"),
             FormulaCell("A3", DataQualifier & removedAddress),
             FormulaCell("A4", "SUM(" & DataQualifier & "B:B," & DataQualifier & "2:2)")})
        Using workbook As New OpenXmlExcelDataOperations(source, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            workbook.AddCells(DataSheet, 1, 1, 1, 1,
                If(vertical, CellInsertShiftDirection.ShiftCellsDown, CellInsertShiftDirection.ShiftCellsRight), True)
            Assert.That(workbook.LookupCellFormula(DataSheet, New ExcelCell(DataSheet, movedFormulaAddress, ExcelCell.ValueTypes.All).RowIndex,
                                                  New ExcelCell(DataSheet, movedFormulaAddress, ExcelCell.ValueTypes.All).ColumnIndex),
                        [Is].EqualTo(firstMovedAddress & "+A1"))
            Assert.That(workbook.LookupCellFormula("Check", 0, 0), [Is].EqualTo("SUM(" & DataQualifier & movedRange & ")"))
            Assert.That(workbook.LookupCellFormula("Check", 1, 0), [Is].EqualTo("SUM(" & DataQualifier & "A1:C3)"))
            Assert.That(workbook.LookupCellFormula("Check", 3, 0), [Is].EqualTo("SUM(" & DataQualifier & "B:B," & DataQualifier & "2:2)"))
            workbook.RemoveCells(DataSheet, If(vertical, 2, 1), If(vertical, 1, 2), 1, 1,
                If(vertical, CellRemoveShiftDirection.ShiftCellsUp, CellRemoveShiftDirection.ShiftCellsLeft), True)
            Assert.That(workbook.LookupCellFormula(DataSheet, If(vertical, 3, 1), If(vertical, 1, 3)), [Is].EqualTo("#REF!+A1"))
            Assert.That(workbook.LookupCellFormula("Check", 0, 0), [Is].EqualTo("SUM(" & DataQualifier & shortenedRange & ")"))
            Assert.That(workbook.LookupCellFormula("Check", 2, 0), [Is].EqualTo(DataQualifier & "#REF!"))
            Assert.That(workbook.LookupCellValue(Of Integer)(New ExcelCell(DataSheet, unaffectedAddress, ExcelCell.ValueTypes.All), FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(19))
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using workbook As New OpenXmlExcelDataOperations(output, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            Assert.That(workbook.LookupCellFormula("Check", 0, 0), [Is].EqualTo("SUM(" & DataQualifier & shortenedRange & ")"))
        End Using
    End Sub

    ' Sheet names can appear in references, error operands, defined names and string literals.
    <TestCase("NewData", "NewData!")>
    <TestCase("O'Brien's Numbers", "'O''Brien''s Numbers'!")>
    <TestCase("XFD1", "'XFD1'!")>
    <TestCase("A01", "'A01'!")>
    <TestCase(" ", "' '!")>
    Public Sub RenamesAWorksheetAndItsExplicitQualifiers(newName As String, newQualifier As String)
        Dim source = Path.Combine(_directory, "rename.xlsx")
        Dim output = Path.Combine(_directory, "renamed.xlsx")
        Dim reference = "SUM(" & DataQualifier & "B1:" & DataQualifier & "B2)+" & DataQualifier & "#REF!"
        Dim literal = "+N(""" & DataQualifier & "B1"")"
        CreateStructuralWorkbook(source, {FormulaCell("B2", "B1+Check!A2")},
            {FormulaCell("A1", reference & literal)},
            New DefinedName(DataQualifier & "$B1") With {.Name = "RelativeInput"},
            New DefinedName("$B$1") With {.Name = "LocalInput", .LocalSheetId = 0UI})

        Using engine As New OpenXmlExcelDataOperations(source, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            Dim workbook As ExcelDataOperationsBase = engine
            Assert.Throws(Of NotSupportedException)(Sub() workbook.RenameWorksheet(DataSheet, newName, False))
            Assert.Throws(Of ArgumentException)(Sub() workbook.RenameWorksheet(DataSheet, "CHECK", True))
            Assert.Throws(Of ArgumentException)(Sub() workbook.RenameWorksheet(DataSheet, "Bad?Name", True))
            workbook.RenameWorksheet("o'brien data", newName, True)
            Assert.That(workbook.LookupCellFormula(newName, 1, 1), [Is].EqualTo("B1+Check!A2"))
            Assert.That(workbook.LookupCellFormula("Check", 0, 0), [Is].EqualTo(
                "SUM(" & newQualifier & "B1:" & newQualifier & "B2)+" & newQualifier & "#REF!" & literal))
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using

        Using document = SpreadsheetDocument.Open(output, False)
            Dim workbook = document.WorkbookPart.Workbook
            Assert.That(workbook.Sheets.Elements(Of Sheet)().Select(Function(item) item.Name.Value), [Is].EqualTo({newName, "Check", "Unrelated"}))
            Assert.That(workbook.DefinedNames.Elements(Of DefinedName)().Select(Function(item) item.Text),
                        [Is].EqualTo({newQualifier & "$B1", "$B$1"}))
        End Using
    End Sub

    <Test>
    Public Sub WorkbookReferences_UpdatesLocalReferencesAndPreservesTheExternalLink()
        WorkbookReferenceCoverage.CopyPair(_directory)
        Dim source = Path.Combine(_directory, WorkbookReferenceCoverage.TargetName)
        Dim output = Path.Combine(_directory, "edited.xlsx")
        Dim linkedFile = Path.Combine(_directory, WorkbookReferenceCoverage.SourceName)
        Dim sourceHash = HashFile(linkedFile)
        Using workbook As New OpenXmlExcelDataOperations(source, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            WorkbookReferenceCoverage.EditTarget(workbook)
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using

        Dim differences = WorkbookReferenceCoverage.CompareEditedTargetWithExcel(output)
        Assert.That(differences, [Is].Empty, String.Join(Environment.NewLine, differences))
        Assert.That(HashFile(linkedFile), [Is].EqualTo(sourceHash))
        Using before = ZipFile.OpenRead(source), after = ZipFile.OpenRead(output)
            For Each entry In before.Entries.Where(Function(item) item.FullName.StartsWith("xl/externalLinks/", StringComparison.Ordinal))
                Assert.That(ReadBytes(after.GetEntry(entry.FullName).Open()), [Is].EqualTo(ReadBytes(entry.Open())), entry.FullName)
            Next
        End Using
    End Sub

    <Test>
    Public Sub WorkbookReferences_RenamesAndDeletesLocallyWithTheExternalFileMissing()
        Dim target = TestEnvironment.FullPathOfExistingTestFile("test_data", WorkbookReferenceCoverage.TargetName)
        Dim localCopy = Path.Combine(_directory, WorkbookReferenceCoverage.TargetName)
        File.Copy(target, localCopy)
        Using workbook As New OpenXmlExcelDataOperations(localCopy, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            workbook.RenameWorksheet(WorkbookReferenceCoverage.LocalSheet, WorkbookReferenceCoverage.RemoteSheet, True)
            workbook.RemoveRows(WorkbookReferenceCoverage.RemoteSheet, 0, 1, True)
            workbook.RemoveColumns(WorkbookReferenceCoverage.RemoteSheet, 0, 1, True)
            Assert.That(workbook.LookupCellFormula(WorkbookReferenceCoverage.ChecksSheet, 1, 0),
                [Is].EqualTo("SUM('Remote Data'!$A1:A$2,'[1]Remote Data'!$B$2:$B$3)"))
        End Using
    End Sub

    ' The link follows the workbook identity even when a local worksheet has the same name.
    <Test>
    Public Sub WorkbookSession_UpdatesAllAttachedDependentsAndTheirExternalCaches()
        WorkbookReferenceCoverage.CopyPair(_directory)
        Dim sourcePath = Path.Combine(_directory, WorkbookReferenceCoverage.SourceName)
        Dim firstPath = Path.Combine(_directory, WorkbookReferenceCoverage.TargetName)
        Dim secondPath = Path.Combine(_directory, "second.xlsx")
        Dim output = Path.Combine(_directory, "saved-links.xlsx")
        Using document = SpreadsheetDocument.Open(firstPath, True)
            Dim book = document.WorkbookPart.Workbook
            If book.DefinedNames Is Nothing Then book.DefinedNames = New DefinedNames()
            book.DefinedNames.Append(New DefinedName("'[1]Remote Data'!$B$2:B3") With {.Name = "RemoteMixed"})
        End Using
        File.Copy(firstPath, secondPath)
        Dim sourceName = WorkbookReferenceCoverage.RemoteSheet
        Dim updatedName = "O'Brien source"
        Dim checks = WorkbookReferenceCoverage.ChecksSheet
        Dim options As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly)
        Using session As New OpenXmlWorkbookSession(),
              source As New OpenXmlExcelDataOperations(sourcePath, OpenMode.OpenExistingFile, options),
              first As New OpenXmlExcelDataOperations(firstPath, OpenMode.OpenExistingFile, options),
              second As New OpenXmlExcelDataOperations(secondPath, OpenMode.OpenExistingFile, options)
            first.RenameWorksheet(WorkbookReferenceCoverage.LocalSheet, sourceName, True)
            session.Attach(source)
            session.Attach(first)
            session.Attach(second)
            source.AddRow(sourceName, 1, 1, True)
            Assert.That(first.LookupCellFormula(checks, 0, 0), [Is].EqualTo("'[1]Remote Data'!$B$3"))
            Assert.That(second.LookupCellFormula(checks, 0, 0), [Is].EqualTo("'[1]Remote Data'!$B$3"))
            Assert.That(session.Detach(second), [Is].True)
            source.RenameWorksheet(sourceName, updatedName, True)
            Assert.That(first.LookupCellFormula(checks, 1, 0),
                        [Is].EqualTo("SUM('Remote Data'!$B2:B$3,'[1]O''Brien source'!$B$3:$B$4)"))
            Assert.That(second.LookupCellFormula(checks, 0, 0), [Is].EqualTo("'[1]Remote Data'!$B$3"))
            Assert.That(first.HasMissingCachedFormulaResult(checks, 0, 0), [Is].True)
            first.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using document = SpreadsheetDocument.Open(output, False)
            Dim mixed = document.WorkbookPart.Workbook.DefinedNames.Elements(Of DefinedName)().Single(Function(item) item.Name.Value = "RemoteMixed")
            Assert.That(mixed.Text, [Is].EqualTo("'[1]O''Brien source'!$B$3:B3"))
            Dim external = document.WorkbookPart.ExternalWorkbookParts.Single().ExternalLink.GetFirstChild(Of ExternalBook)()
            Assert.That(external.SheetNames.GetFirstChild(Of SheetName)().Val.Value, [Is].EqualTo("O'Brien source"))
            Dim cached = external.SheetDataSet.Descendants(Of ExternalCell)()
            Assert.That(cached.Select(Function(cell) cell.CellReference.Value), [Is].EqualTo({"B3", "B4"}))
            Assert.That(cached.Select(Function(cell) cell.Xstring.Text), [Is].EqualTo({"11", "13"}))
        End Using
    End Sub

    ' These addresses were verified in saved workbooks from desktop Excel with both workbooks open.
    <TestCase("AddRow", "$B$3", "$B$3:$B$4")>
    <TestCase("AddColumn", "$C$2", "$C$2:$C$3")>
    <TestCase("RemoveRows", "#REF!", "$B$2:$B$2")>
    <TestCase("RemoveColumns", "#REF!", "#REF!")>
    <TestCase("AddDown", "$B$3", "$B$3:$B$4")>
    <TestCase("AddRight", "$C$2", "$B$2:$B$3")>
    <TestCase("RemoveUp", "#REF!", "$B$2:$B$2")>
    <TestCase("RemoveLeft", "#REF!", "$B$3:$B$3")>
    Public Sub WorkbookSession_TracksSourceEditsOnlyInOpenAttachedWorkbooks(operation As String, cellReference As String, rangeReference As String)
        Const externalQualifier As String = "'[1]Remote Data'!"
        Const mixedFormulaPrefix As String = "SUM('Local Data'!$B2:B$3,"
        Dim checks = WorkbookReferenceCoverage.ChecksSheet
        Dim remote = WorkbookReferenceCoverage.RemoteSheet
        WorkbookReferenceCoverage.CopyPair(_directory)
        Dim sourcePath = Path.Combine(_directory, WorkbookReferenceCoverage.SourceName)
        Dim targetPath = Path.Combine(_directory, WorkbookReferenceCoverage.TargetName)
        Dim closedPath = Path.Combine(_directory, "closed-target.xlsx")
        Dim unattachedPath = Path.Combine(_directory, "unattached-target.xlsx")
        Dim output = Path.Combine(_directory, "edited-target.xlsx")
        File.Copy(targetPath, closedPath)
        File.Copy(targetPath, unattachedPath)
        Dim originalTargetHash = HashFile(targetPath)
        Dim writeOptions As New ExcelDataOperationsOptions(WriteProtectionMode.ReadWrite)

        Using session As New OpenXmlWorkbookSession(),
              source As New OpenXmlExcelDataOperations(sourcePath, OpenMode.OpenExistingFile, writeOptions),
              target = OpenStructuralWorkbook(targetPath),
              closed = OpenStructuralWorkbook(closedPath),
              unattached = OpenStructuralWorkbook(unattachedPath)
            session.Attach(source)
            session.Attach(target)
            session.Attach(closed)
            closed.Close()
            Select Case operation
                Case "AddRow"
                    source.AddRow(remote, 1, 1, True)
                Case "AddColumn"
                    source.AddColumn(remote, 1, 1, True)
                Case "RemoveRows"
                    source.RemoveRows(remote, 1, 1, True)
                Case "RemoveColumns"
                    source.RemoveColumns(remote, 1, 1, True)
                Case "AddDown"
                    source.AddCells(remote, 1, 1, 1, 1, CellInsertShiftDirection.ShiftCellsDown, True)
                Case "AddRight"
                    source.AddCells(remote, 1, 1, 1, 1, CellInsertShiftDirection.ShiftCellsRight, True)
                Case "RemoveUp"
                    source.RemoveCells(remote, 1, 1, 1, 1, CellRemoveShiftDirection.ShiftCellsUp, True)
                Case "RemoveLeft"
                    source.RemoveCells(remote, 1, 1, 1, 1, CellRemoveShiftDirection.ShiftCellsLeft, True)
                Case Else
                    Assert.Fail("Unexpected structural test operation " & operation)
            End Select

            Assert.That(target.LookupCellFormula(checks, 0, 0), [Is].EqualTo(externalQualifier & cellReference))
            Assert.That(target.LookupCellFormula(checks, 1, 0), [Is].EqualTo(mixedFormulaPrefix & externalQualifier & rangeReference & ")"))
            Assert.That(target.HasMissingCachedFormulaResult(checks, 0, 0), [Is].True)
            Assert.That(unattached.LookupCellFormula(checks, 0, 0), [Is].EqualTo(externalQualifier & "$B$2"))
            target.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
            source.Save(SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using

        Assert.That(HashFile(targetPath), [Is].EqualTo(originalTargetHash))
        Assert.That(HashFile(closedPath), [Is].EqualTo(originalTargetHash))
        Assert.That(HashFile(unattachedPath), [Is].EqualTo(originalTargetHash))
        Using reopened = OpenStructuralWorkbook(output)
            Assert.That(reopened.LookupCellFormula(checks, 0, 0), [Is].EqualTo(externalQualifier & cellReference))
            Assert.That(reopened.LookupCellFormula(checks, 1, 0), [Is].EqualTo(mixedFormulaPrefix & externalQualifier & rangeReference & ")"))
        End Using
        Using reopened = OpenStructuralWorkbook(closedPath)
            Assert.That(reopened.LookupCellFormula(checks, 0, 0), [Is].EqualTo(externalQualifier & "$B$2"))
        End Using
    End Sub

    ' Excel trims a deleted edge when the remaining cells still form one rectangle.
    <TestCase(False, "B2:C3", "$B$2:$C$5", "$B$4:$C$5")>
    <TestCase(False, "B4:B6", "$B$2:$B$5", "$B$2:$B$3")>
    <TestCase(False, "B3", "$B$2:$B$5", "$B$2:$B$5")>
    <TestCase(False, "B2:B3", "$B$2:$C$5", "$B$2:$C$5")>
    <TestCase(True, "B2", "$B$2:$E$2", "$C$2:$E$2")>
    <TestCase(True, "E2", "$B$2:$E$2", "$B$2:$D$2")>
    <TestCase(True, "C2", "$B$2:$E$2", "$B$2:$E$2")>
    Public Sub PartialCellDeletionTrimsOnlyEntireRangeEdges(vertical As Boolean, selection As String,
                                                            initialReference As String, expectedReference As String)
        Dim source = Path.Combine(_directory, "partial-range-deletion.xlsx")
        Dim output = Path.Combine(_directory, "partial-range-deletion-saved.xlsx")
        CreateStructuralWorkbook(source, {ValueCell("B2", 7)}, {FormulaCell("A1", "SUM(" & DataQualifier & initialReference & ")")},
            New DefinedName(DataQualifier & initialReference) With {.Name = "InputRange"})
        Dim area As New ExcelRange(DataSheet, selection)
        Using workbook = OpenStructuralWorkbook(source)
            workbook.RemoveCells(DataSheet, area.AddressStart.RowIndex, area.AddressStart.ColumnIndex,
                area.AddressEnd.RowIndex - area.AddressStart.RowIndex + 1, area.AddressEnd.ColumnIndex - area.AddressStart.ColumnIndex + 1,
                If(vertical, CellRemoveShiftDirection.ShiftCellsUp, CellRemoveShiftDirection.ShiftCellsLeft), True)
            Assert.That(workbook.LookupCellFormula("Check", 0, 0), [Is].EqualTo("SUM(" & DataQualifier & expectedReference & ")"))
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using document = SpreadsheetDocument.Open(output, False)
            Assert.That(document.WorkbookPart.Workbook.DefinedNames.Elements(Of DefinedName)().Single().Text,
                        [Is].EqualTo(DataQualifier & expectedReference))
        End Using
    End Sub

    ' The second edit sees the moved filter in the current unsaved table definition.
    <TestCase(False)>
    <TestCase(True)>
    Public Sub StructuralReference_UpdatesTableFiltersAcrossSuccessiveColumnEdits(keepsNumericFilter As Boolean)
        Dim source = Path.Combine(_directory, "filtered-table.xlsx")
        Dim output = Path.Combine(_directory, "filtered-table-edited.xlsx")
        File.Copy(TestEnvironment.FullPathOfExistingTestFile("test_data", StructuralReferenceCoverage.FixtureName), source)
        Using document = SpreadsheetDocument.Open(source, True)
            Dim data = StructuralReferenceCoverage.WorksheetFor(document.WorkbookPart, "Data")
            Dim table = data.TableDefinitionParts.Single().Table
            Dim filter = table.GetFirstChild(Of AutoFilter)()
            filter.Append(New FilterColumn(New Filters(New Filter With {.Val = "2"})) With {.ColumnId = 1UI})
            If keepsNumericFilter Then
                Dim comparison As New CustomFilter With {.Operator = FilterOperatorValues.GreaterThan, .Val = "3"}
                filter.Append(New FilterColumn(New CustomFilters(comparison)) With {.ColumnId = 2UI})
                For Each cell In data.Worksheet.Descendants(Of Cell)().Where(
                    Function(item) {"D4", "D5", "D6"}.Contains(item.CellReference.Value))
                    cell.CellFormula = Nothing
                    cell.CellValue = New CellValue(If(cell.CellReference.Value = "D5", "2", "8"))
                    cell.StyleIndex = Nothing
                Next
            End If
            For Each row In data.Worksheet.GetFirstChild(Of SheetData)().Elements(Of Row)().Where(
                Function(item) item.RowIndex.Value = 4UI OrElse item.RowIndex.Value = 7UI)
                row.Hidden = True
            Next
        End Using
        Using editor As New OpenXmlExcelDataOperations(source, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            editor.AddColumn("Data", 2, 1, True)
            editor.RemoveColumns("Data", 3, 1, True)
            Assert.That(editor.LookupCellFormula("Checks", 13, 0), [Is].EqualTo("SUM(#REF!)"))
            editor.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using document = SpreadsheetDocument.Open(output, False)
            Dim data = StructuralReferenceCoverage.WorksheetFor(document.WorkbookPart, "Data")
            Dim table = data.TableDefinitionParts.Single().Table
            Dim filter = table.GetFirstChild(Of AutoFilter)()
            Assert.That(filter.Reference.Value, [Is].EqualTo("B3:D6"))
            Dim filterColumns = filter.Elements(Of FilterColumn)().Select(Function(item) item.ColumnId.Value).ToArray()
            Assert.That(filterColumns, [Is].EqualTo(If(keepsNumericFilter, {2UI}, Array.Empty(Of UInteger)())))
            Dim hidden = data.Worksheet.GetFirstChild(Of SheetData)().Elements(Of Row)().
                Where(Function(row) If(row.Hidden?.Value, False)).Select(Function(row) row.RowIndex.Value)
            Assert.That(hidden, [Is].EqualTo(If(keepsNumericFilter, {5UI, 7UI}, {7UI})))
        End Using
    End Sub

    <Test>
    Public Sub WorkbookSession_UpdatesAnExternalReferenceInACalculatedTableColumn()
        Dim sourcePath = Path.Combine(_directory, WorkbookReferenceCoverage.SourceName)
        Dim targetPath = Path.Combine(_directory, "linked-table.xlsx")
        Dim output = Path.Combine(_directory, "saved-table.xlsx")
        File.Copy(TestEnvironment.FullPathOfExistingTestFile("test_data", WorkbookReferenceCoverage.SourceName), sourcePath)
        File.Copy(TestEnvironment.FullPathOfExistingTestFile("test_data", StructuralReferenceCoverage.FixtureName), targetPath)
        Using document = SpreadsheetDocument.Open(targetPath, True)
            Dim book = document.WorkbookPart
            book.Workbook.ExternalReferences = New ExternalReferences()
            AddMoveTestLink(book, sourcePath, WorkbookReferenceCoverage.RemoteSheet)
            Dim sheet = StructuralReferenceCoverage.WorksheetFor(book, "PlainTable")
            Dim table = sheet.TableDefinitionParts.Single().Table
            Dim column = table.GetFirstChild(Of TableColumns)().Elements(Of TableColumn)().Last()
            column.CalculatedColumnFormula.Text = "C4*'[1]Remote Data'!$B$2"
            For row = 4 To 6
                Dim address = "D" & row
                Dim cell = sheet.Worksheet.Descendants(Of Cell)().Single(Function(item) item.CellReference.Value = address)
                cell.CellFormula = New CellFormula("C" & row & "*'[1]Remote Data'!$B$2")
            Next
        End Using
        Dim options As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly)
        Using session As New OpenXmlWorkbookSession(),
              source As New OpenXmlExcelDataOperations(sourcePath, OpenMode.OpenExistingFile, options),
              dependent As New OpenXmlExcelDataOperations(targetPath, OpenMode.OpenExistingFile, options)
            session.Attach(source)
            session.Attach(dependent)
            source.AddRow(WorkbookReferenceCoverage.RemoteSheet, 1, 1, True)
            Assert.That(dependent.LookupCellFormula("PlainTable", 3, 3), [Is].EqualTo("C4*'[1]Remote Data'!$B$3"))
            dependent.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using document = SpreadsheetDocument.Open(output, False)
            Dim table = StructuralReferenceCoverage.WorksheetFor(document.WorkbookPart, "PlainTable").TableDefinitionParts.Single().Table
            Dim column = table.GetFirstChild(Of TableColumns)().Elements(Of TableColumn)().Last()
            Assert.That(table.Reference.Value, [Is].EqualTo("B3:D6"))
            Assert.That(column.CalculatedColumnFormula.Text, [Is].EqualTo("C4*'[1]Remote Data'!$B$3"))
        End Using
    End Sub

    <Test>
    Public Sub WorkbookSession_RejectsAnUnsupportedDependentBeforeChangingAnyWorkbook()
        WorkbookReferenceCoverage.CopyPair(_directory)
        Dim sourcePath = Path.Combine(_directory, WorkbookReferenceCoverage.SourceName)
        Dim targetPath = Path.Combine(_directory, WorkbookReferenceCoverage.TargetName)
        Dim output = Path.Combine(_directory, "source-unchanged.xlsx")
        Dim options As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly)
        Using session As New OpenXmlWorkbookSession(),
              source As New OpenXmlExcelDataOperations(sourcePath, OpenMode.OpenExistingFile, options),
              target As New OpenXmlExcelDataOperations(targetPath, OpenMode.OpenExistingFile, options)
            session.Attach(source)
            session.Attach(target)
            target.WriteCellFormula(WorkbookReferenceCoverage.ChecksSheet, 3, 0, "A1#", False)
            Assert.Throws(Of NotSupportedException)(Sub() source.AddRow(WorkbookReferenceCoverage.RemoteSheet, 1, 1, True))
            Assert.That(target.LookupCellFormula(WorkbookReferenceCoverage.ChecksSheet, 0, 0), [Is].EqualTo("'[1]Remote Data'!$B$2"))
            source.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Assert.That(HashFile(output), [Is].EqualTo(HashFile(sourcePath)))
    End Sub

    <Test>
    Public Sub ThreeDimensionalReferencesKeepTheirCoordinatesAndFollowEndpointRenames()
        Dim source = Path.Combine(_directory, "sheet-spans.xlsx")
        CreateStructuralWorkbook(source, {ValueCell("B2", 5)},
            {FormulaCell("A1", "SUM('O''Brien Data:Unrelated'!$B$2:$C$4)"),
             FormulaCell("A2", "SUM(Check:Unrelated!B2)"),
             FormulaCell("A3", "SUM('O''Brien Data:Unrelated'!$B:$C)+B2")})
        Using workbook = OpenStructuralWorkbook(source)
            workbook.AddRow(DataSheet, 0, 1, True)
            workbook.AddColumn("Check", 1, 1, True)
            Assert.That(workbook.LookupCellFormula("Check", 0, 0), [Is].EqualTo("SUM('O''Brien Data:Unrelated'!$B$2:$C$4)"))
            Assert.That(workbook.LookupCellFormula("Check", 2, 0), [Is].EqualTo("SUM('O''Brien Data:Unrelated'!$B:$C)+C2"))
            workbook.RenameWorksheet(DataSheet, "Beginning", True)
            workbook.RenameWorksheet("Unrelated", "O'Brien end", True)
            Assert.That(workbook.LookupCellFormula("Check", 0, 0), [Is].EqualTo("SUM('Beginning:O''Brien end'!$B$2:$C$4)"))
            Assert.That(workbook.LookupCellFormula("Check", 1, 0), [Is].EqualTo("SUM('Check:O''Brien end'!B2)"))
        End Using
    End Sub

    <TestCase("SUM('O''Brien Data:Missing'!B2)")>
    <TestCase("SUM(Check:Check!B2)")>
    <TestCase("'C:\Temp\[External.xlsx]Data'!B2")>
    <TestCase("[1]Remote!B2")>
    <TestCase("'[1]Remote Data'!B2")>
    <TestCase("SUM(Table1[Amount])")>
    <TestCase(DataQualifier & "B2#")>
    <TestCase("_xlfn.ANCHORARRAY(" & DataQualifier & "B2)")>
    Public Sub UnsupportedFormulaReferencesLeaveTheWorkbookByteIdentical(formula As String)
        Dim source = Path.Combine(_directory, "unsupported.xlsx")
        Dim output = Path.Combine(_directory, "unchanged.xlsx")
        CreateStructuralWorkbook(source, {FormulaCell("B2", "A1")}, {FormulaCell("A1", formula)})
        Using workbook As New OpenXmlExcelDataOperations(source, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            Assert.Throws(Of NotSupportedException)(Sub() workbook.AddRow(DataSheet, 0, 1, True))
            Assert.Throws(Of NotSupportedException)(Sub() workbook.RenameWorksheet(DataSheet, "Data", True))
            Assert.That(workbook.LookupCellFormula(DataSheet, 1, 1), [Is].EqualTo("A1"))
            Assert.That(workbook.LookupCellValue(Of Integer)(DataSheet, 1, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(42))
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Assert.That(HashFile(output), [Is].EqualTo(HashFile(source)))
    End Sub

    <TestCase("UnscopedDefinedName")>
    <TestCase("ConditionalFormatting")>
    <TestCase("GroupedFormula")>
    <TestCase("RowExtension")>
    <TestCase("GridOverflow")>
    Public Sub UnsupportedStructureLeavesPreviouslyStagedChangesUnapplied(feature As String)
        Dim source = Path.Combine(_directory, "unsupported-structure.xlsx")
        Dim output = Path.Combine(_directory, "unchanged-structure.xlsx")
        Dim address = If(feature = "GridOverflow", "B1048576", "B2")
        CreateStructuralWorkbook(source, {FormulaCell(address, "A1")}, {FormulaCell("A1", DataQualifier & address)})
        Using document = SpreadsheetDocument.Open(source, True)
            Dim part = document.WorkbookPart
            Dim worksheet = DirectCast(part.GetPartById("rIdData"), WorksheetPart).Worksheet
            Select Case feature
                Case "UnscopedDefinedName"
                    part.Workbook.DefinedNames = New DefinedNames(New DefinedName("B2") With {.Name = "RelativeInput"})
                Case "ConditionalFormatting"
                    Dim other = DirectCast(part.GetPartById("rIdCheck"), WorksheetPart).Worksheet
                    other.AddChild(New ConditionalFormatting())
                Case "RowExtension"
                    Dim other = DirectCast(part.GetPartById("rIdCheck"), WorksheetPart).Worksheet
                    other.GetFirstChild(Of SheetData)().GetFirstChild(Of Row)().Append(New ExtensionList())
                Case "GroupedFormula"
                    Dim formula = worksheet.Descendants(Of CellFormula)().Single()
                    formula.FormulaType = CellFormulaValues.Array
                    formula.Reference = "B2:B3"
            End Select
        End Using

        Using workbook As New OpenXmlExcelDataOperations(source, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            If feature = "GridOverflow" Then
                Assert.Throws(Of InvalidOperationException)(Sub() workbook.AddRow(DataSheet, 0, 1, True))
            Else
                Assert.Throws(Of NotSupportedException)(Sub() workbook.AddRow(DataSheet, 0, 1, True))
            End If
            Assert.That(workbook.LookupCellFormula("Check", 0, 0), [Is].EqualTo(DataQualifier & address))
            Assert.That(workbook.LookupCellValue(Of Integer)("Check", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(42))
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Assert.That(HashFile(output), [Is].EqualTo(HashFile(source)))
    End Sub

    <Test>
    Public Sub StructuralReference_DefinedNameShiftsKeepTheRelativeCoordinates()
        Dim source = Path.Combine(_directory, "relative-names.xlsx")
        Dim output = Path.Combine(_directory, "shifted-names.xlsx")
        CreateStructuralWorkbook(source, {ValueCell("D4", 4)}, {FormulaCell("A1", "SUM(MixedInput)")},
            New DefinedName(DataQualifier & "D4:F5") With {.Name = "RelativeInput"},
            New DefinedName(DataQualifier & "$D$4:F5") With {.Name = "MixedInput"},
            New DefinedName(DataQualifier & "D$4:F$5") With {.Name = "FixedRows"},
            New DefinedName("$D4:$F5") With {.Name = "LocalColumns", .LocalSheetId = 0UI})
        Using workbook As New OpenXmlExcelDataOperations(source, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly))
            workbook.AddCells(DataSheet, 3, 3, 1, 1, CellInsertShiftDirection.ShiftCellsDown, True)
            workbook.AddColumn(DataSheet, 3, 1, True)
            Assert.That(workbook.LookupCellFormula("Check", 0, 0), [Is].EqualTo("SUM(MixedInput)"))
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using document = SpreadsheetDocument.Open(output, False)
            Assert.That(document.WorkbookPart.Workbook.DefinedNames.Elements(Of DefinedName)().Select(Function(item) item.Text),
                [Is].EqualTo({DataQualifier & "D4:F5", DataQualifier & "$E$5:F5", DataQualifier & "D$4:F$5", "$E4:$G5"}))
        End Using
    End Sub

    <Test>
    Public Sub DeletingASpillAnchorClearsItsRemainingGeneratedCells()
        Dim source = Path.Combine(_directory, "dynamic-array.xlsx")
        Dim anchor = FormulaCell("B2", "_xlfn.SEQUENCE(3)")
        anchor.CellFormula.FormulaType = CellFormulaValues.Array
        anchor.CellFormula.Reference = "B2:B4"
        anchor.CellMetaIndex = 1UI
        CreateStructuralWorkbook(source, {anchor, ValueCell("B3", 2), ValueCell("B4", 3), ValueCell("B5", 7)},
            {FormulaCell("A1", "SUM(_xlfn.ANCHORARRAY(" & DataQualifier & "B2))")})
        Using document = SpreadsheetDocument.Open(source, True)
            Dim part = document.WorkbookPart.AddNewPart(Of CellMetadataPart)()
            Using output As New StreamWriter(part.GetStream(FileMode.Create, FileAccess.Write))
                output.Write(<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                                      xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">
                                 <metadataTypes count="1"><metadataType name="XLDAPR" cellMeta="1"/></metadataTypes>
                                 <futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">
                                     <xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>
                                 </ext></extLst></bk></futureMetadata>
                                 <cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>
                             </metadata>.ToString())
            End Using
        End Using
        Using workbook = OpenStructuralWorkbook(source)
            workbook.RemoveRows(DataSheet, 1, 1, True)
            Assert.That(workbook.IsEmptyCell(DataSheet, 1, 1), [Is].True)
            Assert.That(workbook.IsEmptyCell(DataSheet, 2, 1), [Is].True)
            Assert.That(workbook.LookupCellValue(Of Integer)(DataSheet, 3, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(7))
            Assert.That(workbook.LookupCellFormula("Check", 0, 0), [Is].EqualTo("SUM(_xlfn.ANCHORARRAY(" & DataQualifier & "#REF!))"))
        End Using
    End Sub

    ' Empty edits preserve cell coordinates, cached results and the calculation chain.
    <TestCase(True)>
    <TestCase(False)>
    Public Sub EmptyStructuralEditsLeaveTheWorkbookByteIdentical(updateReferences As Boolean)
        Dim source = Path.Combine(_directory, "empty-structural-edits.xlsx")
        Dim output = Path.Combine(_directory, "empty-structural-edits-saved.xlsx")
        CreateStructuralWorkbook(source, {ValueCell("B2", 7)}, {FormulaCell("A1", DataQualifier & "B2")})

        Using workbook = OpenStructuralWorkbook(source)
            workbook.AddColumn(DataSheet, 1, 0, updateReferences)
            workbook.AddRow(DataSheet, 1, 0, updateReferences)
            workbook.RemoveColumns(DataSheet, 1, 0, updateReferences)
            workbook.RemoveRows(DataSheet, 1, 0, updateReferences)
            workbook.AddCells(DataSheet, 1, 1, 0, 1, CellInsertShiftDirection.ShiftCellsRight, updateReferences)
            workbook.AddCells(DataSheet, 1, 1, 1, 0, CellInsertShiftDirection.ShiftCellsDown, updateReferences)
            workbook.RemoveCells(DataSheet, 1, 1, 0, 1, CellRemoveShiftDirection.ShiftCellsLeft, updateReferences)
            workbook.RemoveCells(DataSheet, 1, 1, 1, 0, CellRemoveShiftDirection.ShiftCellsUp, updateReferences)

            Assert.That(workbook.LookupCellValue(Of Integer)("Check", 0, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(42))
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Assert.That(HashFile(output), [Is].EqualTo(HashFile(source)))
    End Sub

    ' Argument errors must occur before any formulas or saved results change.
    <TestCase(True)>
    <TestCase(False)>
    Public Sub InvalidStructuralEditRequestsLeaveTheWorkbookByteIdentical(updateReferences As Boolean)
        Dim source = Path.Combine(_directory, "invalid-structural-edits.xlsx")
        Dim output = Path.Combine(_directory, "invalid-structural-edits-saved.xlsx")
        CreateStructuralWorkbook(source, {ValueCell("B2", 7)}, {FormulaCell("A1", DataQualifier & "B2")})

        Using workbook = OpenStructuralWorkbook(source)
            Assert.That(Assert.Throws(Of ArgumentNullException)(Sub() workbook.AddColumn(Nothing, 1, 1, updateReferences)).ParamName, [Is].EqualTo("sheetName"))
            Assert.That(Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.RemoveRows("Missing", 1, 1, True)).ParamName, [Is].EqualTo("sheetName"))
            Assert.That(Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.AddColumn(DataSheet, -1, 1, True)).ParamName, [Is].EqualTo("columnIndex"))
            Assert.That(Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.AddRow(DataSheet, 1048576, 1, True)).ParamName, [Is].EqualTo("rowIndex"))
            Assert.That(Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.RemoveColumns(DataSheet, 16384, 1, True)).ParamName, [Is].EqualTo("startColumnIndex"))
            Assert.That(Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.RemoveRows(DataSheet, -1, 1, True)).ParamName, [Is].EqualTo("startRowIndex"))
            Assert.That(Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.AddColumn(DataSheet, 1, -1, True)).ParamName, [Is].EqualTo("columns"))
            Assert.That(Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.RemoveRows(DataSheet, 1, -1, True)).ParamName, [Is].EqualTo("rows"))
            Assert.That(Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.AddRow(DataSheet, 1048575, 2, True)).ParamName, [Is].EqualTo("rows"))
            Assert.That(Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.RemoveColumns(DataSheet, 16383, Integer.MaxValue, True)).ParamName, [Is].EqualTo("columns"))
            Assert.That(Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.AddCells(DataSheet, 1, 1, 0, -1, CellInsertShiftDirection.ShiftCellsDown, True)).ParamName, [Is].EqualTo("columns"))
            Assert.That(Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.RemoveCells(DataSheet, 1, 1, -1, 0, CellRemoveShiftDirection.ShiftCellsLeft, True)).ParamName, [Is].EqualTo("rows"))
            Assert.That(Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.AddCells(DataSheet, 1, 16383, 1, 2, CellInsertShiftDirection.ShiftCellsDown, True)).ParamName, [Is].EqualTo("columns"))
            Assert.That(Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.RemoveCells(DataSheet, 1048575, 1, 2, 1, CellRemoveShiftDirection.ShiftCellsLeft, True)).ParamName, [Is].EqualTo("rows"))
            Assert.That(Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.AddCells(DataSheet, 1, 1, 1, 1, CType(2, CellInsertShiftDirection), updateReferences)).ParamName, [Is].EqualTo("shiftDirection"))
            Assert.That(Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.RemoveCells(DataSheet, 1, 1, 1, 1, CType(2, CellRemoveShiftDirection), updateReferences)).ParamName, [Is].EqualTo("shiftDirection"))

            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Assert.That(HashFile(output), [Is].EqualTo(HashFile(source)))
    End Sub

    ' The obsolete overload still dispatches through the base API with Open XML's reference-update mode.
    <Test>
    Public Sub LegacyRemoveRowsUpdatesReferences()
        Dim source = Path.Combine(_directory, "legacy-structural-edit.xlsx")
        CreateStructuralWorkbook(source, {ValueCell("B2", 7)}, {FormulaCell("A1", DataQualifier & "B2")})
        Using workbook = OpenStructuralWorkbook(source)
            Dim operations As ExcelDataOperationsBase = workbook
#Disable Warning BC40000
            operations.RemoveRows(DataSheet, 0, 1)
#Enable Warning BC40000
            Assert.That(workbook.LookupCellFormula("Check", 0, 0), [Is].EqualTo(DataQualifier & "B1"))
        End Using
    End Sub

    ' These expectations are from XLSX copies saved by desktop Excel after editing the same fixture.
    <TestCase("InsertBefore", "Data!$2:$2,Data!$B:$B", "Data!$C$2:$D$4")>
    <TestCase("RemoveColumn", "Data!$1:$1,Data!#REF!", "Data!$A$1:$B$3")>
    <TestCase("RemoveRow", "Data!#REF!,Data!$A:$A", "Data!$B$1:$C$2")>
    <TestCase("RemoveBoth", "Data!#REF!,Data!#REF!", "Data!$A$1:$B$2")>
    <TestCase("InsertRight", "Data!$1:$1,Data!$A:$A", "Data!$B$1:$C$3")>
    <TestCase("InsertDown", "Data!$1:$1,Data!$A:$A", "Data!$B$1:$C$3")>
    <TestCase("RemoveLeft", "Data!$1:$1,Data!$A:$A", "Data!$B$1:$C$3")>
    <TestCase("RemoveUp", "Data!$1:$1,Data!$A:$A", "Data!$B$1:$C$3")>
    Public Sub StructuralEditsPreserveExcelPrintTitleSemantics(operation As String, expectedTitles As String, expectedRange As String)
        Const sheetName As String = "Data"
        Dim source = TestEnvironment.FullPathOfExistingTestFile("test_data", "StructuralChangesFormulaReferences.xlsx")
        Dim output = Path.Combine(_directory, "print-titles-edited.xlsx")
        Using workbook = OpenStructuralWorkbook(source)
            Select Case operation
                Case "InsertBefore"
                    workbook.AddColumn(sheetName, 0, 1, True)
                    workbook.AddRow(sheetName, 0, 1, True)
                Case "RemoveColumn"
                    workbook.RemoveColumns(sheetName, 0, 1, True)
                Case "RemoveRow"
                    workbook.RemoveRows(sheetName, 0, 1, True)
                Case "RemoveBoth"
                    workbook.RemoveColumns(sheetName, 0, 1, True)
                    workbook.RemoveRows(sheetName, 0, 1, True)
                Case "InsertRight"
                    workbook.AddCells(sheetName, 0, 0, 2, 2, CellInsertShiftDirection.ShiftCellsRight, True)
                Case "InsertDown"
                    workbook.AddCells(sheetName, 0, 0, 2, 2, CellInsertShiftDirection.ShiftCellsDown, True)
                Case "RemoveLeft"
                    workbook.RemoveCells(sheetName, 0, 0, 2, 2, CellRemoveShiftDirection.ShiftCellsLeft, True)
                Case "RemoveUp"
                    workbook.RemoveCells(sheetName, 0, 0, 2, 2, CellRemoveShiftDirection.ShiftCellsUp, True)
                Case Else
                    Assert.Fail("Unexpected test operation " & operation)
            End Select
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using

        Using document = SpreadsheetDocument.Open(output, False)
            Dim names = document.WorkbookPart.Workbook.DefinedNames.Elements(Of DefinedName)()
            Dim titles = names.Single(Function(item) item.Name.Value = "_xlnm.Print_Titles")
            Assert.That(titles.LocalSheetId.Value, [Is].EqualTo(0UI))
            Assert.That(titles.Text, [Is].EqualTo(expectedTitles))
            Dim globalRange = names.Single(Function(item) item.Name.Value = "DataValues")
            Assert.That(globalRange.LocalSheetId, [Is].Null)
            Assert.That(globalRange.Text, [Is].EqualTo(expectedRange))
        End Using
    End Sub

    ' Excel moves, expands or contracts a multi-row and multi-column title on the edited worksheet.
    <TestCase(True, 0, 1, "$C:$F", "$3:$6")>
    <TestCase(True, 1, 1, "$C:$F", "$3:$6")>
    <TestCase(True, 2, 2, "$B:$G", "$2:$7")>
    <TestCase(True, 5, 1, "$B:$E", "$2:$5")>
    <TestCase(False, 0, 1, "$A:$D", "$1:$4")>
    <TestCase(False, 1, 1, "$B:$D", "$2:$4")>
    <TestCase(False, 2, 2, "$B:$C", "$2:$3")>
    <TestCase(False, 4, 1, "$B:$D", "$2:$4")>
    <TestCase(False, 5, 1, "$B:$E", "$2:$5")>
    <TestCase(False, 0, 3, "$A:$B", "$1:$2")>
    <TestCase(False, 3, 3, "$B:$C", "$2:$3")>
    <TestCase(False, 1, 4, "#REF!", "#REF!")>
    Public Sub WholeAxisEditsResizeMultiRowAndColumnPrintTitles(inserting As Boolean, startIndex As Integer, count As Integer,
                                                                expectedColumns As String, expectedRows As String)
        Const titleName As String = "_xlnm.Print_Titles"
        Const originalTitles As String = DataQualifier & "$B:$E," & DataQualifier & "$2:$5"
        Const otherTitles As String = "Check!$B:$E,Check!$2:$5"
        Dim source = Path.Combine(_directory, "multi-print-titles.xlsx")
        Dim output = Path.Combine(_directory, "resized-print-titles.xlsx")
        CreateStructuralWorkbook(source, {ValueCell("B2", 7)}, {FormulaCell("A1", DataQualifier & "B2")},
            New DefinedName(originalTitles) With {.Name = titleName, .LocalSheetId = 0UI},
            New DefinedName(otherTitles) With {.Name = titleName, .LocalSheetId = 1UI})
        Using workbook = OpenStructuralWorkbook(source)
            If inserting Then
                workbook.AddRow(DataSheet, startIndex, count, True)
                workbook.AddColumn(DataSheet, startIndex, count, True)
            Else
                workbook.RemoveRows(DataSheet, startIndex, count, True)
                workbook.RemoveColumns(DataSheet, startIndex, count, True)
            End If
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using

        Using reopened = SpreadsheetDocument.Open(output, False)
            Dim titles = reopened.WorkbookPart.Workbook.DefinedNames.Elements(Of DefinedName)().
                Where(Function(item) item.Name.Value = titleName).ToDictionary(Function(item) item.LocalSheetId.Value, Function(item) item.Text)
            Assert.That(titles(0UI), [Is].EqualTo(DataQualifier & expectedColumns & "," & DataQualifier & expectedRows))
            Assert.That(titles(1UI), [Is].EqualTo(otherTitles))
        End Using
    End Sub

    ' A shift can reach the last grid position, but must reject displacing an occupied cell beyond it.
    <Test>
    Public Sub StructuralInsertionsStopAtTheGridEdge()
        Dim source = Path.Combine(_directory, "grid-edge.xlsx")
        Dim output = Path.Combine(_directory, "grid-edge-edited.xlsx")
        CreateStructuralWorkbook(source, {ValueCell("XFC1", 19), ValueCell("A1048575", 17)},
            {FormulaCell("A1", DataQualifier & "XFC1"), FormulaCell("A2", DataQualifier & "A1048575")})

        Using workbook = OpenStructuralWorkbook(source)
            workbook.AddColumn(DataSheet, 16382, 1, True)
            workbook.AddRow(DataSheet, 1048574, 1, True)
            Assert.Throws(Of InvalidOperationException)(Sub() workbook.AddColumn(DataSheet, 16383, 1, True))
            Assert.Throws(Of InvalidOperationException)(Sub() workbook.AddRow(DataSheet, 1048575, 1, True))
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using

        Using workbook = OpenStructuralWorkbook(output)
            Assert.That(workbook.LookupCellValue(Of Integer)(DataSheet, 0, 16383, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(19))
            Assert.That(workbook.LookupCellValue(Of Integer)(DataSheet, 1048575, 0, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(17))
            Assert.That(workbook.LookupCellFormula("Check", 0, 0), [Is].EqualTo(DataQualifier & "XFD1"))
            Assert.That(workbook.LookupCellFormula("Check", 1, 0), [Is].EqualTo(DataQualifier & "A1048576"))
        End Using
    End Sub

    ' A structural edit can move a formula cell while keeping every operand at its original address.
    <TestCase("AddRow", "B3", "C4")>
    <TestCase("AddColumn", "C2", "D3")>
    <TestCase("RemoveRow", "B1", "C2")>
    <TestCase("RemoveColumn", "A2", "B3")>
    <TestCase("ShiftDown", "B3", "C4")>
    <TestCase("ShiftRight", "C2", "D3")>
    <TestCase("ShiftUp", "B1", "C2")>
    <TestCase("ShiftLeft", "A2", "B3")>
    Public Sub StructuralEditsCanKeepExistingReferences(operation As String, movedInput As String, movedFormula As String)
        Const localFormula As String = "SUM(B2,$B$2)"
        Const crossSheetFormula As String = DataQualifier & "B2"
        Const rangeDefinition As String = DataQualifier & "$B$2:$C$3"
        Const printTitles As String = DataQualifier & "$2:$2," & DataQualifier & "$B:$B"
        Dim source = Path.Combine(_directory, "preserve-references.xlsx")
        Dim output = Path.Combine(_directory, "preserve-references-edited.xlsx")
        CreateStructuralWorkbook(source, {ValueCell("B2", 7), FormulaCell("C3", localFormula)}, {FormulaCell("A1", crossSheetFormula)},
            New DefinedName(rangeDefinition) With {.Name = "InputRange"},
            New DefinedName(printTitles) With {.Name = "_xlnm.Print_Titles", .LocalSheetId = 0UI})

        Using workbook = OpenStructuralWorkbook(source)
            Select Case operation
                Case "AddRow"
                    workbook.AddRow(DataSheet, 1, 1, False)
                Case "AddColumn"
                    workbook.AddColumn(DataSheet, 1, 1, False)
                Case "RemoveRow"
                    workbook.RemoveRows(DataSheet, 0, 1, False)
                Case "RemoveColumn"
                    workbook.RemoveColumns(DataSheet, 0, 1, False)
                Case "ShiftDown"
                    workbook.AddCells(DataSheet, 1, 1, 1, 2, CellInsertShiftDirection.ShiftCellsDown, False)
                Case "ShiftRight"
                    workbook.AddCells(DataSheet, 1, 1, 2, 1, CellInsertShiftDirection.ShiftCellsRight, False)
                Case "ShiftUp"
                    workbook.RemoveCells(DataSheet, 0, 1, 1, 2, CellRemoveShiftDirection.ShiftCellsUp, False)
                Case "ShiftLeft"
                    workbook.RemoveCells(DataSheet, 1, 0, 2, 1, CellRemoveShiftDirection.ShiftCellsLeft, False)
            End Select
            Assert.That(workbook.HasMissingCachedFormulaResult("Check", 0, 0), [Is].True)
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using

        Using reopened = OpenStructuralWorkbook(output)
            Dim movedCell As New ExcelCell(DataSheet, movedFormula, ExcelCell.ValueTypes.All)
            Assert.That(reopened.LookupCellFormula(movedCell), [Is].EqualTo(localFormula))
            Assert.That(reopened.HasMissingCachedFormulaResult(DataSheet, movedCell.RowIndex, movedCell.ColumnIndex), [Is].True)
            Assert.That(reopened.LookupCellFormula("Check", 0, 0), [Is].EqualTo(crossSheetFormula))
            Assert.That(reopened.LookupCellValue(Of Integer)(New ExcelCell(DataSheet, movedInput, ExcelCell.ValueTypes.All),
                        FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(7))
            Assert.That(reopened.IsEmptyCell(DataSheet, 1, 1), [Is].True)
        End Using
        Using document = SpreadsheetDocument.Open(output, False)
            Dim part = document.WorkbookPart
            Dim names = part.Workbook.DefinedNames.Elements(Of DefinedName)().ToArray()
            Assert.That(StructuralReferenceCoverage.NameText(names, "InputRange"), [Is].EqualTo(rangeDefinition))
            Assert.That(StructuralReferenceCoverage.NameText(names, "_xlnm.Print_Titles"), [Is].EqualTo(printTitles))
            Assert.That(part.CalculationChainPart, [Is].Null)
            Assert.That(part.Workbook.CalculationProperties.FullCalculationOnLoad.Value, [Is].True)
            Assert.That(part.Workbook.CalculationProperties.CalculationMode.Value, [Is].EqualTo(CalculateModeValues.Manual))
        End Using
    End Sub

    <Test>
    Public Sub StructuralEditsCanKeepTheResolvedTextOfSharedFormulas()
        Dim source = Path.Combine(_directory, "shared-references.xlsx")
        Dim output = Path.Combine(_directory, "shared-references-edited.xlsx")
        Dim anchor = FormulaCell("B2", "A2")
        anchor.CellFormula.FormulaType = CellFormulaValues.Shared
        anchor.CellFormula.SharedIndex = 0UI
        anchor.CellFormula.Reference = "B2:B3"
        Dim follower = FormulaCell("B3", "")
        follower.CellFormula.FormulaType = CellFormulaValues.Shared
        follower.CellFormula.SharedIndex = 0UI
        CreateStructuralWorkbook(source, {anchor, follower}, {FormulaCell("A1", DataQualifier & "B3")})
        Using workbook = OpenStructuralWorkbook(source)
            workbook.AddRow(DataSheet, 2, 1, False)
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using reopened = OpenStructuralWorkbook(output)
            Assert.That(reopened.LookupCellFormula(DataSheet, 1, 1), [Is].EqualTo("A2"))
            Assert.That(reopened.LookupCellFormula(DataSheet, 3, 1), [Is].EqualTo("A3"))
            Assert.That(reopened.LookupCellFormula("Check", 0, 0), [Is].EqualTo(DataQualifier & "B3"))
        End Using
    End Sub

    <Test>
    Public Sub StructuralEditsCanMoveATableWithoutRewritingItsFormulas()
        Dim source = TestEnvironment.FullPathOfExistingTestFile("test_data", StructuralReferenceCoverage.FixtureName)
        Dim output = Path.Combine(_directory, "fixed-table-references.xlsx")
        Using workbook = OpenStructuralWorkbook(source)
            workbook.AddRow("PlainTable", 0, 1, False)
            Assert.That(workbook.LookupCellFormula("PlainTable", 4, 3), [Is].EqualTo("C4*$A$10"))
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using document = SpreadsheetDocument.Open(output, False)
            Dim table = StructuralReferenceCoverage.WorksheetFor(document.WorkbookPart, "PlainTable").TableDefinitionParts.Single().Table
            Assert.That(table.Reference.Value, [Is].EqualTo("B4:D7"))
            Assert.That(table.GetFirstChild(Of AutoFilter)().Reference.Value, [Is].EqualTo("B4:D7"))
            Assert.That(table.Descendants(Of CalculatedColumnFormula)().Single().Text, [Is].EqualTo("C4*$A$10"))
        End Using
    End Sub

    <Test>
    Public Sub StructuralEditsCanKeepChartSourcesAndDiscardStaleChartData()
        Dim source = TestEnvironment.FullPathOfExistingTestFile("test_data", EmbeddedChartReferenceCoverage.FixtureName)
        Dim output = Path.Combine(_directory, "fixed-chart-references.xlsx")
        Using workbook = OpenStructuralWorkbook(source)
            workbook.AddRow("SeriesData", 0, 1, False)
            workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using document = SpreadsheetDocument.Open(output, False)
            Dim drawing = StructuralReferenceCoverage.WorksheetFor(document.WorkbookPart, "Dashboard").DrawingsPart
            Assert.That(drawing.ChartParts.Count(), [Is].EqualTo(3))
            For Each chart In drawing.ChartParts
                Assert.That(chart.ChartSpace.Descendants(Of ChartXml.Formula)().Select(Function(item) item.Text),
                            [Is].EqualTo({"SeriesData!$B$1", "SeriesData!$A$2:$A$5", "SeriesData!$B$2:$B$5"}))
                Assert.That(chart.ChartSpace.Descendants(Of ChartXml.NumberingCache)(), [Is].Empty)
            Next
        End Using
    End Sub

    <Test>
    Public Sub WorkbookSessionCanKeepIncomingReferencesAndInvalidateTheirCaches()
        WorkbookReferenceCoverage.CopyPair(_directory)
        Dim sourcePath = Path.Combine(_directory, WorkbookReferenceCoverage.SourceName)
        Dim targetPath = Path.Combine(_directory, WorkbookReferenceCoverage.TargetName)
        Dim output = Path.Combine(_directory, "fixed-external-references.xlsx")
        Dim checks = WorkbookReferenceCoverage.ChecksSheet
        Using session As New OpenXmlWorkbookSession(),
              source = OpenStructuralWorkbook(sourcePath),
              target = OpenStructuralWorkbook(targetPath)
            session.Attach(source)
            session.Attach(target)
            source.AddRow(WorkbookReferenceCoverage.RemoteSheet, 1, 1, False)
            Assert.That(target.LookupCellFormula(checks, 0, 0), [Is].EqualTo("'[1]Remote Data'!$B$2"))
            Assert.That(target.HasMissingCachedFormulaResult(checks, 0, 0), [Is].True)
            target.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using document = SpreadsheetDocument.Open(output, False)
            Dim external = document.WorkbookPart.ExternalWorkbookParts.Single().ExternalLink.GetFirstChild(Of ExternalBook)()
            Assert.That(external.SheetDataSet, [Is].Null)
            Assert.That(external.SheetNames.GetFirstChild(Of SheetName)().Val.Value, [Is].EqualTo(WorkbookReferenceCoverage.RemoteSheet))
        End Using
    End Sub

    Private Shared Function FormulaCell(address As String, formula As String) As Cell
        Return New Cell With {.CellReference = address, .CellFormula = New CellFormula(formula), .CellValue = New CellValue("42")}
    End Function

    Private Shared Function ValueCell(address As String, value As Integer) As Cell
        Return New Cell With {.CellReference = address, .CellValue = New CellValue(value)}
    End Function

    Private Shared Function StructuralSheet(cells As IEnumerable(Of Cell)) As Worksheet
        Dim data As New SheetData()
        For Each group In cells.GroupBy(Function(cell) New ExcelCell(Nothing, cell.CellReference.Value, ExcelCell.ValueTypes.All).RowNumber).OrderBy(Function(item) item.Key)
            data.Append(New Row(group.OrderBy(Function(cell) New ExcelCell(Nothing, cell.CellReference.Value, ExcelCell.ValueTypes.All).ColumnIndex)) With {.RowIndex = CUInt(group.Key)})
        Next
        Return New Worksheet(New SheetDimension With {.Reference = "A1"}, data)
    End Function

    Private Shared Sub CreateStructuralWorkbook(path As String, data As Cell(), check As Cell(), ParamArray names As DefinedName())
        Using document = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook)
            Dim workbookPart = document.AddWorkbookPart()
            workbookPart.AddNewPart(Of WorksheetPart)("rIdData").Worksheet = StructuralSheet(data)
            workbookPart.AddNewPart(Of WorksheetPart)("rIdCheck").Worksheet = StructuralSheet(check)
            Dim unrelatedPart = workbookPart.AddNewPart(Of WorksheetPart)("rIdUnrelated")
            unrelatedPart.Worksheet = StructuralSheet({ValueCell("A1", 17)})
            AddImage(unrelatedPart)
            document.PackageProperties.Title = "Synthetic structural edit"
            workbookPart.Workbook = New Workbook(
                New Sheets(New Sheet With {.Id = "rIdData", .SheetId = 1UI, .Name = DataSheet},
                           New Sheet With {.Id = "rIdCheck", .SheetId = 2UI, .Name = "Check"},
                           New Sheet With {.Id = "rIdUnrelated", .SheetId = 3UI, .Name = "Unrelated"}),
                New CalculationProperties With {.CalculationId = 191029UI, .CalculationMode = CalculateModeValues.Manual})
            If names.Length > 0 Then workbookPart.Workbook.DefinedNames = New DefinedNames(names)
            workbookPart.AddNewPart(Of CalculationChainPart)().CalculationChain =
                New CalculationChain(New CalculationCell With {.CellReference = "A1", .SheetId = 2})
        End Using
    End Sub

End Class
