Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

<TestFixture>
Public Class OpenXmlSpillFormulaTest
    Private Const SheetName As String = "Spills"

    <Test>
    Public Sub SpillsTextAndCriteriaArraysWithExcelShapesAndErrors()
        Dim options As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {.DisableCalculationEngine = False}
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            Const sheet As String = "Sheet1"
            workbook.WriteCellValue(sheet, 0, 0, "ax")
            workbook.WriteCellValue(sheet, 1, 0, "by")
            workbook.WriteCellValue(sheet, 2, 0, "ax")
            workbook.WriteCellFormula(sheet, 3, 0, "NA()", False)
            workbook.WriteCellValue(sheet, 0, 1, "ax")
            workbook.WriteCellValue(sheet, 1, 1, "yy")
            workbook.WriteCellFormula(sheet, 2, 1, "NA()", False)
            For row = 0 To 3
                workbook.WriteCellValue(sheet, row, 2, (row + 1) * 10)
            Next

            Dim cases As (Formula As String, Output As Object(,))() = {
                ("LEFT(A1:A4,1)", New Object(,) {{"a"}, {"b"}, {"a"}, {"#N/A"}}),
                ("RIGHT(A1:A3,{1,2})", New Object(,) {{"x", "ax"}, {"y", "by"}, {"x", "ax"}}),
                ("EXACT(A1:A4,""ax"")", New Object(,) {{True}, {False}, {True}, {"#N/A"}}),
                ("REPT(A1:A3,{1,2})", New Object(,) {{"ax", "axax"}, {"by", "byby"}, {"ax", "axax"}}),
                ("CONCATENATE(A1:A3,""!"")", New Object(,) {{"ax!"}, {"by!"}, {"ax!"}}),
                ("COUNTIF(A1:A4,B1:B3)", New Object(,) {{2.0}, {0.0}, {1.0}}),
                ("COUNTIFS(A1:A4,B1:B3,C1:C4,{"">0"","">15""})", New Object(,) {{2.0, 1.0}, {0.0, 0.0}, {1.0, 1.0}}),
                ("SUMIF(A1:A4,B1:B3,C1:C4)", New Object(,) {{40.0}, {0.0}, {40.0}}),
                ("INDEX(B1:B2,MATCH(0,COUNTIF(A1:A3,B1:B2),0))", New Object(,) {{"yy"}}),
                ("COUNTIFS(A1:A4,{""ax"";""by"";""ax""},C1:C4,{"">0"";"">15""})", New Object(,) {{2.0}, {1.0}, {0.0}}),
                ("ROW(A1:B3)", New Object(,) {{1.0}, {2.0}, {3.0}}),
                ("COLUMN(A1:B3)", New Object(,) {{1.0, 2.0}}),
                ("SUM(ROW(A1:A4))", New Object(,) {{10.0}})
            }
            For index = 0 To cases.Length - 1
                workbook.WriteDynamicArrayFormula(sheet, 0, 4 + index * 3, cases(index).Formula, immediatelyCalculateCellValue:=False)
            Next

            workbook.WriteCellFormula(sheet, 7, 1, "SUM(ROW(A1:A4))", False)
            workbook.WriteCellFormula(sheet, 7, 2, "SUMPRODUCT(ROW(A1:A4))", False)
            workbook.RecalculateAll()
            Assert.That(Number(workbook, sheet, "B8"), [Is].EqualTo(1.0))
            Assert.That(Number(workbook, sheet, "C8"), [Is].EqualTo(10.0))
            For index = 0 To cases.Length - 1
                Dim expected = cases(index).Output
                For row = 0 To expected.GetLength(0) - 1
                    For column = 0 To expected.GetLength(1) - 1
                        Dim address = ExcelCell.LocalCellAddress(row, 4 + index * 3 + column)
                        Assert.That(Value(workbook, sheet, address), [Is].EqualTo(expected(row, column)), address)
                    Next
                Next
            Next
        End Using
    End Sub

    <Test>
    Public Sub EvaluatesNumericFunctionsForEachArrayPosition()
        Dim options As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {.DisableCalculationEngine = False}
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            Const sheet As String = "Sheet1"
            For index = 0 To 5
                workbook.WriteCellValue(sheet, index, 0, (index + 1) * 10)
            Next
            workbook.WriteCellValue(sheet, 0, 1, -5.25)
            workbook.WriteCellValue(sheet, 1, 1, 2)
            workbook.WriteCellFormula(sheet, 2, 1, "NA()", False)

            Dim cases As (Formula As String, Output As Object(,))() = {
                ("SUM(IF(MOD(ROW(A1:A6),2)=0,A1:A6))", New Object(,) {{120.0}}),
                ("MOD(B1:B3,{2,0})", New Object(,) {{0.75, "#DIV/0!"}, {0.0, "#DIV/0!"}, {"#N/A", "#N/A"}}),
                ("ROUND(B1:B3,{0,1})", New Object(,) {{-5.0, -5.3}, {2.0, 2.0}, {"#N/A", "#N/A"}}),
                ("SQRT(B1:B3)", New Object(,) {{"#NUM!"}, {Math.Sqrt(2)}, {"#N/A"}})
            }
            For index = 0 To cases.Length - 1
                workbook.WriteDynamicArrayFormula(sheet, 0, 4 + index * 3, cases(index).Formula, immediatelyCalculateCellValue:=False)
            Next
            workbook.RecalculateAll()

            For index = 0 To cases.Length - 1
                Dim expected = cases(index).Output
                For row = 0 To expected.GetLength(0) - 1
                    For column = 0 To expected.GetLength(1) - 1
                        Dim address = ExcelCell.LocalCellAddress(row, 4 + index * 3 + column)
                        Dim wanted = expected(row, column)
                        Dim actual = Value(workbook, sheet, address)
                        If TypeOf wanted Is Double Then
                            Assert.That(actual, [Is].EqualTo(wanted).Within(0.000000000001), address)
                        Else
                            Assert.That(actual, [Is].EqualTo(wanted), address)
                        End If
                    Next
                Next
            Next
        End Using
    End Sub

    <Test>
    Public Sub WritesGroupingFormulasWithExcelAggregationTokens()
        Dim options As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {.DisableCalculationEngine = False}
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            Const source As String = "GROUPBY({""a"";""b"";""a""},{2;3;4},HSTACK(SUM,MAX),0,0)"
            workbook.WriteDynamicArrayFormula("Sheet1", 0, 0, source, immediatelyCalculateCellValue:=True)
            Dim stored = workbook.LookupCellFormula("Sheet1", 0, 0)
            Assert.That(stored, Does.StartWith("_xlfn.GROUPBY("))
            Assert.That(stored, Does.Contain("_xlfn.HSTACK(_xleta.SUM,_xleta.MAX)"))
            Assert.That(Value(workbook, "Sheet1", "A2"), [Is].EqualTo("a"))
            Assert.That(Number(workbook, "Sheet1", "B2"), [Is].EqualTo(6.0))
            Assert.That(Number(workbook, "Sheet1", "C2"), [Is].EqualTo(4.0))
        End Using
    End Sub

    <Test>
    Public Sub WritesPivotFormulasAndReportsUnsupportedMultiValueColumnSubtotals()
        Dim options As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {.DisableCalculationEngine = False}
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            Const source As String = "PIVOTBY({""a"";""b"";""a""},{""x"";""y"";""x""},{2;3;4},SUM,0,0,,0)"
            workbook.WriteDynamicArrayFormula("Sheet1", 0, 0, source, immediatelyCalculateCellValue:=True)
            Dim stored = workbook.LookupCellFormula("Sheet1", 0, 0)
            Assert.That(stored, Does.StartWith("_xlfn.PIVOTBY("))
            Assert.That(stored, Does.Contain("_xleta.SUM"))
            Assert.That(Value(workbook, "Sheet1", "A2"), [Is].EqualTo("a"))
            Assert.That(Number(workbook, "Sheet1", "B2"), [Is].EqualTo(6.0))
            Assert.That(Number(workbook, "Sheet1", "C3"), [Is].EqualTo(3.0))
            Const subtotals As String = "PIVOTBY({""a"";""b"";""a""},{""x"",1;""y"",2;""x"",2},{2,8;3,9;4,7},SUM,0,0,,2)"
            Assert.Throws(Of FormulaComplexityNotSupportedException)(
                Sub() workbook.WriteDynamicArrayFormula("Sheet1", 0, 5, subtotals, immediatelyCalculateCellValue:=True))
        End Using
    End Sub

    <TestCase(False)>
    <TestCase(True)>
    Public Sub ExpandsAndShrinksAnExcelSpillWithDependentFormulas(automatic As Boolean)
        Using workbook = OpenReference(automatic)
            Assert.That(Number(workbook, SheetName, "G4"), [Is].EqualTo(90.0))
            Assert.That(Number(workbook, SheetName, "G5"), [Is].EqualTo(21.0))
            Assert.That(Value(workbook, SheetName, "H4"), [Is].EqualTo("#SPILL!"))
            Assert.That(Value(workbook, SheetName, "G8"), [Is].EqualTo("#SPILL!"))

            workbook.WriteCellValue(SheetName, 1, 0, 4.0)
            workbook.WriteCellValue(Of String)(SheetName, 4, 7, Nothing)
            If Not automatic Then workbook.RecalculateAll()
            Assert.That(Number(workbook, SheetName, "C7"), [Is].EqualTo(24.0))
            Assert.That(Number(workbook, SheetName, "G4"), [Is].EqualTo(136.0))
            Assert.That(Number(workbook, SheetName, "G6"), [Is].EqualTo(4.0))
            Assert.That(Number(workbook, SheetName, "G7"), [Is].EqualTo(25.0))
            Assert.That(Number(workbook, SheetName, "G8"), [Is].EqualTo(3.0))
            Assert.That(Number(workbook, "Summary", "B2"), [Is].EqualTo(136.0))
            Assert.That(Number(workbook, "Summary", "B3"), [Is].EqualTo(4.0))
            Assert.Throws(Of NotSupportedException)(Sub() workbook.WriteCellValue(SheetName, 6, 2, 77.0))

            workbook.WriteCellValue(SheetName, 1, 0, 1.0)
            If Not automatic Then workbook.RecalculateAll()
            Assert.That(Value(workbook, SheetName, "C6"), [Is].Null)
            Assert.That(Number(workbook, SheetName, "G4"), [Is].EqualTo(22.0))
            Assert.That(Number(workbook, SheetName, "G5"), [Is].EqualTo(1.0))
            Assert.That(Number(workbook, "Summary", "B3"), [Is].EqualTo(1.0))
            workbook.WriteCellValue(SheetName, 6, 2, 77.0)
            Assert.That(Number(workbook, SheetName, "C7"), [Is].EqualTo(77.0))
        End Using
    End Sub

    <Test>
    Public Sub ClearsAndRecalculatesAnEntireSpillFromAChildCell()
        Using workbook = OpenReference(False)
            Dim anchor = Address(SheetName, "B4")
            Dim child = Address(SheetName, "C6")
            workbook.ResetCellValueFromFormulaCell(anchor)
            Assert.That(workbook.HasMissingCachedFormulaResult(anchor), [Is].True)
            Assert.That(workbook.HasMissingCachedFormulaResult(child), [Is].True)
            Assert.Throws(Of MissingCalculatedCellValueException)(Sub() workbook.LookupCellValueAsObject(child, FormulaCalculationMode.UseCachedValueOnly))
            Assert.That(workbook.LookupCellValueAsObject(child, FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo(20.0))
            Assert.That(Number(workbook, SheetName, "B4"), [Is].EqualTo(10.0))
            Assert.That(workbook.HasMissingCachedFormulaResult(child), [Is].False)
        End Using
    End Sub

    <Test>
    Public Sub SavesABlockedSpillAsAnExcelErrorWithoutOverwritingTheBlocker()
        Dim output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using workbook = OpenReference(False)
                workbook.WriteCellValue(SheetName, 6, 2, 123.0)
                workbook.WriteCellValue(SheetName, 1, 0, 4.0)
                workbook.RecalculateSheet(SheetName)
                Assert.That(Value(workbook, SheetName, "B4"), [Is].EqualTo("#SPILL!"))
                Assert.That(Value(workbook, SheetName, "G4"), [Is].EqualTo("#SPILL!"))
                Assert.That(Value(workbook, SheetName, "C6"), [Is].Null)
                Assert.That(Number(workbook, SheetName, "C7"), [Is].EqualTo(123.0))
                workbook.SaveCopyAs(output, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using

            Using document = SpreadsheetDocument.Open(output, False)
                Dim part = document.WorkbookPart
                Dim sheet = part.Workbook.Sheets.Elements(Of Sheet)().Single(Function(item) item.Name.Value = SheetName)
                Dim cells = DirectCast(part.GetPartById(sheet.Id.Value), WorksheetPart).Worksheet.Descendants(Of Cell)().ToArray()
                Dim anchor = cells.Single(Function(item) item.CellReference.Value = "B4")
                Assert.That(anchor.CellFormula.Reference.Value, [Is].EqualTo("B4"))
                Assert.That(anchor.CellValue.Text, [Is].EqualTo("#VALUE!"))
                Assert.That(anchor.ValueMetaIndex, [Is].Not.Null)
            End Using

            Using workbook = OpenWorkbook(output, False)
                Assert.That(Value(workbook, SheetName, "B4"), [Is].EqualTo("#SPILL!"))
                Assert.That(Value(workbook, SheetName, "G4"), [Is].EqualTo("#SPILL!"))
                Assert.That(Number(workbook, SheetName, "C7"), [Is].EqualTo(123.0))
            End Using
        Finally
            If File.Exists(output) Then File.Delete(output)
        End Try
    End Sub

    <Test>
    Public Sub AuthorsDynamicArraysWithoutATemplateAndReusesTheirMetadata()
        Dim output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".xlsx")
        Try
            Using workbook = CreateBlankWorkbook()
                Dim sheet = workbook.SheetNames()(0)
                workbook.WriteDynamicArrayFormula(sheet, 1, 1, "=SEQUENCE(3,2,10,2)", True)
                Assert.That(Number(workbook, sheet, "C4"), [Is].EqualTo(20.0))

                workbook.WriteDynamicArrayFormula(sheet, 1, 4, "HSTACK(""FILTER(x)"", TAKE({7;8},1))", False)
                Assert.That(workbook.HasMissingCachedFormulaResult(Address(sheet, "E2")), [Is].True)
                workbook.WriteCellValue(sheet, 2, 11, 123.0)
                workbook.WriteDynamicArrayFormula(sheet, 1, 11, "SEQUENCE(2)", True)
                workbook.SaveCopyAs(output, recalculateWorkbook:=False, SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using

            Using document = SpreadsheetDocument.Open(output, False)
                Dim part = document.WorkbookPart
                Dim cells = part.WorksheetParts.Single().Worksheet.Descendants(Of Cell)().ToArray()
                Dim first = cells.Single(Function(item) item.CellReference.Value = "B2")
                Dim second = cells.Single(Function(item) item.CellReference.Value = "E2")
                Assert.That(first.CellFormula.Text, [Is].EqualTo("_xlfn.SEQUENCE(3,2,10,2)"))
                Assert.That(first.CellFormula.Reference.Value, [Is].EqualTo("B2:C4"))
                Assert.That(second.CellFormula.Text, [Is].EqualTo("_xlfn.HSTACK(""FILTER(x)"", _xlfn.TAKE({7;8},1))"))
                Assert.That(first.CellMetaIndex.Value, [Is].EqualTo(second.CellMetaIndex.Value))
                Assert.That(part.CellMetadataPart.Metadata.GetFirstChild(Of CellMetadata)().Count.Value, [Is].EqualTo(1UI))
                Assert.That(part.CellMetadataPart.Metadata.Elements(Of FutureMetadata)().Select(Function(item) item.Name.Value),
                    [Is].EquivalentTo({"XLDAPR", "XLRICHVALUE"}))
            End Using

            Using workbook = OpenWorkbook(output, False)
                Dim sheet = workbook.SheetNames()(0)
                Assert.That(Number(workbook, sheet, "C4"), [Is].EqualTo(20.0))
                Assert.That(Value(workbook, sheet, "L2"), [Is].EqualTo("#SPILL!"))
                Assert.That(workbook.LookupCellValueAsObject(Address(sheet, "E2"), FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo("FILTER(x)"))
                Assert.That(Number(workbook, sheet, "F2"), [Is].EqualTo(7.0))
                workbook.WriteCellFormula(sheet, 5, 0, "SUM(_xlfn.ANCHORARRAY(B2))", True)
                Assert.That(Number(workbook, sheet, "A6"), [Is].EqualTo(90.0))
                workbook.WriteDynamicArrayFormula(sheet, 1, 7, "TRANSPOSE('" & sheet & "'!$E$2#)", True)
                Assert.That(Value(workbook, sheet, "H2"), [Is].EqualTo("FILTER(x)"))
                Assert.That(Number(workbook, sheet, "H3"), [Is].EqualTo(7.0))

                workbook.WriteDynamicArrayFormula(sheet, 1, 1, "SEQUENCE(1)", True)
                Assert.That(Number(workbook, sheet, "B2"), [Is].EqualTo(1.0))
                Assert.That(Value(workbook, sheet, "C4"), [Is].Null)

                workbook.WriteDynamicArrayFormula(sheet, 1, 4, "SEQUENCE(2)", False)
                Assert.That(workbook.HasMissingCachedFormulaResult(Address(sheet, "E2")), [Is].True)
                Assert.That(Value(workbook, sheet, "F2"), [Is].Null)
                workbook.RecalculateCell(sheet, 1, 4)
                Assert.That(Number(workbook, sheet, "E3"), [Is].EqualTo(2.0))
            End Using
        Finally
            If File.Exists(output) Then File.Delete(output)
        End Try
    End Sub

    <Test>
    Public Sub AuthorsABlockedAnchorAndKeepsExistingCellsOnUnsupportedCalculation()
        Using workbook = CreateBlankWorkbook()
            Dim sheet = workbook.SheetNames()(0)
            workbook.WriteCellValue(sheet, 0, 0, 17.0)
            Assert.Throws(Of FormulaComplexityNotSupportedException)(
                Sub() workbook.WriteDynamicArrayFormula(sheet, 0, 0, "UNREGISTERED(A1, B1:B2)", True))
            Assert.That(Number(workbook, sheet, "A1"), [Is].EqualTo(17.0))
            workbook.WriteCellValue(sheet, 1, 2, 123.0)
            workbook.WriteDynamicArrayFormula(sheet, 0, 2, "SEQUENCE(2)", True)
            Assert.That(Value(workbook, sheet, "C1"), [Is].EqualTo("#SPILL!"))
            Assert.That(Number(workbook, sheet, "C2"), [Is].EqualTo(123.0))
            workbook.WriteCellValue(Of String)(sheet, 1, 2, Nothing)
            workbook.RecalculateCell(sheet, 0, 2)
            Assert.That(Number(workbook, sheet, "C2"), [Is].EqualTo(2.0))
        End Using
    End Sub

    <Test>
    Public Sub DetectsAReferenceInEitherArrayIfBranchAndKeepsScalarIfLazy()
        Using workbook = CreateBlankWorkbook()
            Dim sheet = workbook.SheetNames()(0)
            workbook.WriteCellFormula(sheet, 0, 0, "IF(TRUE,1,A1)", True)
            Assert.That(Number(workbook, sheet, "A1"), [Is].EqualTo(1.0))
            Assert.Throws(Of CircularReferenceException)(
                Sub() workbook.WriteDynamicArrayFormula(sheet, 0, 0, "IF({TRUE,TRUE},2,A1)", True))
            Assert.That(Number(workbook, sheet, "A1"), [Is].EqualTo(1.0))
        End Using
    End Sub

    <Test>
    Public Sub AuthorsExcelCompatibleIdentityMatrixFormula()
        Using workbook = CreateBlankWorkbook()
            Dim sheet = workbook.SheetNames()(0)
            workbook.WriteDynamicArrayFormula(sheet, 0, 0, "MUNIT(2)", True)
            Assert.That(workbook.LookupCellFormula(sheet, 0, 0), [Is].EqualTo("_xlfn.MUNIT(2)"))
            Assert.That(Number(workbook, sheet, "A2"), [Is].EqualTo(0.0))
            Assert.That(Number(workbook, sheet, "B2"), [Is].EqualTo(1.0))
        End Using
    End Sub

    <Test>
    Public Sub AuthorsExcelCompatibleLambdaArraysAndShorthand()
        Using workbook = CreateBlankWorkbook()
            Dim sheet = workbook.SheetNames()(0)
            workbook.WriteDynamicArrayFormula(sheet, 0, 0, "MAP({1;2},LAMBDA(item,item+3))", True)
            workbook.WriteDynamicArrayFormula(sheet, 0, 2, "BYROW({1,2;3,4},SUM)", True)
            workbook.WriteDynamicArrayFormula(sheet, 0, 4, "LET(fn,LAMBDA(item,item+5),MAP({1;2},fn))", True)
            Assert.That(workbook.LookupCellFormula(sheet, 0, 0), [Is].EqualTo("_xlfn.MAP({1;2},_xlfn.LAMBDA(_xlpm.item,_xlpm.item+3))"))
            Assert.That(workbook.LookupCellFormula(sheet, 0, 2), [Is].EqualTo("_xlfn.BYROW({1,2;3,4},_xleta.SUM)"))
            Assert.That(workbook.LookupCellFormula(sheet, 0, 4), [Is].EqualTo("_xlfn.LET(_xlpm.fn,_xlfn.LAMBDA(_xlpm.item,_xlpm.item+5),_xlfn.MAP({1;2},_xlpm.fn))"))
            Assert.That(Number(workbook, sheet, "A2"), [Is].EqualTo(5.0))
            Assert.That(Number(workbook, sheet, "C2"), [Is].EqualTo(7.0))
            Assert.That(Number(workbook, sheet, "E2"), [Is].EqualTo(7.0))
        End Using
    End Sub

    <Test>
    Public Sub AuthorsLocalLambdaCallsWithoutChangingBuiltInCalls()
        Using workbook = CreateBlankWorkbook()
            Dim sheet = workbook.SheetNames()(0)
            workbook.WriteDynamicArrayFormula(sheet, 0, 0, "LET(SIN,3,LAMBDA(item,SIN(item)+SIN)(0))", True)
            workbook.WriteDynamicArrayFormula(sheet, 0, 1, "LET(fn,LAMBDA(item,item*2),fn(3))", True)
            Assert.That(workbook.LookupCellFormula(sheet, 0, 0),
                        [Is].EqualTo("_xlfn.LET(_xlpm.SIN,3,_xlfn.LAMBDA(_xlpm.item,SIN(_xlpm.item)+_xlpm.SIN)(0))"))
            Assert.That(workbook.LookupCellFormula(sheet, 0, 1),
                        [Is].EqualTo("_xlfn.LET(_xlpm.fn,_xlfn.LAMBDA(_xlpm.item,_xlpm.item*2),_xlpm.fn(3))"))
            Assert.That(Number(workbook, sheet, "A1"), [Is].EqualTo(3.0))
            Assert.That(Number(workbook, sheet, "B1"), [Is].EqualTo(6.0))
        End Using
    End Sub

    <Test>
    Public Sub MovesANewDynamicAnchorBeforeTheFirstSave()
        Using workbook = CreateBlankWorkbook()
            Dim sheet = workbook.SheetNames()(0)
            workbook.WriteCellValue(sheet, 0, 0, 3.0)
            workbook.WriteDynamicArrayFormula(sheet, 1, 1, "SEQUENCE(A1)", True)
            workbook.WriteDynamicArrayFormula(sheet, 1, 4, "TRANSPOSE(B2#)", True)
            workbook.AddRow(sheet, 1, 1, updateFormulasAndReferences:=True)
            Assert.That(workbook.LookupCellFormula(sheet, 2, 4), [Is].EqualTo("TRANSPOSE(_xlfn.ANCHORARRAY(B3))"))
            workbook.RecalculateAll()
            Assert.That(Number(workbook, sheet, "B5"), [Is].EqualTo(3.0))
            Assert.That(Number(workbook, sheet, "G3"), [Is].EqualTo(3.0))
        End Using
    End Sub

    Private Shared Function CreateBlankWorkbook() As OpenXmlExcelDataOperations
        Return New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile,
            New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {.DisableCalculationEngine = False})
    End Function

    Private Shared Function OpenReference(automatic As Boolean) As OpenXmlExcelDataOperations
        Return OpenWorkbook(TestEnvironment.FullPathOfExistingTestFile("test_data", "FormulaConformance", "FormulaReferenceSpills.xlsx"), automatic)
    End Function

    Private Shared Function OpenWorkbook(path As String, automatic As Boolean) As OpenXmlExcelDataOperations
        Dim options As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {
            .DisableCalculationEngine = False, .DisableInitialCalculation = True, .CalculateOnCellEdit = automatic
        }
        Dim workbook As New OpenXmlExcelDataOperations(File.ReadAllBytes(path), options)
        workbook.AutoCalculationEnabledWorkbookSetting = automatic
        Return workbook
    End Function

    Private Shared Function Address(sheet As String, cell As String) As ExcelCell
        Return New ExcelCell(sheet, cell, ExcelCell.ValueTypes.All)
    End Function

    Private Shared Function Number(workbook As OpenXmlExcelDataOperations, sheet As String, cell As String) As Double
        Return workbook.LookupCellValue(Of Double)(Address(sheet, cell), FormulaCalculationMode.UseCachedValueOnly)
    End Function

    Private Shared Function Value(workbook As OpenXmlExcelDataOperations, sheet As String, cell As String) As Object
        Return workbook.LookupCellValueAsObject(Address(sheet, cell), FormulaCalculationMode.UseCachedValueOnly)
    End Function
End Class
