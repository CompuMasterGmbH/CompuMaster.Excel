Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub SharedFormula_LookupReturnsEffectiveTextBeforeAndAfterContentTransfer()
        Dim sourcePath = Path.Combine(_directory, "shared-formula-source.xlsx")
        Dim recalculatedPath = Path.Combine(_directory, "shared-formula-recalculated.xlsx")
        Dim targetPath = Path.Combine(_directory, "shared-formula-target.xlsx")
        Const anchor = "12/($A1-B$1+$A$1)"
        Const mixedFollower = "12/($A2-C$1+$A$1)"
        Using document = SpreadsheetDocument.Create(sourcePath, SpreadsheetDocumentType.Workbook)
            Dim book = document.AddWorkbookPart()
            Dim sheet = book.AddNewPart(Of WorksheetPart)()
            book.Workbook = New Workbook(New Sheets(New Sheet With {.Name = "Inputs", .Id = book.GetIdOfPart(sheet), .SheetId = 1UI}))
            sheet.Worksheet = New Worksheet(New SheetData(
                New Row(ValueCell("A1", 3), SharedFormulaCell("B1", 0UI, "A1*2", "B1:B2"), ValueCell("C1", 5),
                    SharedFormulaCell("D1", 1UI, anchor, "D1:E2"), SharedFormulaCell("E1", 1UI)) With {.RowIndex = 1UI},
                New Row(ValueCell("A2", 2), SharedFormulaCell("B2", 0UI), SharedFormulaCell("D2", 1UI),
                    SharedFormulaCell("E2", 1UI)) With {.RowIndex = 2UI}))
        End Using

        Const cached As FormulaCalculationMode = FormulaCalculationMode.UseCachedValueOnly
        Dim options As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {
            .DisableCalculationEngine = False, .DisableInitialCalculation = True
        }
        Using source As New OpenXmlExcelDataOperations(sourcePath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
            Dim api As ExcelDataOperationsBase = source
            Assert.That(api.LookupCellFormula("Inputs", 1, 1), [Is].EqualTo("A2*2"))
            Assert.That(api.LookupCellFormula(New ExcelCell("Inputs", "E2", ExcelCell.ValueTypes.All)), [Is].EqualTo(mixedFollower))
            Assert.That(api.LookupCellFormula("Inputs", 0, 3), [Is].EqualTo(anchor))
            Assert.That(api.LookupCellFormula("Inputs", 0, 0), [Is].Null)
            Assert.That(api.LookupCellFormula("Inputs", 4, 4), [Is].Null)
            Assert.That(source.LookupStoredCellFormula("Inputs", 1, 1), [Is].Empty)
            Assert.That(source.LookupStoredCellFormula("Inputs", 0, 1), [Is].EqualTo("A1*2"))
            Assert.That(source.LookupStoredCellFormula("Inputs", 0, 0), [Is].Null)
            source.RecalculateAll()
            Assert.That(api.LookupCellValue(Of Double)("Inputs", 1, 1, cached), [Is].EqualTo(4))
            Assert.That(api.LookupCellErrorValue("Inputs", 1, 4), [Is].EqualTo("#DIV/0!"))
            source.SaveCopyAs(recalculatedPath, recalculateWorkbook:=False, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using source As New OpenXmlExcelDataOperations(recalculatedPath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options),
              target As New OpenXmlExcelDataOperations(Nothing, ExcelDataOperationsBase.OpenMode.CreateFile, options)
            Assert.That(source.LookupCellFormula("Inputs", 1, 1), [Is].EqualTo("A2*2"))
            Assert.That(source.LookupCellFormula("Inputs", 1, 4), [Is].EqualTo(mixedFollower))
            Assert.That(source.LookupStoredCellFormula("Inputs", 1, 4), [Is].Empty)
            Assert.That(source.LookupCellErrorValue("Inputs", 1, 4), [Is].EqualTo("#DIV/0!"))
            source.CopySheetContent("Inputs", target, "Report", ExcelDataOperationsBase.CopySheetOption.TargetSheetMustNotExist)
            Assert.That(target.LookupCellFormula("Report", 1, 4), [Is].EqualTo(mixedFollower))
            ' Content copy clears cached formula results so the destination can calculate its own values and errors.
            target.WriteCellValue("Report", 1, 0, 4)
            target.RecalculateAll()
            Assert.That(target.LookupCellFormula("Report", 1, 4), [Is].EqualTo(mixedFollower))
            Assert.That(target.LookupCellValue(Of Double)("Report", 1, 1, cached), [Is].EqualTo(8))
            Assert.That(target.LookupCellValue(Of Double)("Report", 1, 4, cached), [Is].EqualTo(6))
            target.WriteCellValue("Report", 1, 0, 2)
            target.RecalculateAll()
            target.SaveCopyAs(targetPath, recalculateWorkbook:=False, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using target As New OpenXmlExcelDataOperations(targetPath, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options)
            Assert.That(target.LookupCellFormula("Report", 1, 1), [Is].EqualTo("A2*2"))
            Assert.That(target.LookupCellFormula("Report", 1, 4), [Is].EqualTo(mixedFollower))
            Assert.That(target.LookupCellErrorValue("Report", 1, 4), [Is].EqualTo("#DIV/0!"))
        End Using
    End Sub

    <Test>
    Public Sub SharedFormula_LookupUsesTheReplacementSheetGroupWithTheSameIndex()
        Using source = OpenSharedAnchorFixture("interior", "+1"), target = OpenSharedAnchorFixture("interior")
            Assert.That(source.LookupCellFormula("Inputs", 1, 1), [Is].EqualTo("D2+$F$1+1"))
            Assert.That(target.LookupCellFormula("Inputs", 1, 1), [Is].EqualTo("D2+$F$1"))

            source.CopySheetContent("Inputs", target, "Inputs", ExcelDataOperationsBase.CopySheetOption.TargetSheetMustExist)

            Assert.That(target.LookupCellFormula("Inputs", 1, 1), [Is].EqualTo("D2+$F$1+1"))
        End Using
    End Sub

    <Test>
    Public Sub SharedFormula_UsesAnchorInsideTheRangeForNegativeOffsets()
        Using workbook = OpenSharedAnchorFixture("interior")
            Assert.That(workbook.LookupCellFormula("Inputs", 1, 1), [Is].EqualTo("D2+$F$1"))
            workbook.RecalculateCell("Inputs", 1, 1, True)
            Assert.That(workbook.LookupCellValue(Of Double)("Inputs", 1, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(46.0))
            workbook.RecalculateAll()
            For Each item In {(Row:=1, Column:=1, Value:=46.0), (Row:=1, Column:=2, Value:=50.0),
                             (Row:=2, Column:=1, Value:=57.0), (Row:=2, Column:=2, Value:=58.0)}
                Assert.That(workbook.LookupCellValue(Of Double)("Inputs", item.Row, item.Column, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(item.Value))
            Next
        End Using
    End Sub

    <TestCase("outside", "outside its group")>
    <TestCase("duplicate", "multiple anchors")>
    Public Sub SharedFormula_RejectsAnInvalidOrAmbiguousAnchor(mode As String, reason As String)
        Using workbook = OpenSharedAnchorFixture(mode)
            Assert.That(Assert.Throws(Of InvalidDataException)(Sub() workbook.LookupCellFormula("Inputs", 1, 2)).Message, Does.Contain(reason))
            Assert.That(Assert.Throws(Of InvalidDataException)(AddressOf workbook.RecalculateAll).Message, Does.Contain(reason))
        End Using
    End Sub

    <Test>
    Public Sub SharedFormula_ClearingTheAnchorKeepsTheOtherFormulas()
        Using workbook = OpenSharedAnchorFixture("interior")
            Assert.That(workbook.LookupCellFormula("Inputs", 2, 1), [Is].EqualTo("D3+$F$1"))
            workbook.RecalculateAll()
            workbook.WriteCellValue(Of Object)("Inputs", 2, 2, Nothing)
            Assert.That(workbook.IsEmptyCell("Inputs", 2, 2), [Is].True)
            Assert.That(workbook.LookupCellFormula("Inputs", 1, 1), [Is].EqualTo("D2+$F$1"))
            Assert.That(workbook.LookupCellFormula("Inputs", 1, 2), [Is].EqualTo("E2+$F$1"))
            Assert.That(workbook.LookupCellFormula("Inputs", 2, 1), [Is].EqualTo("D3+$F$1"))
            workbook.WriteCellValue("Inputs", 0, 5, 50)
            workbook.RecalculateAll()
            Assert.That(workbook.LookupCellValue(Of Double)("Inputs", 1, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(54.0))
            Assert.That(workbook.LookupCellValue(Of Double)("Inputs", 1, 2, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(58.0))
            Assert.That(workbook.LookupCellValue(Of Double)("Inputs", 2, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(65.0))
        End Using
    End Sub

    <TestCase(False)>
    <TestCase(True)>
    Public Sub SharedFormula_ReplacingAMemberKeepsTheAnchorAndOtherFormulas(calculateImmediately As Boolean)
        Using workbook = OpenSharedAnchorFixture("interior")
            workbook.WriteCellFormula("Inputs", 1, 2, "B2+100", calculateImmediately)
            workbook.RecalculateAll()
            Assert.That(workbook.LookupCellFormula("Inputs", 2, 2), [Is].EqualTo("E3+$F$1"))
            Assert.That(workbook.LookupCellValue(Of Double)("Inputs", 1, 2, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(146.0))
            Assert.That(workbook.LookupCellValue(Of Double)("Inputs", 2, 2, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(58.0))
        End Using
    End Sub

    Friend Shared Function OpenSharedAnchorFixture(mode As String, Optional anchorSuffix As String = "") As OpenXmlExcelDataOperations
        Using output As New MemoryStream()
            Using doc = SpreadsheetDocument.Create(output, SpreadsheetDocumentType.Workbook)
                Dim book = doc.AddWorkbookPart()
                Dim sheet = book.AddNewPart(Of WorksheetPart)()
                book.Workbook = New Workbook(New Sheets(New Sheet With {.Name = "Inputs", .Id = book.GetIdOfPart(sheet), .SheetId = 1UI}))
                sheet.Worksheet = New Worksheet(New SheetData(
                    New Row(ValueCell("F1", 42)) With {.RowIndex = 1UI},
                    New Row(If(mode = "excel", ValueCell("B2", 46), SharedAnchorFormula("B2", If(mode = "duplicate", "D2+$F$1", Nothing))),
                        SharedAnchorFormula("C2", If(mode = "excel", "E2+$F$1", Nothing)), ValueCell("D2", 4), ValueCell("E2", 8)) With {.RowIndex = 2UI},
                    New Row(SharedAnchorFormula("B3"), SharedAnchorFormula("C3", If(mode = "outside" OrElse mode = "excel", Nothing, "E3+$F$1" & anchorSuffix)),
                        If(mode = "outside", SharedAnchorFormula("D3", "E3+$F$1"), ValueCell("D3", 15)),
                        ValueCell("E3", 16)) With {.RowIndex = 3UI}))
            End Using
            Dim options As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {.DisableCalculationEngine = False, .DisableInitialCalculation = True}
            Return New OpenXmlExcelDataOperations(output.ToArray(), options)
        End Using
    End Function

    Private Shared Function SharedAnchorFormula(address As String, Optional text As String = Nothing) As Cell
        Return SharedFormulaCell(address, 7UI, text, "B2:C3")
    End Function

    Private Shared Function SharedFormulaCell(address As String, group As UInteger,
                                              Optional text As String = Nothing, Optional range As String = Nothing) As Cell
        Dim formula As New CellFormula With {.FormulaType = CellFormulaValues.Shared, .SharedIndex = group}
        If text IsNot Nothing Then
            formula.Text = text
            formula.Reference = range
        End If
        Return New Cell With {.CellReference = address, .CellFormula = formula}
    End Function

End Class
