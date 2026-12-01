Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub SharedFormula_UsesAnchorInsideTheRangeForNegativeOffsets()
        Using workbook = OpenSharedAnchorFixture("interior")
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
            Assert.That(Assert.Throws(Of InvalidDataException)(AddressOf workbook.RecalculateAll).Message, Does.Contain(reason))
        End Using
    End Sub

    <Test>
    Public Sub SharedFormula_ClearingTheAnchorKeepsTheOtherFormulas()
        Using workbook = OpenSharedAnchorFixture("interior")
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

    Friend Shared Function OpenSharedAnchorFixture(mode As String) As OpenXmlExcelDataOperations
        Using output As New MemoryStream()
            Using doc = SpreadsheetDocument.Create(output, SpreadsheetDocumentType.Workbook)
                Dim book = doc.AddWorkbookPart()
                Dim sheet = book.AddNewPart(Of WorksheetPart)()
                book.Workbook = New Workbook(New Sheets(New Sheet With {.Name = "Inputs", .Id = book.GetIdOfPart(sheet), .SheetId = 1UI}))
                sheet.Worksheet = New Worksheet(New SheetData(
                    New Row(ValueCell("F1", 42)) With {.RowIndex = 1UI},
                    New Row(If(mode = "excel", ValueCell("B2", 46), SharedAnchorFormula("B2", If(mode = "duplicate", "D2+$F$1", Nothing))),
                        SharedAnchorFormula("C2", If(mode = "excel", "E2+$F$1", Nothing)), ValueCell("D2", 4), ValueCell("E2", 8)) With {.RowIndex = 2UI},
                    New Row(SharedAnchorFormula("B3"), SharedAnchorFormula("C3", If(mode = "outside" OrElse mode = "excel", Nothing, "E3+$F$1")),
                        If(mode = "outside", SharedAnchorFormula("D3", "E3+$F$1"), ValueCell("D3", 15)),
                        ValueCell("E3", 16)) With {.RowIndex = 3UI}))
            End Using
            Dim options As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {.DisableCalculationEngine = False, .DisableInitialCalculation = True}
            Return New OpenXmlExcelDataOperations(output.ToArray(), options)
        End Using
    End Function

    Private Shared Function SharedAnchorFormula(address As String, Optional text As String = Nothing) As Cell
        Dim formula As New CellFormula With {.FormulaType = CellFormulaValues.Shared, .SharedIndex = 7UI}
        If text IsNot Nothing Then
            formula.Text = text
            formula.Reference = "B2:C3"
        End If
        Return New Cell With {.CellReference = address, .CellFormula = formula}
    End Function

End Class
