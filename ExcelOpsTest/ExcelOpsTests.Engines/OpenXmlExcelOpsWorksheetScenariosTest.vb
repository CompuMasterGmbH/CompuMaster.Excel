Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub WorksheetScenariosApplyInvariantNumbersLiteralTextAndKeepSummaryReferences()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableCalculationEngine = False, .DisableInitialCalculation = True
        }
        Dim a1 = New ExcelRange("Sheet1", "A1").AddressStart
        Dim a2 = New ExcelRange("Sheet1", "A2").AddressStart
        Dim a3 = New ExcelRange("Sheet1", "A3").AddressStart
        Using original As New MemoryStream(), output As New MemoryStream()
            Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                book.WriteRangeValues(a1, New Object(,) {{3}, {"old"}, {"clear"}})
                book.WriteCellFormula("Sheet1", 0, 1, "A1*2", False)
                book.SetWorksheetScenario("Sheet1", "Base", {New ExcelScenarioInput(a1, "3")})
                book.SetWorksheetScenario("Sheet1", "Stress", {New ExcelScenarioInput(a1, "20.25", 2UI),
                                          New ExcelScenarioInput(a2, "TRUE"), New ExcelScenarioInput(a3, Nothing)}, author:="QA", locked:=True)
                book.SaveCopyTo(original, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            original.Position = 0
            Using document = SpreadsheetDocument.Open(original, True)
                Dim sheet = document.WorkbookPart.WorksheetParts.Single().Worksheet
                sheet.GetFirstChild(Of Scenarios)().SequenceOfReferences = New ListValue(Of StringValue) With {.InnerText = "B1 B3:B4"}
                sheet.Save()
            End Using
            original.Position = 0
            Using book As New OpenXmlExcelDataOperations(original, options)
                book.ApplyWorksheetScenario("Sheet1", "Stress", immediatelyCalculate:=True)
                Assert.That(book.LookupCellValue(Of Double)(a1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(20.25))
                Assert.That(book.LookupCellValueAsObject(a2, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo("TRUE"))
                Assert.That(book.IsEmptyCell(a3), [Is].True)
                Assert.That(book.LookupCellValue(Of Double)("Sheet1", 0, 1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(40.5))
                Dim scenario = book.GetWorksheetScenarios("Sheet1").Single(Function(item) item.Name = "Stress")
                Assert.That(scenario.Locked, [Is].True)
                Assert.That(scenario.WasLastShown, [Is].True)
                Assert.That(scenario.IsCurrent, [Is].True)
                Assert.That(scenario.Inputs(0).NumberFormatId, [Is].EqualTo(2UI))
                Assert.That(book.GetWorksheetScenarioSummaryRanges("Sheet1").Select(Function(area) area.AddressStart.Address),
                            [Is].EqualTo({"B1", "B3"}))
                book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(output)
        End Using
    End Sub

    <Test>
    Public Sub GoalSeekFindsAScalarRootAndLeavesTheWorkbookUntouched()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableCalculationEngine = False, .DisableInitialCalculation = True
        }
        Dim a1 = New ExcelRange("Sheet1", "A1").AddressStart
        Dim b1 = New ExcelRange("Sheet1", "B1").AddressStart
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book.WriteCellValue(a1, 2)
            book.WriteCellFormula("Sheet1", 0, 1, "A1^2+2", True)
            Dim value As Double
            Assert.That(book.TryFindGoalSeekInput(b1, a1, 102, 3, 21, value), [Is].True)
            Assert.That(value, [Is].EqualTo(10).Within(0.000000001))
            Assert.That(book.LookupCellValue(Of Double)(a1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(2.0))
            Assert.That(book.LookupCellValue(Of Double)(b1, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(6.0))
            Assert.That(book.TryFindGoalSeekInput(b1, a1, 102, 0, 5, value), [Is].False)
            Assert.That(Double.IsNaN(value), [Is].True)
        End Using
    End Sub

    <Test>
    Public Sub GoalSeekDoesNotClaimConvergenceForAJumpAcrossTheTarget()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableCalculationEngine = False, .DisableInitialCalculation = True
        }
        Dim a1 = New ExcelRange("Sheet1", "A1").AddressStart
        Dim b1 = New ExcelRange("Sheet1", "B1").AddressStart
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book.WriteCellFormula("Sheet1", 0, 1, "IF(A1<0,-1,1)", False)
            Dim value As Double
            Assert.That(book.TryFindGoalSeekInput(b1, a1, 0, -1, 1, value), [Is].False)
            Assert.That(Double.IsNaN(value), [Is].True)
            Assert.That(book.IsEmptyCell(a1), [Is].True)
        End Using
    End Sub

End Class
