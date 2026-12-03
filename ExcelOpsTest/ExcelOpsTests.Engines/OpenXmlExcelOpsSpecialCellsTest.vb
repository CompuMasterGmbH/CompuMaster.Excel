Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub SpecialCellsSelectValuesFormulasAndBlankStyles()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableCalculationEngine = False, .DisableInitialCalculation = True
        }
        Dim area As New ExcelRange("Sheet1", "A1:D3")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book.WriteRangeValues(area.AddressStart, New Object(,) {{3, "text", True, Nothing}})
            book.WriteCellFormula("Sheet1", 1, 0, "A1*2", False)
            book.WriteCellFormula("Sheet1", 1, 1, """""", True)
            book.WriteCellFormula("Sheet1", 1, 2, "A1>2", True)
            book.ApplyCellFormatting(New ExcelRange("Sheet1", "D2"), New ExcelCellFormatting With {.Italic = True})
            book.ApplyCellFormatting(New ExcelRange("Sheet1", "G10"), New ExcelCellFormatting With {.Italic = True})

            Assert.That(SpecialAddresses(book, area, ExcelSpecialCellKind.Constants), [Is].EqualTo({"A1:C1"}))
            Assert.That(SpecialAddresses(book, area, ExcelSpecialCellKind.Constants,
                                         ExcelSpecialCellValueTypes.Logical Or ExcelSpecialCellValueTypes.Text), [Is].EqualTo({"B1:C1"}))
            Assert.That(SpecialAddresses(book, area, ExcelSpecialCellKind.Formulas), [Is].EqualTo({"A2:C2"}))
            Assert.That(SpecialAddresses(book, area, ExcelSpecialCellKind.Formulas, ExcelSpecialCellValueTypes.Text,
                                         FormulaCalculationMode.CalculateIfMissing), [Is].EqualTo({"B2"}))
            Assert.That(SpecialAddresses(book, area, ExcelSpecialCellKind.Blanks), [Is].EqualTo({"D1:D2", "A3:D3"}))
            Assert.That(SpecialAddresses(book, area, ExcelSpecialCellKind.LastUsedCell), [Is].EqualTo({"G10"}))
        End Using
    End Sub

    <Test>
    Public Sub SpecialCellsUsesVisibilityNotesAndWorksheetRules()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim area As New ExcelRange("Sheet1", "A1:D5")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            book.SetRowHidden("Sheet1", 2, True)
            book.SetColumnHidden("Sheet1", 1, True)
            book.SetCellNote(New ExcelRange("Sheet1", "B3").AddressStart, New ExcelCellNote("Hidden note", "QA"))
            Dim rule As New ExcelDataValidationRule With {.Type = ExcelValidationType.Whole, .Comparison = ExcelRuleOperator.Between,
                                                        .Formula1 = "1", .Formula2 = "20"}
            book.SetDataValidation(New ExcelRange("Sheet1", "A1:A3"), rule)
            book.SetDataValidation(New ExcelRange("Sheet1", "C4:C5"), rule)
            book.SetDataValidation(New ExcelRange("Sheet1", "D3:D4"),
                                   New ExcelDataValidationRule With {.Type = ExcelValidationType.List, .Formula1 = """Yes,No"""})
            book.SetConditionalFormattingRule(New ExcelRange("Sheet1", "A1:A3"),
                New ExcelConditionalRule With {.Type = "expression", .Formula1 = "A1>1"})
            book.SetConditionalFormattingRule(New ExcelRange("Sheet1", "A2:A3"),
                New ExcelConditionalRule With {.Type = "expression", .Formula1 = "A2<10"})
            book.SetConditionalFormattingRule(New ExcelRange("Sheet1", "D3:D4"),
                New ExcelConditionalRule With {.Type = "expression", .Formula1 = "D3>1"})

            Assert.That(SpecialAddresses(book, area, ExcelSpecialCellKind.Visible), [Is].EqualTo({"A1:A2", "C1:D2", "A4:A5", "C4:D5"}))
            Assert.That(SpecialAddresses(book, area, ExcelSpecialCellKind.Notes), [Is].EqualTo({"B3"}))
            Assert.That(SpecialAddresses(book, area, ExcelSpecialCellKind.SameDataValidation), [Is].EqualTo({"A1:A3", "C4:C5"}))
            Assert.That(SpecialAddresses(book, area, ExcelSpecialCellKind.ConditionalFormatting), [Is].EqualTo({"A1:A3", "D3:D4"}))
            Assert.That(SpecialAddresses(book, area, ExcelSpecialCellKind.SameConditionalFormatting), [Is].EqualTo({"A1:A3"}))
        End Using
    End Sub

    <Test>
    Public Sub SpecialCellsDistinguishesFixedArrayAndDynamicSpillFollowers()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableCalculationEngine = False, .DisableInitialCalculation = True
        }
        Using output As New MemoryStream()
            Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                book.WriteDynamicArrayFormula("Sheet1", 0, 0, "SEQUENCE(3)", True)
                book.WriteRangeValues(New ExcelRange("Sheet1", "B1").AddressStart, New Object(,) {{1}, {2}, {3}})
                book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            output.Position = 0
            Using document = SpreadsheetDocument.Open(output, True)
                Dim sheet = document.WorkbookPart.WorksheetParts.Single().Worksheet
                Dim anchor = sheet.Descendants(Of Cell)().Single(Function(cell) cell.CellReference.Value = "B1")
                anchor.CellFormula = New CellFormula("ROW(B1:B3)") With {.FormulaType = CellFormulaValues.Array, .Reference = "B1:B3"}
                sheet.Save()
            End Using
            output.Position = 0
            Using book As New OpenXmlExcelDataOperations(output, options)
                Dim area As New ExcelRange("Sheet1", "A1:C3")
                Assert.That(SpecialAddresses(book, area, ExcelSpecialCellKind.Formulas), [Is].EqualTo({"A1:B1", "B2:B3"}))
                Assert.That(SpecialAddresses(book, area, ExcelSpecialCellKind.Formulas, ExcelSpecialCellValueTypes.Numbers),
                            [Is].EqualTo({"A1:B1", "B2:B3"}))
                Assert.That(SpecialAddresses(book, area, ExcelSpecialCellKind.Constants), [Is].Empty)
                Assert.That(SpecialAddresses(book, area, ExcelSpecialCellKind.Blanks), [Is].EqualTo({"C1:C3"}))
            End Using
        End Using
    End Sub

    Private Shared Function SpecialAddresses(book As OpenXmlExcelDataOperations, range As ExcelRange, kind As ExcelSpecialCellKind,
                                              Optional valueTypes As ExcelSpecialCellValueTypes = ExcelSpecialCellValueTypes.All,
                                              Optional calculationMode As FormulaCalculationMode = FormulaCalculationMode.UseCachedValueOnly) As String()
        Return book.FindSpecialCells(range, kind, valueTypes, calculationMode).
            Select(Function(area) If(area.AddressStart.Address = area.AddressEnd.Address, area.AddressStart.Address,
                                      area.AddressStart.Address & ":" & area.AddressEnd.Address)).ToArray()
    End Function

End Class
