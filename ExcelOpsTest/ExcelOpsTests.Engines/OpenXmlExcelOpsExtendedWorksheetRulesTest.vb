Imports System.IO
Imports Color = System.Drawing.Color
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub ExtendedDataValidationSupportsCrossSheetListsAndMultiAreaEdits()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim areas = {New ExcelRange("Sheet1", "A1:A2"), New ExcelRange("Sheet1", "C1:C2")}
        Dim criteria As New ExcelDataValidationRule With {.Type = ExcelValidationType.List, .Formula1 = "'Lookup'!$A$1:$A$2",
                                                         .ShowPrompt = True, .Prompt = "Choose a value."}
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options), output As New MemoryStream()
            book.AddSheet("Lookup")
            book.WriteRangeValues(New ExcelRange("Lookup", "A1").AddressStart, New Object(,) {{"North"}, {"South"}})
            book.SetDataValidationForAreas(areas, criteria, useExtendedStorage:=True)
            Assert.That(book.GetDataValidations("Sheet1"), [Is].Empty)
            Assert.That(book.GetExtendedDataValidations("Sheet1").Single().AppliesTo, [Is].EqualTo("A1:A2 C1:C2"))
            Assert.That(book.GetExtendedDataValidations("Sheet1").Single().Formula1, [Is].EqualTo("'Lookup'!$A$1:$A$2"))
            Assert.Throws(Of NotSupportedException)(Sub() book.SetDataValidationForAreas(
                {New ExcelRange("Sheet1", "A2:B3")}, criteria, useExtendedStorage:=True))
            criteria.ShowPrompt = False
            criteria.Prompt = Nothing
            book.SetDataValidationForAreas(areas, criteria, useExtendedStorage:=True)
            Assert.That(book.GetExtendedDataValidations("Sheet1").Single().ShowPrompt, [Is].False)
            Assert.That(book.GetExtendedDataValidations("Sheet1").Single().Prompt, [Is].Null)
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Assert.That(reopened.GetExtendedDataValidations("Sheet1").Single().Formula1, [Is].EqualTo("'Lookup'!$A$1:$A$2"))
                reopened.SetDataValidationForAreas(areas, Nothing, useExtendedStorage:=True)
                Assert.That(reopened.GetExtendedDataValidations("Sheet1"), [Is].Empty)
            End Using
        End Using
    End Sub

    <Test>
    Public Sub ConditionalFormattingSupportsMultipleAreasAndPriorityMoves()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableCalculationEngine = False, .DisableInitialCalculation = True
        }
        Dim area As New ExcelRange("Sheet1", "A2:C2")
        Dim areas = {New ExcelRange("Sheet1", "A2"), New ExcelRange("Sheet1", "C2")}
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options), output As New MemoryStream()
            book.WriteRangeValues(area.AddressStart, New Object(,) {{3, 10, 5}})
            Dim green = book.SetConditionalFormattingRuleForAreas(areas, New ExcelConditionalRule With {
                .Type = "expression", .Formula1 = "A2>2", .StopIfTrue = True,
                .Formatting = New ExcelCellFormatting With {.FillColor = Color.Green}
            })
            Dim orange = book.SetConditionalFormattingRuleForAreas(areas, New ExcelConditionalRule With {
                .Type = "expression", .Formula1 = "A2>4",
                .Formatting = New ExcelCellFormatting With {.FillColor = Color.Orange}
            })
            Assert.That(book.GetDisplayedCellFormatting(area.AddressEnd, calculateRules:=True).FillStyleColor.Rgb.Value.ToArgb(),
                        [Is].EqualTo(Color.Green.ToArgb()))
            book.MoveConditionalFormattingRule("Sheet1", orange, green)
            Assert.That(book.GetDisplayedCellFormatting(area.AddressEnd, calculateRules:=True).FillStyleColor.Rgb.Value.ToArgb(),
                        [Is].EqualTo(Color.Orange.ToArgb()))
            Assert.That(book.GetDisplayedCellFormatting(area.AddressStart, calculateRules:=True).FillStyleColor.Rgb.Value.ToArgb(),
                        [Is].EqualTo(Color.Green.ToArgb()))
            Assert.That(book.GetConditionalFormattingRules("Sheet1").Select(Function(rule) rule.Formula1), [Is].EqualTo({"A2>4", "A2>2"}))
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
        End Using
    End Sub

    <Test>
    Public Sub ConditionalDataBarMaintainsLinkedModernAppearanceAfterReordering()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim range As New ExcelRange("Sheet1", "B1:B5")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options), output As New MemoryStream()
            book.WriteRangeValues(range.AddressStart, New Object(,) {{-3}, {1}, {2}, {3}, {6}})
            Dim priority = book.SetConditionalFormattingRule(range, New ExcelConditionalRule With {
                .Type = "dataBar",
                .Visual = New ExcelConditionalVisual With {
                    .Thresholds = {New ExcelConditionalThreshold(ExcelConditionalThresholdKind.Min),
                                   New ExcelConditionalThreshold(ExcelConditionalThresholdKind.Max)},
                    .Colors = {New ExcelStyleColor(Color.Blue)}
                }
            })
            Assert.That(book.GetConditionalDataBarAppearance("Sheet1", priority), [Is].Null)
            book.SetConditionalFormattingRule(range, New ExcelConditionalRule With {.Type = "expression", .Formula1 = "B1=1"})
            book.SetConditionalDataBarAppearance("Sheet1", priority, New ExcelConditionalDataBarAppearance With {
                .Gradient = False, .Axis = ExcelDataBarAxis.Middle
            })
            book.MoveConditionalFormattingRule("Sheet1", priority, 2)
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Dim settings = reopened.GetConditionalDataBarAppearance("Sheet1", 2)
                Assert.That(settings.Gradient, [Is].False)
                Assert.That(settings.Axis, [Is].EqualTo(ExcelDataBarAxis.Middle))
                reopened.SetConditionalDataBarAppearance("Sheet1", 2, New ExcelConditionalDataBarAppearance With {.Axis = ExcelDataBarAxis.None})
                Assert.That(reopened.GetConditionalDataBarAppearance("Sheet1", 2).Axis, [Is].EqualTo(ExcelDataBarAxis.None))
            End Using
        End Using
    End Sub

End Class
