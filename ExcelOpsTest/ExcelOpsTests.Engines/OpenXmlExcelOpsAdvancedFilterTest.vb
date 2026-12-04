Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub AdvancedFilterCombinesCriteriaRowsAndKeepsSavedRangesInExcelFormat()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableInitialCalculation = True, .DisableCalculationEngine = False
        }
        Dim data As New ExcelRange("Sheet1", "A1:C9")
        Dim criteria As New ExcelRange("Sheet1", "F1:H3")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            book.WriteRangeValues(data.AddressStart, New Object(,) {
                {"Item", "Region", "Sales"}, {"A", "East", 12}, {"B", "Eastern", 25}, {"B", "Eastern", 25},
                {"C", "West", 20}, {"D", "West", 30}, {"E", "West", 10}, {"F", "North", 45}, {"G", "East", 12}
            })
            book.WriteRangeValues(criteria.AddressStart, New Object(,) {
                {"Region", "Sales", "Sales"}, {"East", ">=10", "<=30"}, {"=West", ">15", "<25"}
            })
            Assert.That(book.FindAdvancedFilterRows(data, criteria), [Is].EqualTo({1, 2, 3, 4, 8}))
            Assert.That(book.FindAdvancedFilterRows(data, criteria, uniqueOnly:=True), [Is].EqualTo({1, 2, 4, 8}))
            book.AddSheet("Extract")
            Dim count = book.CopyAdvancedFilterRows(data, criteria, New ExcelCell("Extract", "A1", ExcelCell.ValueTypes.All), {2, 0}, uniqueOnly:=True)
            Assert.That(count, [Is].EqualTo(4))
            Assert.That(book.ReadRangeValues(New ExcelRange("Extract", "A1:B5"), FormulaCalculationMode.UseCachedValueOnly).Cast(Of Object)(),
                        [Is].EqualTo(New Object() {"Sales", "Item", 12.0, "A", 25.0, "B", 20.0, "C", 12.0, "G"}))
            book.WriteCellValue("Sheet1", 0, 9, "Computed condition")
            book.WriteCellFormula("Sheet1", 1, 9, "AND(LEFT(B2,4)=""East"",C2>=20)", False)
            Assert.That(book.FindAdvancedFilterRows(data, New ExcelRange("Sheet1", "J1:J2")), [Is].EqualTo({2, 3}))
            book.SetWorksheetValueFilters(data, {New ExcelValueFilter(1, {"West"})})
            book.GroupRows("Sheet1", 7, 8)
            book.SetRowGroupCollapsed("Sheet1", 7, 8, True)
            book.ApplyWorksheetAdvancedFilter(data, criteria, uniqueOnly:=True)
            Assert.That(Enumerable.Range(1, 8).Where(Function(row) Not book.GetRowOutline("Sheet1", row).Hidden), [Is].EqualTo({1, 2, 4}))
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim part = file.WorkbookPart
                Assert.That(part.WorksheetParts.First().Worksheet.GetFirstChild(Of AutoFilter)(), [Is].Null)
                Assert.That(part.WorksheetParts.First().Worksheet.SheetProperties.FilterMode.Value, [Is].True)
                Assert.That(part.Workbook.DefinedNames.Elements(Of DefinedName)().
                    Single(Function(item) item.Name.Value = "_xlnm.Criteria").Text, [Is].EqualTo("Sheet1!$F$1:$H$3"))
            End Using
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Dim saved = reopened.GetWorksheetAdvancedFilter("Sheet1").Value
                Assert.That(saved.DataRange.AddressStart.Address, [Is].EqualTo(data.AddressStart.Address))
                Assert.That(saved.DataRange.AddressEnd.Address, [Is].EqualTo(data.AddressEnd.Address))
                Assert.That(saved.CriteriaRange.AddressStart.Address, [Is].EqualTo(criteria.AddressStart.Address))
                Assert.That(saved.CriteriaRange.AddressEnd.Address, [Is].EqualTo(criteria.AddressEnd.Address))
                reopened.ReapplyWorksheetAdvancedFilter("Sheet1")
                Assert.That(Enumerable.Range(1, 8).Where(Function(row) Not reopened.GetRowOutline("Sheet1", row).Hidden), [Is].EqualTo({1, 2, 3, 4}))
                reopened.ClearWorksheetAdvancedFilter("Sheet1")
                Assert.That(Enumerable.Range(1, 8).Where(Function(row) Not reopened.GetRowOutline("Sheet1", row).Hidden), [Is].EqualTo({1, 2, 3, 4, 5, 6}))
                reopened.ReapplyWorksheetAdvancedFilter("Sheet1")
                reopened.SetWorksheetValueFilters(data, {New ExcelValueFilter(1, {"West"})})
                Assert.That(Enumerable.Range(1, 8).Where(Function(row) Not reopened.GetRowOutline("Sheet1", row).Hidden), [Is].EqualTo({4, 5, 6}))
            End Using
        End Using
    End Sub

End Class
