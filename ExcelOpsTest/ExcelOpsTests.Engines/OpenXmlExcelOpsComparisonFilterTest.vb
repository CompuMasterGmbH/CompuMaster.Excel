Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <TestCase(False)>
    <TestCase(True)>
    Public Sub ComparisonFiltersPersistDateNumberAndWildcardCriteriaAndAllowSorting(table As Boolean)
        Dim settings As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim range As New ExcelRange("Sheet1", "A1:C6")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, settings),
              output As New MemoryStream()
            book.WriteRangeValues(range.AddressStart, New Object(,) {
                {"Amount", "Period", "Region"},
                {2, New DateTime(2026, 5, 2), "East"},
                {5, New DateTime(2026, 5, 3), "East"},
                {10, New DateTime(2026, 5, 4), "West"},
                {15, New DateTime(2026, 5, 5), "Eastern"},
                {20, New DateTime(2026, 5, 6), "East"}
            })
            Dim filters = {
                New ExcelComparisonFilter(0, ExcelRuleOperator.GreaterThanOrEqual, 5, ExcelRuleOperator.LessThanOrEqual, 15),
                New ExcelComparisonFilter(1, ExcelRuleOperator.GreaterThanOrEqual, New DateTime(2026, 5, 3)),
                New ExcelComparisonFilter(2, ExcelRuleOperator.Equal, "East*")
            }
            If table Then
                book.AddExcelTable(range, "Selections")
                book.SetExcelTableComparisonFilters("Sheet1", "Selections", filters)
                book.SortExcelTable("Sheet1", "Selections", {New ExcelSortKey("Amount", descending:=True)})
            Else
                book.SetWorksheetComparisonFilters(range, filters)
                book.SortRange(range, {New ExcelSortKey(0, descending:=True)})
            End If
            Assert.That(book.ReadRangeValues(New ExcelRange("Sheet1", "A2:A6"), FormulaCalculationMode.UseCachedValueOnly).Cast(Of Object)(),
                        [Is].EqualTo({2.0, 15.0, 10.0, 5.0, 20.0}))
            Assert.That(Enumerable.Range(1, 5).Select(Function(row) book.GetRowOutline("Sheet1", row).Hidden),
                        [Is].EqualTo({True, False, True, False, True}))
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim sheet = file.WorkbookPart.WorksheetParts.Single()
                Dim filter = If(table, sheet.TableDefinitionParts.Single().Table.GetFirstChild(Of AutoFilter)(),
                                sheet.Worksheet.GetFirstChild(Of AutoFilter)())
                Assert.That(filter.Descendants(Of CustomFilter)().Count(), [Is].EqualTo(4))
            End Using
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, settings)
                Dim criteria = reopened.GetComparisonFilters("Sheet1", If(table, "Selections", Nothing))
                Assert.That(criteria.Count, [Is].EqualTo(3))
                Assert.That(criteria(0).Value, [Is].EqualTo("5"))
                Assert.That(criteria(0).SecondValue, [Is].EqualTo("15"))
                Assert.That(criteria(0).RequireBoth, [Is].True)
                Assert.That(criteria(2).Value, [Is].EqualTo("East*"))
                reopened.WriteCellValue("Sheet1", 3, 2, "EAST")
                If table Then
                    reopened.ReapplyExcelTableValueFilters("Sheet1", "Selections")
                Else
                    reopened.ReapplyWorksheetValueFilters("Sheet1")
                End If
                Assert.That(reopened.GetRowOutline("Sheet1", 3).Hidden, [Is].False)
                If table Then
                    reopened.SetExcelTableValueFilters("Sheet1", "Selections", Array.Empty(Of ExcelValueFilter)())
                Else
                    reopened.SetWorksheetValueFilters(range, Array.Empty(Of ExcelValueFilter)())
                End If
                Assert.That(Enumerable.Range(1, 5).All(Function(row) Not reopened.GetRowOutline("Sheet1", row).Hidden), [Is].True)
            End Using
        End Using
    End Sub

End Class
