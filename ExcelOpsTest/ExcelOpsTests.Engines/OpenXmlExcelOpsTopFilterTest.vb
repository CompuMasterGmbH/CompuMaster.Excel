Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <TestCase(False)>
    <TestCase(True)>
    Public Sub TopAndBottomFiltersUseTheFullNumericColumnAndPersistTiedCutoff(table As Boolean)
        Dim settings As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim range As New ExcelRange("Sheet1", "A1:B8")
        Dim tableName = If(table, "RankedEntries", Nothing)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, settings),
              output As New MemoryStream()
            book.WriteRangeValues(range.AddressStart, New Object(,) {
                {"Amount", "Region"}, {10, "East"}, {20, "East"}, {20, "West"}, {30, "West"},
                {5, "West"}, {"100", "East"}, {Nothing, "East"}
            })
            Dim top = {New ExcelTopFilter(0, 50, percent:=True)}
            Dim east = {New ExcelComparisonFilter(1, ExcelRuleOperator.Equal, "East")}
            If table Then
                book.AddExcelTable(range, tableName)
                book.SetExcelTableTopFilters("Sheet1", tableName, top, east)
            Else
                book.SetWorksheetTopFilters(range, top, east)
            End If
            Assert.That(Enumerable.Range(1, 7).Where(Function(row) Not book.GetRowOutline("Sheet1", row).Hidden),
                        [Is].EqualTo({2}), "The cutoff uses all numeric rows, including the West rows.")
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim sheet = file.WorkbookPart.WorksheetParts.Single()
                Dim filter = If(table, sheet.TableDefinitionParts.Single().Table.GetFirstChild(Of AutoFilter)(),
                                sheet.Worksheet.GetFirstChild(Of AutoFilter)())
                Assert.That(filter.Descendants(Of Top10)().Single().FilterValue.Value, [Is].EqualTo(20))
            End Using
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, settings)
                Dim stored = reopened.GetTopFilters("Sheet1", tableName).Single()
                Assert.That(stored.ColumnIndex, [Is].Zero)
                Assert.That(stored.Limit, [Is].EqualTo(50))
                Assert.That(stored.Percent, [Is].True)
                Assert.That(stored.Bottom, [Is].False)
                reopened.WriteCellValue("Sheet1", 1, 0, 100)
                If table Then
                    reopened.ReapplyExcelTableValueFilters("Sheet1", tableName)
                Else
                    reopened.ReapplyWorksheetValueFilters("Sheet1")
                End If
                Assert.That(Enumerable.Range(1, 7).Where(Function(row) Not reopened.GetRowOutline("Sheet1", row).Hidden), [Is].EqualTo({1}))
                Dim bottom = {New ExcelTopFilter(0, 2, bottom:=True)}
                If table Then
                    reopened.SetExcelTableTopFilters("Sheet1", tableName, bottom)
                Else
                    reopened.SetWorksheetTopFilters(range, bottom)
                End If
                Assert.That(Enumerable.Range(1, 7).Where(Function(row) Not reopened.GetRowOutline("Sheet1", row).Hidden), [Is].EqualTo({2, 3, 5}))
            End Using
        End Using
    End Sub

End Class
