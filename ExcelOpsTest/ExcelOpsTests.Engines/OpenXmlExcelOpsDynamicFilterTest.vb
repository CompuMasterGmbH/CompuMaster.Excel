Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <TestCase(False)>
    <TestCase(True)>
    Public Sub DynamicFiltersPersistCalendarPeriodsAndReapplyNumericAverage(table As Boolean)
        Dim settings As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim range As New ExcelRange("Sheet1", "A1:B7")
        Dim tableName = If(table, "DynamicEntries", Nothing)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, settings),
              output As New MemoryStream()
            book.WriteRangeValues(range.AddressStart, New Object(,) {
                {"When", "Amount"}, {New DateTime(2026, 11, 28), 60}, {New DateTime(2026, 11, 29), 50},
                {New DateTime(2026, 12, 1, 23, 55, 0), 40}, {New DateTime(2026, 12, 5), 10},
                {New DateTime(2026, 12, 6), 30}, {New DateTime(2026, 12, 3).ToOADate(), 40}
            })
            Dim filters = {
                New ExcelDynamicFilter(0, ExcelDynamicFilterKind.ThisWeek),
                New ExcelDynamicFilter(1, ExcelDynamicFilterKind.AboveAverage)
            }
            If table Then
                book.AddExcelTable(range, tableName)
                book.SetExcelTableDynamicFilters("Sheet1", tableName, filters, New DateTime(2026, 12, 2))
            Else
                book.SetWorksheetDynamicFilters(range, filters, New DateTime(2026, 12, 2))
            End If
            Assert.That(Enumerable.Range(1, 6).Where(Function(row) Not book.GetRowOutline("Sheet1", row).Hidden), [Is].EqualTo({2, 3}))
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim sheet = file.WorkbookPart.WorksheetParts.Single()
                Dim filter = If(table, sheet.TableDefinitionParts.Single().Table.GetFirstChild(Of AutoFilter)(),
                                sheet.Worksheet.GetFirstChild(Of AutoFilter)())
                Dim dynamicFilters = filter.Descendants(Of DynamicFilter)().ToArray()
                Assert.That(dynamicFilters(0).Val.Value, [Is].EqualTo(New DateTime(2026, 11, 29).ToOADate()))
                Assert.That(dynamicFilters(0).MaxVal.Value, [Is].EqualTo(New DateTime(2026, 12, 6).ToOADate()))
                Assert.That(dynamicFilters(1).Val.Value, [Is].EqualTo(230.0 / 6))
            End Using
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, settings)
                Assert.That(reopened.GetDynamicFilters("Sheet1", tableName).Select(Function(item) item.Kind),
                            [Is].EqualTo({ExcelDynamicFilterKind.ThisWeek, ExcelDynamicFilterKind.AboveAverage}))
                Dim selection = {New ExcelDynamicFilter(0, ExcelDynamicFilterKind.December),
                                 New ExcelDynamicFilter(1, ExcelDynamicFilterKind.BelowAverage)}
                If table Then
                    reopened.SetExcelTableDynamicFilters("Sheet1", tableName, selection)
                    reopened.WriteCellValue("Sheet1", 3, 1, 0)
                    reopened.ReapplyExcelTableValueFilters("Sheet1", tableName)
                Else
                    reopened.SetWorksheetDynamicFilters(range, selection)
                    reopened.WriteCellValue("Sheet1", 3, 1, 0)
                    reopened.ReapplyWorksheetValueFilters("Sheet1")
                End If
                Assert.That(Enumerable.Range(1, 6).Where(Function(row) Not reopened.GetRowOutline("Sheet1", row).Hidden), [Is].EqualTo({3, 4, 5}))
            End Using
        End Using
    End Sub

End Class
