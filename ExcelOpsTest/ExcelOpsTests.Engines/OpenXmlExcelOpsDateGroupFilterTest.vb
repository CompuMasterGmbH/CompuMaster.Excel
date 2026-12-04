Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <TestCase(False)>
    <TestCase(True)>
    Public Sub DateGroupFiltersPreserveMonthDayValueAndBlankSelections(table As Boolean)
        Dim settings As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim range As New ExcelRange("Sheet1", "A1:B10")
        Dim tableName = If(table, "GroupedDates", Nothing)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, settings),
              output As New MemoryStream()
            book.WriteRangeValues(range.AddressStart, New Object(,) {
                {"When", "Region"}, {New DateTime(2026, 12, 1), "East"}, {New DateTime(2026, 12, 31, 23, 59, 59), "North"},
                {New DateTime(2027, 1, 1), "East"}, {New DateTime(2027, 1, 3, 22, 0, 0), "East"}, {New DateTime(2027, 1, 3), "West"},
                {"Pending", "East"}, {Nothing, "East"}, {New DateTime(2026, 12, 12).ToOADate(), "East"}, {New DateTime(2025, 12, 2), "East"}
            })
            Dim selection = {
                New ExcelDateFilterSelection(New DateTime(2026, 12, 31), ExcelDateFilterPrecision.Month),
                New ExcelDateFilterSelection(New DateTime(2027, 1, 3, 23, 59, 0), ExcelDateFilterPrecision.Day)
            }
            Dim filters = {New ExcelDateGroupFilter(0, selection, includeBlanks:=True)}
            Dim values = {New ExcelValueFilter(1, {"East", "North"})}
            If table Then
                book.AddExcelTable(range, tableName)
                book.SetExcelTableDateGroupFilters("Sheet1", tableName, filters, values)
                Assert.Throws(Of ArgumentException)(Sub() book.SetExcelTableDateGroupFilters("Sheet1", tableName, filters, {New ExcelValueFilter(0, {"Pending"})}))
            Else
                book.SetWorksheetDateGroupFilters(range, filters, values)
                Assert.Throws(Of ArgumentException)(Sub() book.SetWorksheetDateGroupFilters(range, filters, {New ExcelValueFilter(0, {"Pending"})}))
            End If
            Assert.That(Enumerable.Range(1, 9).Where(Function(row) Not book.GetRowOutline("Sheet1", row).Hidden), [Is].EqualTo({1, 2, 4, 7}))
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using file = SpreadsheetDocument.Open(output, False)
                Dim sheet = file.WorkbookPart.WorksheetParts.Single()
                Dim filter = If(table, sheet.TableDefinitionParts.Single().Table.GetFirstChild(Of AutoFilter)(),
                                sheet.Worksheet.GetFirstChild(Of AutoFilter)())
                Dim groups = filter.Descendants(Of DateGroupItem)().ToArray()
                Assert.That(groups.Select(Function(item) item.DateTimeGrouping.Value), [Is].EqualTo({DateTimeGroupingValues.Month, DateTimeGroupingValues.Day}))
                Assert.That(groups(0).Month.Value, [Is].EqualTo(12))
                Assert.That(groups(0).Day, [Is].Null)
                Assert.That(groups(1).Day.Value, [Is].EqualTo(3))
                Assert.That(groups(1).Hour, [Is].Null)
            End Using
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, settings)
                Dim saved = reopened.GetDateGroupFilters("Sheet1", tableName).Single()
                Assert.That(saved.Groups.Select(Function(group) group.Value), [Is].EqualTo({New DateTime(2026, 12, 1), New DateTime(2027, 1, 3)}))
                Assert.That(saved.IncludeBlanks, [Is].True)
                reopened.WriteCellValue("Sheet1", 5, 1, "East")
                If table Then
                    reopened.ReapplyExcelTableValueFilters("Sheet1", tableName)
                Else
                    reopened.ReapplyWorksheetValueFilters("Sheet1")
                End If
                Assert.That(reopened.GetRowOutline("Sheet1", 5).Hidden, [Is].False)
            End Using
        End Using
    End Sub

    <Test>
    Public Sub DateGroupFiltersUseThe1904DateSystemAndRoundTripTheSameRows()
        Dim settings As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim range As New ExcelRange("Sheet1", "A1:A6")
        Using source As New MemoryStream(), output As New MemoryStream()
            Using blank As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, settings)
                blank.SaveCopyTo(source, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            source.Position = 0
            Using file = SpreadsheetDocument.Open(source, True)
                Dim workbook = file.WorkbookPart.Workbook
                If workbook.WorkbookProperties Is Nothing Then workbook.AddChild(New WorkbookProperties())
                workbook.WorkbookProperties.Date1904 = True
                workbook.Save()
            End Using
            source.Position = 0
            Using book As New OpenXmlExcelDataOperations(source, settings)
                book.WriteRangeValues(range.AddressStart, New Object(,) {
                    {"When"}, {New DateTime(2026, 12, 31, 23, 59, 59)}, {New DateTime(2027, 1, 1)}, {New DateTime(2027, 12, 31, 23, 59, 59)},
                    {New DateTime(2028, 1, 1)}, {New DateTime(2027, 2, 1).ToOADate()}
                })
                book.SetWorksheetDateGroupFilters(range, {New ExcelDateGroupFilter(0, {
                    New ExcelDateFilterSelection(New DateTime(2027, 6, 10), ExcelDateFilterPrecision.Year)
                })})
                book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, settings)
                reopened.ReapplyWorksheetValueFilters("Sheet1")
                Assert.That(Enumerable.Range(1, 5).Where(Function(row) Not reopened.GetRowOutline("Sheet1", row).Hidden), [Is].EqualTo({2, 3}))
                Assert.That(reopened.GetDateGroupFilters("Sheet1").Single().Groups.Single().Value, [Is].EqualTo(New DateTime(2027, 1, 1)))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub DateGroupFiltersTreatTheEndOfAnHourAsExclusive()
        Dim settings As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim range As New ExcelRange("Sheet1", "A1:A6")
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, settings)
            Dim limit As New DateTime(2026, 12, 31, 23, 0, 0)
            book.WriteRangeValues(range.AddressStart, New Object(,) {
                {"When"}, {limit.AddSeconds(-1)}, {limit}, {limit.AddMinutes(59).AddSeconds(59)}, {limit.AddHours(1)}, {limit.AddYears(1)}
            })
            Dim hour = New ExcelDateFilterSelection(limit.AddMinutes(55), ExcelDateFilterPrecision.Hour)
            Dim minute = New ExcelDateFilterSelection(limit.AddMinutes(15), ExcelDateFilterPrecision.Minute)
            book.SetWorksheetDateGroupFilters(range, {New ExcelDateGroupFilter(0, {minute, hour})})
            Assert.That(Enumerable.Range(1, 5).Where(Function(row) Not book.GetRowOutline("Sheet1", row).Hidden), [Is].EqualTo({2, 3}))
        End Using
    End Sub

End Class
