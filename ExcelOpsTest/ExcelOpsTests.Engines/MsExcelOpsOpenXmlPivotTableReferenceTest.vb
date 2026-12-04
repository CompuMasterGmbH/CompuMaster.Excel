Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports NativeExcel = Microsoft.Office.Interop.Excel
Imports NUnit.Framework

Namespace ExcelOpsTests.Engines

    Partial Public Class MsExcelOpsTest

        <TestCase(False)>
        <TestCase(True)>
        Public Sub ExcelRecognizesAndRefreshesOpenXmlAuthoredPivotTable(useExcelTable As Boolean)
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim excelCopy = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-excel-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {
                        {"Region", "Year", "Sales"}, {"West", 2025, 9}, {"East", 2025, 4},
                        {"West", 2026, 3}, {"West", 2025, 5}, {"East", 2026, 11}
                    })
                    Dim source As New ExcelRange("Sheet1", "A1:C6")
                    Dim target As New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All)
                    Dim layout As New ExcelPivotTableLayout("Region", "Sales") With {.ColumnField = "Year", .ValueCaption = "Total Sales"}
                    If useExcelTable Then
                        workbook.AddExcelTable(source, "SalesSource")
                        workbook.AddPivotTableFromExcelTable("SalesPivot", "SalesSource", target, layout, FormulaCalculationMode.UseCachedValueOnly)
                    Else
                        workbook.AddPivotTable("SalesPivot", source, target, layout, FormulaCalculationMode.UseCachedValueOnly)
                    End If
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim summary = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                Dim data = DirectCast(excel.Workbook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(summary.PivotTables("SalesPivot"), NativeExcel.PivotTable)
                Assert.That(pivot.Name, [Is].EqualTo("SalesPivot"))
                Assert.That(CDbl(summary.Range("E7").Value2), [Is].EqualTo(32))
                data.Range("C2").Value2 = 19.0
                Assert.That(pivot.RefreshTable(), [Is].True)
                Assert.That(CDbl(summary.Range("E7").Value2), [Is].EqualTo(42))
                excel.Workbook.SaveCopyAs(excelCopy)
                Using reopened As New OpenXmlExcelDataOperations(excelCopy, OpenMode.OpenExistingFile, options)
                    Assert.That(reopened.GetPivotTables("Summary").Single().Name, [Is].EqualTo("SalesPivot"))
                    reopened.WriteCellValue("Sheet1", 1, 2, 29)
                    reopened.RefreshPivotTable("Summary", "SalesPivot", FormulaCalculationMode.UseCachedValueOnly)
                    Assert.That(reopened.LookupCellValue(Of Double)("Summary", 6, 4, FormulaCalculationMode.UseCachedValueOnly), [Is].EqualTo(52))
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
                File.Delete(excelCopy)
            End Try
        End Sub

        <TestCase(False, False)>
        <TestCase(True, False)>
        <TestCase(False, True)>
        <TestCase(True, True)>
        Public Sub ExcelRefreshesOpenXmlMultiAxisPivotTable(topOnly As Boolean, outline As Boolean)
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-multi-pivot-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim excelCopy = Path.Combine(Path.GetTempPath(), "ExcelOps-multi-pivot-excel-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
                .DisableInitialCalculation = True
            }
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), OpenXmlExcelOpsTest.MultiAxisPivotRows)
                    Dim layout = OpenXmlExcelOpsTest.MultiAxisPivotLayout()
                    If outline Then layout.RowLayout = ExcelPivotRowLayout.Outline
                    If topOnly Then layout.ValueFilters = {New ExcelPivotValueFilter("Company", "Total Actual", 1)}
                    workbook.AddPivotTable("ControlPivot", New ExcelRange("Sheet1", "A1:G6"),
                        New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All), layout, cached)
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim summary = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                Dim data = DirectCast(excel.Workbook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(summary.PivotTables("ControlPivot"), NativeExcel.PivotTable)
                Dim lastRow = If(topOnly, 12, 14)
                Dim range = If(outline, "B5:O", "B5:N") & lastRow.ToString(Globalization.CultureInfo.InvariantCulture)
                Dim actual = If(outline, "N", "M") & lastRow.ToString(Globalization.CultureInfo.InvariantCulture)
                Dim plan = If(outline, "O", "N") & lastRow.ToString(Globalization.CultureInfo.InvariantCulture)
                Assert.That(pivot.TableRange1.Address(False, False), [Is].EqualTo(range))
                Assert.That(CStr(summary.Range("C3").Value2), [Is].EqualTo("OK"))
                If outline Then
                    Assert.That(CStr(summary.Range("B8").Value2), [Is].EqualTo("Company"))
                    Assert.That(CStr(summary.Range("B9").Value2), [Is].EqualTo(If(topOnly, "West", "East")))
                    Assert.That(CStr(summary.Range("C10").Value2), [Is].EqualTo(If(topOnly, "A", "B")))
                End If
                Assert.That(CDbl(summary.Range(actual).Value2), [Is].EqualTo(If(topOnly, 17, 21)))
                data.Range("E2").Value2 = 19.0
                Assert.That(pivot.RefreshTable(), [Is].True)
                Assert.That(pivot.TableRange1.Address(False, False), [Is].EqualTo(range))
                Assert.That(CDbl(summary.Range(actual).Value2), [Is].EqualTo(If(topOnly, 27, 31)))
                Assert.That(CDbl(summary.Range(plan).Value2), [Is].EqualTo(If(topOnly, 19, 26)))
                excel.Workbook.SaveCopyAs(excelCopy)
                Using reopened As New OpenXmlExcelDataOperations(excelCopy, OpenMode.OpenExistingFile, options)
                    Assert.That(reopened.GetPivotTableLayout("Summary", "ControlPivot").RowLayout,
                        [Is].EqualTo(If(outline, ExcelPivotRowLayout.Outline, ExcelPivotRowLayout.Compact)))
                    reopened.WriteCellValue("Sheet1", 1, 4, 29)
                    reopened.RefreshPivotTable("Summary", "ControlPivot", cached)
                    Assert.That(reopened.LookupCellValue(Of Double)("Summary", lastRow - 1, If(outline, 13, 12), cached),
                        [Is].EqualTo(If(topOnly, 37, 41)))
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
                File.Delete(excelCopy)
            End Try
        End Sub

        <TestCase(ExcelRuleOperator.Equal, 7, 7)>
        <TestCase(ExcelRuleOperator.NotEqual, 7, 36)>
        <TestCase(ExcelRuleOperator.LessThan, 7, 4)>
        <TestCase(ExcelRuleOperator.LessThanOrEqual, 7, 11)>
        <TestCase(ExcelRuleOperator.GreaterThan, 7, 32)>
        <TestCase(ExcelRuleOperator.GreaterThanOrEqual, 7, 39)>
        <TestCase(ExcelRuleOperator.Between, 7, 19, 12)>
        <TestCase(ExcelRuleOperator.NotBetween, 7, 24, 12)>
        Public Sub ExcelRefreshesOpenXmlPivotValueComparison(comparison As ExcelRuleOperator, threshold As Integer,
                                                           expected As Integer, Optional upper As Integer = -1)
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-value-filter-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim copied = Path.Combine(Path.GetTempPath(), "ExcelOps-value-filter-excel-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
                .DisableInitialCalculation = True
            }
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Dim bound = If(upper = -1, Nothing, CType(upper, Double?))
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), OpenXmlExcelOpsTest.PivotValueFilterRows)
                    Dim layout As New ExcelPivotTableLayout("Region", "Sales") With {
                        .ValueFilters = {New ExcelPivotValueFilter("Region", "Sum of Sales", comparison, threshold, bound)}
                    }
                    workbook.AddPivotTable("SalesPivot", New ExcelRange("Sheet1", "A1:B6"),
                        New ExcelCell("Sheet1", "D1", ExcelCell.ValueTypes.All), layout, cached)
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim sheet = DirectCast(excel.Workbook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(sheet.PivotTables("SalesPivot"), NativeExcel.PivotTable)
                Dim region = DirectCast(pivot.PivotFields("Region"), NativeExcel.PivotField)
                Assert.That(region.PivotFilters.Count, [Is].EqualTo(1))
                Assert.That(pivot.RefreshTable(), [Is].True)
                Dim range = pivot.TableRange1
                Assert.That(CDbl(DirectCast(range.Cells(range.Rows.Count, range.Columns.Count), NativeExcel.Range).Value2), [Is].EqualTo(expected))
                excel.Workbook.SaveCopyAs(copied)
                Using reopened As New OpenXmlExcelDataOperations(copied, OpenMode.OpenExistingFile, options)
                    reopened.RefreshPivotTable("Sheet1", "SalesPivot", cached)
                    OpenXmlExcelOpsTest.AssertPivotValueComparisonTotal(reopened, expected)
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
                File.Delete(copied)
            End Try
        End Sub

        <TestCase(5)>
        <TestCase(10)>
        Public Sub ExcelRefreshesOpenXmlNestedPivotValueFilter(threshold As Integer)
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-nested-value-filter-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim copied = Path.Combine(Path.GetTempPath(), "ExcelOps-nested-value-filter-excel-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
                .DisableInitialCalculation = True
            }
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    OpenXmlExcelOpsTest.CreateNestedComparisonPivot(workbook, threshold)
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim sheet = DirectCast(excel.Workbook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(sheet.PivotTables("SalesPivot"), NativeExcel.PivotTable)
                Assert.That(pivot.RefreshTable(), [Is].True)
                If threshold = 10 Then
                    Assert.That(sheet.Range("E2").Value2, [Is].Null)
                    Assert.That(sheet.Range("F2").Value2, [Is].Null)
                Else
                    Assert.That(sheet.Range("E3").Value2, [Is].EqualTo("B"))
                    Assert.That(sheet.Range("E5").Value2, [Is].EqualTo("A"))
                    Assert.That(sheet.Range("F6").Value2, [Is].EqualTo(18))
                End If
                excel.Workbook.SaveCopyAs(copied)
                Using reopened As New OpenXmlExcelDataOperations(copied, OpenMode.OpenExistingFile, options)
                    reopened.RefreshPivotTable("Sheet1", "SalesPivot", FormulaCalculationMode.UseCachedValueOnly)
                    OpenXmlExcelOpsTest.AssertNestedComparisonPivot(reopened, threshold)
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
                File.Delete(copied)
            End Try
        End Sub

        <TestCaseSource(GetType(OpenXmlExcelOpsTest), NameOf(OpenXmlExcelOpsTest.PivotCumulativeRankingCases))>
        Public Sub ExcelRefreshesOpenXmlPivotCumulativeRanking(ranking As ExcelPivotRanking, target As Double, lowest As Boolean,
                                                              a As Integer, b As Integer, c As Integer, d As Integer, expected As Integer)
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-ranking-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim copied = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-ranking-excel-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
                .DisableInitialCalculation = True
            }
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    OpenXmlExcelOpsTest.CreatePivotWithRanking(workbook, ranking, target, lowest, a, b, c, d)
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim sheet = DirectCast(excel.Workbook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(sheet.PivotTables("SalesPivot"), NativeExcel.PivotTable)
                Dim field = DirectCast(pivot.PivotFields("Region"), NativeExcel.PivotField)
                Assert.That(field.PivotFilters.Count, [Is].EqualTo(1))
                Dim expectedType = If(ranking = ExcelPivotRanking.Percent,
                    If(lowest, NativeExcel.XlPivotFilterType.xlBottomPercent, NativeExcel.XlPivotFilterType.xlTopPercent),
                    If(lowest, NativeExcel.XlPivotFilterType.xlBottomSum, NativeExcel.XlPivotFilterType.xlTopSum))
                Assert.That(field.PivotFilters.Item(1).FilterType, [Is].EqualTo(expectedType))
                Assert.That(pivot.RefreshTable(), [Is].True)
                Dim range = pivot.TableRange1
                Assert.That(CDbl(DirectCast(range.Cells(range.Rows.Count, range.Columns.Count), NativeExcel.Range).Value2), [Is].EqualTo(expected))
                excel.Workbook.SaveCopyAs(copied)
                Using reopened As New OpenXmlExcelDataOperations(copied, OpenMode.OpenExistingFile, options)
                    reopened.RefreshPivotTable("Sheet1", "SalesPivot", FormulaCalculationMode.UseCachedValueOnly)
                    OpenXmlExcelOpsTest.AssertPivotValueComparisonTotal(reopened, expected)
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
                File.Delete(copied)
            End Try
        End Sub

        <TestCase(False)>
        <TestCase(True)>
        Public Sub ExcelKeepsOpenXmlPivotItemGroupsAfterRefresh(showMembers As Boolean)
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-item-groups-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim copied = Path.Combine(Path.GetTempPath(), "ExcelOps-item-groups-excel-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
                .DisableInitialCalculation = True
            }
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    OpenXmlExcelOpsTest.CreateManualGroupPivot(workbook, showMembers)
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim sheet = DirectCast(excel.Workbook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(sheet.PivotTables("SalesPivot"), NativeExcel.PivotTable)
                Dim field = DirectCast(pivot.PivotFields("Territory"), NativeExcel.PivotField)
                Assert.That(field.Name, [Is].EqualTo("Territory"))
                Assert.That(CDbl(sheet.Range("E2").Value2), [Is].EqualTo(3))
                sheet.Range("B3").Value2 = 7.0
                Assert.That(pivot.RefreshTable(), [Is].True)
                Dim range = pivot.TableRange1
                Dim totals = Enumerable.Range(2, range.Rows.Count - 1).
                    Where(Function(row) CStr(DirectCast(range.Cells(row, 1), NativeExcel.Range).Value2) = "Coastal").
                    Select(Function(row) CDbl(DirectCast(range.Cells(row, 2), NativeExcel.Range).Value2)).ToArray()
                Assert.That(totals, [Is].EqualTo({8.0}))
                excel.Workbook.SaveCopyAs(copied)
                Using reopened As New OpenXmlExcelDataOperations(copied, OpenMode.OpenExistingFile, options)
                    Dim group = reopened.GetPivotTableLayout("Sheet1", "SalesPivot").ItemGroups.Single()
                    Assert.That(group.Caption, [Is].EqualTo("Coastal"))
                    Assert.That(group.Members, [Is].EquivalentTo({"East", "North"}))
                    reopened.RefreshPivotTable("Sheet1", "SalesPivot", FormulaCalculationMode.UseCachedValueOnly)
                    OpenXmlExcelOpsTest.AssertPivotValueComparisonTotal(reopened, 20)
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
                File.Delete(copied)
            End Try
        End Sub

        <TestCase(False)>
        <TestCase(True)>
        Public Sub ExcelRefreshesOpenXmlMultilevelPivotItemGroups(reverseDefinitions As Boolean)
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-item-hierarchy-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim copied = Path.Combine(Path.GetTempPath(), "ExcelOps-item-hierarchy-excel-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
                .DisableInitialCalculation = True
            }
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    OpenXmlExcelOpsTest.CreateMultilevelGroupPivot(workbook, reverseDefinitions)
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim sheet = DirectCast(excel.Workbook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(sheet.PivotTables("SalesPivot"), NativeExcel.PivotTable)
                Assert.That(DirectCast(pivot.RowFields, NativeExcel.PivotFields).Count, [Is].EqualTo(3))
                Assert.That(sheet.Range("D2").Value2, [Is].EqualTo("Domestic"))
                Assert.That(sheet.Range("E2").Value2, [Is].EqualTo(7))
                sheet.Range("B3").Value2 = 7.0
                Assert.That(pivot.RefreshTable(), [Is].True)
                Assert.That(sheet.Range("D2").Value2, [Is].EqualTo("Domestic"))
                Assert.That(sheet.Range("E2").Value2, [Is].EqualTo(12))
                excel.Workbook.SaveCopyAs(copied)
                Using reopened As New OpenXmlExcelDataOperations(copied, OpenMode.OpenExistingFile, options)
                    OpenXmlExcelOpsTest.AssertMultilevelPivotGroups(reopened)
                    reopened.RefreshPivotTable("Sheet1", "SalesPivot", cached)
                    OpenXmlExcelOpsTest.AssertPivotValueComparisonTotal(reopened, 20)
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
                File.Delete(copied)
            End Try
        End Sub

        <TestCase(False)>
        <TestCase(True)>
        Public Sub ExcelRefreshesOpenXmlPivotNumberGroups(fractional As Boolean)
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-number-groups-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim copied = Path.Combine(Path.GetTempPath(), "ExcelOps-number-groups-excel-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
                .DisableInitialCalculation = True, .FormulaEvaluationCulture = Globalization.CultureInfo.InvariantCulture
            }
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    OpenXmlExcelOpsTest.CreateNumericGroupPivot(workbook, fractional)
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim sheet = DirectCast(excel.Workbook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(sheet.PivotTables("SalesPivot"), NativeExcel.PivotTable)
                Assert.That(pivot.RefreshTable(), [Is].True)
                Dim values = If(fractional, {1, 2, 7, 5, 13, 8, 36}, {1, 2, 7, 5, 6, 21})
                Assert.That(pivot.TableRange1.Rows.Count, [Is].EqualTo(values.Length + 1))
                For index = 0 To values.Length - 1
                    Assert.That(CDbl(DirectCast(pivot.TableRange1.Cells(index + 2, 2), NativeExcel.Range).Value2), [Is].EqualTo(values(index)))
                Next
                excel.Workbook.SaveCopyAs(copied)
                Using reopened As New OpenXmlExcelDataOperations(copied, OpenMode.OpenExistingFile, options)
                    reopened.RefreshPivotTable("Sheet1", "SalesPivot", FormulaCalculationMode.UseCachedValueOnly)
                    OpenXmlExcelOpsTest.AssertNumericGroupPivot(reopened, fractional)
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
                File.Delete(copied)
            End Try
        End Sub

        <TestCaseSource(GetType(OpenXmlExcelOpsTest), NameOf(OpenXmlExcelOpsTest.PivotCalendarIntervalCases))>
        Public Sub ExcelRefreshesOpenXmlExtendedCalendarIntervals(period As ExcelPivotDatePeriod, interval As Integer,
                                                                 labels As String(), expected As Integer())
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-calendar-interval-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim copied = Path.Combine(Path.GetTempPath(), "ExcelOps-calendar-interval-excel-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options = OpenXmlExcelOpsTest.PivotIntervalOptions()
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    OpenXmlExcelOpsTest.CreateExtendedCalendarPivot(workbook, period, interval)
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim sheet = DirectCast(excel.Workbook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(sheet.PivotTables("SalesPivot"), NativeExcel.PivotTable)
                Assert.That(pivot.RefreshTable(), [Is].True)
                Assert.That(pivot.TableRange1.Rows.Count, [Is].EqualTo(expected.Length + 2))
                For index = 0 To expected.Length - 1
                    Dim row = index + 2
                    Assert.That(CDbl(DirectCast(pivot.TableRange1.Cells(row, 2), NativeExcel.Range).Value2), [Is].EqualTo(expected(index)))
                Next
                excel.Workbook.SaveCopyAs(copied)
                Using reopened As New OpenXmlExcelDataOperations(copied, OpenMode.OpenExistingFile, options)
                    reopened.RefreshPivotTable("Sheet1", "SalesPivot", cached)
                    OpenXmlExcelOpsTest.AssertExtendedCalendarPivot(reopened, labels, expected)
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
                File.Delete(copied)
            End Try
        End Sub

        <TestCase(False)>
        <TestCase(True)>
        <Apartment(Threading.ApartmentState.STA)>
        Public Sub ExcelPreservesOriginalConnectionAfterOpenXmlExternalPivotRefresh(useDataModel As Boolean)
            Dim root = Path.Combine(Path.GetTempPath(), "ExcelOps-external-pivot-" & Guid.NewGuid().ToString("N"))
            Directory.CreateDirectory(root)
            Dim source = Path.Combine(root, "Data.xlsx")
            Dim native = Path.Combine(root, "Native.xlsx")
            Dim refreshed = Path.Combine(root, "Refreshed.xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
                .DisableInitialCalculation = True
            }
            Dim nativeApp As NativeExcel.Application = Nothing
            Dim nativeBook As NativeExcel.Workbook = Nothing
            Try
                nativeApp = New NativeExcel.Application()
                nativeApp.DisplayAlerts = False
                nativeBook = nativeApp.Workbooks.Add()
                Dim sourceSheet = DirectCast(nativeBook.Worksheets.Item(1), NativeExcel.Worksheet)
                sourceSheet.Name = "SourceData"
                sourceSheet.Range("A1:B3").Value2 = New Object(,) {{"Region", "Sales"}, {"East", 4.0}, {"West", 7.0}}
                nativeBook.SaveAs(source, NativeExcel.XlFileFormat.xlOpenXMLWorkbook)
                nativeBook.Close(False)
                nativeBook = nativeApp.Workbooks.Add()
                Dim sheet = DirectCast(nativeBook.Worksheets.Item(1), NativeExcel.Worksheet)
                sheet.Name = "Sheet1"
                Dim connection = "OLEDB;Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & source &
                    ";Extended Properties=""Excel 12.0 Xml;HDR=YES"";"
                Dim link As NativeExcel.WorkbookConnection
                Try
                    If useDataModel Then nativeBook.Model.Initialize()
                    link = nativeBook.Connections.Add2("Source sales", "Synthetic workbook source", connection,
                        "SELECT Region, Sales FROM [SourceData$]", CInt(NativeExcel.XlCmdType.xlCmdSql), useDataModel, False)
                    If useDataModel Then
                        nativeBook.Model.Refresh()
                        link = nativeBook.Model.DataModelConnection
                    End If
                Catch ex As Runtime.InteropServices.COMException When ex.HResult = -2147221164
                    Assert.Ignore("The Excel test workstation needs the Microsoft ACE OLE DB provider.")
                    Return
                End Try
                Dim version = If(useDataModel, NativeExcel.XlPivotTableVersionList.xlPivotTableVersion15,
                    NativeExcel.XlPivotTableVersionList.xlPivotTableVersion12)
                Dim cache = nativeBook.PivotCaches().Create(NativeExcel.XlPivotTableSourceType.xlExternal, link, version)
                Dim report = cache.CreatePivotTable(sheet.Range("D1"), "SalesPivot")
                If useDataModel Then
                    Assert.That(cache.OLAP, [Is].True)
                Else
                    DirectCast(report.PivotFields("Region"), NativeExcel.PivotField).Orientation = NativeExcel.XlPivotFieldOrientation.xlRowField
                    report.AddDataField(report.PivotFields("Sales"), "Total Sales", NativeExcel.XlConsolidationFunction.xlSum)
                    Assert.That(CDbl(sheet.Range("E4").Value2), [Is].EqualTo(11))
                End If
                nativeBook.SaveAs(native, NativeExcel.XlFileFormat.xlOpenXMLWorkbook)
                nativeBook.Close(False)
                nativeBook = Nothing
                Using workbook As New OpenXmlExcelDataOperations(native, OpenMode.OpenExistingFile, options)
                    Dim info = workbook.GetPivotTables("Sheet1").Single()
                    Dim rows As Object(,) = {{"Region", "Sales"}, {"East", 12}, {"West", 7}}
                    If useDataModel Then
                        Dim external = workbook.GetWorkbookExternalData()
                        Assert.That(external.HasDataModel, [Is].True)
                        Assert.That(external.Connections.Single(Function(item) item.Id = info.SourceConnectionId.GetValueOrDefault()).IsOlap, [Is].True)
                        Assert.Throws(Of NotSupportedException)(Sub() workbook.RefreshExternalPivotTable("Sheet1", "SalesPivot", rows))
                    Else
                        Assert.That(info.SourceConnectionName, [Is].EqualTo("Source sales"))
                        workbook.RefreshExternalPivotTable("Sheet1", "SalesPivot", rows)
                        OpenXmlExcelOpsTest.AssertPivotValueComparisonTotal(workbook, 19)
                    End If
                    workbook.SaveCopyAs(refreshed, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                If useDataModel Then Assert.That(ReadPivotDataModel(refreshed), [Is].EqualTo(ReadPivotDataModel(native)))
                nativeBook = nativeApp.Workbooks.Open(refreshed, UpdateLinks:=0, ReadOnly:=True)
                sheet = DirectCast(nativeBook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                report = DirectCast(sheet.PivotTables("SalesPivot"), NativeExcel.PivotTable)
                If useDataModel Then
                    Assert.That(report.PivotCache().OLAP, [Is].True)
                    Assert.That(nativeBook.Model.ModelTables.Count, [Is].EqualTo(1))
                Else
                    Assert.That(CDbl(sheet.Range("E4").Value2), [Is].EqualTo(19))
                    Assert.That(report.RefreshTable(), [Is].True)
                    Assert.That(CDbl(sheet.Range("E4").Value2), [Is].EqualTo(11))
                End If
            Finally
                If nativeBook IsNot Nothing Then nativeBook.Close(False)
                If nativeApp IsNot Nothing Then nativeApp.Quit()
                For Each fileName In {source, native, refreshed}
                    File.Delete(fileName)
                Next
                Directory.Delete(root)
            End Try
        End Sub

        Private Shared Function ReadPivotDataModel(fileName As String) As Byte()
            Using document = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(fileName, False)
                Dim part = document.WorkbookPart.Parts.Select(Function(item) item.OpenXmlPart).
                    Single(Function(item) item.ContentType = "application/vnd.openxmlformats-officedocument.model+data")
                Using contents = part.GetStream(FileMode.Open, FileAccess.Read), output As New MemoryStream()
                    contents.CopyTo(output)
                    Return output.ToArray()
                End Using
            End Using
        End Function

        <Test>
        Public Sub ExcelRefreshesOpenXmlCalendarPivotTable()
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-calendar-pivot-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim copied = Path.Combine(Path.GetTempPath(), "ExcelOps-calendar-excel-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
                .DisableInitialCalculation = True
            }
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), OpenXmlExcelOpsTest.PivotDateRows)
                    workbook.AddPivotTable("CalendarPivot", New ExcelRange("Sheet1", "A1:B4"),
                        New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All), OpenXmlExcelOpsTest.PivotCalendarLayout(), cached)
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim summary = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                Dim data = DirectCast(excel.Workbook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(summary.PivotTables("CalendarPivot"), NativeExcel.PivotTable)
                Assert.That(pivot.TableRange1.Address(False, False), [Is].EqualTo("B3:C12"))
                Assert.That(CDbl(summary.Range("C12").Value2), [Is].EqualTo(9))
                data.Range("B2").Value2 = 12.0
                Assert.That(pivot.RefreshTable(), [Is].True)
                Assert.That(pivot.TableRange1.Address(False, False), [Is].EqualTo("B3:C12"))
                Assert.That(CDbl(summary.Range("C12").Value2), [Is].EqualTo(19))
                excel.Workbook.SaveCopyAs(copied)
                Using reopened As New OpenXmlExcelDataOperations(copied, OpenMode.OpenExistingFile, options)
                    reopened.WriteCellValue("Sheet1", 1, 1, 22.0)
                    reopened.RefreshPivotTable("Summary", "CalendarPivot", cached)
                    Assert.That(reopened.LookupCellValue(Of Double)("Summary", 11, 2, cached), [Is].EqualTo(29))
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
                File.Delete(copied)
            End Try
        End Sub

        <Test>
        Public Sub ExcelPivotChartStaysLinkedAfterOpenXmlPivotTableRefresh()
            Dim original = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-chart-original-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim withChart = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-chart-linked-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim updated = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-chart-updated-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), OpenXmlExcelOpsTest.MultiAxisPivotRows)
                    workbook.AddPivotTable("ControlPivot", New ExcelRange("Sheet1", "A1:G6"),
                        New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All), OpenXmlExcelOpsTest.MultiAxisPivotLayout(), cached)
                    workbook.SaveCopyAs(original, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(original, OpenMode.OpenExistingFile, options)
                Dim sheet = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                sheet.Activate()
                sheet.Range("B5").Select()
                Dim shape = sheet.Shapes.AddChart2(-1, NativeExcel.XlChartType.xlColumnClustered, 400, 120, 560, 360)
                Assert.That(shape.Chart.PivotLayout.PivotTable.Name, [Is].EqualTo("ControlPivot"))
                excel.Workbook.SaveCopyAs(withChart)
                excel.Close()
                excel = Nothing
                Using workbook As New OpenXmlExcelDataOperations(withChart, OpenMode.OpenExistingFile, options)
                    workbook.WriteCellValue("Sheet1", 1, 4, 29.0)
                    workbook.RefreshPivotTable("Summary", "ControlPivot", cached)
                    Dim svg = System.Text.Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Summary",
                        New ChartExportOptions With {.UseCurrentWorksheetValues = True}).Single().ToArray())
                    Assert.That(svg, Does.Contain("Total Actual").And.Contain("West"))
                    workbook.SaveCopyAs(updated, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                Using package = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(updated, False)
                    Dim chart = package.WorkbookPart.WorksheetParts.Select(Function(part) part.DrawingsPart).
                        Where(Function(part) part IsNot Nothing).SelectMany(Function(part) part.ChartParts).Single()
                    Dim data = chart.ChartSpace.Descendants(Of DocumentFormat.OpenXml.Drawing.Charts.NumericValue)().
                        Select(Function(item) item.Text).ToArray()
                    Assert.That(data, Does.Contain("34"))
                End Using
                excel = CreateInstance(updated, OpenMode.OpenExistingFile, options)
                sheet = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                Assert.That(sheet.Shapes.Item(1).Chart.PivotLayout.PivotTable.Name, [Is].EqualTo("ControlPivot"))
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(original)
                File.Delete(withChart)
                File.Delete(updated)
            End Try
        End Sub

        <Test>
        Public Sub ExcelRefreshesOpenXmlPivotTableCalculatedField()
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-calculated-pivot-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim copied = Path.Combine(Path.GetTempPath(), "ExcelOps-calculated-pivot-excel-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), OpenXmlExcelOpsTest.MultiAxisPivotRows)
                    Dim layout As New ExcelPivotTableLayout({"Company"}, {
                        New ExcelPivotValueField("Delta", caption:="Actual vs Plan"),
                        New ExcelPivotValueField("Variance", caption:="Variance Rate")
                    }) With {
                        .CalculatedFields = {New ExcelPivotCalculatedField("Delta", "=Actual-Plan"),
                            New ExcelPivotCalculatedField("Variance", "=Delta/Plan")},
                        .ReportFilters = {New ExcelPivotReportFilter("Status", {"OK"})}
                    }
                    workbook.AddPivotTable("FormulaPivot", New ExcelRange("Sheet1", "A1:G6"),
                        New ExcelCell("Summary", "B4", ExcelCell.ValueTypes.All), layout, cached)
                    Assert.That(workbook.LookupCellValue(Of Double)("Summary", 6, 2, cached), [Is].EqualTo(-5))
                    Assert.That(workbook.LookupCellValue(Of Double)("Summary", 6, 3, cached), [Is].EqualTo(-5.0 / 26.0))
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim summary = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                Dim data = DirectCast(excel.Workbook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(summary.PivotTables("FormulaPivot"), NativeExcel.PivotTable)
                data.Range("E2").Value2 = 19.0
                Assert.That(pivot.RefreshTable(), [Is].True)
                Assert.That(CDbl(summary.Range("C7").Value2), [Is].EqualTo(5))
                Assert.That(CDbl(summary.Range("D7").Value2), [Is].EqualTo(5.0 / 26.0).Within(0.000000000001))
                excel.Workbook.SaveCopyAs(copied)
                Using reopened As New OpenXmlExcelDataOperations(copied, OpenMode.OpenExistingFile, options)
                    reopened.WriteCellValue("Sheet1", 1, 4, 29.0)
                    reopened.RefreshPivotTable("Summary", "FormulaPivot", cached)
                    Assert.That(reopened.LookupCellValue(Of Double)("Summary", 6, 2, cached), [Is].EqualTo(15))
                    Assert.That(reopened.LookupCellValue(Of Double)("Summary", 6, 3, cached), [Is].EqualTo(15.0 / 26.0))
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
                File.Delete(copied)
            End Try
        End Sub

        <TestCase(False)>
        <TestCase(True)>
        Public Sub ExcelPivotTableKeepsExistingControlSelection(timeline As Boolean)
            Dim original = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-control-original-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim controlled = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-control-linked-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim updated = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-control-updated-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim controlName = If(timeline, "ControlDates", "ControlCompany")
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    Dim target As New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All)
                    If timeline Then
                        workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), OpenXmlExcelOpsTest.PivotDateRows)
                        workbook.AddPivotTable("ControlPivot", New ExcelRange("Sheet1", "A1:B4"), target, OpenXmlExcelOpsTest.PivotCalendarLayout(), cached)
                    Else
                        workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), OpenXmlExcelOpsTest.MultiAxisPivotRows)
                        workbook.AddPivotTable("ControlPivot", New ExcelRange("Sheet1", "A1:G6"), target, OpenXmlExcelOpsTest.MultiAxisPivotLayout(), cached)
                    End If
                    workbook.SaveCopyAs(original, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(original, OpenMode.OpenExistingFile, options)
                Dim sheet = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(sheet.PivotTables("ControlPivot"), NativeExcel.PivotTable)
                Dim control = excel.Workbook.SlicerCaches.Add2(pivot, If(timeline, "Booked", "Company"), controlName,
                    If(timeline, NativeExcel.XlSlicerCacheType.xlTimeline, NativeExcel.XlSlicerCacheType.xlSlicer))
                control.Slicers.Add(sheet, Name:=controlName & "View", Top:=20.0, Left:=420.0)
                If timeline Then
                    control.TimelineState.SetFilterDateRange(New DateTime(2025, 1, 1), New DateTime(2025, 12, 31))
                Else
                    control.SlicerItems.Item("East").Selected = False
                End If
                excel.Workbook.SaveCopyAs(controlled)
                excel.Close()
                excel = Nothing
                Using workbook As New OpenXmlExcelDataOperations(controlled, OpenMode.OpenExistingFile, options)
                    Dim info = workbook.GetPivotControls().Single()
                    Assert.That(info.Name, [Is].EqualTo(controlName))
                    Assert.That(info.IsTimeline, [Is].EqualTo(timeline))
                    If timeline Then
                        workbook.SetPivotTimelineSelection(controlName, New DateTime(2026, 1, 1), New DateTime(2026, 12, 31), cached)
                        Assert.That(workbook.LookupCellValue(Of Double)("Summary", 8, 2, cached), [Is].EqualTo(4))
                    Else
                        workbook.SetPivotSlicerSelection(controlName, {"East"}, cached)
                        Assert.That(workbook.LookupCellValue(Of String)("Summary", 8, 1, cached), [Is].EqualTo("East"))
                    End If
                    workbook.SaveCopyAs(updated, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(updated, OpenMode.OpenExistingFile, options)
                control = excel.Workbook.SlicerCaches.Item(controlName)
                Assert.That(control.PivotTables.Count, [Is].EqualTo(1))
                sheet = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                pivot = DirectCast(sheet.PivotTables("ControlPivot"), NativeExcel.PivotTable)
                Assert.That(pivot.RefreshTable(), [Is].True)
                If timeline Then
                    Assert.That(CDate(control.TimelineState.StartDate), [Is].EqualTo(New DateTime(2026, 1, 1)))
                Else
                    Assert.That(control.SlicerItems.Item("East").Selected, [Is].True)
                    Assert.That(control.SlicerItems.Item("West").Selected, [Is].False)
                End If
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(original)
                File.Delete(controlled)
                File.Delete(updated)
            End Try
        End Sub

        <Test>
        Public Sub ExcelRefreshesOpenXmlPivotTableCalculatedItem()
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-item-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim copied = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-item-excel-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {
                        {"Company", "Year", "Sales"}, {"West", 2025, 9}, {"East", 2025, 4},
                        {"West", 2026, 3}, {"West", 2025, 5}, {"East", 2026, 11}
                    })
                    Dim layout As New ExcelPivotTableLayout("Company", "Sales") With {
                        .ColumnField = "Year", .ValueCaption = "Total Sales",
                        .CalculatedItems = {New ExcelPivotCalculatedItem("Company", "Ratio", "=Company[West]/Company[East]"),
                            New ExcelPivotCalculatedItem("Company", "Combined", "=Company[Ratio]+Company[East]")}
                    }
                    workbook.AddPivotTable("FormulaPivot", New ExcelRange("Sheet1", "A1:C6"),
                        New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All), layout, cached)
                    Assert.That(workbook.LookupCellValue(Of Double)("Summary", 8, 4, cached), [Is].EqualTo(3.5 + 3.0 / 11.0).Within(0.000000000001))
                    Assert.That(workbook.LookupCellValue(Of Double)("Summary", 9, 4, cached), [Is].EqualTo(18.5 + 3.0 / 11.0).Within(0.000000000001))
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim summary = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                Dim data = DirectCast(excel.Workbook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(summary.PivotTables("FormulaPivot"), NativeExcel.PivotTable)
                data.Range("C2").Value2 = 19.0
                Assert.That(pivot.RefreshTable(), [Is].True)
                Assert.That(CStr(summary.Range("B9").Value2), [Is].EqualTo("Ratio"))
                Assert.That(CDbl(summary.Range("E9").Value2), [Is].EqualTo(6 + 3.0 / 11.0).Within(0.000000000001))
                Assert.That(CDbl(summary.Range("E10").Value2), [Is].EqualTo(21 + 3.0 / 11.0).Within(0.000000000001))
                Assert.That(CDbl(summary.Range("E11").Value2), [Is].EqualTo(69 + 6.0 / 11.0).Within(0.000000000001))
                excel.Workbook.SaveCopyAs(copied)
                Using reopened As New OpenXmlExcelDataOperations(copied, OpenMode.OpenExistingFile, options)
                    reopened.WriteCellValue("Sheet1", 1, 2, 29.0)
                    reopened.RefreshPivotTable("Summary", "FormulaPivot", cached)
                    Assert.That(reopened.LookupCellValue(Of Double)("Summary", 8, 4, cached), [Is].EqualTo(8.5 + 3.0 / 11.0).Within(0.000000000001))
                    Assert.That(reopened.LookupCellValue(Of Double)("Summary", 9, 4, cached), [Is].EqualTo(23.5 + 3.0 / 11.0).Within(0.000000000001))
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
                File.Delete(copied)
            End Try
        End Sub

        <TestCase(ExcelPivotChartType.Column, NativeExcel.XlChartType.xlColumnClustered)>
        <TestCase(ExcelPivotChartType.Bar, NativeExcel.XlChartType.xlBarClustered)>
        <TestCase(ExcelPivotChartType.Line, NativeExcel.XlChartType.xlLine)>
        <TestCase(ExcelPivotChartType.Area, NativeExcel.XlChartType.xlArea)>
        <TestCase(ExcelPivotChartType.Pie, NativeExcel.XlChartType.xlPie)>
        <TestCase(ExcelPivotChartType.Doughnut, NativeExcel.XlChartType.xlDoughnut)>
        Public Sub ExcelRecognizesOpenXmlPivotChartCreation(kind As ExcelPivotChartType, nativeKind As NativeExcel.XlChartType)
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-chart-created-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary Data")
                    workbook.AddSheet("Charts")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {
                        {"Company", "Sales"}, {"West", 9}, {"East", 4}, {"West", 3}
                    })
                    workbook.AddPivotTable("SalesPivot", New ExcelRange("Sheet1", "A1:B4"),
                        New ExcelCell("Summary Data", "B5", ExcelCell.ValueTypes.All),
                        New ExcelPivotTableLayout("Company", "Sales") With {.ValueCaption = "Total Sales"}, cached)
                    Dim id = workbook.AddPivotChart("Summary Data", "SalesPivot", New ExcelRange("Charts", "B2:L18"), "Sales chart", kind, cached)
                    Assert.That(workbook.GetWorksheetChartObjects("Charts").Single().Id, [Is].EqualTo(id))
                    Dim svg = System.Text.Encoding.UTF8.GetString(workbook.ExportWorksheetCharts("Charts").Single().ToArray())
                    Assert.That(svg, Does.Contain("East").And.Contain("West"))
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim sheet = DirectCast(excel.Workbook.Worksheets.Item("Charts"), NativeExcel.Worksheet)
                Dim chart = sheet.Shapes.Item("Sales chart").Chart
                Assert.That(chart.ChartType, [Is].EqualTo(nativeKind))
                Assert.That(chart.PivotLayout.PivotTable.Name, [Is].EqualTo("SalesPivot"))
                Assert.That(chart.PivotLayout.PivotTable.RefreshTable(), [Is].True)
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
            End Try
        End Sub

        <TestCase(False)>
        <TestCase(True)>
        Public Sub ExcelRecognizesTransferredPivotTableAndChart(move As Boolean)
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-chart-transferred-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Dim destinationChartSheet As String = Nothing
            Dim destinationPivot As String = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
                      target As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    For Each book In {workbook, target}
                        book.AddSheet("Summary Data")
                        book.AddSheet("Charts")
                        book.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {
                            {"Company", "Sales"}, {"West", 9}, {"East", 4}, {"West", 3}
                        })
                        book.AddPivotTable("SalesPivot", New ExcelRange("Sheet1", "A1:B4"),
                            New ExcelCell("Summary Data", "B5", ExcelCell.ValueTypes.All), New ExcelPivotTableLayout("Company", "Sales"), cached)
                    Next
                    workbook.AddPivotChart("Summary Data", "SalesPivot", New ExcelRange("Charts", "B2:L18"),
                        "Sales chart", ExcelPivotChartType.Column, cached)

                    Dim sheets = {"Charts", "Summary Data", "Sheet1"}
                    Dim result = If(move, workbook.MoveSheets(sheets, target), workbook.CopySheets(sheets, target))
                    destinationChartSheet = result.Single(Function(item) item.TargetSheetName.StartsWith("Charts", StringComparison.Ordinal)).TargetSheetName
                    Dim report = result.Single(Function(item) item.TargetSheetName.StartsWith("Summary Data", StringComparison.Ordinal)).TargetSheetName
                    Dim source = result.Single(Function(item) item.TargetSheetName.StartsWith("Sheet1", StringComparison.Ordinal)).TargetSheetName
                    destinationPivot = target.GetPivotTables(report).Single().Name
                    Assert.That(destinationPivot, [Is].Not.EqualTo("SalesPivot"))
                    Assert.That(target.GetPivotTables(report).Single().SourceSheet, [Is].EqualTo(source))
                    Dim svg = System.Text.Encoding.UTF8.GetString(target.ExportWorksheetCharts(destinationChartSheet).Single().ToArray())
                    Assert.That(svg, Does.Contain("East").And.Contain("West"))
                    target.WriteCellValue(source, 1, 1, 19.0)
                    target.RefreshPivotTable(report, destinationPivot, cached)
                    Assert.That(target.LookupCellValue(Of Double)(report, 7, 2, cached), [Is].EqualTo(26))
                    target.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim sheet = DirectCast(excel.Workbook.Worksheets.Item(destinationChartSheet), NativeExcel.Worksheet)
                Dim pivot = sheet.Shapes.Item("Sales chart").Chart.PivotLayout.PivotTable
                Assert.That(pivot.Name, [Is].EqualTo(destinationPivot))
                Assert.That(pivot.RefreshTable(), [Is].True)
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
            End Try
        End Sub

        <TestCase(False, False)>
        <TestCase(False, True)>
        <TestCase(True, False)>
        <TestCase(True, True)>
        Public Sub ExcelOpensSeparatelyTransferredPivotChartOrReport(move As Boolean, sendChart As Boolean)
            Dim chartPath = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-chart-separate-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Dim linked = Not sendChart AndAlso Not move
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
                      target As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    workbook.AddSheet("Charts")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {
                        {"Company", "Sales"}, {"West", 9}, {"East", 4}, {"West", 3}
                    })
                    workbook.AddPivotTable("SalesPivot", New ExcelRange("Sheet1", "A1:B4"),
                        New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All), New ExcelPivotTableLayout("Company", "Sales"), cached)
                    workbook.AddPivotChart("Summary", "SalesPivot", New ExcelRange("Charts", "B2:L18"), "Sales chart", ExcelPivotChartType.Column, cached)

                    Dim names = If(sendChart, {"Charts"}, {"Summary", "Sheet1"})
                    Dim result = If(move, workbook.MoveSheets(names, target), workbook.CopySheets(names, target))
                    Dim chartBook = If(sendChart, target, workbook)
                    Dim name = If(sendChart, result.Single().TargetSheetName, "Charts")
                    Dim svg = System.Text.Encoding.UTF8.GetString(chartBook.ExportWorksheetCharts(name).Single().ToArray())
                    Assert.That(svg, Does.Contain("East").And.Contain("West"))
                    If Not sendChart Then
                        Dim summary = result.Single(Function(item) item.TargetSheetName = "Summary").TargetSheetName
                        Dim pivot = target.GetPivotTables(summary).Single()
                        target.RefreshPivotTable(summary, pivot.Name, cached)
                        Assert.That(target.LookupCellValue(Of Double)(summary, 7, 2, cached), [Is].EqualTo(16))
                    End If
                    Assert.That(chartBook.SheetNames(), Does.Contain(name))
                    chartBook.SaveCopyAs(chartPath, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(chartPath, OpenMode.OpenExistingFile, options)
                Dim sheet = DirectCast(excel.Workbook.Worksheets.Item("Charts"), NativeExcel.Worksheet)
                Dim chart = DirectCast(sheet.ChartObjects(1), NativeExcel.ChartObject).Chart
                If linked Then
                    Assert.That(chart.PivotLayout.PivotTable.Name, [Is].EqualTo("SalesPivot"))
                Else
                    Assert.That(chart.PivotLayout, [Is].Null)
                    Dim series = DirectCast(chart.SeriesCollection(1), NativeExcel.Series)
                    Assert.That(DirectCast(series.Values, Array).Cast(Of Object)().Select(Function(value) CDbl(value)), [Is].EqualTo({4.0, 12.0}))
                End If
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(chartPath)
            End Try
        End Sub

        <Test>
        Public Sub ExcelOpensDetachedPivotChartWithNestedCategoryLabels()
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-nested-chart-copy-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
                      target As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    OpenXmlExcelOpsTest.CreateNestedComparisonPivot(workbook, 5)
                    workbook.AddSheet("Charts")
                    workbook.AddPivotChart("Sheet1", "SalesPivot", New ExcelRange("Charts", "B2:L18"), "Sales chart",
                        ExcelPivotChartType.Column, FormulaCalculationMode.UseCachedValueOnly)
                    workbook.CopySheet("Charts", target)
                    target.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim sheet = DirectCast(excel.Workbook.Worksheets.Item("Charts"), NativeExcel.Worksheet)
                Dim chart = DirectCast(sheet.ChartObjects(1), NativeExcel.ChartObject).Chart
                Assert.That(chart.PivotLayout, [Is].Null)
                Dim series = DirectCast(chart.SeriesCollection(1), NativeExcel.Series)
                Assert.That(DirectCast(series.XValues, Array).Cast(Of Object)().Select(Function(value) CStr(value)),
                    [Is].EqualTo({"X B", "Y A"}))
                Assert.That(DirectCast(series.Values, Array).Cast(Of Object)().Select(Function(value) CDbl(value)),
                    [Is].EqualTo({8.0, 10.0}))
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
            End Try
        End Sub

        <Test>
        Public Sub ExcelRecognizesOpenXmlPivotSlicers()
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-authored-slicers-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim updated = Path.Combine(Path.GetTempPath(), "ExcelOps-updated-slicers-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    workbook.AddSheet("Dashboard")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), OpenXmlExcelOpsTest.MultiAxisPivotRows)
                    Dim layout = OpenXmlExcelOpsTest.MultiAxisPivotLayout()
                    layout.AxisFilters = {New ExcelPivotReportFilter("Company", {"West"})}
                    workbook.AddPivotTable("ControlPivot", New ExcelRange("Sheet1", "A1:G6"),
                        New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All), layout, cached)
                    workbook.AddPivotSlicer("Summary", "ControlPivot", "Company", New ExcelRange("Dashboard", "B2:E14"), "CompanyFilter", "Company")
                    workbook.AddPivotSlicer("Summary", "ControlPivot", "Status", New ExcelRange("Dashboard", "G2:J14"), "StatusFilter")
                    Assert.That(workbook.GetPivotControls().Select(Function(item) item.Name), [Is].EquivalentTo({"CompanyFilter", "StatusFilter"}))
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim company = excel.Workbook.SlicerCaches.Item("CompanyFilter")
                Dim status = excel.Workbook.SlicerCaches.Item("StatusFilter")
                Assert.That(company.Slicers.Count, [Is].EqualTo(1))
                Assert.That(DirectCast(company.Slicers.Item(1).Shape.Parent, NativeExcel.Worksheet).Name, [Is].EqualTo("Dashboard"))
                Assert.That(company.SlicerItems.Item("West").Selected, [Is].True)
                Assert.That(company.SlicerItems.Item("East").Selected, [Is].False)
                Assert.That(status.SlicerItems.Item("Hold").Selected, [Is].False)
                excel.Close()
                excel = Nothing
                Using workbook As New OpenXmlExcelDataOperations(output, OpenMode.OpenExistingFile, options)
                    workbook.SetPivotSlicerSelection("CompanyFilter", {"East"}, cached)
                    workbook.SaveCopyAs(updated, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(updated, OpenMode.OpenExistingFile, options)
                company = excel.Workbook.SlicerCaches.Item("CompanyFilter")
                Assert.That(company.PivotTables.Count, [Is].EqualTo(1))
                Assert.That(company.SlicerItems.Item("East").Selected, [Is].True)
                Assert.That(company.SlicerItems.Item("West").Selected, [Is].False)
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
                File.Delete(updated)
            End Try
        End Sub

        <TestCase(False)>
        <TestCase(True)>
        Public Sub ExcelRefreshesOpenXmlNestedPivotTableCalculatedItem(innerField As Boolean)
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-nested-calcitem-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim copied = Path.Combine(Path.GetTempPath(), "ExcelOps-nested-calcitem-native-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Dim totalRow = If(innerField, 15, 16)
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), OpenXmlExcelOpsTest.MultiAxisPivotRows)
                    Dim field = If(innerField, "Center", "Company")
                    Dim layout As New ExcelPivotTableLayout({"Company", "Center"}, {New ExcelPivotValueField("Actual", caption:="Total Actual")}) With {
                        .ColumnFields = {"Year", "Quarter"},
                        .ReportFilters = {New ExcelPivotReportFilter("Status", {"OK"})},
                        .CalculatedItems = {New ExcelPivotCalculatedItem(field, "Delta", If(innerField, "=Center[A]-Center[B]", "=Company[West]-Company[East]"))}
                    }
                    workbook.AddPivotTable("FormulaPivot", New ExcelRange("Sheet1", "A1:G6"),
                        New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All), layout, cached)
                    Assert.That(workbook.LookupCellValue(Of Double)("Summary", totalRow - 1, 8, cached), [Is].EqualTo(If(innerField, 28, 34)))
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim summary = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                Dim data = DirectCast(excel.Workbook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(summary.PivotTables("FormulaPivot"), NativeExcel.PivotTable)
                data.Range("E2").Value2 = 19.0
                Assert.That(pivot.RefreshTable(), [Is].True)
                Assert.That(pivot.TableRange1.Address(False, False), [Is].EqualTo("B5:I" & totalRow.ToString(Globalization.CultureInfo.InvariantCulture)))
                Assert.That(CDbl(summary.Range("I" & totalRow.ToString(Globalization.CultureInfo.InvariantCulture)).Value2), [Is].EqualTo(If(innerField, 48, 54)))
                excel.Workbook.SaveCopyAs(copied)
                Using reopened As New OpenXmlExcelDataOperations(copied, OpenMode.OpenExistingFile, options)
                    reopened.WriteCellValue("Sheet1", 1, 4, 29.0)
                    reopened.RefreshPivotTable("Summary", "FormulaPivot", cached)
                    Assert.That(reopened.LookupCellValue(Of Double)("Summary", totalRow - 1, 8, cached), [Is].EqualTo(If(innerField, 68, 74)))
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
                File.Delete(copied)
            End Try
        End Sub

        <Test>
        Public Sub ExcelRefreshesOpenXmlPivotTableWithCalculatedFieldAndItem()
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-combined-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim copied = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-combined-native-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {
                        {"Company", "Year", "Sales"}, {"West", 2025, 9}, {"East", 2025, 4},
                        {"West", 2026, 3}, {"West", 2025, 5}, {"East", 2026, 11}
                    })
                    Dim layout As New ExcelPivotTableLayout({"Company"}, {
                        New ExcelPivotValueField("Sales", caption:="Total sales"),
                        New ExcelPivotValueField("SquareSales", caption:="Squared sales")
                    }) With {
                        .ColumnField = "Year",
                        .CalculatedFields = {New ExcelPivotCalculatedField("SquareSales", "=Sales^2")},
                        .CalculatedItems = {New ExcelPivotCalculatedItem("Company", "Net", "=Company[West]-Company[East]")}
                    }
                    workbook.AddPivotTable("FormulaPivot", New ExcelRange("Sheet1", "A1:C6"),
                        New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All), layout, cached)
                    Assert.That(workbook.LookupCellValue(Of Double)("Summary", 9, 3, cached), [Is].EqualTo(100))
                    Assert.That(workbook.LookupCellValue(Of Double)("Summary", 9, 5, cached), [Is].EqualTo(64))
                    Assert.That(workbook.LookupCellValue(Of Double)("Summary", 9, 7, cached), [Is].EqualTo(4))
                    Assert.That(workbook.LookupCellValue(Of Double)("Summary", 10, 7, cached), [Is].EqualTo(1156))
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim summary = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                Dim data = DirectCast(excel.Workbook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(summary.PivotTables("FormulaPivot"), NativeExcel.PivotTable)
                data.Range("C2").Value2 = 19.0
                Assert.That(pivot.RefreshTable(), [Is].True)
                Assert.That(CDbl(summary.Range("H10").Value2), [Is].EqualTo(144))
                Assert.That(CDbl(summary.Range("H11").Value2), [Is].EqualTo(2916))
                excel.Workbook.SaveCopyAs(copied)
                Using reopened As New OpenXmlExcelDataOperations(copied, OpenMode.OpenExistingFile, options)
                    reopened.WriteCellValue("Sheet1", 1, 2, 29.0)
                    reopened.RefreshPivotTable("Summary", "FormulaPivot", cached)
                    Assert.That(reopened.LookupCellValue(Of Double)("Summary", 9, 7, cached), [Is].EqualTo(484))
                    Assert.That(reopened.LookupCellValue(Of Double)("Summary", 10, 7, cached), [Is].EqualTo(5476))
                End Using
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
                File.Delete(copied)
            End Try
        End Sub

        <TestCase(False, False)>
        <TestCase(True, False)>
        <TestCase(False, True)>
        <TestCase(True, True)>
        Public Sub ExcelRecognizesTransferredPivotSlicerWithRemappedReportAndCache(move As Boolean, matchingControlName As Boolean)
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-slicer-copy-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Dim copiedReport As String = Nothing
            Dim copiedDashboard As String = Nothing
            Dim originalControlName = If(matchingControlName, "CompanyFilter", "OriginalFilter")
            Dim copiedControlName = If(matchingControlName, "CompanyFilter_2", "CompanyFilter")
            Try
                Using source As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
                      target As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    For Each book In {source, target}
                        book.AddSheet("Summary")
                        book.AddSheet("Dashboard")
                        book.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {
                            {"Company", "Sales"}, {"West", 9}, {"East", 4}, {"West", 3}
                        })
                        book.AddPivotTable("SalesPivot", New ExcelRange("Sheet1", "A1:B4"),
                            New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All), New ExcelPivotTableLayout("Company", "Sales"), cached)
                    Next
                    source.AddPivotSlicer("Summary", "SalesPivot", "Company", New ExcelRange("Dashboard", "B2:E14"), "CompanyFilter")
                    target.AddPivotSlicer("Summary", "SalesPivot", "Company", New ExcelRange("Dashboard", "B2:E14"), originalControlName)
                    source.AddSheet("Keep")
                    Dim sheets = {"Sheet1", "Summary", "Dashboard"}
                    Dim copies As IReadOnlyList(Of SheetTransferResult)
                    If move Then
                        Assert.Throws(Of NotSupportedException)(Sub() source.MoveSheets({"Sheet1", "Summary"}, target))
                        copies = source.MoveSheets(sheets, target)
                    Else
                        Using reportsOnly As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                            source.CopySheets({"Sheet1", "Summary"}, reportsOnly)
                            Assert.That(reportsOnly.GetPivotControls(), [Is].Empty)
                            Assert.That(reportsOnly.GetPivotTables("Summary"), Has.Count.EqualTo(1))
                        End Using
                        copies = source.CopySheets(sheets, target)
                    End If
                    copiedReport = copies.Single(Function(item) item.TargetSheetName.StartsWith("Summary", StringComparison.Ordinal)).TargetSheetName
                    copiedDashboard = copies.Single(Function(item) item.TargetSheetName.StartsWith("Dashboard", StringComparison.Ordinal)).TargetSheetName
                    Dim copiedPivot = target.GetPivotTables(copiedReport).Single().Name
                    Assert.That(copiedPivot, [Is].Not.EqualTo("SalesPivot"))
                    target.SetPivotSlicerSelection(copiedControlName, {"East"}, cached)
                    Assert.That(target.GetPivotControls().Single(Function(item) item.Name = copiedControlName).PivotTables, [Is].EqualTo({copiedPivot}))
                    If move Then
                        Assert.That(source.GetPivotControls(), [Is].Empty)
                        Assert.That(source.SheetNames(), [Is].EqualTo({"Keep"}))
                    Else
                        Assert.That(source.GetPivotControls().Single().PivotTables, [Is].EqualTo({"SalesPivot"}))
                    End If
                    target.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim copied = excel.Workbook.SlicerCaches.Item(copiedControlName)
                Dim original = excel.Workbook.SlicerCaches.Item(originalControlName)
                Assert.That(copied.SlicerItems.Item("East").Selected, [Is].True)
                Assert.That(copied.SlicerItems.Item("West").Selected, [Is].False)
                Assert.That(original.SlicerItems.Item("West").Selected, [Is].True)
                Assert.That(DirectCast(copied.Slicers.Item(1).Shape.Parent, NativeExcel.Worksheet).Name, [Is].EqualTo(copiedDashboard))
                Dim pivot = DirectCast(copied.PivotTables.Item(1), NativeExcel.PivotTable)
                Assert.That(DirectCast(pivot.Parent, NativeExcel.Worksheet).Name, [Is].EqualTo(copiedReport))
                Assert.That(pivot.RefreshTable(), [Is].True)
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
            End Try
        End Sub

        <Test>
        Public Sub ExcelRefreshesOpenXmlPivotWithFixedCalendarBounds()
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-fixed-bounds-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Dim start = New DateTime(2025, 1, 1)
            Dim finish = New DateTime(2025, 12, 31)
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {
                        {"Booked", "Revenue"}, {start.AddDays(-1), 2.0}, {start, 3.0}, {finish, 5.0}, {finish.AddDays(1), 11.0}
                    })
                    Dim layout As New ExcelPivotTableLayout("Year", "Revenue") With {
                        .DateGroups = {New ExcelPivotDateGroup("Booked", "Year", ExcelPivotDatePeriod.Year, start, finish)}
                    }
                    workbook.AddPivotTable("CalendarPivot", New ExcelRange("Sheet1", "A1:B5"),
                        New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All), layout, cached)
                    workbook.RefreshPivotTable("Summary", "CalendarPivot", cached)
                    Dim group = workbook.GetPivotTableLayout("Summary", "CalendarPivot").DateGroups.Single()
                    Assert.That(group.StartDate, [Is].EqualTo(start))
                    Assert.That(group.EndDate, [Is].EqualTo(finish))
                    For Each expected In {2.0, 8.0, 11.0, 21.0}.Select(Function(value, index) (Value:=value, Row:=index + 3))
                        Assert.That(workbook.LookupCellValue(Of Double)("Summary", expected.Row, 2, cached), [Is].EqualTo(expected.Value))
                    Next
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim sheet = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(sheet.PivotTables("CalendarPivot"), NativeExcel.PivotTable)
                Assert.That(pivot.RefreshTable(), [Is].True)
                For Each expected In {2.0, 8.0, 11.0, 21.0}.Select(Function(value, index) (Value:=value, Row:=index + 4))
                    Assert.That(CDbl(DirectCast(sheet.Cells(expected.Row, 3), NativeExcel.Range).Value2), [Is].EqualTo(expected.Value))
                Next
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
            End Try
        End Sub

        <Test>
        Public Sub ExcelRecognizesAPivotTimelineOnAnUngroupedSourceDate()
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-ungrouped-timeline-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Dim start = New DateTime(2026, 1, 1)
            Dim finish = New DateTime(2026, 12, 31)
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {
                        {"Booked", "Company", "Revenue"}, {start.AddDays(-1), "West", 7.0},
                        {start, "West", 4.0}, {finish, "East", 3.0}
                    })
                    workbook.AddPivotTable("CalendarPivot", New ExcelRange("Sheet1", "A1:C4"),
                        New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All), New ExcelPivotTableLayout("Company", "Revenue"), cached)
                    workbook.AddPivotTimeline("Summary", "CalendarPivot", "Booked", New ExcelRange("Summary", "G2:M10"), "Dates")
                    workbook.SetPivotTimelineSelection("Dates", start, finish, cached)
                    Assert.That(workbook.LookupCellValue(Of Double)("Summary", 5, 2, cached), [Is].EqualTo(7.0))
                    workbook.ClearPivotTimelineSelection("Dates", cached)
                    Assert.That(workbook.LookupCellValue(Of Double)("Summary", 5, 2, cached), [Is].EqualTo(14.0))
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim sheet = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(sheet.PivotTables("CalendarPivot"), NativeExcel.PivotTable)
                Dim control = excel.Workbook.SlicerCaches.Item("Dates")
                Assert.That(control.FilterCleared, [Is].True)
                control.TimelineState.SetFilterDateRange(start, finish)
                Assert.That(pivot.RefreshTable(), [Is].True)
                Assert.That(CDbl(sheet.Range("C6").Value2), [Is].EqualTo(7.0))
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
            End Try
        End Sub

        <TestCase(False)>
        <TestCase(True)>
        Public Sub ExcelRecognizesOpenXmlPivotTimeline(initialSelection As Boolean)
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-authored-timeline-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Dim start = New DateTime(2026, 1, 1)
            Dim finish = New DateTime(2026, 12, 31)
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    workbook.AddSheet("Dashboard")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), OpenXmlExcelOpsTest.PivotDateRows)
                    Dim layout = OpenXmlExcelOpsTest.PivotCalendarLayout()
                    If initialSelection Then layout.DateFilters = {New ExcelPivotDateFilter("Booked", start, finish)}
                    workbook.AddPivotTable("ControlPivot", New ExcelRange("Sheet1", "A1:B4"),
                        New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All), layout, cached)
                    Dim anchor As New ExcelRange("Dashboard", "B2:H10")
                    workbook.AddPivotTimeline("Summary", "ControlPivot", "Booked", anchor, "TimelineBooked", "Booking dates")
                    Assert.That(workbook.GetPivotControls().Single().IsTimeline, [Is].True)
                    Assert.Throws(Of ArgumentException)(Sub() workbook.AddPivotTimeline("Summary", "ControlPivot", "Booked", anchor, "TimelineBooked"))
                    Assert.Throws(Of NotSupportedException)(Sub() workbook.AddPivotTimeline("Summary", "ControlPivot", "Revenue", anchor, "TimelineRevenue"))
                    workbook.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim control = excel.Workbook.SlicerCaches.Item("TimelineBooked")
                Dim pivot = DirectCast(control.PivotTables.Item(1), NativeExcel.PivotTable)
                Assert.That(control.SlicerCacheType, [Is].EqualTo(NativeExcel.XlSlicerCacheType.xlTimeline))
                Assert.That(pivot.Name, [Is].EqualTo("ControlPivot"))
                Assert.That(control.Slicers.Item(1).Caption, [Is].EqualTo("Booking dates"))
                Assert.That(DirectCast(control.Slicers.Item(1).Shape.Parent, NativeExcel.Worksheet).Name, [Is].EqualTo("Dashboard"))
                Assert.That(control.FilterCleared, [Is].EqualTo(Not initialSelection))
                If Not initialSelection Then control.TimelineState.SetFilterDateRange(start, finish)
                Assert.That(pivot.RefreshTable(), [Is].True)
                Assert.That(CDate(control.TimelineState.StartDate), [Is].EqualTo(start))
                Assert.That(CDate(control.TimelineState.EndDate), [Is].EqualTo(finish))
                Assert.That(CDbl(DirectCast(pivot.Parent, NativeExcel.Worksheet).Range("C9").Value2), [Is].EqualTo(4))
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
            End Try
        End Sub

        <TestCase(False)>
        <TestCase(True)>
        Public Sub ExcelRecognizesTransferredPivotTimeline(move As Boolean)
            Dim prefix = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-timeline-" & Guid.NewGuid().ToString("N"))
            Dim original = prefix & "-original.xlsx"
            Dim controlled = prefix & "-controlled.xlsx"
            Dim output = prefix & "-output.xlsx"
            Dim standalone = prefix & "-standalone.xlsx"
            Dim movedControl = prefix & "-moved-control.xlsx"
            Dim retainedControl = prefix & "-retained-control.xlsx"
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Const controlName = "ControlDates"
            Const reportName = "ControlPivot"
            Dim excel As MsExcelDataOperations = Nothing
            Dim copiedDashboard As String = Nothing
            Dim copiedReport As String = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    workbook.AddSheet("Dashboard")
                    workbook.AddSheet("Keep")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), OpenXmlExcelOpsTest.PivotDateRows)
                    workbook.AddPivotTable(reportName, New ExcelRange("Sheet1", "A1:B4"),
                        New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All), OpenXmlExcelOpsTest.PivotCalendarLayout(), cached)
                    workbook.SaveCopyAs(original, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(original, OpenMode.OpenExistingFile, options)
                Dim summary = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                Dim dashboard = DirectCast(excel.Workbook.Worksheets.Item("Dashboard"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(summary.PivotTables(reportName), NativeExcel.PivotTable)
                Dim control = excel.Workbook.SlicerCaches.Add2(pivot, "Booked", controlName, NativeExcel.XlSlicerCacheType.xlTimeline)
                control.Slicers.Add(dashboard, Name:=controlName & "View", Top:=20.0, Left:=420.0)
                control.TimelineState.SetFilterDateRange(New DateTime(2025, 1, 1), New DateTime(2025, 12, 31))
                excel.Workbook.SaveCopyAs(controlled)
                excel.Close()
                excel = Nothing
                Using source As New OpenXmlExcelDataOperations(controlled, OpenMode.OpenExistingFile, options),
                      target As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    target.AddSheet("Summary")
                    target.AddSheet("Dashboard")
                    target.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), OpenXmlExcelOpsTest.PivotDateRows)
                    target.AddPivotTable(reportName, New ExcelRange("Sheet1", "A1:B4"),
                        New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All), OpenXmlExcelOpsTest.PivotCalendarLayout(), cached)
                    Dim sheets = {"Sheet1", "Summary", "Dashboard"}
                    Dim copies As IReadOnlyList(Of SheetTransferResult)
                    If move Then
                        Assert.Throws(Of NotSupportedException)(Sub() source.MoveSheets({"Sheet1", "Summary"}, target))
                        copies = source.MoveSheets(sheets, target)
                        Assert.That(source.GetPivotControls(), [Is].Empty)
                        Assert.That(source.SheetNames(), [Is].EqualTo({"Keep"}))
                    Else
                        Using reportsOnly As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                            source.CopySheets({"Sheet1", "Summary"}, reportsOnly)
                            Assert.That(reportsOnly.GetPivotControls(), [Is].Empty)
                            Assert.That(reportsOnly.GetPivotTables("Summary"), Has.Count.EqualTo(1))
                        End Using
                        Using controlsOnly As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                            source.CopySheets({"Dashboard"}, controlsOnly)
                            Assert.That(controlsOnly.GetPivotControls().Single().PivotTables, [Is].Empty)
                            controlsOnly.SaveCopyAs(standalone, SaveOptionsForDisabledCalculationEngines.NoReset)
                        End Using
                        copies = source.CopySheets(sheets, target)
                        Assert.That(source.GetPivotControls().Single().PivotTables, [Is].EqualTo({reportName}))
                    End If
                    copiedReport = copies.Single(Function(item) item.TargetSheetName.StartsWith("Summary", StringComparison.Ordinal)).TargetSheetName
                    copiedDashboard = copies.Single(Function(item) item.TargetSheetName.StartsWith("Dashboard", StringComparison.Ordinal)).TargetSheetName
                    Dim info = target.GetPivotControls().Single()
                    Dim copiedPivot = target.GetPivotTables(copiedReport).Single().Name
                    Assert.That(info.IsTimeline, [Is].True)
                    Assert.That(info.PivotTables, [Is].EqualTo({copiedPivot}))
                    Assert.That(copiedPivot, [Is].Not.EqualTo(reportName))
                    Assert.That(target.LookupCellValue(Of Double)(copiedReport, 5, 2, cached), [Is].EqualTo(5))
                    target.SetPivotTimelineSelection(controlName, New DateTime(2026, 1, 1), New DateTime(2026, 12, 31), cached)
                    Assert.That(target.LookupCellValue(Of Double)(copiedReport, 8, 2, cached), [Is].EqualTo(4))
                    target.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                control = excel.Workbook.SlicerCaches.Item(controlName)
                Assert.That(control.PivotTables.Count, [Is].EqualTo(1))
                Assert.That(DirectCast(control.Slicers.Item(1).Shape.Parent, NativeExcel.Worksheet).Name, [Is].EqualTo(copiedDashboard))
                pivot = DirectCast(control.PivotTables.Item(1), NativeExcel.PivotTable)
                Assert.That(DirectCast(pivot.Parent, NativeExcel.Worksheet).Name, [Is].EqualTo(copiedReport))
                Assert.That(pivot.RefreshTable(), [Is].True)
                Assert.That(CDate(control.TimelineState.StartDate), [Is].EqualTo(New DateTime(2026, 1, 1)))
                Assert.That(CDate(control.TimelineState.EndDate), [Is].EqualTo(New DateTime(2026, 12, 31)))
                If Not move Then
                    excel.Close()
                    excel = CreateInstance(standalone, OpenMode.OpenExistingFile, options)
                    control = excel.Workbook.SlicerCaches.Item(controlName)
                    Assert.That(control.PivotTables.Count, [Is].Zero)
                    Assert.That(control.Slicers.Count, [Is].EqualTo(1))
                    excel.Close()
                    Using source As New OpenXmlExcelDataOperations(controlled, OpenMode.OpenExistingFile, options),
                          controlsOnly As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                        source.MoveSheets({"Dashboard"}, controlsOnly)
                        Assert.That(controlsOnly.GetPivotControls().Single().PivotTables, [Is].Empty)
                        Assert.That(source.GetPivotControls(), [Is].Empty)
                        Assert.That(source.GetPivotTables("Summary"), Has.Count.EqualTo(1))
                        controlsOnly.SaveCopyAs(movedControl, SaveOptionsForDisabledCalculationEngines.NoReset)
                    End Using
                    excel = CreateInstance(movedControl, OpenMode.OpenExistingFile, options)
                    control = excel.Workbook.SlicerCaches.Item(controlName)
                    Assert.That(control.PivotTables.Count, [Is].Zero)
                    Assert.That(control.Slicers.Count, [Is].EqualTo(1))
                    excel.Close()
                    Using source As New OpenXmlExcelDataOperations(controlled, OpenMode.OpenExistingFile, options),
                          reportOnly As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                        source.MoveSheets({"Summary"}, reportOnly)
                        Assert.That(reportOnly.GetPivotControls(), [Is].Empty)
                        Assert.That(reportOnly.GetPivotTables("Summary"), Has.Count.EqualTo(1))
                        Assert.That(source.GetPivotControls().Single().PivotTables, [Is].Empty)
                        source.SaveCopyAs(retainedControl, SaveOptionsForDisabledCalculationEngines.NoReset)
                    End Using
                    excel = CreateInstance(retainedControl, OpenMode.OpenExistingFile, options)
                    control = excel.Workbook.SlicerCaches.Item(controlName)
                    Assert.That(control.PivotTables.Count, [Is].Zero)
                    Assert.That(control.Slicers.Count, [Is].EqualTo(1))
                End If
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(original)
                File.Delete(controlled)
                File.Delete(output)
                File.Delete(standalone)
                File.Delete(movedControl)
                File.Delete(retainedControl)
            End Try
        End Sub

        <TestCase(False)>
        <TestCase(True)>
        Public Sub ExcelRefreshesTransferredPivotWithItsSourceInTheOriginalWorkbook(move As Boolean)
            Dim prefix = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-retained-source-" & Guid.NewGuid().ToString("N"))
            Dim original = prefix & "-original.xlsx"
            Dim revised = prefix & "-revised.xlsx"
            Dim output = prefix & "-output.xlsx"
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Dim excelSource As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {
                        {"Company", "Sales"}, {"West", 9.0}, {"East", 4.0}
                    })
                    workbook.AddPivotTable("SalesPivot", New ExcelRange("Sheet1", "A1:B3"),
                        New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All), New ExcelPivotTableLayout("Company", "Sales"), cached)
                    workbook.SaveCopyAs(original, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                Using source As New OpenXmlExcelDataOperations(original, OpenMode.OpenExistingFile, options),
                      target As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    Dim sheets = {"Summary"}
                    Dim transferred = If(move, source.MoveSheets(sheets, target), source.CopySheets(sheets, target))
                    Assert.That(transferred.Single().TargetSheetName, [Is].EqualTo("Summary"))
                    Assert.That(target.LookupCellValue(Of Double)("Summary", 7, 2, cached), [Is].EqualTo(13.0))
                    If move Then Assert.That(source.SheetNames(), [Is].EqualTo({"Sheet1"}))
                    target.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                    source.WriteCellValue("Sheet1", 1, 1, 29.0)
                    source.SaveCopyAs(revised, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                File.Copy(revised, original, overwrite:=True)
                AlwaysCloseAllWorkbooksInNewEngineInstances = False
                excelSource = CreateInstance(original, OpenMode.OpenExistingFile, options)
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim summary = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(summary.PivotTables("SalesPivot"), NativeExcel.PivotTable)
                Assert.That(pivot.RefreshTable(), [Is].True)
                Assert.That(CDbl(summary.Range("C8").Value2), [Is].EqualTo(33.0))
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                If excelSource IsNot Nothing AndAlso Not excelSource.IsClosed Then excelSource.Close()
                File.Delete(original)
                File.Delete(revised)
                File.Delete(output)
            End Try
        End Sub

        <TestCase(False)>
        <TestCase(True)>
        Public Sub ExcelRefreshesTransferredPivotWithNamedTableSource(move As Boolean)
            Dim output = Path.Combine(Path.GetTempPath(), "ExcelOps-transferred-pivot-table-" & Guid.NewGuid().ToString("N") & ".xlsx")
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Dim excel As MsExcelDataOperations = Nothing
            Dim sourceName As String = Nothing
            Dim tableName As String = Nothing
            Try
                Using source As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
                      target As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    For Each book In {source, target}
                        book.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {
                            {"Company", "Sales"}, {"West", 9.0}, {"East", 4.0}
                        })
                        book.AddExcelTable(New ExcelRange("Sheet1", "A1:B3"), "SalesData")
                    Next
                    source.AddSheet("Summary")
                    source.AddSheet("Keep")
                    source.WriteCellFormula("Summary", 0, 0, "SUM(SalesData[Sales])", False)
                    source.AddPivotTableFromExcelTable("SalesPivot", "SalesData", New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All),
                        New ExcelPivotTableLayout("Company", "Sales"), cached)
                    Assert.Throws(Of NotSupportedException)(Sub() source.CopySheets({"Summary"}, target))
                    Dim sheets = {"Sheet1", "Summary"}
                    Dim transferred = If(move, source.MoveSheets(sheets, target), source.CopySheets(sheets, target))
                    sourceName = transferred(0).TargetSheetName
                    tableName = target.GetPivotTables("Summary").Single().SourceName
                    Assert.That(tableName, [Is].EqualTo("SalesData_2"))
                    Assert.That(target.LookupCellFormula("Summary", 0, 0), Does.Contain("SalesData_2[Sales]"))
                    target.WriteCellValue(sourceName, 3, 0, "East")
                    target.WriteCellValue(sourceName, 3, 1, 21.0)
                    target.ResizeExcelTable(tableName, New ExcelRange(sourceName, "A1:B4"))
                    target.RefreshPivotTable("Summary", "SalesPivot", cached)
                    Assert.That(target.LookupCellValue(Of Double)("Summary", 7, 2, cached), [Is].EqualTo(34.0))
                    If move Then Assert.That(source.SheetNames(), [Is].EqualTo({"Keep"}))
                    target.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                Dim summary = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                Dim data = DirectCast(excel.Workbook.Worksheets.Item(sourceName), NativeExcel.Worksheet)
                Dim pivot = DirectCast(summary.PivotTables("SalesPivot"), NativeExcel.PivotTable)
                Assert.That(data.ListObjects.Item(tableName).Name, [Is].EqualTo(tableName))
                data.Range("B4").Value2 = 31.0
                Assert.That(pivot.RefreshTable(), [Is].True)
                Assert.That(CDbl(summary.Range("C8").Value2), [Is].EqualTo(44))
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(output)
            End Try
        End Sub

        <Test>
        Public Sub ExcelRefreshesTransferredPivotWithCustomNumberFormat()
            Dim prefix = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-number-format-" & Guid.NewGuid().ToString("N"))
            Dim original = prefix & "-original.xlsx"
            Dim formatted = prefix & "-formatted.xlsx"
            Dim output = prefix & "-output.xlsx"
            Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Const cached = FormulaCalculationMode.UseCachedValueOnly
            Const format = "0.0000 ""source"""
            Const targetFormat = "0.00000 ""target"""
            Dim excel As MsExcelDataOperations = Nothing
            Try
                Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    workbook.AddSheet("Summary")
                    workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {
                        {"Company", "Sales"}, {"West", 9}, {"East", 4}, {"West", 3}
                    })
                    workbook.AddPivotTable("SalesPivot", New ExcelRange("Sheet1", "A1:B4"),
                        New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All), New ExcelPivotTableLayout("Company", "Sales"), cached)
                    workbook.SaveCopyAs(original, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(original, OpenMode.OpenExistingFile, options)
                Dim summary = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                Dim pivot = DirectCast(summary.PivotTables("SalesPivot"), NativeExcel.PivotTable)
                DirectCast(pivot.DataFields(1), NativeExcel.PivotField).NumberFormat = format
                excel.Workbook.SaveCopyAs(formatted)
                excel.Close()
                excel = Nothing
                Using source As New OpenXmlExcelDataOperations(formatted, OpenMode.OpenExistingFile, options),
                      target As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                    target.WriteCellValue("Sheet1", 0, 0, 42.0)
                    target.ApplyCellFormatting(New ExcelRange("Sheet1", "A1"), New ExcelCellFormatting With {.NumberFormat = targetFormat})
                    Dim valueCell As New ExcelCell("Summary", "C6", ExcelCell.ValueTypes.All)
                    Dim storedFormat = source.GetCellFormatting(valueCell).NumberFormat
                    Assert.That(storedFormat, Does.Contain("source"))
                    source.CopySheets({"Sheet1", "Summary"}, target)
                    target.RefreshPivotTable("Summary", "SalesPivot", cached)
                    Assert.That(target.GetCellFormatting(valueCell).NumberFormat, [Is].EqualTo(storedFormat))
                    target.SaveCopyAs(output, SaveOptionsForDisabledCalculationEngines.NoReset)
                End Using
                excel = CreateInstance(output, OpenMode.OpenExistingFile, options)
                summary = DirectCast(excel.Workbook.Worksheets.Item("Summary"), NativeExcel.Worksheet)
                pivot = DirectCast(summary.PivotTables("SalesPivot"), NativeExcel.PivotTable)
                Assert.That(pivot.RefreshTable(), [Is].True)
                Assert.That(DirectCast(pivot.DataFields(1), NativeExcel.PivotField).NumberFormat, [Is].EqualTo(format))
                Dim targetSheet = DirectCast(excel.Workbook.Worksheets.Item("Sheet1"), NativeExcel.Worksheet)
                Assert.That(CStr(targetSheet.Range("A1").NumberFormat), [Is].EqualTo(targetFormat))
            Finally
                If excel IsNot Nothing AndAlso Not excel.IsClosed Then excel.Close()
                File.Delete(original)
                File.Delete(formatted)
                File.Delete(output)
            End Try
        End Sub

    End Class

End Namespace