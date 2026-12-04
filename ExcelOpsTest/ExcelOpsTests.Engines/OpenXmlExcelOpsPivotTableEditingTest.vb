Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    Private Shared ReadOnly PivotSampleRows As Object(,) = {
        {"Region", "Year", "Sales"}, {"West", 2025, 9}, {"East", 2025, 4},
        {"West", 2026, 3}, {"West", 2025, 5}, {"East", 2026, 11}
    }

    <Test>
    Public Sub EngineAuthorsAndRefreshesAnExcelPivotTable()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableInitialCalculation = True, .DisableCalculationEngine = False
        }
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              snapshot As New MemoryStream(), removed As New MemoryStream()
            workbook.AddSheet("Summary")
            workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotSampleRows)
            workbook.AddExcelTable(New ExcelRange("Sheet1", "A1:C6"), "SalesSource")
            Dim target As New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All)
            workbook.AddPivotTableFromExcelTable("SalesPivot", "SalesSource", target,
                New ExcelPivotTableLayout("Region", "Sales") With {.ColumnField = "Year", .ValueCaption = "Total Sales"}, cached)

            Dim pivot = workbook.GetPivotTables("Summary").Single()
            Assert.That(pivot.Address, [Is].EqualTo("B3:E7"))
            Assert.That(pivot.SourceKind, [Is].EqualTo("worksheet"))
            Assert.That(pivot.SourceName, [Is].EqualTo("SalesSource"))
            Assert.That(pivot.Fields, [Is].EqualTo({"Region", "Year", "Sales"}))
            Assert.That(workbook.LookupCellValue(Of Double)(New ExcelCell("Summary", "C5", ExcelCell.ValueTypes.All), cached), [Is].EqualTo(4))
            Assert.That(workbook.LookupCellValue(Of Double)(New ExcelCell("Summary", "E7", ExcelCell.ValueTypes.All), cached), [Is].EqualTo(32))
            workbook.WriteCellFormula("Summary", 0, 7, "GETPIVOTDATA(""Total Sales"",B3,""Region"",""East"",""Year"",2025)", True)
            Assert.That(workbook.LookupCellValue(Of Double)("Summary", 0, 7, cached), [Is].EqualTo(4))
            workbook.SetPivotTableRefreshOnOpen("Summary", "SalesPivot", True)
            workbook.SaveCopyTo(snapshot, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(snapshot)
            snapshot.Position = 0

            Using reopened As New OpenXmlExcelDataOperations(snapshot, options)
                Assert.That(reopened.GetPivotTables("Summary").Single().RefreshOnOpen, [Is].True)
                reopened.WriteRangeValues(New ExcelCell("Sheet1", "A7", ExcelCell.ValueTypes.All), New Object(,) {{"North", 2027, 23}})
                reopened.ResizeExcelTable("SalesSource", New ExcelRange("Sheet1", "A1:C7"))
                reopened.RefreshPivotTable("Summary", "SalesPivot", cached)
                Assert.That(reopened.GetPivotTables("Summary").Single().Address, [Is].EqualTo("B3:F8"))
                Assert.That(reopened.LookupCellValue(Of Double)(New ExcelCell("Summary", "F8", ExcelCell.ValueTypes.All), cached), [Is].EqualTo(55))
                reopened.SetPivotTableLayout("Summary", "SalesPivot",
                    New ExcelPivotTableLayout("Region", "Sales") With {.Aggregation = ExcelPivotAggregation.Average}, cached)
                Assert.That(reopened.GetPivotTables("Summary").Single().Address, [Is].EqualTo("B3:C7"))
                Assert.That(reopened.IsEmptyCell(New ExcelCell("Summary", "F8", ExcelCell.ValueTypes.All)), [Is].True)
                Assert.That(reopened.LookupCellValue(Of Double)(New ExcelCell("Summary", "C7", ExcelCell.ValueTypes.All), cached), [Is].EqualTo(55.0 / 6))
                reopened.SetPivotTableLayout("Summary", "SalesPivot",
                    New ExcelPivotTableLayout("Region", "Region") With {.Aggregation = ExcelPivotAggregation.Count}, cached)
                Assert.That(reopened.LookupCellValue(Of Double)("Summary", 6, 2, cached), [Is].EqualTo(6))
                reopened.SetPivotTableSourceRange("Summary", "SalesPivot", New ExcelRange("Sheet1", "A1:C3"), cached)
                Assert.That(reopened.GetPivotTables("Summary").Single().SourceAddress, [Is].EqualTo("A1:C3"))
                Assert.That(reopened.LookupCellValue(Of Double)("Summary", 5, 2, cached), [Is].EqualTo(2))
                Assert.That(reopened.RemovePivotTable("Summary", "SalesPivot"), [Is].True)
                Assert.That(reopened.RemovePivotTable("Summary", "SalesPivot"), [Is].False)
                Assert.That(reopened.GetPivotTables("Summary"), [Is].Empty)
                Assert.That(reopened.LookupCellValue(Of Double)("Sheet1", 6, 2, cached), [Is].EqualTo(23))
                reopened.SaveCopyTo(removed, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(removed)
            removed.Position = 0
            Using file = SpreadsheetDocument.Open(removed, False)
                Assert.That(file.WorkbookPart.PivotTableCacheDefinitionParts, [Is].Empty)
            End Using
        End Using
    End Sub

    Friend Shared ReadOnly PivotValueFilterRows As Object(,) = {
        {"Region", "Sales"}, {"A", 4}, {"B", 2}, {"B", 5}, {"C", 12}, {"D", 20}
    }

    <TestCase(ExcelRuleOperator.Equal, 7, 7)>
    <TestCase(ExcelRuleOperator.NotEqual, 7, 36)>
    <TestCase(ExcelRuleOperator.LessThan, 7, 4)>
    <TestCase(ExcelRuleOperator.LessThanOrEqual, 7, 11)>
    <TestCase(ExcelRuleOperator.GreaterThan, 7, 32)>
    <TestCase(ExcelRuleOperator.GreaterThanOrEqual, 7, 39)>
    <TestCase(ExcelRuleOperator.Between, 7, 19, 12)>
    <TestCase(ExcelRuleOperator.NotBetween, 7, 24, 12)>
    Public Sub PivotValueComparisonFiltersAggregateGroupsAndRoundTrip(comparison As ExcelRuleOperator, threshold As Integer,
                                                                     expected As Integer, Optional upper As Integer = -1)
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Dim bound = If(upper = -1, Nothing, CType(upper, Double?))
        Using snapshot As New MemoryStream()
            Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotValueFilterRows)
                Dim layout As New ExcelPivotTableLayout("Region", "Sales") With {
                    .ValueFilters = {New ExcelPivotValueFilter("Region", "Sum of Sales", comparison, threshold, bound)}
                }
                workbook.AddPivotTable("SalesPivot", New ExcelRange("Sheet1", "A1:B6"),
                    New ExcelCell("Sheet1", "D1", ExcelCell.ValueTypes.All), layout, cached)
                AssertPivotValueComparisonTotal(workbook, expected)
                workbook.SaveCopyTo(snapshot, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(snapshot)
            snapshot.Position = 0
            Using workbook As New OpenXmlExcelDataOperations(snapshot, options)
                Dim rule = workbook.GetPivotTableLayout("Sheet1", "SalesPivot").ValueFilters.Single()
                Assert.That(rule.Comparison, [Is].EqualTo(comparison))
                Assert.That(rule.Value, [Is].EqualTo(threshold))
                Assert.That(rule.UpperValue, [Is].EqualTo(bound))
                workbook.RefreshPivotTable("Sheet1", "SalesPivot", cached)
                AssertPivotValueComparisonTotal(workbook, expected)
            End Using
        End Using
    End Sub

    <TestCase(5)>
    <TestCase(10)>
    Public Sub PivotValueFilterUsesEachParentGroup(threshold As Integer)
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using snapshot As New MemoryStream(), workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            CreateNestedComparisonPivot(workbook, threshold)
            AssertNestedComparisonPivot(workbook, threshold)
            workbook.SaveCopyTo(snapshot, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(snapshot)
            snapshot.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(snapshot, options)
                reopened.RefreshPivotTable("Sheet1", "SalesPivot", cached)
                AssertNestedComparisonPivot(reopened, threshold)
            End Using
        End Using
    End Sub

    Friend Shared Sub CreateNestedComparisonPivot(workbook As OpenXmlExcelDataOperations, threshold As Integer)
        workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {
            {"Region", "Company", "Sales"}, {"X", "A", 1}, {"X", "B", 8}, {"Y", "A", 10}, {"Y", "B", 1}
        })
        Dim layout As New ExcelPivotTableLayout({"Region", "Company"}, {New ExcelPivotValueField("Sales")}) With {
            .ValueFilters = {New ExcelPivotValueFilter("Company", "Sum of Sales", ExcelRuleOperator.GreaterThan, threshold)}
        }
        workbook.AddPivotTable("SalesPivot", New ExcelRange("Sheet1", "A1:C5"),
            New ExcelCell("Sheet1", "E1", ExcelCell.ValueTypes.All), layout, FormulaCalculationMode.UseCachedValueOnly)
    End Sub

    Friend Shared Sub AssertNestedComparisonPivot(workbook As OpenXmlExcelDataOperations, threshold As Integer)
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        If threshold = 10 Then
            Assert.That(workbook.IsEmptyCell(New ExcelCell("Sheet1", "E2", ExcelCell.ValueTypes.All)), [Is].True)
            Assert.That(workbook.IsEmptyCell(New ExcelCell("Sheet1", "F2", ExcelCell.ValueTypes.All)), [Is].True)
        Else
            Assert.That(workbook.LookupCellValue(Of String)("Sheet1", 2, 4, cached), [Is].EqualTo("B"))
            Assert.That(workbook.LookupCellValue(Of String)("Sheet1", 4, 4, cached), [Is].EqualTo("A"))
            AssertPivotValueComparisonTotal(workbook, 18)
        End If
    End Sub

    Friend Shared ReadOnly PivotCumulativeRankingCases As Object()() = {
        New Object() {ExcelPivotRanking.Percent, 50.0, False, 4, 7, 12, 20, 32},
        New Object() {ExcelPivotRanking.Percent, 50.0, True, 4, 7, 12, 20, 23},
        New Object() {ExcelPivotRanking.Percent, 100.0, False, -10, 1, 7, 20, 20},
        New Object() {ExcelPivotRanking.Percent, 50.0, False, -10, -8, -2, -1, -11},
        New Object() {ExcelPivotRanking.Percent, 50.0, True, -10, -8, -2, -1, -18},
        New Object() {ExcelPivotRanking.Percent, 50.0, False, -4, 1, 1, 2, 0},
        New Object() {ExcelPivotRanking.Sum, 11.1, True, 4, 7, 12, 20, 23},
        New Object() {ExcelPivotRanking.Sum, 11.0, True, 4, 7, 12, 20, 11},
        New Object() {ExcelPivotRanking.Sum, 11.0, False, 4, 7, 12, 12, 12},
        New Object() {ExcelPivotRanking.Sum, 0.0, False, 4, 7, 12, 20, 20},
        New Object() {ExcelPivotRanking.Sum, 15.0, True, -10, 1, 7, 20, 18}
    }

    <TestCaseSource(GetType(OpenXmlExcelOpsTest), NameOf(PivotCumulativeRankingCases))>
    Public Sub PivotCumulativeRankingRoundTrips(ranking As ExcelPivotRanking, target As Double, lowest As Boolean,
                                                a As Integer, b As Integer, c As Integer, d As Integer, expected As Integer)
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using snapshot As New MemoryStream()
            Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                CreatePivotWithRanking(workbook, ranking, target, lowest, a, b, c, d)
                AssertPivotValueComparisonTotal(workbook, expected)
                workbook.SaveCopyTo(snapshot, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(snapshot)
            snapshot.Position = 0
            Using workbook As New OpenXmlExcelDataOperations(snapshot, options)
                Dim rule = workbook.GetPivotTableLayout("Sheet1", "SalesPivot").ValueFilters.Single()
                Assert.That(rule.Ranking, [Is].EqualTo(ranking))
                Assert.That(rule.Value, [Is].EqualTo(target))
                Assert.That(rule.TakeLowest, [Is].EqualTo(lowest))
                workbook.RefreshPivotTable("Sheet1", "SalesPivot", FormulaCalculationMode.UseCachedValueOnly)
                AssertPivotValueComparisonTotal(workbook, expected)
            End Using
        End Using
    End Sub

    Friend Shared Sub CreatePivotWithRanking(workbook As OpenXmlExcelDataOperations, ranking As ExcelPivotRanking, target As Double,
                                            lowest As Boolean, a As Integer, b As Integer, c As Integer, d As Integer)
        workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {
            {"Region", "Sales"}, {"A", a}, {"B", b}, {"C", c}, {"D", d}
        })
        Dim layout As New ExcelPivotTableLayout("Region", "Sales") With {
            .ValueFilters = {New ExcelPivotValueFilter("Region", "Sum of Sales", ranking, target, lowest)}
        }
        workbook.AddPivotTable("SalesPivot", New ExcelRange("Sheet1", "A1:B5"),
            New ExcelCell("Sheet1", "D1", ExcelCell.ValueTypes.All), layout, FormulaCalculationMode.UseCachedValueOnly)
    End Sub

    Friend Shared Sub AssertPivotValueComparisonTotal(workbook As OpenXmlExcelDataOperations, expected As Integer)
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Dim endCell = workbook.GetPivotTables("Sheet1").Single().Address.Split(":"c).Last()
        Assert.That(workbook.LookupCellValue(Of Double)(New ExcelCell("Sheet1", endCell, ExcelCell.ValueTypes.All), cached),
            [Is].EqualTo(expected))
    End Sub

    Friend Shared ReadOnly PivotItemGroupRows As Object(,) = {
        {"Region", "Sales"}, {"East", 1}, {"North", 2}, {"West", 3}, {"South", 4}, {"West", 5}
    }

    <TestCase(False)>
    <TestCase(True)>
    Public Sub PivotItemGroupsSurviveRefreshAndIncludeNewUngroupedItems(showMembers As Boolean)
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using snapshot As New MemoryStream()
            Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                CreateManualGroupPivot(workbook, showMembers)
                AssertPivotValueComparisonTotal(workbook, 15)
                Assert.That(workbook.LookupCellValue(Of Double)(New ExcelCell("Sheet1", "E2", ExcelCell.ValueTypes.All), cached), [Is].EqualTo(3))
                workbook.SaveCopyTo(snapshot, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(snapshot)
            snapshot.Position = 0
            Using workbook As New OpenXmlExcelDataOperations(snapshot, options)
                Dim group = workbook.GetPivotTableLayout("Sheet1", "SalesPivot").ItemGroups.Single()
                Assert.That(group.Field, [Is].EqualTo("Territory"))
                Assert.That(group.Members, [Is].EquivalentTo({"East", "North"}))
                workbook.WriteCellValue("Sheet1", 2, 0, "Inland")
                workbook.WriteCellValue("Sheet1", 2, 1, 7)
                workbook.RefreshPivotTable("Sheet1", "SalesPivot", cached)
                AssertPivotValueComparisonTotal(workbook, 20)
                Assert.That(workbook.LookupCellValue(Of Double)(New ExcelCell("Sheet1", "E2", ExcelCell.ValueTypes.All), cached), [Is].EqualTo(1))
                Assert.That(workbook.GetPivotTableLayout("Sheet1", "SalesPivot").ItemGroups.Single().Members, [Is].EquivalentTo({"East", "North"}))
            End Using
        End Using
    End Sub

    <TestCase(False)>
    <TestCase(True)>
    Public Sub MultilevelPivotItemGroupsRetainTheirImmediateMembers(reverseDefinitions As Boolean)
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using snapshot As New MemoryStream()
            Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                CreateMultilevelGroupPivot(workbook, reverseDefinitions)
                Assert.That(workbook.LookupCellValue(Of Double)("Sheet1", 1, 4, cached), [Is].EqualTo(7))
                workbook.SaveCopyTo(snapshot, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(snapshot)
            snapshot.Position = 0
            Using workbook As New OpenXmlExcelDataOperations(snapshot, options)
                AssertMultilevelPivotGroups(workbook)
                workbook.WriteCellValue("Sheet1", 2, 0, "Inland")
                workbook.WriteCellValue("Sheet1", 2, 1, 7)
                workbook.RefreshPivotTable("Sheet1", "SalesPivot", cached)
                Assert.That(workbook.LookupCellValue(Of Double)("Sheet1", 1, 4, cached), [Is].EqualTo(5))
                AssertPivotValueComparisonTotal(workbook, 20)
                AssertMultilevelPivotGroups(workbook)
            End Using
        End Using
    End Sub

    Friend Shared Sub CreateMultilevelGroupPivot(workbook As OpenXmlExcelDataOperations, reverseDefinitions As Boolean)
        workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotItemGroupRows)
        Dim groups = {
            New ExcelPivotItemGroup("Region", "Territory", "Coastal", New Object() {"East", "North"}),
            New ExcelPivotItemGroup("Territory", "Market", "Domestic", New Object() {"Coastal", "South"})
        }
        If reverseDefinitions Then Array.Reverse(groups)
        Dim layout As New ExcelPivotTableLayout({"Market", "Territory", "Region"}, {New ExcelPivotValueField("Sales")}) With {
            .ItemGroups = groups
        }
        workbook.AddPivotTable("SalesPivot", New ExcelRange("Sheet1", "A1:B6"), New ExcelCell("Sheet1", "D1", ExcelCell.ValueTypes.All),
            layout, FormulaCalculationMode.UseCachedValueOnly)
    End Sub

    Friend Shared Sub AssertMultilevelPivotGroups(workbook As OpenXmlExcelDataOperations)
        Dim groups = workbook.GetPivotTableLayout("Sheet1", "SalesPivot").ItemGroups.ToDictionary(Function(group) group.Field)
        Assert.That(groups("Territory").SourceField, [Is].EqualTo("Region"))
        Assert.That(groups("Territory").Members, [Is].EquivalentTo({"East", "North"}))
        Assert.That(groups("Market").SourceField, [Is].EqualTo("Territory"))
        Assert.That(groups("Market").Members, [Is].EquivalentTo({"Coastal", "South"}))
    End Sub

    Friend Shared Sub CreateManualGroupPivot(workbook As OpenXmlExcelDataOperations, showMembers As Boolean)
        workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotItemGroupRows)
        Dim layout As New ExcelPivotTableLayout(If(showMembers, {"Territory", "Region"}, {"Territory"}),
            {New ExcelPivotValueField("Sales")}) With {
                .ItemGroups = {New ExcelPivotItemGroup("Region", "Territory", "Coastal", New Object() {"East", "North"})}
            }
        workbook.AddPivotTable("SalesPivot", New ExcelRange("Sheet1", "A1:B6"),
            New ExcelCell("Sheet1", "D1", ExcelCell.ValueTypes.All), layout, FormulaCalculationMode.UseCachedValueOnly)
    End Sub

    <TestCase(False)>
    <TestCase(True)>
    Public Sub PivotNumberGroupsKeepRawSourceValuesAndRoundTrip(fractional As Boolean)
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .FormulaEvaluationCulture = Globalization.CultureInfo.InvariantCulture
        }
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using snapshot As New MemoryStream()
            Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                CreateNumericGroupPivot(workbook, fractional)
                AssertNumericGroupPivot(workbook, fractional)
                workbook.SaveCopyTo(snapshot, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(snapshot)
            snapshot.Position = 0
            Using workbook As New OpenXmlExcelDataOperations(snapshot, options)
                Dim group = workbook.GetPivotTableLayout("Sheet1", "SalesPivot").NumberGroups.Single()
                Assert.That(group.Interval, [Is].EqualTo(If(fractional, 0.5, 5)))
                Assert.That(group.StartValue, [Is].EqualTo(If(fractional, 0.5, 0)))
                Assert.That(group.EndValue, [Is].EqualTo(If(fractional, 2.5, 20)))
                workbook.RefreshPivotTable("Sheet1", "SalesPivot", cached)
                AssertNumericGroupPivot(workbook, fractional)
            End Using
        End Using
    End Sub

    Friend Shared Sub CreateNumericGroupPivot(workbook As OpenXmlExcelDataOperations, fractional As Boolean)
        Dim rows As Object(,) = If(fractional,
            New Object(,) {{"Amount", "Sales"}, {0.25, 1}, {0.5, 2}, {1.0, 3}, {1.25, 4}, {1.5, 5}, {2.0, 6}, {2.5, 7}, {2.6, 8}},
            New Object(,) {{"Amount", "Sales"}, {2, 1}, {7, 2}, {10, 3}, {12, 4}, {20, 5}, {25, 6}})
        workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), rows)
        Dim target As New ExcelCell("Sheet1", "D1", ExcelCell.ValueTypes.All)
        Dim layout As New ExcelPivotTableLayout("Amount", "Sales") With {
            .NumberGroups = If(fractional, {New ExcelPivotNumberGroup("Amount", 0.5, 0.5, 2.5)},
                {New ExcelPivotNumberGroup("Amount", 5, 0, 20)})
        }
        workbook.AddPivotTable("SalesPivot", New ExcelRange("Sheet1", "A1:B" & rows.GetLength(0).ToString(Globalization.CultureInfo.InvariantCulture)),
            target, layout, FormulaCalculationMode.UseCachedValueOnly)
    End Sub

    Friend Shared Sub AssertNumericGroupPivot(workbook As OpenXmlExcelDataOperations, fractional As Boolean)
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Dim labels = If(fractional, {"<0.5", "0.5-1", "1-1.5", "1.5-2", "2-2.5", ">2.5"},
            {"0-4", "5-9", "10-14", "15-20", ">20"})
        Dim totals = If(fractional, {1, 2, 7, 5, 13, 8}, {1, 2, 7, 5, 6})
        For index = 0 To labels.Length - 1
            Assert.That(workbook.LookupCellValue(Of String)("Sheet1", index + 1, 3, cached), [Is].EqualTo(labels(index)))
            Assert.That(workbook.LookupCellValue(Of Double)("Sheet1", index + 1, 4, cached), [Is].EqualTo(totals(index)))
        Next
        AssertPivotValueComparisonTotal(workbook, totals.Sum())
    End Sub

    <TestCase("flat")>
    <TestCase("olap")>
    <TestCase("model")>
    Public Sub RefreshExternalPivotTableValidatesConnectionAndKeepsItsMetadata(sourceKind As String)
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using original As New MemoryStream(), output As New MemoryStream()
            Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {
                    {"Region", "Sales"}, {"East", 4}, {"West", 7}
                })
                workbook.AddPivotTable("SalesPivot", New ExcelRange("Sheet1", "A1:B3"), New ExcelCell("Sheet1", "D1", ExcelCell.ValueTypes.All),
                    New ExcelPivotTableLayout("Region", "Sales"), cached)
                workbook.SaveCopyTo(original, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            original.Position = 0
            Using document = SpreadsheetDocument.Open(original, True)
                Dim book = document.WorkbookPart
                Dim connections = book.AddNewPart(Of ConnectionsPart)()
                Dim connection As New DocumentFormat.OpenXml.Spreadsheet.Connection(
                    New DocumentFormat.OpenXml.Spreadsheet.DatabaseProperties With {
                        .Connection = "Provider=Fixture", .Command = "ReportData", .CommandType = 2UI
                    }) With {.Id = 1UI, .Name = "Sales source", .Type = 1UI, .RefreshedVersion = CByte(3)}
                If sourceKind = "olap" Then connection.AppendChild(New DocumentFormat.OpenXml.Spreadsheet.OlapProperties())
                If sourceKind = "model" Then
                    connection.AppendChild(New DocumentFormat.OpenXml.Spreadsheet.ConnectionExtensionList(
                        New DocumentFormat.OpenXml.Spreadsheet.ConnectionExtension(New DocumentFormat.OpenXml.Office2013.Excel.Connection With {.Model = True}) With {
                            .Uri = "{DE250136-89BD-433C-8126-D09CA5730AF9}"
                        }))
                End If
                connections.Connections = New DocumentFormat.OpenXml.Spreadsheet.Connections(connection)
                connections.Connections.Save()
                Dim cache = book.PivotTableCacheDefinitionParts.Single().PivotCacheDefinition
                cache.CacheSource = New DocumentFormat.OpenXml.Spreadsheet.CacheSource With {
                    .Type = DocumentFormat.OpenXml.Spreadsheet.SourceValues.External, .ConnectionId = 1UI
                }
                cache.Save()
            End Using
            original.Position = 0
            Using workbook As New OpenXmlExcelDataOperations(original, options)
                Dim info = workbook.GetPivotTables("Sheet1").Single()
                Assert.That(info.SourceConnectionName, [Is].EqualTo("Sales source"))
                Assert.That(info.SourceConnectionId, [Is].EqualTo(1UI))
                Assert.That(workbook.GetWorkbookExternalData().Connections.Single().Id, [Is].EqualTo(info.SourceConnectionId))
                Assert.Throws(Of NotSupportedException)(Sub() workbook.RefreshPivotTable("Sheet1", "SalesPivot", cached))
                If sourceKind <> "flat" Then
                    Assert.Throws(Of NotSupportedException)(Sub() workbook.RefreshExternalPivotTable("Sheet1", "SalesPivot", New Object(,) {
                        {"Region", "Sales"}, {"East", 12}
                    }))
                    AssertPivotValueComparisonTotal(workbook, 11)
                    Return
                End If
                Assert.Throws(Of ArgumentException)(Sub() workbook.RefreshExternalPivotTable("Sheet1", "SalesPivot", New Object(,) {
                    {"Sales", "Region"}, {7, "East"}
                }))
                AssertPivotValueComparisonTotal(workbook, 11)
                workbook.RefreshExternalPivotTable("Sheet1", "SalesPivot", New Object(,) {
                    {"Region", "Sales"}, {"East", 12D}, {"West", 7}, {"North", DBNull.Value}
                })
                AssertPivotValueComparisonTotal(workbook, 19)
                workbook.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(output)
            output.Position = 0
            Using document = SpreadsheetDocument.Open(output, False)
                Dim cache = document.WorkbookPart.PivotTableCacheDefinitionParts.Single().PivotCacheDefinition
                Assert.That(cache.CacheSource.ConnectionId.Value, [Is].EqualTo(1UI))
                Assert.That(cache.CacheSource.Type.InnerText, [Is].EqualTo("external"))
                Dim connection = document.WorkbookPart.ConnectionsPart.Connections.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Connection)().Single()
                Assert.That(connection.DatabaseProperties.Connection.Value, [Is].EqualTo("Provider=Fixture"))
                Assert.That(connection.DatabaseProperties.Command.Value, [Is].EqualTo("ReportData"))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub OversizePivotRangeIsRejectedBeforeGeneratingItsRecordCache()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .OpenXmlPackageLoadLimits = New OpenXmlPackageLoadLimits(maxXmlPartBytes:=32768)
        }
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotSampleRows)
            Dim target As New ExcelCell("Sheet1", "F1", ExcelCell.ValueTypes.All)
            Assert.Throws(Of InvalidDataException)(Sub() workbook.AddPivotTable("SalesPivot",
                New ExcelRange("Sheet1", "A1:C10000"), target, New ExcelPivotTableLayout("Region", "Sales"),
                FormulaCalculationMode.UseCachedValueOnly))
            Assert.That(workbook.GetPivotTables("Sheet1"), [Is].Empty)
        End Using
    End Sub

    <Test>
    Public Sub CreatingOrGrowingAPivotPreservesExistingCellsOnRejection()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
            workbook.AddSheet("Summary")
            workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotSampleRows)
            workbook.AddExcelTable(New ExcelRange("Sheet1", "A1:C6"), "SalesSource")
            Dim target As New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All)
            Dim layout As New ExcelPivotTableLayout("Region", "Sales")
            workbook.WriteCellValue("Summary", 3, 1, "Must stay")
            Assert.Throws(Of ArgumentException)(Sub() workbook.AddPivotTableFromExcelTable("SalesPivot", "SalesSource", target, layout, cached))
            Assert.That(workbook.GetPivotTables("Summary"), [Is].Empty)

            workbook.WriteCellValue(Of String)("Summary", 3, 1, Nothing)
            workbook.AddPivotTableFromExcelTable("SalesPivot", "SalesSource", target, layout, cached)
            workbook.WriteRangeValues(New ExcelCell("Sheet1", "A7", ExcelCell.ValueTypes.All), New Object(,) {{"North", 2027, 23}})
            workbook.ResizeExcelTable("SalesSource", New ExcelRange("Sheet1", "A1:C7"))
            workbook.WriteCellValue("Summary", 6, 1, "Keep this too")
            Assert.Throws(Of ArgumentException)(Sub() workbook.RefreshPivotTable("Summary", "SalesPivot", cached))
            Assert.That(workbook.GetPivotTables("Summary").Single().Address, [Is].EqualTo("B3:C6"))
            Assert.That(workbook.LookupCellValue(Of Double)("Summary", 5, 2, cached), [Is].EqualTo(32))
            Assert.That(workbook.LookupCellValue(Of String)("Summary", 6, 1, cached), [Is].EqualTo("Keep this too"))
        End Using
    End Sub

    Friend Shared ReadOnly MultiAxisPivotRows As Object(,) = {
        {"Company", "Center", "Year", "Quarter", "Actual", "Plan", "Status"},
        {"West", "A", 2025, "Q1", 9, 10, "OK"},
        {"East", "B", 2025, "Q2", 4, 7, "OK"},
        {"West", "B", 2026, "Q1", 3, 5, "OK"},
        {"West", "A", 2025, "Q1", 5, 4, "OK"},
        {"East", "A", 2026, "Q2", 11, 10, "Hold"}
    }

    Friend Shared Function MultiAxisPivotLayout() As ExcelPivotTableLayout
        Return New ExcelPivotTableLayout({"Company", "Center"}, {
            New ExcelPivotValueField("Actual", caption:="Total Actual"),
            New ExcelPivotValueField("Plan", caption:="Total Plan")
        }) With {.ColumnFields = {"Year", "Quarter"},
                 .ReportFilters = {New ExcelPivotReportFilter("Status", {"OK"})}}
    End Function

    <Test>
    Public Sub MultiAxisPivotTablePreservesSubtotalsAndFilterAcrossRefresh()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableInitialCalculation = True, .DisableCalculationEngine = False
        }
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              snapshot As New MemoryStream()
            workbook.AddSheet("Summary")
            workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), MultiAxisPivotRows)
            workbook.WriteCellValue("Summary", 3, 1, "Keep separator")
            workbook.AddPivotTable("ControlPivot", New ExcelRange("Sheet1", "A1:G6"),
                New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All), MultiAxisPivotLayout(), cached)
            Assert.That(workbook.GetPivotTables("Summary").Single().Address, [Is].EqualTo("B5:N14"))
            Assert.That(workbook.LookupCellValue(Of String)("Summary", 2, 1, cached), [Is].EqualTo("Status"))
            Assert.That(workbook.LookupCellValue(Of String)("Summary", 2, 2, cached), [Is].EqualTo("OK"))
            Assert.That(workbook.LookupCellValue(Of Double)("Summary", 8, 4, cached), [Is].EqualTo(4))
            Assert.That(workbook.LookupCellValue(Of Double)("Summary", 13, 12, cached), [Is].EqualTo(21))
            Assert.That(workbook.LookupCellValue(Of Double)("Summary", 13, 13, cached), [Is].EqualTo(26))
            workbook.WriteCellFormula("Summary", 0, 0,
                "GETPIVOTDATA(""Total Actual"",B5,""Company"",""West"",""Center"",""B"",""Year"",2026,""Quarter"",""Q1"")", True)
            Assert.That(workbook.LookupCellValue(Of Double)("Summary", 0, 0, cached), [Is].EqualTo(3))
            workbook.SaveCopyTo(snapshot, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(snapshot)
            snapshot.Position = 0

            Using reopened As New OpenXmlExcelDataOperations(snapshot, options)
                reopened.WriteCellValue("Sheet1", 1, 4, 19.0)
                reopened.RefreshPivotTable("Summary", "ControlPivot", cached)
                Assert.That(reopened.LookupCellValue(Of Double)("Summary", 13, 12, cached), [Is].EqualTo(31))
                Assert.That(reopened.LookupCellValue(Of String)("Summary", 2, 2, cached), [Is].EqualTo("OK"))
                Assert.That(reopened.LookupCellValue(Of String)("Summary", 3, 1, cached), [Is].EqualTo("Keep separator"))
                reopened.RemovePivotTable("Summary", "ControlPivot")
                Assert.That(reopened.IsEmptyCell(New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All)), [Is].True)
                Assert.That(reopened.LookupCellValue(Of String)("Summary", 3, 1, cached), [Is].EqualTo("Keep separator"))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub MovingAPivotReportAndSourcePreservesTheTimelineThatStaysBehind()
        Dim path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "ExcelOps-moved-calendar-source-" & Guid.NewGuid().ToString("N") & ".xlsx")
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {.DisableInitialCalculation = True}
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Try
            Using initial As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                initial.SaveCopyAs(path, SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using
            Using dashboard As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
                  target As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, options),
                  saved As New MemoryStream()
                dashboard.AddSheet("Summary")
                dashboard.AddSheet("Dashboard")
                dashboard.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotDateRows)
                dashboard.AddPivotTable("CalendarPivot", New ExcelRange("Sheet1", "A1:B4"),
                    New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All), PivotCalendarLayout(), cached)
                dashboard.AddPivotTimeline("Summary", "CalendarPivot", "Booked", New ExcelRange("Dashboard", "B2:L12"), "TimelineBooked")
                Dim moved = dashboard.MoveSheets({"Sheet1", "Summary"}, target)
                Assert.That(dashboard.SheetNames(), [Is].EqualTo({"Dashboard"}))
                Assert.That(dashboard.GetPivotControls().Single().PivotTables, [Is].Empty)
                Assert.That(target.GetPivotControls(), [Is].Empty)
                Assert.That(target.GetPivotTables("Summary").Single().SourceSheet, [Is].EqualTo(moved(0).TargetSheetName))
                dashboard.SaveCopyTo(saved, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
                saved.Position = 0
                Using document = SpreadsheetDocument.Open(saved, False)
                    Dim cache = document.WorkbookPart.PivotTableCacheDefinitionParts.Single()
                    Dim link = cache.ExternalRelationships.Single()
                    Assert.That(link.Uri.LocalPath, [Is].EqualTo(path))
                    Assert.That(cache.PivotCacheDefinition.CacheSource.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.WorksheetSource)().Sheet.Value,
                        [Is].EqualTo(moved(0).TargetSheetName))
                End Using
            End Using
        Finally
            File.Delete(path)
        End Try
    End Sub

    <TestCase(False)>
    <TestCase(True)>
    Public Sub MovingAPivotSourceRetargetsTheReportThatStaysBehind(useExcelTable As Boolean)
        Dim path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "ExcelOps-moved-pivot-source-" & Guid.NewGuid().ToString("N") & ".xlsx")
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {.DisableInitialCalculation = True}
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Try
            Using initial As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                initial.SaveCopyAs(path, SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using
            Using report As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
                  source As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, options),
                  session As New OpenXmlWorkbookSession()
                report.AddSheet("Summary")
                report.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotSampleRows)
                Dim range As New ExcelRange("Sheet1", "A1:C6")
                Dim target As New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All)
                Dim layout As New ExcelPivotTableLayout("Region", "Sales")
                If useExcelTable Then
                    report.AddExcelTable(range, "LinkedSales")
                    report.AddPivotTableFromExcelTable("LinkedPivot", "LinkedSales", target, layout, cached)
                Else
                    report.AddPivotTable("LinkedPivot", range, target, layout, cached)
                End If
                session.Attach(report)
                session.Attach(source)
                Dim result = report.MoveSheets({"Sheet1"}, source).Single()
                Assert.That(report.SheetNames(), [Is].EqualTo({"Summary"}))
                Assert.That(report.LookupCellValue(Of Double)("Summary", 5, 2, cached), [Is].EqualTo(32.0))
                source.WriteCellValue(result.TargetSheetName, 1, 2, 19.0)
                report.RefreshPivotTable("Summary", "LinkedPivot", cached)
                Assert.That(report.LookupCellValue(Of Double)("Summary", 5, 2, cached), [Is].EqualTo(42.0))
            End Using
        Finally
            File.Delete(path)
        End Try
    End Sub

    <TestCase(False)>
    <TestCase(True)>
    Public Sub PivotRefreshUsesTheLinkedOpenWorkbookAndKeepsTheLink(useExcelTable As Boolean)
        Dim sourcePath = Path.Combine(Path.GetTempPath(), "ExcelOps-pivot-linked-source-" & Guid.NewGuid().ToString("N") & ".xlsx")
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {.DisableInitialCalculation = True}
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Try
            Using initial As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                initial.AddSheet("Summary")
                initial.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotSampleRows)
                Dim range As New ExcelRange("Sheet1", "A1:C6")
                Dim target As New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All)
                Dim layout As New ExcelPivotTableLayout("Region", "Sales")
                If useExcelTable Then
                    initial.AddExcelTable(range, "LinkedSales")
                    initial.AddPivotTableFromExcelTable("LinkedPivot", "LinkedSales", target, layout, cached)
                Else
                    initial.AddPivotTable("LinkedPivot", range, target, layout, cached)
                End If
                initial.SaveCopyAs(sourcePath, SaveOptionsForDisabledCalculationEngines.NoReset)
            End Using
            Using source As New OpenXmlExcelDataOperations(sourcePath, OpenMode.OpenExistingFile, options),
                  target As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
                  session As New OpenXmlWorkbookSession(),
                  saved As New MemoryStream()
                source.CopySheets({"Summary"}, target)
                session.Attach(target)
                Assert.Throws(Of InvalidOperationException)(Sub() target.RefreshPivotTable("Summary", "LinkedPivot", cached))
                Assert.That(target.LookupCellValue(Of Double)("Summary", 5, 2, cached), [Is].EqualTo(32.0))
                session.Attach(source)
                source.WriteCellValue("Sheet1", 1, 2, 19.0)
                target.RefreshPivotTable("Summary", "LinkedPivot", cached)
                Assert.That(target.LookupCellValue(Of Double)("Summary", 5, 2, cached), [Is].EqualTo(42.0))
                target.SaveCopyTo(saved, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
                saved.Position = 0
                Using reopened As New OpenXmlExcelDataOperations(saved, options)
                    session.Attach(reopened)
                    source.WriteCellValue("Sheet1", 1, 2, 29.0)
                    reopened.RefreshPivotTable("Summary", "LinkedPivot", cached)
                    Assert.That(reopened.LookupCellValue(Of Double)("Summary", 5, 2, cached), [Is].EqualTo(52.0))
                End Using
            End Using
        Finally
            File.Delete(sourcePath)
        End Try
    End Sub

    <TestCase(False)>
    <TestCase(True)>
    Public Sub SharedPivotCacheRefreshesEveryReportInOneWorkbookChange(calculatedItem As Boolean)
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {.DisableInitialCalculation = True}
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              snapshot As New MemoryStream(), saved As New MemoryStream()
            workbook.AddSheet("First")
            workbook.AddSheet("Second")
            workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotSampleRows)
            Dim source As New ExcelRange("Sheet1", "A1:C6")
            Dim firstLayout As New ExcelPivotTableLayout("Region", "Sales")
            Dim secondLayout As New ExcelPivotTableLayout("Region", "Sales")
            If calculatedItem Then
                Dim item As New ExcelPivotCalculatedItem("Region", "Net", "Region[West]-Region[East]")
                firstLayout.CalculatedItems = {item}
                secondLayout.CalculatedItems = {item}
                secondLayout.DescendingFields = {"Region"}
            Else
                secondLayout.Aggregation = ExcelPivotAggregation.Average
            End If
            workbook.AddPivotTable("FirstPivot", source, New ExcelCell("First", "B3", ExcelCell.ValueTypes.All), firstLayout, cached)
            workbook.AddPivotTable("SecondPivot", source, New ExcelCell("Second", "B3", ExcelCell.ValueTypes.All), secondLayout, cached)
            workbook.SaveCopyTo(snapshot, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            snapshot.Position = 0
            Using document = SpreadsheetDocument.Open(snapshot, True)
                Dim book = document.WorkbookPart
                Dim pivots = book.WorksheetParts.SelectMany(Function(part) part.PivotTableParts).ToArray()
                Dim first = pivots.Single(Function(part) part.PivotTableDefinition.Name.Value = "FirstPivot")
                Dim second = pivots.Single(Function(part) part.PivotTableDefinition.Name.Value = "SecondPivot")
                Dim oldCache = second.PivotTableCacheDefinitionPart
                Dim oldId = second.PivotTableDefinition.CacheId.Value
                second.DeletePart(oldCache)
                second.AddPart(first.PivotTableCacheDefinitionPart)
                second.PivotTableDefinition.CacheId = first.PivotTableDefinition.CacheId.Value
                second.PivotTableDefinition.Save()
                book.DeletePart(oldCache)
                book.Workbook.PivotCaches.Elements(Of DocumentFormat.OpenXml.Spreadsheet.PivotCache)().
                    Single(Function(item) item.CacheId.Value = oldId).Remove()
                book.Workbook.Save()
            End Using
            snapshot.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(snapshot, options)
                reopened.WriteCellValue("Sheet1", 1, 2, 19.0)
                reopened.RefreshPivotTable("First", "FirstPivot", cached)
                Dim totalRow = If(calculatedItem, 6, 5)
                Assert.That(reopened.LookupCellValue(Of Double)("First", totalRow, 2, cached), [Is].EqualTo(If(calculatedItem, 54.0, 42.0)))
                Assert.That(reopened.LookupCellValue(Of Double)("Second", totalRow, 2, cached), [Is].EqualTo(If(calculatedItem, 54.0, 8.4)))
                If calculatedItem Then
                    Assert.That(reopened.LookupCellValue(Of Double)("First", 5, 2, cached), [Is].EqualTo(12.0))
                    Assert.That(reopened.LookupCellValue(Of Double)("Second", 5, 2, cached), [Is].EqualTo(12.0))
                End If
                reopened.SaveCopyTo(saved, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(saved)
            saved.Position = 0
            Using document = SpreadsheetDocument.Open(saved, False)
                Assert.That(document.WorkbookPart.PivotTableCacheDefinitionParts.Count(), [Is].EqualTo(1))
                Dim cacheIds = document.WorkbookPart.WorksheetParts.SelectMany(Function(part) part.PivotTableParts).
                    Select(Function(part) part.PivotTableDefinition.CacheId.Value).Distinct()
                Assert.That(cacheIds.Count(), [Is].EqualTo(1))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub PivotTableCalculatesPercentagesRunningTotalsAndPreviousDifferences()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream()
            workbook.AddSheet("Summary")
            workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotSampleRows)
            Dim layout As New ExcelPivotTableLayout({"Year"}, {
                New ExcelPivotValueField("Sales", caption:="Sales share") With {.Display = ExcelPivotValueDisplay.PercentOfGrandTotal},
                New ExcelPivotValueField("Sales", caption:="Running Sales") With {.Display = ExcelPivotValueDisplay.RunningTotal, .BaseField = "Year"},
                New ExcelPivotValueField("Sales", caption:="Sales change") With {.Display = ExcelPivotValueDisplay.DifferenceFromPrevious, .BaseField = "Year"}
            })
            workbook.AddPivotTable("CalcPivot", New ExcelRange("Sheet1", "A1:C6"), New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All), layout, cached)
            Assert.That(workbook.LookupCellValue(Of Double)("Summary", 3, 2, cached), [Is].EqualTo(18.0 / 32))
            Assert.That(workbook.LookupCellValue(Of Double)("Summary", 4, 3, cached), [Is].EqualTo(32))
            Assert.That(workbook.LookupCellValue(Of Double)("Summary", 4, 4, cached), [Is].EqualTo(-4))
            Assert.That(workbook.IsEmptyCell(New ExcelCell("Summary", "E4", ExcelCell.ValueTypes.All)), [Is].True)
            Assert.That(workbook.LookupCellFormat("Summary", 3, 2), Does.Contain("%"))
            workbook.RefreshPivotTable("Summary", "CalcPivot", cached)
            workbook.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
        End Using
    End Sub

    <TestCase(False)>
    <TestCase(True)>
    Public Sub PivotTableTransfersWithTheSourceSheetAndMapsItsNewName(move As Boolean)
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              target As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              output As New MemoryStream(), sourceOutput As New MemoryStream()
            workbook.AddSheet("Summary")
            workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotSampleRows)
            workbook.AddPivotTable("SourcePivot", New ExcelRange("Sheet1", "A1:C6"),
                New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All), New ExcelPivotTableLayout("Region", "Sales"), cached)
            Assert.Throws(Of NotSupportedException)(Sub() workbook.CopySheet("Summary", target))
            Assert.That(target.WorkSheetNames(), [Is].EqualTo({"Sheet1"}))
            Dim result = If(move, workbook.MoveSheets({"Summary", "Sheet1"}, target), workbook.CopySheets({"Summary", "Sheet1"}, target))
            Dim summary = result.Single(Function(item) item.TargetSheetName = "Summary").TargetSheetName
            Dim data = result.Single(Function(item) item.TargetSheetName <> "Summary").TargetSheetName
            Assert.That(data, [Is].Not.EqualTo("Sheet1"))
            Assert.That(target.GetPivotTables(summary).Single().SourceSheet, [Is].EqualTo(data))
            target.WriteCellValue(data, 1, 2, 19.0)
            target.RefreshPivotTable(summary, "SourcePivot", cached)
            Assert.That(target.LookupCellValue(Of Double)(summary, 5, 2, cached), [Is].EqualTo(42))
            target.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            If move Then
                workbook.SaveCopyTo(sourceOutput, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
                sourceOutput.Position = 0
                Using file = SpreadsheetDocument.Open(sourceOutput, False)
                    Assert.That(file.WorkbookPart.PivotTableCacheDefinitionParts, [Is].Empty)
                End Using
            Else
                Assert.That(workbook.GetPivotTables("Summary").Single().SourceSheet, [Is].EqualTo("Sheet1"))
            End If
        End Using
    End Sub

    Friend Shared ReadOnly PivotCalendarIntervalCases As Object()() = {
        New Object() {ExcelPivotDatePeriod.Day, 1, New String() {"02. Jan", "03. Jan", "07. Jan", "08. Jan", ">31.01.2025"}, New Integer() {1, 2, 3, 4, 5}},
        New Object() {ExcelPivotDatePeriod.Day, 7, New String() {"01.01.2025 - 07.01.2025", "08.01.2025 - 14.01.2025", ">31.01.2025"}, New Integer() {6, 4, 5}},
        New Object() {ExcelPivotDatePeriod.Hour, 1, New String() {"03", "04", ">31.01.2025"}, New Integer() {7, 3, 5}},
        New Object() {ExcelPivotDatePeriod.Minute, 1, New String() {":12", ":14", ">31.01.2025"}, New Integer() {7, 3, 5}},
        New Object() {ExcelPivotDatePeriod.Second, 1, New String() {":30", ":34", ":55", ">31.01.2025"}, New Integer() {3, 5, 2, 5}}
    }

    <TestCaseSource(GetType(OpenXmlExcelOpsTest), NameOf(PivotCalendarIntervalCases))>
    Public Sub PivotExtendedCalendarIntervalsRoundTrip(period As ExcelPivotDatePeriod, interval As Integer,
                                                       labels As String(), expected As Integer())
        Dim options = PivotIntervalOptions()
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using snapshot As New MemoryStream()
            Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options)
                CreateExtendedCalendarPivot(workbook, period, interval)
                AssertExtendedCalendarPivot(workbook, labels, expected)
                workbook.SaveCopyTo(snapshot, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(snapshot)
            snapshot.Position = 0
            Using workbook As New OpenXmlExcelDataOperations(snapshot, options)
                Dim group = workbook.GetPivotTableLayout("Sheet1", "SalesPivot").DateGroups.Single()
                Assert.That(group.Period, [Is].EqualTo(period))
                Assert.That(group.DayInterval, [Is].EqualTo(interval))
                workbook.RefreshPivotTable("Sheet1", "SalesPivot", cached)
                AssertExtendedCalendarPivot(workbook, labels, expected)
            End Using
        End Using
    End Sub

    Friend Shared Function PivotIntervalOptions() As ExcelDataOperationsOptions
        Return New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
            .DisableInitialCalculation = True, .FormulaEvaluationCulture = Globalization.CultureInfo.GetCultureInfo("de-DE")
        }
    End Function

    Friend Shared Sub CreateExtendedCalendarPivot(workbook As OpenXmlExcelDataOperations, period As ExcelPivotDatePeriod, interval As Integer)
        workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), New Object(,) {
            {"Booked", "Sales"}, {New Date(2025, 1, 2, 3, 12, 34), 1}, {New Date(2025, 1, 3, 3, 12, 55), 2},
            {New Date(2025, 1, 7, 4, 14, 30), 3}, {New Date(2025, 1, 8, 3, 12, 34), 4}, {New Date(2025, 1, 31, 23, 12, 34), 5}
        })
        Dim layout As New ExcelPivotTableLayout("Calendar", "Sales") With {
            .DateGroups = {New ExcelPivotDateGroup("Booked", "Calendar", period, New Date(2025, 1, 1), New Date(2025, 1, 31), interval)}
        }
        workbook.AddPivotTable("SalesPivot", New ExcelRange("Sheet1", "A1:B6"), New ExcelCell("Sheet1", "D1", ExcelCell.ValueTypes.All),
            layout, FormulaCalculationMode.UseCachedValueOnly)
    End Sub

    Friend Shared Sub AssertExtendedCalendarPivot(workbook As OpenXmlExcelDataOperations, labels As String(), expected As Integer())
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        For index = 0 To labels.Length - 1
            Assert.That(workbook.LookupCellValue(Of String)("Sheet1", index + 1, 3, cached), [Is].EqualTo(labels(index)))
            Assert.That(workbook.LookupCellValue(Of Double)("Sheet1", index + 1, 4, cached), [Is].EqualTo(expected(index)))
        Next
        AssertPivotValueComparisonTotal(workbook, expected.Sum())
    End Sub

    Friend Shared ReadOnly PivotDateRows As Object(,) = {
        {"Booked", "Revenue"}, {New DateTime(2025, 1, 15), 2},
        {New DateTime(2025, 5, 12), 3}, {New DateTime(2026, 4, 4), 4}
    }

    Friend Shared Function PivotCalendarLayout() As ExcelPivotTableLayout
        Return New ExcelPivotTableLayout({"Year", "Quarter", "Month"}, {New ExcelPivotValueField("Revenue", caption:="Total Revenue")}) With {
            .DateGroups = {New ExcelPivotDateGroup("Booked", "Month", ExcelPivotDatePeriod.Month),
                New ExcelPivotDateGroup("Booked", "Quarter", ExcelPivotDatePeriod.Quarter),
                New ExcelPivotDateGroup("Booked", "Year", ExcelPivotDatePeriod.Year)}
        }
    End Function

    <Test>
    Public Sub PivotTableGroupsDatesByYearQuarterAndMonth()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableInitialCalculation = True, .DisableCalculationEngine = False
        }
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              snapshot As New MemoryStream()
            workbook.AddSheet("Summary")
            workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotDateRows)
            workbook.AddPivotTable("CalendarPivot", New ExcelRange("Sheet1", "A1:B4"),
                New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All), PivotCalendarLayout(), cached)
            Assert.That(workbook.GetPivotTables("Summary").Single().Address, [Is].EqualTo("B3:C12"))
            Assert.That(workbook.LookupCellValue(Of Double)("Summary", 3, 2, cached), [Is].EqualTo(5))
            Assert.That(workbook.LookupCellValue(Of Double)("Summary", 11, 2, cached), [Is].EqualTo(9))
            workbook.WriteCellFormula("Summary", 0, 0,
                "GETPIVOTDATA(""Total Revenue"",B3,""Year"",2025,""Quarter"",""Q2"")", True)
            Assert.That(workbook.LookupCellValue(Of Double)("Summary", 0, 0, cached), [Is].EqualTo(3))
            workbook.SaveCopyTo(snapshot, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(snapshot)
            snapshot.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(snapshot, options)
                reopened.WriteCellValue("Sheet1", 1, 1, 12.0)
                reopened.RefreshPivotTable("Summary", "CalendarPivot", cached)
                Assert.That(reopened.LookupCellValue(Of Double)("Summary", 3, 2, cached), [Is].EqualTo(15))
                Assert.That(reopened.LookupCellValue(Of Double)("Summary", 11, 2, cached), [Is].EqualTo(19))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub PivotTableStyleIsAppliedInHtmlAndPdf()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              pdf As New MemoryStream()
            workbook.AddSheet("Summary")
            workbook.SetThemeColors(New Dictionary(Of ExcelThemeColorSlot, System.Drawing.Color) From {
                {ExcelThemeColorSlot.Accent1, System.Drawing.Color.FromArgb(&H15, &H60, &H82)}
            })
            workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotSampleRows)
            workbook.AddPivotTable("StyledPivot", New ExcelRange("Sheet1", "A1:C6"),
                New ExcelCell("Summary", "B3", ExcelCell.ValueTypes.All), New ExcelPivotTableLayout("Region", "Sales"), cached)
            Dim html = workbook.ExportSheetToHtml("Summary", New HtmlSheetExportOptions()).ToString()
            Assert.That(html, Does.Contain("background-color:#C0E6F5").And.Contain("border-bottom:1px solid #44B3E1"))
            workbook.ExportSheetToPdfStream("Summary", pdf)
            Using document = UglyToad.PdfPig.PdfDocument.Open(pdf.ToArray())
                Dim colors = document.GetPage(1).Paths.Where(Function(item) item.FillColor IsNot Nothing).
                    Select(Function(item) item.FillColor.ToRGBValues()).ToArray()
                Assert.That(colors.Any(Function(rgb) Math.Abs(rgb.Item1 - &HC0 / 255.0) < 0.01 AndAlso
                    Math.Abs(rgb.Item2 - &HE6 / 255.0) < 0.01 AndAlso Math.Abs(rgb.Item3 - &HF5 / 255.0) < 0.01), [Is].True)
            End Using
        End Using
    End Sub

    <TestCase(False, False)>
    <TestCase(True, False)>
    <TestCase(False, True)>
    <TestCase(True, True)>
    Public Sub StandalonePivotChartTransferRetainsStaticSeries(move As Boolean, nested As Boolean)
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              target As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              snapshot As New MemoryStream()
            workbook.AddSheet("Charts")
            If nested Then
                CreateNestedComparisonPivot(workbook, 5)
            Else
                workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), PivotItemGroupRows)
                workbook.AddPivotTable("SalesPivot", New ExcelRange("Sheet1", "A1:B6"),
                    New ExcelCell("Sheet1", "D1", ExcelCell.ValueTypes.All), New ExcelPivotTableLayout("Region", "Sales"), cached)
            End If
            workbook.AddPivotChart("Sheet1", "SalesPivot", New ExcelRange("Charts", "B2:L18"), "Sales chart", ExcelPivotChartType.Column, cached)

            Dim result = If(move, workbook.MoveSheet("Charts", target), workbook.CopySheet("Charts", target))
            Assert.That(result.TargetSheetName, [Is].EqualTo("Charts"))
            Assert.That(workbook.SheetNames().Contains("Charts"), [Is].EqualTo(Not move))
            Assert.That(workbook.GetPivotTables("Sheet1").Single().Name, [Is].EqualTo("SalesPivot"))
            target.SaveCopyTo(snapshot, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(snapshot)
            snapshot.Position = 0
            Using saved = SpreadsheetDocument.Open(snapshot, False)
                Dim chart = saved.WorkbookPart.WorksheetParts.Select(Function(part) part.DrawingsPart).
                    Where(Function(part) part IsNot Nothing).Single().ChartParts.Single().ChartSpace
                Assert.That(chart.Descendants(Of DocumentFormat.OpenXml.Drawing.Charts.PivotSource)(), [Is].Empty)
                Assert.That(chart.Descendants(Of DocumentFormat.OpenXml.Drawing.Charts.Formula)(), [Is].Empty)
                Assert.That(chart.Descendants(Of DocumentFormat.OpenXml.Drawing.Charts.NumberLiteral)().Single().
                    Descendants(Of DocumentFormat.OpenXml.Drawing.Charts.NumericValue)().Select(Function(item) item.Text),
                    [Is].EqualTo(If(nested, {"8", "10"}, {"1", "2", "4", "8"})))
                Assert.That(chart.Descendants(Of DocumentFormat.OpenXml.Drawing.Charts.StringLiteral)().Single().
                    Descendants(Of DocumentFormat.OpenXml.Drawing.Charts.NumericValue)().Select(Function(item) item.Text),
                    [Is].EqualTo(If(nested, {"X B", "Y A"}, {"East", "North", "South", "West"})))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub PivotChartsKeepTheirSeriesAfterSavingAndRefreshingAnOutlineReport()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              snapshot As New MemoryStream(), saved As New MemoryStream()
            workbook.AddSheet("Summary")
            workbook.AddSheet("Charts")
            workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), MultiAxisPivotRows)
            Dim layout = MultiAxisPivotLayout()
            layout.RowLayout = ExcelPivotRowLayout.Outline
            workbook.AddPivotTable("SourcePivot", New ExcelRange("Sheet1", "A1:G6"),
                New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All), layout, cached)
            workbook.AddPivotChart("Summary", "SourcePivot", New ExcelRange("Charts", "B2:H13"), "Columns", ExcelPivotChartType.Column, cached)
            workbook.AddPivotChart("Summary", "SourcePivot", New ExcelRange("Charts", "J2:Q13"), "Lines", ExcelPivotChartType.Line, cached)
            workbook.SaveCopyTo(snapshot, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(snapshot)
            snapshot.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(snapshot, options)
                Assert.That(reopened.GetPivotTableLayout("Summary", "SourcePivot").RowLayout, [Is].EqualTo(ExcelPivotRowLayout.Outline))
                reopened.WriteCellValue("Sheet1", 1, 4, 29.0)
                reopened.RefreshPivotTable("Summary", "SourcePivot", cached)
                Assert.That(reopened.LookupCellValue(Of Double)("Summary", 13, 13, cached), [Is].EqualTo(41))
                Dim charts = reopened.ExportWorksheetCharts("Charts", New ChartExportOptions With {.UseCurrentWorksheetValues = True})
                Assert.That(charts.Count, [Is].EqualTo(2))
                For Each chart In charts
                    Dim svg = System.Text.Encoding.UTF8.GetString(chart.ToArray())
                    Assert.That(svg, Does.Contain("Total Actual").And.Contain("West"))
                Next
                reopened.SaveCopyTo(saved, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            End Using
            AssertWorkbookSchema(saved)
        End Using
    End Sub

    <Test>
    Public Sub SlicerOnAnotherFieldRefreshesNestedCalculatedItemsAfterStreamOpen()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {
            .DisableInitialCalculation = True
        }
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using workbook As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options),
              snapshot As New MemoryStream()
            workbook.AddSheet("Summary")
            workbook.AddSheet("Dashboard")
            workbook.WriteRangeValues(New ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All), MultiAxisPivotRows)
            Dim layout As New ExcelPivotTableLayout({"Company", "Center"}, {New ExcelPivotValueField("Actual", caption:="Total Actual")}) With {
                .ColumnFields = {"Year", "Quarter"},
                .ReportFilters = {New ExcelPivotReportFilter("Status", {"OK"})},
                .CalculatedItems = {New ExcelPivotCalculatedItem("Company", "Delta", "=Company[West]-Company[East]")}
            }
            workbook.AddPivotTable("FormulaPivot", New ExcelRange("Sheet1", "A1:G6"),
                New ExcelCell("Summary", "B5", ExcelCell.ValueTypes.All), layout, cached)
            workbook.AddPivotSlicer("Summary", "FormulaPivot", "Status", New ExcelRange("Dashboard", "B2:E14"), "StatusFilter")
            workbook.SaveCopyTo(snapshot, SaveOptionsForDisabledCalculationEngines.NoReset)
            AssertWorkbookSchema(snapshot)
            snapshot.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(snapshot, options)
                Assert.That(reopened.GetPivotControls().Single().SourceField, [Is].EqualTo("Status"))
                reopened.SetPivotSlicerSelection("StatusFilter", {"Hold"}, cached)
                Dim bounds As New ExcelRange("Summary", reopened.GetPivotTables("Summary").Single().Address)
                Dim total = bounds.AddressEnd
                Assert.That(reopened.LookupCellValue(Of Double)(total.SheetName, total.RowIndex, total.ColumnIndex, cached), [Is].Zero)
                reopened.SetPivotSlicerSelection("StatusFilter", {"OK"}, cached)
                Assert.That(reopened.LookupCellValue(Of Double)("Summary", 15, 8, cached), [Is].EqualTo(34))
            End Using
            Assert.That(snapshot.CanRead, [Is].True)
        End Using
    End Sub

End Class