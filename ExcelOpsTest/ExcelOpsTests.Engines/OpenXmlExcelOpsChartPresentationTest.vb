Imports System.IO
Imports Color = System.Drawing.Color
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
Imports NUnit.Framework
Imports Art = DocumentFormat.OpenXml.Drawing
Imports Chart = DocumentFormat.OpenXml.Drawing.Charts

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub ClassicChartPresentationRoundTripsAxesLegendLabelsAndSeriesStyles()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options), output As New MemoryStream()
            Dim values As New ExcelRange("Sheet1", "B2:B4")
            Dim categories As New ExcelRange("Sheet1", "A2:A4")
            book.WriteRangeValues(categories.AddressStart, New Object(,) {{"North", 20}, {"South", 45}, {"West", 32}})
            Dim id = book.AddWorksheetChart(New ExcelRange("Sheet1", "D2:N20"), "Volume", ExcelWorksheetChartType.Column,
                                            {New ExcelWorksheetChartSeries(values, categories, "Revenue")}, "Report")
            Dim valueAxis = book.GetWorksheetChartAxes("Sheet1", id).Single(Function(axis) axis.Kind = ExcelChartAxisKind.Value)
            book.SetWorksheetChartAxis("Sheet1", id, valueAxis.Id, New ExcelChartAxisOptions With {
                .Title = "Revenue", .Minimum = 0, .Maximum = 50, .MajorUnit = 10, .NumberFormat = "0.0"
            })
            Assert.Throws(Of ArgumentException)(Sub() book.SetWorksheetChartAxis("Sheet1", id, valueAxis.Id,
                                                                                 New ExcelChartAxisOptions With {.Minimum = 80}))
            book.SetWorksheetChartLegend("Sheet1", id, ExcelChartLegendPosition.Bottom)
            book.SetWorksheetChartDataLabels("Sheet1", id, New ExcelChartDataLabels With {.ShowValue = True}, seriesIndex:=0)
            book.SetWorksheetChartSeriesStyle("Sheet1", id, 0, New ExcelChartSeriesStyle With {
                .FillColor = Color.Orange, .LineColor = Color.Navy, .LineWidth = 2
            })
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using document = SpreadsheetDocument.Open(output, False)
                Dim sheet = document.WorkbookPart.WorksheetParts.Single()
                Dim series = sheet.DrawingsPart.ChartParts.Single().ChartSpace.Descendants(Of Chart.BarChartSeries)().Single()
                Assert.That(series.Descendants(Of Art.RgbColorModelHex)().Select(Function(color) color.Val.Value),
                            [Is].EqualTo({"FFA500", "000080"}))
                Assert.That(series.Descendants(Of Art.Outline)().Single().Width.Value, [Is].EqualTo(25400))
            End Using
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Dim axis = reopened.GetWorksheetChartAxes("Sheet1", id).Single(Function(item) item.Kind = ExcelChartAxisKind.Value)
                Assert.That(axis.Options.Title, [Is].EqualTo("Revenue"))
                Assert.That(axis.Options.Maximum, [Is].EqualTo(50.0))
                Assert.That(axis.Options.MajorUnit, [Is].EqualTo(10.0))
                Assert.That(reopened.GetWorksheetChartLegend("Sheet1", id).Position, [Is].EqualTo(ExcelChartLegendPosition.Bottom))
                Assert.That(reopened.GetWorksheetChartDataLabels("Sheet1", id, 0).ShowValue, [Is].True)
                reopened.SetWorksheetChartAxis("Sheet1", id, axis.Id, New ExcelChartAxisOptions With {.UseAutomaticScale = True})
                Assert.That(reopened.GetWorksheetChartAxes("Sheet1", id).Single(Function(item) item.Id = axis.Id).Options.Maximum, [Is].Null)
            End Using
        End Using
    End Sub

    <Test>
    Public Sub PercentageStackedPivotChartRetainsTheNativePlotTypeAndAxisFormat()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Const cached = FormulaCalculationMode.UseCachedValueOnly
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options), output As New MemoryStream()
            book.AddSheet("Summary")
            book.WriteRangeValues(New ExcelRange("Sheet1", "A1").AddressStart, New Object(,) {{"Region", "Plan", "Actual"}, {"East", 40, 30}, {"West", 20, 15}})
            book.AddPivotTable("Results", New ExcelRange("Sheet1", "A1:C3"), New ExcelRange("Summary", "A2").AddressStart,
                               New ExcelPivotTableLayout({"Region"}, {New ExcelPivotValueField("Plan"), New ExcelPivotValueField("Actual")}), cached)
            book.AddPivotChart("Summary", "Results", New ExcelRange("Summary", "E2:M17"), "Shares",
                               ExcelPivotChartType.PercentStackedColumn, cached)
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using document = SpreadsheetDocument.Open(output, False)
                Dim sheet = document.WorkbookPart.WorksheetParts.Single(Function(part) part.DrawingsPart IsNot Nothing)
                Dim plot = sheet.DrawingsPart.ChartParts.Single().ChartSpace.Descendants(Of Chart.BarChart)().Single()
                Assert.That(plot.GetFirstChild(Of Chart.BarGrouping)().Val.InnerText, [Is].EqualTo("percentStacked"))
                Assert.That(plot.GetFirstChild(Of Chart.Overlap)().Val.Value, [Is].EqualTo(100))
                Dim axis = sheet.DrawingsPart.ChartParts.Single().ChartSpace.Descendants(Of Chart.ValueAxis)().Single()
                Assert.That(axis.GetFirstChild(Of Chart.NumberingFormat)().FormatCode.Value, [Is].EqualTo("0%"))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub ShapesAndSparklinesRoundTripAndRemoveIndependently()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options), output As New MemoryStream()
            Dim source As New ExcelRange("Sheet1", "A1:C2")
            book.WriteRangeValues(source.AddressStart, New Object(,) {{3, 5, 2}, {8, 7, 9}})
            Dim textBox = book.AddWorksheetShape(New ExcelRange("Sheet1", "F2:I6"), "Text summary", ExcelWorksheetShapeKind.TextBox, "First",
                                                 Color.PaleGoldenrod, Color.Blue, "Summary text")
            Dim ellipse = book.AddWorksheetShape(New ExcelRange("Sheet1", "F8:I10"), "Ellipse", ExcelWorksheetShapeKind.Ellipse)
            book.SetWorksheetShapeText("Sheet1", textBox, "New text" & vbLf & "Second")
            book.MoveWorksheetShape(ellipse, New ExcelRange("Sheet1", "F9:I12"))
            Dim group As New ExcelRange("Sheet1", "D1:D2")
            book.AddWorksheetSparklines(source, group, ExcelSparklineKind.Line, Color.Purple, showMarkers:=True)
            Assert.Throws(Of NotSupportedException)(Sub() book.AddWorksheetSparklines(source, group, ExcelSparklineKind.Column))
            book.AddWorksheetSparklines(New ExcelRange("Sheet1", "B1:B2"), New ExcelRange("Sheet1", "D4"), ExcelSparklineKind.WinLoss)
            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Dim shape = reopened.GetWorksheetShapes("Sheet1").Single(Function(item) item.IsTextBox)
                Assert.That(shape.Text, [Is].EqualTo("New text" & vbLf & "Second"))
                Dim sparklines = reopened.GetWorksheetSparklines("Sheet1")
                Assert.That(sparklines.Select(Function(item) item.SourceFormula), [Is].EqualTo({"Sheet1!A1:C1", "Sheet1!A2:C2", "Sheet1!B1:B2"}))
                Assert.That(sparklines.Last().Kind, [Is].EqualTo(ExcelSparklineKind.WinLoss))
                Assert.That(reopened.RemoveWorksheetSparklineGroup(group.AddressEnd), [Is].True)
                Assert.That(reopened.GetWorksheetSparklines("Sheet1").Single().Cell.Address, [Is].EqualTo("D4"))
                reopened.RemoveWorksheetShape("Sheet1", ellipse)
                Assert.That(reopened.GetWorksheetShapes("Sheet1").Single().Info.Id, [Is].EqualTo(textBox))
            End Using
        End Using
    End Sub

End Class
