Imports CompuMaster.Excel.ExcelOps
Imports NUnit.Framework
Imports Pagination = CompuMaster.Excel.ExcelOps.OpenXmlPrintPagination

<TestFixture>
Public Class OpenXmlPrintPaginationTest

    <TestCase(False, "1:0,3:0,1:2,3:2")>
    <TestCase(True, "1:0,1:2,3:0,3:2")>
    Public Sub SplitsAtManualBreaksAndAppliesPageOrder(overThenDown As Boolean, expected As String)
        Dim rows As New Pagination.Axis({12.0, 20.0, 20.0, 20.0, 20.0}, New Pagination.Band(1, 5), New Pagination.Band(0, 1), {3})
        Dim columns As New Pagination.Axis({20.0, 20.0, 20.0, 20.0}, New Pagination.Band(0, 4), Nothing, {2})
        Dim plan = Pagination.Plan(rows, columns, 100, 100, 100, Nothing, Nothing, overThenDown)
        Assert.That(String.Join(",", plan.Pages.Select(Function(page) $"{page.Rows.First}:{page.Columns.First}")), [Is].EqualTo(expected))
        Assert.That(plan.Pages.All(Function(page) page.RepeatedRows.HasValue AndAlso page.RepeatedRows.Value.First = 0), [Is].True)
    End Sub

    <TestCase(75, 1)>
    <TestCase(125, 4)>
    Public Sub ScalesPrintedHeadingsBeforeSplittingColumns(zoom As Integer, expectedPages As Integer)
        Dim rows As New Pagination.Axis({10.0}, New Pagination.Band(0, 1), Nothing, Array.Empty(Of Integer)())
        Dim columns As New Pagination.Axis({20.0, 20.0, 20.0, 20.0}, New Pagination.Band(0, 4), Nothing, Array.Empty(Of Integer)(), headingLength:=26.0)
        Dim plan = Pagination.Plan(rows, columns, 80, 60, zoom, Nothing, Nothing, False)
        Assert.That(plan.Pages.Count, [Is].EqualTo(expectedPages))
    End Sub

    <Test>
    Public Sub FitsTheColumnsAndIgnoresManualBreaks()
        Dim rows As New Pagination.Axis({10.0, 10.0, 10.0, 10.0}, New Pagination.Band(0, 4), Nothing, {2})
        Dim columns As New Pagination.Axis({40.0, 40.0, 40.0, 40.0}, New Pagination.Band(0, 4), Nothing, {2})
        Dim plan = Pagination.Plan(rows, columns, 80, 50, 100, 1, 0, False)
        Assert.That(plan.ScalePercent, [Is].EqualTo(50))
        Assert.That(plan.Pages.Count, [Is].EqualTo(1))
        Assert.That(plan.Pages(0).Columns.AfterLast, [Is].EqualTo(4))
    End Sub

    <Test>
    Public Sub ReservesRepeatTitleSpaceAndDoesNotDuplicateTitlesOnTheFirstPage()
        Dim rows As New Pagination.Axis({10.0, 20.0, 0.0, 20.0, 20.0}, New Pagination.Band(0, 5), New Pagination.Band(0, 1), Array.Empty(Of Integer)())
        Dim columns As New Pagination.Axis({40.0}, New Pagination.Band(0, 1), Nothing, Array.Empty(Of Integer)())
        Dim plan = Pagination.Plan(rows, columns, 60, 49, 100, Nothing, Nothing, False)
        Assert.That(plan.Pages.Count, [Is].EqualTo(3))
        Assert.That(plan.Pages(0).Rows.AfterLast, [Is].EqualTo(3))
        Assert.That(plan.Pages(0).RepeatedRows.HasValue, [Is].False)
        Assert.That(plan.Pages(1).RepeatedRows.Value.AfterLast, [Is].EqualTo(1))
        Assert.That(plan.Pages(1).Rows.AfterLast, [Is].EqualTo(4))
    End Sub

End Class
