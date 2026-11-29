Imports System.Globalization
Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports DocumentFormat.OpenXml.Packaging
Imports NUnit.Framework
Imports ChartXml = DocumentFormat.OpenXml.Drawing.Charts
Imports NativeExcel = Microsoft.Office.Interop.Excel

Namespace ExcelOpsTests.Engines

    Partial Public Class MsExcelOpsTest

        <TestCase("OpenXML")>
        <TestCase("EPPlus4")>
        <TestCase("EPPlusPolyform")>
        Public Sub WorkbookChartCacheReset_ExcelReopensAndRepopulatesCharts(engine As String)
            Dim directory = CreateChartTestDirectory()
            Dim input = Path.Combine(directory, "source.xlsx")
            Dim reset = Path.Combine(directory, "reset.xlsx")
            Dim original As MsExcelDataOperations = Nothing
            Dim reopened As MsExcelDataOperations = Nothing
            Try
                original = CreateChartWorkbook()
                Dim data = DirectCast(original.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                data.Range("C3").Formula = "=2*5"
                Dim embedded = AddEmbeddedReferenceChart(data)
                Dim chartSheet = AddReferenceChartSheet(original.Workbook, data)
                ConfigureReferenceChart(embedded.Chart, NativeExcel.XlChartType.xlColumnClustered)
                ConfigureReferenceChart(chartSheet, NativeExcel.XlChartType.xlLineMarkers)
                original.SaveAs(input, SaveOptionsForDisabledCalculationEngines.NoReset)
                original.Close()

                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
                    .DisableInitialCalculation = True, .DisableCalculationEngine = True}
                Dim editor As ExcelDataOperationsBase
                Select Case engine
                    Case "EPPlus4"
                        editor = New EpplusFreeExcelDataOperations(input, OpenMode.OpenExistingFile, options)
                    Case "EPPlusPolyform"
                        EpplusPolyformEditionOpsTest.AssignLicenseContext()
                        editor = New EpplusPolyformExcelDataOperations(input, OpenMode.OpenExistingFile, options)
                    Case Else
                        editor = New OpenXmlExcelDataOperations(input, OpenMode.OpenExistingFile, options)
                End Select
                Try
                    editor.SaveCopyAs(reset, False, SaveOptionsForDisabledCalculationEngines.AlwaysResetCalculatedValuesForForcedCellRecalculation)
                Finally
                    editor.Close()
                End Try

                Using document = SpreadsheetDocument.Open(reset, False)
                    Dim book = document.WorkbookPart
                    Dim charts = book.WorksheetParts.Select(Function(sheet) sheet.DrawingsPart).
                        Concat(book.ChartsheetParts.Select(Function(sheet) sheet.DrawingsPart)).
                        Where(Function(drawing) drawing IsNot Nothing).
                        SelectMany(Function(drawing) drawing.ChartParts).ToArray()
                    Assert.That(charts.Length, [Is].EqualTo(2))
                    Assert.That(charts.SelectMany(Function(chart) chart.ChartSpace.Descendants(Of ChartXml.NumberingCache)()), [Is].Empty)
                End Using

                reopened = CreateInstance(reset, OpenMode.OpenExistingFile, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly))
                reopened.RecalculateAll()
                Dim resetSheet = DirectCast(reopened.Workbook.Worksheets.Item(ChartDataSheet), NativeExcel.Worksheet)
                Assert.That(CDbl(resetSheet.Range("C3").Value2), [Is].EqualTo(10))
                Dim reopenedChartSheet = DirectCast(reopened.Workbook.Charts.Item(ChartViewSheet), NativeExcel.Chart)
                Dim objects = DirectCast(resetSheet.ChartObjects(), NativeExcel.ChartObjects)
                Assert.That(objects.Count, [Is].EqualTo(1))
                Dim embeddedChart = DirectCast(objects.Item(1), NativeExcel.ChartObject).Chart
                For Each chart In {reopenedChartSheet, embeddedChart}
                    Dim series = DirectCast(chart.SeriesCollection(1), NativeExcel.Series)
                    Dim values = DirectCast(series.Values, Array).Cast(Of Object)().
                        Select(Function(value) Convert.ToDouble(value, CultureInfo.InvariantCulture)).ToArray()
                    Assert.That(values, [Is].EqualTo({10.0, 20.0, 30.0}))
                Next
            Finally
                If original IsNot Nothing AndAlso Not original.IsClosed Then original.Close()
                If reopened IsNot Nothing AndAlso Not reopened.IsClosed Then reopened.Close()
                IO.Directory.Delete(directory, True)
            End Try
        End Sub

    End Class

End Namespace
