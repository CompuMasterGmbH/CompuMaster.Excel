Option Explicit On
Option Strict On

Namespace ExcelOps

    Partial Public MustInherit Class ExcelDataOperationsBase
        ''' <summary>Renders the charts on a worksheet in drawing order.</summary>
        ''' <param name="worksheetName">The worksheet name.</param>
        ''' <param name="options">The requested rendering backend and format, or Nothing for engine defaults.</param>
        ''' <returns>The encoded chart images. An empty list indicates that the worksheet has no charts.</returns>
        ''' <exception cref="NotSupportedException">The engine cannot render the requested chart, backend, or format.</exception>
        Public Overridable Function ExportWorksheetCharts(worksheetName As String, Optional options As ChartExportOptions = Nothing) As IReadOnlyList(Of RenderedChart)
            Throw New NotSupportedException("Encoded chart export is not supported by the " & EngineName & " engine.")
        End Function

        ''' <summary>Renders the chart on a chart sheet.</summary>
        ''' <param name="chartSheetName">The chart sheet name.</param>
        ''' <param name="options">The requested rendering backend and format, or Nothing for engine defaults.</param>
        ''' <returns>The encoded chart image.</returns>
        ''' <exception cref="NotSupportedException">The engine cannot render the requested chart, backend, or format.</exception>
        Public Overridable Function ExportChartSheet(chartSheetName As String, Optional options As ChartExportOptions = Nothing) As RenderedChart
            Throw New NotSupportedException("Encoded chart export is not supported by the " & EngineName & " engine.")
        End Function
    End Class

End Namespace
