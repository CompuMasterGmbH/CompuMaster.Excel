Imports System.Globalization

Namespace ExcelOps

    ''' <summary>Controls headless PDF export.</summary>
    Public NotInheritable Class ExcelPdfExportOptions
        ''' <summary>Gets or sets the inclusive zero-based first page in the selected output.</summary>
        Public Property FromPageIndex As Integer?

        ''' <summary>Gets or sets the inclusive zero-based last page in the selected output.</summary>
        Public Property ToPageIndex As Integer?

        ''' <summary>Gets or sets whether to ignore worksheet print areas.</summary>
        Public Property IgnorePrintAreas As Boolean

        ''' <summary>Gets or sets how missing formula values are handled.</summary>
        ''' <remarks>Defaults to saved values. CalculateIfMissing may update the open workbook's formula caches.</remarks>
        Public Property FormulaCalculationMode As FormulaCalculationMode = FormulaCalculationMode.UseCachedValueOnly

        ''' <summary>Gets or sets the culture for display values and header and footer fields.</summary>
        ''' <remarks>Defaults to the calling thread's current culture.</remarks>
        Public Property Culture As CultureInfo

        ''' <summary>Gets or sets a receiver for rendering diagnostics.</summary>
        ''' <remarks>With a receiver, the Open XML engine reports unsupported content and continues where possible.
        ''' Without a receiver, missing formula results and unsupported content fail the export.
        ''' Font substitutions are reported when a receiver is supplied.</remarks>
        Public Property ReportDiagnostic As Action(Of String)
    End Class

End Namespace
