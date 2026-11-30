Namespace ExcelOps

    ''' <summary>Identifies how an offline calculation used saved values.</summary>
    Public Enum OpenXmlExternalFormulaCacheSource
        ''' <summary>Uses a cell value saved in the workbook's external link data.</summary>
        ExternalLink = 0
        ''' <summary>Reuses a formula's saved result.</summary>
        FormulaResult = 1
        ''' <summary>Calculates a new result from another formula that used cached data.</summary>
        Precedent = 2
        ''' <summary>Uses an omitted cell from a saved external worksheet cache as a blank.</summary>
        ExternalLinkBlank = 3
        ''' <summary>Uses the stored cells and implicit blanks of an external range without enumerating all positions.</summary>
        ExternalLinkRange = 4
        ''' <summary>Retains the saved result of a non-iterative circular formula.</summary>
        CircularFormulaResult = 5
        ''' <summary>Uses empty text for a non-iterative circular formula without a saved result.</summary>
        CircularFormulaWithoutResult = 6
        ''' <summary>Produces a worksheet reference error for an unavailable external value.</summary>
        UnavailableExternalReference = 7
    End Enum

    ''' <summary>Describes a formula result affected by cached data or an explicitly enabled Excel fallback during recalculation.</summary>
    Public NotInheritable Class OpenXmlExternalFormulaCacheUse
        Friend Sub New(workbook As String, cell As String, source As OpenXmlExternalFormulaCacheSource,
                       sourceWorkbook As String, sourceCell As String, externalLinkIndex As Integer?)
            Me.Workbook = workbook
            Me.Cell = cell
            Me.Source = source
            Me.SourceWorkbook = sourceWorkbook
            Me.SourceCell = sourceCell
            Me.ExternalLinkIndex = externalLinkIndex
        End Sub

        ''' <summary>Gets the workbook path or session name of the affected formula.</summary>
        Public ReadOnly Property Workbook As String

        ''' <summary>Gets the worksheet-qualified address of the affected formula.</summary>
        Public ReadOnly Property Cell As String

        ''' <summary>Gets how the cached data contributed to the affected cell.</summary>
        Public ReadOnly Property Source As OpenXmlExternalFormulaCacheSource

        ''' <summary>Gets the source workbook path, link location, or session name if available.</summary>
        Public ReadOnly Property SourceWorkbook As String

        ''' <summary>Gets the worksheet-qualified address supplying the cached or dependent result.</summary>
        Public ReadOnly Property SourceCell As String

        ''' <summary>Gets the one-based index of the unavailable external link, when known.</summary>
        Public ReadOnly Property ExternalLinkIndex As Integer?
    End Class
End Namespace
