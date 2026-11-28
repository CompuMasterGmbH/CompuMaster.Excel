Namespace ExcelOps

    ''' <summary>Defines resource limits for a complete HTML export operation.</summary>
    Public NotInheritable Class HtmlExportResourceLimits

        ''' <summary>Gets the default resource limits for the built-in HTML renderers.</summary>
        Public Shared ReadOnly Property [Default] As New HtmlExportResourceLimits()

        ''' <summary>Creates limits for HTML export.</summary>
        ''' <param name="maxWorksheetCells">The maximum number of grid positions in an included worksheet rectangle.</param>
        ''' <param name="maxWorkbookCells">The maximum combined grid positions across the exported worksheets.</param>
        ''' <param name="maxOutputCharacters">The maximum number of UTF-16 code units produced by the export.</param>
        ''' <exception cref="ArgumentOutOfRangeException">A limit is nonpositive.</exception>
        Public Sub New(Optional maxWorksheetCells As Long = 100000,
                       Optional maxWorkbookCells As Long = 500000,
                       Optional maxOutputCharacters As Long = 24000000)
            If maxWorksheetCells <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxWorksheetCells))
            If maxWorkbookCells <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxWorkbookCells))
            If maxOutputCharacters <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxOutputCharacters))
            Me.MaxWorksheetCells = maxWorksheetCells
            Me.MaxWorkbookCells = maxWorkbookCells
            Me.MaxOutputCharacters = maxOutputCharacters
        End Sub

        ''' <summary>Gets the maximum grid positions in an included worksheet rectangle.</summary>
        Public ReadOnly Property MaxWorksheetCells As Long

        ''' <summary>Gets the maximum combined grid positions in an export.</summary>
        Public ReadOnly Property MaxWorkbookCells As Long

        ''' <summary>Gets the maximum UTF-16 code units produced by an export.</summary>
        Public ReadOnly Property MaxOutputCharacters As Long

    End Class

End Namespace
