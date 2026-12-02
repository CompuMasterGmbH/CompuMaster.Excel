Namespace ExcelOps

    ''' <summary>Defines resource limits for a complete HTML export operation.</summary>
    Public NotInheritable Class HtmlExportResourceLimits

        ''' <summary>Gets the default resource limits for the built-in HTML renderers.</summary>
        Public Shared ReadOnly Property [Default] As New HtmlExportResourceLimits()

        ''' <summary>Creates limits for HTML export.</summary>
        ''' <param name="maxWorksheetCells">The maximum number of grid positions in an included worksheet rectangle.</param>
        ''' <param name="maxWorkbookCells">The maximum combined grid positions across the exported worksheets.</param>
        ''' <param name="maxOutputCharacters">The maximum number of UTF-16 code units of ordinary HTML markup.</param>
        ''' <param name="maxGraphics">The maximum count of processed pictures and charts, including raster pictures used by charts.</param>
        ''' <param name="maxAssetBytes">The maximum encoded byte count for one asset.</param>
        ''' <param name="maxTotalAssetBytes">The maximum combined encoded asset bytes.</param>
        ''' <param name="maxImageDimension">The maximum width or height of an image in pixels.</param>
        ''' <param name="maxImagePixels">The maximum area of one image in pixels.</param>
        ''' <param name="maxInlineCharacters">The maximum UTF-16 code units for all inline data URLs.</param>
        ''' <param name="maxTotalOutputCharacters">The maximum combined UTF-16 code units for ordinary markup and inline data URLs.</param>
        ''' <exception cref="ArgumentOutOfRangeException">A limit is nonpositive.</exception>
        Public Sub New(Optional maxWorksheetCells As Long = 100000,
                       Optional maxWorkbookCells As Long = 500000,
                       Optional maxOutputCharacters As Long = 24000000,
                       Optional maxGraphics As Integer = 1024,
                       Optional maxAssetBytes As Integer = 16 * 1024 * 1024,
                       Optional maxTotalAssetBytes As Long = 128L * 1024 * 1024,
                       Optional maxImageDimension As Integer = 16384,
                       Optional maxImagePixels As Long = 64L * 1024 * 1024,
                       Optional maxInlineCharacters As Long = 64L * 1024 * 1024,
                       Optional maxTotalOutputCharacters As Long = 96L * 1024 * 1024)
            If maxWorksheetCells <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxWorksheetCells))
            If maxWorkbookCells <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxWorkbookCells))
            If maxOutputCharacters <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxOutputCharacters))
            If maxGraphics <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxGraphics))
            If maxAssetBytes <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxAssetBytes))
            If maxTotalAssetBytes <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxTotalAssetBytes))
            If maxImageDimension <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxImageDimension))
            If maxImagePixels <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxImagePixels))
            If maxInlineCharacters <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxInlineCharacters))
            If maxTotalOutputCharacters <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(maxTotalOutputCharacters))
            Me.MaxWorksheetCells = maxWorksheetCells
            Me.MaxWorkbookCells = maxWorkbookCells
            Me.MaxOutputCharacters = maxOutputCharacters
            Me.MaxGraphics = maxGraphics
            Me.MaxAssetBytes = maxAssetBytes
            Me.MaxTotalAssetBytes = maxTotalAssetBytes
            Me.MaxImageDimension = maxImageDimension
            Me.MaxImagePixels = maxImagePixels
            Me.MaxInlineCharacters = maxInlineCharacters
            Me.MaxTotalOutputCharacters = maxTotalOutputCharacters
        End Sub

        ''' <summary>Gets the maximum grid positions in an included worksheet rectangle.</summary>
        Public ReadOnly Property MaxWorksheetCells As Long

        ''' <summary>Gets the maximum combined grid positions in an export.</summary>
        Public ReadOnly Property MaxWorkbookCells As Long

        ''' <summary>Gets the maximum UTF-16 code units produced by an export.</summary>
        Public ReadOnly Property MaxOutputCharacters As Long

        ''' <summary>Gets the maximum processed graphics per export, including pictures used by charts.</summary>
        Public ReadOnly Property MaxGraphics As Integer

        ''' <summary>Gets the maximum encoded bytes for one asset.</summary>
        Public ReadOnly Property MaxAssetBytes As Integer

        ''' <summary>Gets the maximum combined encoded asset bytes.</summary>
        Public ReadOnly Property MaxTotalAssetBytes As Long

        ''' <summary>Gets the maximum width or height of an image in pixels.</summary>
        Public ReadOnly Property MaxImageDimension As Integer

        ''' <summary>Gets the maximum area of one image in pixels.</summary>
        Public ReadOnly Property MaxImagePixels As Long

        ''' <summary>Gets the maximum combined UTF-16 code units of inline data URLs.</summary>
        Public ReadOnly Property MaxInlineCharacters As Long

        ''' <summary>Gets the maximum combined UTF-16 code units of ordinary markup and inline data URLs.</summary>
        Public ReadOnly Property MaxTotalOutputCharacters As Long

    End Class

End Namespace
