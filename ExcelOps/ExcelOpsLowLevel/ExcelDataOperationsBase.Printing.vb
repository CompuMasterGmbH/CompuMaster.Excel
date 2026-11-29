Namespace ExcelOps

    Partial Public MustInherit Class ExcelDataOperationsBase

        ''' <summary>Exports the workbook to a PDF file.</summary>
        ''' <param name="filePath">The target path for the PDF.</param>
        ''' <param name="fromPageIndex">The zero-based first printed page, or <see langword="Nothing"/> to start at the first page.</param>
        ''' <param name="toPageIndex">The zero-based last printed page, or <see langword="Nothing"/> to include all remaining pages.</param>
        ''' <param name="ignorePrintAreas">Whether to ignore the configured print areas.</param>
        ''' <exception cref="NotSupportedException">The engine does not support workbook PDF export.</exception>
        Public Overridable Sub ExportWorkbookToPdf(filePath As String, Optional fromPageIndex As Integer? = Nothing,
                                                   Optional toPageIndex As Integer? = Nothing, Optional ignorePrintAreas As Boolean = False)
            Throw New NotSupportedException(EngineName & " does not support workbook PDF export.")
        End Sub

        ''' <inheritdoc cref="ExportWorkbookToPdf(String, Integer?, Integer?, Boolean)"/>
        ''' <summary>Exports a sheet to a PDF file.</summary>
        ''' <param name="sheetName">The name of the sheet.</param>
        ''' <exception cref="NotSupportedException">The engine does not support PDF export for the sheet.</exception>
        Public Overridable Sub ExportSheetToPdf(sheetName As String, filePath As String, Optional fromPageIndex As Integer? = Nothing,
                                                Optional toPageIndex As Integer? = Nothing, Optional ignorePrintAreas As Boolean = False)
            Throw New NotSupportedException(EngineName & " does not support sheet PDF export.")
        End Sub

        ''' <summary>Submits the workbook for printing.</summary>
        ''' <param name="printerName">The printer name in the engine's format, or <see langword="Nothing"/> to use its active or default printer.</param>
        ''' <param name="copies">The number of copies.</param>
        ''' <param name="fromPageIndex">The zero-based first printed page, or <see langword="Nothing"/> to start at the first page.</param>
        ''' <param name="toPageIndex">The zero-based last printed page, or <see langword="Nothing"/> to include all remaining pages.</param>
        ''' <param name="ignorePrintAreas">Whether to ignore the configured print areas.</param>
        ''' <param name="printToFilePath">An optional target for output written by a printer driver that supports printing to a file.</param>
        ''' <remarks>The printer driver determines the format of a print-to-file output.</remarks>
        ''' <exception cref="NotSupportedException">The engine does not support workbook printing.</exception>
        Public Overridable Sub PrintWorkbook(Optional printerName As String = Nothing, Optional copies As Integer = 1,
                                             Optional fromPageIndex As Integer? = Nothing, Optional toPageIndex As Integer? = Nothing,
                                             Optional ignorePrintAreas As Boolean = False, Optional printToFilePath As String = Nothing)
            Throw New NotSupportedException(EngineName & " does not support workbook printing.")
        End Sub

        ''' <inheritdoc cref="PrintWorkbook(String, Integer, Integer?, Integer?, Boolean, String)"/>
        ''' <summary>Submits a sheet for printing.</summary>
        ''' <param name="sheetName">The name of the sheet.</param>
        ''' <exception cref="NotSupportedException">The engine does not support printing the sheet.</exception>
        Public Overridable Sub PrintSheet(sheetName As String, Optional printerName As String = Nothing, Optional copies As Integer = 1,
                                          Optional fromPageIndex As Integer? = Nothing, Optional toPageIndex As Integer? = Nothing,
                                          Optional ignorePrintAreas As Boolean = False, Optional printToFilePath As String = Nothing)
            Throw New NotSupportedException(EngineName & " does not support sheet printing.")
        End Sub

    End Class

End Namespace
