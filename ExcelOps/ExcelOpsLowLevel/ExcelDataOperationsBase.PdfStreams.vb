Imports System.IO

Namespace ExcelOps

    Partial Public MustInherit Class ExcelDataOperationsBase

        ''' <summary>Writes the selected sheets, in the specified order, to a PDF file.</summary>
        ''' <param name="sheetNames">The worksheet or chart sheet names in output order.</param>
        ''' <param name="filePath">The destination PDF path.</param>
        ''' <param name="options">The export options, or <see langword="Nothing"/> to use defaults.</param>
        ''' <exception cref="NotSupportedException">The engine does not support ordered sheet PDF file export.</exception>
        Public Overridable Sub ExportSheetsToPdf(sheetNames As IEnumerable(Of String), filePath As String, Optional options As ExcelPdfExportOptions = Nothing)
            Throw New NotSupportedException(EngineName & " does not support ordered sheet PDF file export.")
        End Sub

        ''' <summary>Writes the visible sheets of a workbook, in workbook order, to a PDF stream.</summary>
        ''' <param name="output">The writable destination stream. The caller retains ownership.</param>
        ''' <param name="options">The export options, or <see langword="Nothing"/> to use defaults.</param>
        ''' <exception cref="NotSupportedException">The engine does not support workbook PDF stream export.</exception>
        Public Overridable Sub ExportWorkbookToPdfStream(output As Stream, Optional options As ExcelPdfExportOptions = Nothing)
            Throw New NotSupportedException(EngineName & " does not support workbook PDF stream export.")
        End Sub

        ''' <inheritdoc cref="ExportSheetsToPdfStream(IEnumerable(Of String), Stream, ExcelPdfExportOptions)"/>
        ''' <summary>Writes a worksheet or chart sheet to a PDF stream.</summary>
        ''' <param name="sheetName">The name of the sheet.</param>
        Public Sub ExportSheetToPdfStream(sheetName As String, output As Stream, Optional options As ExcelPdfExportOptions = Nothing)
            ExportSheetsToPdfStream({sheetName}, output, options)
        End Sub

        ''' <summary>Writes the selected sheets, in the specified order, to a PDF stream.</summary>
        ''' <param name="sheetNames">The worksheet or chart sheet names in output order.</param>
        ''' <param name="output">The writable destination stream. The caller retains ownership.</param>
        ''' <param name="options">The export options, or <see langword="Nothing"/> to use defaults.</param>
        ''' <exception cref="NotSupportedException">The engine does not support PDF stream export for the selected sheets.</exception>
        Public Overridable Sub ExportSheetsToPdfStream(sheetNames As IEnumerable(Of String), output As Stream, Optional options As ExcelPdfExportOptions = Nothing)
            Throw New NotSupportedException(EngineName & " does not support ordered sheet PDF stream export.")
        End Sub

    End Class

End Namespace
