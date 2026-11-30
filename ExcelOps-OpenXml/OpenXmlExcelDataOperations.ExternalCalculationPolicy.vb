Imports System.IO

Namespace ExcelOps

    ''' <summary>Specifies how Open XML calculation obtains values from external workbook links.</summary>
    Public Enum OpenXmlExternalReferenceMode
        ''' <summary>Uses an open source workbook when available and falls back to saved link values.</summary>
        PreferOpenWorkbooks = 0
        ''' <summary>Uses only saved link values for external workbook references.</summary>
        UseCachedLinkValues = 1
        ''' <summary>Uses an open source workbook or opens the linked local file for calculation.</summary>
        OpenLinkedWorkbooks = 2
    End Enum

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Recalculates the workbook using an explicit external workbook link policy.</summary>
        ''' <param name="externalReferences">The policy for resolving external workbook references.</param>
        ''' <returns>Formula cells affected by saved external link values and the origins of those values.</returns>
        ''' <remarks>
        ''' <see cref="OpenXmlExternalReferenceMode.PreferOpenWorkbooks"/> matches recalculation using open
        ''' sources while refresh of closed sources is disabled. The inherited parameterless overload retains
        ''' its strict open-source policy. Automatically opened files are read-only and close when the call ends.
        ''' </remarks>
        ''' <exception cref="FileNotFoundException">A required local source file is missing in <see cref="OpenXmlExternalReferenceMode.OpenLinkedWorkbooks"/> mode.</exception>
        Public Overloads Function RecalculateAll(externalReferences As OpenXmlExternalReferenceMode) As IReadOnlyList(Of OpenXmlExternalFormulaCacheUse)
            Return RecalculateWithExternalPolicy(externalReferences, True,
                Sub(trace, scope) RecalculateSheets(Nothing, trace, scope))
        End Function

        ''' <inheritdoc cref="RecalculateAll(OpenXmlExternalReferenceMode)"/>
        ''' <param name="sheetName">The worksheet to recalculate.</param>
        Public Overloads Function RecalculateSheet(sheetName As String, externalReferences As OpenXmlExternalReferenceMode) As IReadOnlyList(Of OpenXmlExternalFormulaCacheUse)
            Return RecalculateWithExternalPolicy(externalReferences, False,
                Sub(trace, scope)
                    GetWorksheetPart(sheetName)
                    RecalculateSheets({sheetName}, trace, scope)
                End Sub)
        End Function

        ''' <inheritdoc cref="RecalculateAll(OpenXmlExternalReferenceMode)"/>
        ''' <param name="sheetName">The target worksheet name.</param>
        ''' <param name="rowIndex">The zero-based target row.</param>
        ''' <param name="columnIndex">The zero-based target column.</param>
        ''' <param name="throwExceptionOnCalculationError">Whether a worksheet error in the target result raises an exception.</param>
        Public Overloads Function RecalculateCell(sheetName As String, rowIndex As Integer, columnIndex As Integer,
                                                  externalReferences As OpenXmlExternalReferenceMode,
                                                  Optional throwExceptionOnCalculationError As Boolean = True) As IReadOnlyList(Of OpenXmlExternalFormulaCacheUse)
            Return RecalculateWithExternalPolicy(externalReferences, False,
                Sub(trace, scope) RecalculateTargetCell(sheetName, rowIndex, columnIndex, throwExceptionOnCalculationError, trace, scope))
        End Function

        ''' <inheritdoc cref="RecalculateAll(OpenXmlExternalReferenceMode)"/>
        ''' <param name="cell">The target cell with its worksheet name.</param>
        ''' <param name="throwExceptionOnCalculationError">Whether a worksheet error in the target result raises an exception.</param>
        Public Overloads Function RecalculateCell(cell As ExcelCell, externalReferences As OpenXmlExternalReferenceMode,
                                                  Optional throwExceptionOnCalculationError As Boolean = True) As IReadOnlyList(Of OpenXmlExternalFormulaCacheUse)
            If cell Is Nothing Then Throw New ArgumentNullException(NameOf(cell))
            If Not cell.ValidateFullCellAddressInclSheetName() Then Throw New InvalidCellAddressException(cell)
            Return RecalculateCell(cell.SheetName, cell.RowIndex, cell.ColumnIndex, externalReferences, throwExceptionOnCalculationError)
        End Function

        Private Function RecalculateWithExternalPolicy(mode As OpenXmlExternalReferenceMode, wholeWorkbook As Boolean,
                                                       recalculate As Action(Of OfflineFormulaCacheTrace, ExternalCalculationScope)) As IReadOnlyList(Of OpenXmlExternalFormulaCacheUse)
            If Not [Enum].IsDefined(GetType(OpenXmlExternalReferenceMode), mode) Then Throw New ArgumentOutOfRangeException(NameOf(mode))
            Using LockWorkbookOperation()
                EnsureCalculationEnabled()
                Using scope As New ExternalCalculationScope(Me, mode)
                    Dim trace = If(mode = OpenXmlExternalReferenceMode.OpenLinkedWorkbooks, Nothing, New OfflineFormulaCacheTrace(False))
                    Try
                        recalculate(trace, scope)
                    Finally
                        If If(trace?.HasUses(), False) Then RecalculationRequired = True
                    End Try
                    If wholeWorkbook AndAlso Not If(trace?.HasUses(), False) Then RecalculationRequired = False
                    Return If(trace?.Report(), Array.Empty(Of OpenXmlExternalFormulaCacheUse)())
                End Using
            End Using
        End Function

        Private NotInheritable Class ExternalCalculationScope
            Implements IDisposable

            Friend ReadOnly Root As OpenXmlExcelDataOperations
            Friend ReadOnly Mode As OpenXmlExternalReferenceMode
            Friend Shared ReadOnly PathComparison As StringComparison =
                If(Path.DirectorySeparatorChar = "\"c, StringComparison.OrdinalIgnoreCase, StringComparison.Ordinal)
            Private ReadOnly _opened As New Dictionary(Of String, OpenXmlExcelDataOperations)(
                If(PathComparison = StringComparison.OrdinalIgnoreCase, StringComparer.OrdinalIgnoreCase, StringComparer.Ordinal))

            Friend Sub New(root As OpenXmlExcelDataOperations, mode As OpenXmlExternalReferenceMode)
                Me.Root = root
                Me.Mode = mode
            End Sub

            Friend Function FindOpened(path As String) As OpenXmlExcelDataOperations
                If String.Equals(Root.FilePath, path, PathComparison) Then Return Root
                Dim workbook As OpenXmlExcelDataOperations = Nothing
                _opened.TryGetValue(path, workbook)
                Return workbook
            End Function

            Friend Function OpenSource(path As String, source As OpenXmlExcelDataOperations) As OpenXmlExcelDataOperations
                If path.StartsWith("\\\\", StringComparison.Ordinal) OrElse path.StartsWith("//", StringComparison.Ordinal) Then
                    Throw New NotSupportedException("Opening linked workbooks automatically requires a local file path.")
                End If
                Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {
                    .DisableCalculationEngine = False, .DisableInitialCalculation = True,
                    .FormulaSession = Root._formulaSession, .FormulaEvaluationCulture = source.LoadOptions.FormulaEvaluationCulture
                }
                Try
                    Dim workbook As New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, options)
                    _opened.Add(path, workbook)
                    Return workbook
                Catch ex As DirectoryNotFoundException
                    Throw New FileNotFoundException("The linked workbook was not found.", path, ex)
                End Try
            End Function

            ''' <inheritdoc/>
            Public Sub Dispose() Implements IDisposable.Dispose
                For Each workbook In _opened.Values
                    workbook.Dispose()
                Next
            End Sub
        End Class
    End Class

End Namespace
