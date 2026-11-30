Imports System.Globalization
Imports System.IO
Imports System.Xml
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Recalculates the workbook using saved external link values when a source workbook is unavailable.</summary>
        ''' <param name="allowSavedFormulaResults">Whether a formula may reuse its saved result when the required external link data is unavailable.</param>
        ''' <returns>The affected formula cells and the origins of their cached inputs or dependent results.</returns>
        ''' <remarks>The workbook still requires a full recalculation with its original sources when the returned list is nonempty.
        ''' A missing cache entry remains an error. Save with an explicit recalculation setting to retain the offline results.</remarks>
        ''' <exception cref="FormulaComplexityNotSupportedException">A required external source and its permitted cache are unavailable.</exception>
        Public Function RecalculateAllWithCachedExternalReferences(Optional allowSavedFormulaResults As Boolean = False) As IReadOnlyList(Of OpenXmlExternalFormulaCacheUse)
            Using LockWorkbookOperation()
                EnsureCalculationEnabled()
                Dim cache As New OfflineFormulaCacheTrace(allowSavedFormulaResults)
                RecalculateSheets(Nothing, cache)
                Dim report = cache.Report()
                RecalculationRequired = report.Count > 0
                Return report
            End Using
        End Function

        Private NotInheritable Class UnavailableExternalWorkbookException
            Inherits NotSupportedException

            Friend ReadOnly Index As Integer
            Friend ReadOnly CanBecomeReferenceError As Boolean

            Friend Sub New(index As Integer, Optional detail As String = Nothing, Optional canBecomeReferenceError As Boolean = True)
                MyBase.New("External workbook [" & index.ToString(CultureInfo.InvariantCulture) & "] is unavailable. " &
                           If(detail, "Open its source workbook in the same calculation session."))
                Me.Index = index
                Me.CanBecomeReferenceError = canBecomeReferenceError
            End Sub
        End Class

        Private NotInheritable Class OfflineFormulaCacheTrace
            Friend ReadOnly AllowSavedFormulaResults As Boolean
            Friend ReadOnly Compatibility As OpenXmlCalculationCompatibility
            Private ReadOnly _origins As New Dictionary(Of FormulaLocation, HashSet(Of (Kind As OpenXmlExternalFormulaCacheSource,
                Workbook As String, Cell As String, Link As Integer?)))

            Friend Sub New(allowSavedFormulaResults As Boolean,
                           Optional compatibility As OpenXmlCalculationCompatibility = OpenXmlCalculationCompatibility.Strict)
                Me.AllowSavedFormulaResults = allowSavedFormulaResults
                Me.Compatibility = compatibility
            End Sub

            Friend Sub Clear(location As FormulaLocation)
                _origins.Remove(location)
            End Sub

            Friend Sub Add(target As FormulaLocation, source As OpenXmlExternalFormulaCacheSource, sourceWorkbook As String,
                           sourceCell As String, Optional linkIndex As Integer? = Nothing)
                If target.Workbook Is Nothing Then Return
                Dim origins As HashSet(Of (Kind As OpenXmlExternalFormulaCacheSource, Workbook As String,
                                           Cell As String, Link As Integer?)) = Nothing
                If Not _origins.TryGetValue(target, origins) Then
                    origins = New HashSet(Of (OpenXmlExternalFormulaCacheSource, String, String, Integer?))()
                    _origins.Add(target, origins)
                End If
                origins.Add((source, sourceWorkbook, sourceCell, linkIndex))
            End Sub

            Friend Sub RecordPrecedentUse(dependent As FormulaLocation, precedent As FormulaLocation)
                If dependent.Workbook Is Nothing OrElse dependent.Equals(precedent) OrElse Not _origins.ContainsKey(precedent) Then Return
                Add(dependent, OpenXmlExternalFormulaCacheSource.Precedent, DisplayWorkbook(precedent), DisplayCell(precedent))
            End Sub

            Friend Function ReusedFormulaResult(location As FormulaLocation) As Boolean
                Dim origins As HashSet(Of (Kind As OpenXmlExternalFormulaCacheSource, Workbook As String,
                                           Cell As String, Link As Integer?)) = Nothing
                Return _origins.TryGetValue(location, origins) AndAlso origins.Any(Function(origin) origin.Kind = OpenXmlExternalFormulaCacheSource.FormulaResult OrElse
                    origin.Kind = OpenXmlExternalFormulaCacheSource.CircularFormulaResult)
            End Function

            Friend Function HasUses() As Boolean
                Return _origins.Count > 0
            End Function

            Friend Function Report() As IReadOnlyList(Of OpenXmlExternalFormulaCacheUse)
                Return _origins.SelectMany(Function(item) item.Value.Select(Function(origin)
                    Return New OpenXmlExternalFormulaCacheUse(DisplayWorkbook(item.Key), DisplayCell(item.Key),
                                                              origin.Kind, origin.Workbook, origin.Cell, origin.Link)
                End Function)).ToArray()
            End Function

            Private Shared Function DisplayWorkbook(location As FormulaLocation) As String
                Return If(location.Workbook.FilePath, location.Workbook._formulaWorkbookName)
            End Function

            Private Shared Function DisplayCell(location As FormulaLocation) As String
                Return New ExcelCell(location.Sheet, location.Row, location.Column, ExcelCell.ValueTypes.All).Address(True)
            End Function
        End Class

        Private NotInheritable Partial Class FormulaCalculation
            Private ReadOnly _offlineLinkSheets As New Dictionary(Of (Link As Integer, Sheet As String), CachedExternalSheet)

            Private NotInheritable Class CachedExternalSheet
                Friend ReadOnly Cells As New Dictionary(Of (Row As Integer, Column As Integer), ExternalCell)
                Friend ReadOnly AllowsOmittedCells As Boolean

                Friend Sub New(data As ExternalSheetData)
                    AllowsOmittedCells = data IsNot Nothing AndAlso Not If(data.RefreshError?.Value, False)
                End Sub
            End Class

            Private Function GetOfflineLinkSheet(area As FormulaArea) As CachedExternalSheet
                Dim index = area.WorkbookIndex.Value
                Dim key = (index, area.Sheet.ToUpperInvariant())
                Dim sheet As CachedExternalSheet = Nothing
                If Not _offlineLinkSheets.TryGetValue(key, sheet) Then
                    sheet = ReadOfflineLinkSheet(index, area.Sheet)
                    _offlineLinkSheets.Add(key, sheet)
                End If
                Return sheet
            End Function

            Private Function ReadOfflineLinkCell(area As FormulaArea, row As Integer, column As Integer,
                                                 Optional traceUse As Boolean = True) As Object
                Try
                    Return ReadOfflineLinkCellCore(area, row, column, traceUse)
                Catch ex As UnavailableExternalWorkbookException When CanUseExternalReferenceError(ex)
                    Return ExternalReferenceError(ex)
                End Try
            End Function

            Private Function CanUseExternalReferenceError(ex As UnavailableExternalWorkbookException) As Boolean
                Return ex.CanBecomeReferenceError AndAlso
                    If(_run.ExternalScope?.Mode, OpenXmlExternalReferenceMode.PreferOpenWorkbooks) <> OpenXmlExternalReferenceMode.OpenLinkedWorkbooks AndAlso
                    If(_run.OfflineCache?.Compatibility.HasFlag(OpenXmlCalculationCompatibility.ExcelWorksheetErrors), False)
            End Function

            Private Function ExternalReferenceError(ex As UnavailableExternalWorkbookException) As FormulaError
                RecordExternalCacheUse(ex.Index, Nothing, OpenXmlExternalFormulaCacheSource.UnavailableExternalReference)
                Return New FormulaError("#REF!")
            End Function

            Private Function ReadOfflineLinkCellCore(area As FormulaArea, row As Integer, column As Integer, traceUse As Boolean) As Object
                Dim index = area.WorkbookIndex.Value
                Dim sheet = GetOfflineLinkSheet(area)
                Dim cell As ExternalCell = Nothing
                sheet.Cells.TryGetValue((row, column), cell)
                Dim stored = cell?.GetFirstChild(Of Xstring)()
                Dim address = New ExcelCell(area.Sheet, row, column, ExcelCell.ValueTypes.All).Address(True)
                Dim failure = "The external link cache has no supported stored value for " & address & "."
                If stored Is Nothing Then
                    If _run.ExternalScope IsNot Nothing AndAlso sheet.AllowsOmittedCells AndAlso cell?.DataType Is Nothing Then
                        If traceUse Then RecordExternalCacheUse(index, address, OpenXmlExternalFormulaCacheSource.ExternalLinkBlank)
                        Return Nothing
                    End If
                    Throw New UnavailableExternalWorkbookException(index, failure)
                End If
                Dim text = stored.Text
                Dim result As Object
                Select Case If(cell.DataType?.Value, CellValues.Number)
                    Case CellValues.Number
                        Dim value As Double
                        If Not Double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, value) OrElse
                           Double.IsInfinity(value) OrElse Double.IsNaN(value) Then Throw New UnavailableExternalWorkbookException(index, failure)
                        result = value
                    Case CellValues.Boolean
                        If text <> "0" AndAlso text <> "1" AndAlso text <> "false" AndAlso text <> "true" Then
                            Throw New UnavailableExternalWorkbookException(index, failure)
                        End If
                        result = XmlConvert.ToBoolean(text)
                    Case CellValues.Error
                        If String.IsNullOrEmpty(text) Then Throw New UnavailableExternalWorkbookException(index, failure)
                        result = New FormulaError(text)
                    Case CellValues.String, CellValues.InlineString
                        result = DecodeText(text)
                    Case Else
                        Throw New UnavailableExternalWorkbookException(index, failure)
                End Select
                If traceUse Then RecordExternalCacheUse(index, address, OpenXmlExternalFormulaCacheSource.ExternalLink)
                Return result
            End Function

            Private Sub RecordExternalCacheUse(index As Integer, address As String, source As OpenXmlExternalFormulaCacheSource)
                _run.OfflineCache.Add(_run.ActiveLocation, source, _owner.ExternalWorkbookUri(index)?.OriginalString, address, index)
            End Sub

            Private Function ReadOfflineLinkSheet(index As Integer, sheet As String) As CachedExternalSheet
                Dim external = _owner.ExternalWorkbookData(index)
                Dim names = external?.SheetNames?.Elements(Of SheetName)().ToArray()
                If names Is Nothing Then Return New CachedExternalSheet(Nothing)
                Dim sheetIndex = Array.FindIndex(names, Function(item) String.Equals(item.Val?.Value, sheet, StringComparison.OrdinalIgnoreCase))
                If sheetIndex < 0 Then Return New CachedExternalSheet(Nothing)
                Dim data = external.SheetDataSet?.Elements(Of ExternalSheetData)().SingleOrDefault(
                    Function(item) If(item.SheetId?.Value, UInteger.MaxValue) = CUInt(sheetIndex))
                Dim result As New CachedExternalSheet(data)
                If data Is Nothing Then Return result
                For Each cell In data.Descendants(Of ExternalCell)()
                    Dim text = If(cell.CellReference?.Value, String.Empty)
                    Dim ending As Integer
                    Dim position = ReadEndpoint(text, 0, ending)
                    If position Is Nothing OrElse Not position.IsCell OrElse ending <> text.Length Then
                        Throw New InvalidDataException("An external link cache contains an invalid cell address.")
                    End If
                    result.Cells.Add((position.Row, position.Column), cell)
                Next
                Return result
            End Function

            Private Shared Sub ValidateOfflineLinkRange(area As FormulaArea)
                If CLng(area.LastRow - area.FirstRow + 1) * (area.LastColumn - area.FirstColumn + 1) > MaxMaterializedReferenceCells Then
                    Throw New UnavailableExternalWorkbookException(area.WorkbookIndex.Value, "The external range is too large to validate against saved cells.", canBecomeReferenceError:=False)
                End If
            End Sub

            Private Function ReadReferencedFormulaCell(area As FormulaArea) As Object
                Dim source = ResolveReference(area, allowOffline:=True)
                If source Is Nothing Then Return ReadOfflineLinkCell(area, area.FirstRow, area.FirstColumn)
                Return source.ReadCell(area.Sheet, area.FirstRow, area.FirstColumn)
            End Function
        End Class
    End Class
End Namespace
