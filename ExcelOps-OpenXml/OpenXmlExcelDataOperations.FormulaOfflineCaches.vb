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

            Friend Sub New(index As Integer, Optional detail As String = Nothing)
                MyBase.New("External workbook [" & index.ToString(CultureInfo.InvariantCulture) & "] is unavailable. " &
                           If(detail, "Open its source workbook in the same calculation session."))
                Me.Index = index
            End Sub
        End Class

        Private NotInheritable Class OfflineFormulaCacheTrace
            Friend ReadOnly AllowSavedFormulaResults As Boolean
            Private ReadOnly _origins As New Dictionary(Of FormulaLocation, HashSet(Of (Kind As OpenXmlExternalFormulaCacheSource,
                Workbook As String, Cell As String, Link As Integer?)))

            Friend Sub New(allowSavedFormulaResults As Boolean)
                Me.AllowSavedFormulaResults = allowSavedFormulaResults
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
                Return _origins.TryGetValue(location, origins) AndAlso origins.Any(Function(origin) origin.Kind = OpenXmlExternalFormulaCacheSource.FormulaResult)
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
            Private _offlineLinkCells As Dictionary(Of (Link As Integer, Sheet As String), Dictionary(Of (Row As Integer, Column As Integer), ExternalCell))

            Private Function ReadOfflineLinkCell(area As FormulaArea, row As Integer, column As Integer) As Object
                Dim index = area.WorkbookIndex.Value
                Dim key = (index, area.Sheet.ToUpperInvariant())
                If _offlineLinkCells Is Nothing Then _offlineLinkCells = New Dictionary(Of (Integer, String), Dictionary(Of (Integer, Integer), ExternalCell))
                Dim cells As Dictionary(Of (Row As Integer, Column As Integer), ExternalCell) = Nothing
                If Not _offlineLinkCells.TryGetValue(key, cells) Then
                    cells = ReadOfflineLinkSheet(index, area.Sheet)
                    _offlineLinkCells.Add(key, cells)
                End If
                Dim cell As ExternalCell = Nothing
                Dim address = New ExcelCell(area.Sheet, row, column, ExcelCell.ValueTypes.All).Address(True)
                Dim failure = "The external link cache has no supported stored value for " & address & "."
                If Not cells.TryGetValue((row, column), cell) Then Throw New UnavailableExternalWorkbookException(index, failure)
                Dim stored = cell.GetFirstChild(Of Xstring)()
                If stored Is Nothing Then Throw New UnavailableExternalWorkbookException(index, failure)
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
                _run.OfflineCache.Add(_run.ActiveLocation, OpenXmlExternalFormulaCacheSource.ExternalLink,
                                      _owner.ExternalWorkbookUri(index)?.OriginalString, address, index)
                Return result
            End Function

            Private Function ReadOfflineLinkSheet(index As Integer, sheet As String) As Dictionary(Of (Row As Integer, Column As Integer), ExternalCell)
                Dim result As New Dictionary(Of (Row As Integer, Column As Integer), ExternalCell)
                Dim external = _owner.ExternalWorkbookData(index)
                Dim names = external?.SheetNames?.Elements(Of SheetName)().ToArray()
                If names Is Nothing Then Return result
                Dim sheetIndex = Array.FindIndex(names, Function(item) String.Equals(item.Val?.Value, sheet, StringComparison.OrdinalIgnoreCase))
                If sheetIndex < 0 Then Return result
                Dim data = external.SheetDataSet?.Elements(Of ExternalSheetData)().SingleOrDefault(
                    Function(item) If(item.SheetId?.Value, UInteger.MaxValue) = CUInt(sheetIndex))
                If data Is Nothing Then Return result
                For Each cell In data.Descendants(Of ExternalCell)()
                    Dim text = If(cell.CellReference?.Value, String.Empty)
                    Dim ending As Integer
                    Dim position = ReadEndpoint(text, 0, ending)
                    If position Is Nothing OrElse Not position.IsCell OrElse ending <> text.Length Then
                        Throw New InvalidDataException("An external link cache contains an invalid cell address.")
                    End If
                    result.Add((position.Row, position.Column), cell)
                Next
                Return result
            End Function

            Private Shared Sub ValidateOfflineLinkRange(area As FormulaArea)
                If CLng(area.LastRow - area.FirstRow + 1) * (area.LastColumn - area.FirstColumn + 1) > MaxMaterializedReferenceCells Then
                    Throw New UnavailableExternalWorkbookException(area.WorkbookIndex.Value, "The external range is too large to validate against saved cells.")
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
