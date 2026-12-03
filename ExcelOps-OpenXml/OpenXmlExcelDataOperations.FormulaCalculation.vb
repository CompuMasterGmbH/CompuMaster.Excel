Imports System.Globalization
Imports System.Runtime.CompilerServices
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports WorkbookTextVersion = DocumentFormat.OpenXml.Office.SpreadSheetML.Y2024.WorkbookCompatibilityVersion.Version

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <inheritdoc/>
        Protected Overrides Sub RecalculateAllInternal()
            EnsureCalculationEnabled()
            RecalculateSheets(Nothing)
        End Sub

        ''' <inheritdoc/>
        Public Overloads Overrides Sub RecalculateSheet(sheetName As String)
            Using LockWorkbookOperation()
                EnsureCalculationEnabled()
                GetWorksheetPart(sheetName)
                RecalculateSheets({sheetName})
            End Using
        End Sub

        Private Sub RecalculateSheets(sheetNames As IEnumerable(Of String), Optional offlineCache As OfflineFormulaCacheTrace = Nothing,
                                      Optional externalScope As ExternalCalculationScope = Nothing)
            Dim previousLastCells = _recalculationLastCells
            _recalculationLastCells = New Dictionary(Of WorksheetPart, (RowIndex As Integer, ColumnIndex As Integer))
            Try
                Dim calculation As New FormulaCalculation(Me, offlineCache, externalScope)
                If sheetNames Is Nothing Then
                    calculation.RecalculateWorkbook()
                Else
                    For Each sheetName In sheetNames
                        calculation.RecalculateSheet(sheetName)
                    Next
                End If
                calculation.Commit()
            Finally
                _recalculationLastCells = previousLastCells
            End Try
        End Sub

        ''' <inheritdoc/>
        Public Overloads Overrides Sub RecalculateCell(sheetName As String, rowIndex As Integer, columnIndex As Integer, throwExceptionOnCalculationError As Boolean)
            Using LockWorkbookOperation()
                EnsureCalculationEnabled()
                RecalculateTargetCell(sheetName, rowIndex, columnIndex, throwExceptionOnCalculationError)
            End Using
        End Sub

        Private Sub RecalculateTargetCell(sheetName As String, rowIndex As Integer, columnIndex As Integer,
                                          throwExceptionOnCalculationError As Boolean,
                                          Optional offlineCache As OfflineFormulaCacheTrace = Nothing,
                                          Optional externalScope As ExternalCalculationScope = Nothing)
            ValidateCoordinates(rowIndex, columnIndex)
            Dim formula = GetCell(sheetName, rowIndex, columnIndex)?.CellFormula
            If formula Is Nothing AndAlso Not IsGroupedFormulaCell(GetWorksheetPart(sheetName), sheetName, rowIndex, columnIndex, formula, includeShared:=False) Then Return
            Dim calculation As New FormulaCalculation(Me, offlineCache, externalScope)
            calculation.ReadCell(sheetName, rowIndex, columnIndex)
            calculation.Commit()
            If throwExceptionOnCalculationError Then
                ThrowIfFormulaError(sheetName, rowIndex, columnIndex, calculation.ReadCell(sheetName, rowIndex, columnIndex))
            End If
        End Sub

        ''' <inheritdoc/>
        Protected Overrides Sub CalculateMissingFormulaResult(sheetName As String, rowIndex As Integer, columnIndex As Integer)
            RecalculateCell(sheetName, rowIndex, columnIndex, throwExceptionOnCalculationError:=False)
        End Sub

        Private Shared Function HasFormulaStackSpace() As Boolean
            Try
                RuntimeHelpers.EnsureSufficientExecutionStack()
                Return True
            Catch ex As InsufficientExecutionStackException
                Return False
            End Try
        End Function

        Private Shared Sub ThrowIfFormulaError(sheetName As String, rowIndex As Integer, columnIndex As Integer, result As Object)
            If Not TypeOf result Is FormulaError Then Return
            Dim address As New ExcelCell(sheetName, rowIndex, columnIndex, ExcelCell.ValueTypes.All)
            Throw New InvalidOperationException("Formula " & address.Address(True) & " evaluated to " & DirectCast(result, FormulaError).Code & ".")
        End Sub

        Private Sub EnsureCalculationEnabled()
            If CalculationModuleDisabled Then
                Throw New FeatureDisabledException("Calculation engine", "Enable the Open XML formula evaluator through ExcelDataOperationsOptions.DisableCalculationEngine.")
            End If
        End Sub

        Private NotInheritable Class FormulaError
            Friend ReadOnly Code As String

            Friend Sub New(code As String)
                Me.Code = code
            End Sub
        End Class

        Private NotInheritable Class FormulaArea
            Friend ReadOnly Sheet As String
            Friend ReadOnly WorkbookIndex As Integer?
            Friend ReadOnly SourceWorkbook As OpenXmlExcelDataOperations
            Friend ReadOnly FirstRow As Integer
            Friend ReadOnly FirstColumn As Integer
            Friend ReadOnly LastRow As Integer
            Friend ReadOnly LastColumn As Integer

            Friend Sub New(sheet As String, first As ExcelCell, last As ExcelCell, workbookIndex As Integer?,
                           Optional sourceWorkbook As OpenXmlExcelDataOperations = Nothing)
                Me.Sheet = sheet
                Me.WorkbookIndex = workbookIndex
                Me.SourceWorkbook = sourceWorkbook
                FirstRow = Math.Min(first.RowIndex, last.RowIndex)
                FirstColumn = Math.Min(first.ColumnIndex, last.ColumnIndex)
                LastRow = Math.Max(first.RowIndex, last.RowIndex)
                LastColumn = Math.Max(first.ColumnIndex, last.ColumnIndex)
            End Sub
        End Class


        Private NotInheritable Class DeferredFormulaPrecedent
            Inherits Exception

            Friend ReadOnly Location As FormulaLocation
            Friend ReadOnly Formula As String
            Friend ReadOnly Path As New List(Of FormulaLocation)

            Friend Sub New(location As FormulaLocation, formula As String)
                Me.Location = location
                Me.Formula = formula
            End Sub
        End Class

        Private NotInheritable Class PreserveCircularFormulas
            Inherits Exception

            Friend ReadOnly First As Cell

            Friend Sub New(first As Cell)
                Me.First = first
            End Sub
        End Class

        Private NotInheritable Partial Class FormulaCalculation
            Private ReadOnly _owner As OpenXmlExcelDataOperations
            Private ReadOnly _unicodeTextPositions As Boolean
            Private ReadOnly _precisionAsDisplayed As Boolean
            Private ReadOnly _usesIteration As Boolean
            Private ReadOnly _worksheets As New Dictionary(Of String, WorksheetSnapshot)(StringComparer.OrdinalIgnoreCase)
            Private ReadOnly _results As New Dictionary(Of Cell, (Part As WorksheetPart, Location As FormulaLocation, Result As Object))
            Private ReadOnly _run As CalculationRun
            Private _sharedStrings As SharedStringItem()

            Friend Sub New(owner As OpenXmlExcelDataOperations, Optional offlineCache As OfflineFormulaCacheTrace = Nothing,
                           Optional externalScope As ExternalCalculationScope = Nothing)
                Me.New(owner, New CalculationRun(owner, owner._formulaSession?.Snapshot(), offlineCache:=offlineCache, externalScope:=externalScope))
            End Sub

            Friend Sub New(owner As OpenXmlExcelDataOperations, session As ExcelFormulaSessionSnapshot, sourcePath As String)
                Me.New(owner, New CalculationRun(owner, session, owner, sourcePath))
            End Sub

            Private Sub New(owner As OpenXmlExcelDataOperations, run As CalculationRun, Optional source As FormulaCalculation = Nothing)
                _owner = owner
                _run = run
                _usesIteration = IterationSettings(owner).Enabled
                _precisionAsDisplayed = Not If(owner.WorkbookPart.Workbook.CalculationProperties?.FullPrecision?.Value, True)
                Dim compatibility = owner.WorkbookPart.Workbook.Descendants(Of WorkbookTextVersion)().FirstOrDefault()
                _unicodeTextPositions = If(compatibility?.SetVersion?.Value, 1UI) >= 2UI
                run.Workbooks.Add(owner, Me)
                If source IsNot Nothing Then
                    For Each item In source._worksheets
                        _worksheets.Add(item.Key, New WorksheetSnapshot(item.Value))
                    Next
                    Return
                End If
                For Each sheet In owner.WorkbookSheets()
                    Dim part = TryCast(owner.WorkbookPart.GetPartById(sheet.Id.Value), WorksheetPart)
                    If part IsNot Nothing Then _worksheets.Add(sheet.Name.Value, New WorksheetSnapshot(owner, sheet.Name.Value, part))
                Next
            End Sub

            Friend Sub RecalculateWorkbook()
                For Each worksheet In _worksheets.Values
                    RecalculateSpillAnchors(worksheet)
                Next
                For Each worksheet In _worksheets.Keys
                    RecalculateSheet(worksheet)
                Next
                If _run.TrackDependencies Then _run.FullyCalculated.Add(_owner)
            End Sub

            Friend Sub RecalculateSheet(sheetName As String)
                Dim worksheet As WorksheetSnapshot = Nothing
                If Not _worksheets.TryGetValue(sheetName, worksheet) Then Throw New ArgumentException("The selected sheet is not a worksheet.", NameOf(sheetName))
                RecalculateSpillAnchors(worksheet)
                For Each item In worksheet.Cells
                    If item.Value.CellFormula IsNot Nothing Then ReadCell(worksheet.Name, item.Key.RowIndex, item.Key.ColumnIndex)
                Next
            End Sub

            Friend Function EvaluateReplacement(sheetName As String, rowIndex As Integer, columnIndex As Integer, replacement As Cell) As Object
                Dim worksheet = _worksheets(sheetName)
                Dim coordinates = (rowIndex, columnIndex)
                If replacement.CellMetaIndex IsNot Nothing AndAlso Not worksheet.SpillAnchors.ContainsKey(coordinates) Then
                    worksheet.SpillAnchors.Add(coordinates, New SpillArea(replacement, Nothing))
                End If
                worksheet.SetCell(coordinates, replacement)
                ReadCell(sheetName, rowIndex, columnIndex)
                CompleteIterations()
                Dim result = _results(replacement).Result
                _results.Remove(replacement)
                WriteCachedResult(replacement, result)
                Return result
            End Function

            Friend Sub AttachDynamicReplacement(sheetName As String, rowIndex As Integer, columnIndex As Integer, cell As Cell)
                _worksheets(sheetName).SetCell((rowIndex, columnIndex), cell)
            End Sub


            Friend Function ReadCell(sheetName As String, rowIndex As Integer, columnIndex As Integer,
                                     Optional trackRead As Boolean = True, Optional calculateIterationMember As Boolean = False) As Object
                If _run.OfflineCache Is Nothing Then Return ReadCellResolvingDeferred(sheetName, rowIndex, columnIndex, trackRead, calculateIterationMember)
                Dim dependent = _run.ActiveLocation
                Dim result = ReadCellResolvingDeferred(sheetName, rowIndex, columnIndex, trackRead, calculateIterationMember)
                _run.OfflineCache.RecordPrecedentUse(dependent, New FormulaLocation(_owner, sheetName, rowIndex, columnIndex))
                Dim worksheet As WorksheetSnapshot = Nothing
                Dim spill As SpillArea = Nothing
                If _worksheets.TryGetValue(sheetName, worksheet) AndAlso worksheet.SpillChildren.TryGetValue((rowIndex, columnIndex), spill) Then
                    _run.OfflineCache.RecordPrecedentUse(dependent, New FormulaLocation(_owner, sheetName, spill.First.Row, spill.First.Column))
                End If
                Return result
            End Function

            Private Function ReadCellResolvingDeferred(sheetName As String, rowIndex As Integer, columnIndex As Integer,
                                                     trackRead As Boolean, calculateIterationMember As Boolean) As Object
                If _run.ResolvingRoot OrElse _run.InOrderedIterationPass OrElse calculateIterationMember Then
                    Return ReadCellCore(sheetName, rowIndex, columnIndex, trackRead, calculateIterationMember)
                End If
                _run.ResolvingRoot = True
                _run.CalledUserCode = False
                Try
                    Return ReadCellCore(sheetName, rowIndex, columnIndex, trackRead, calculateIterationMember)
                Catch deferred As DeferredFormulaPrecedent
                    Dim root As New FormulaLocation(_owner, sheetName, rowIndex, columnIndex)
                    Return ReadAfterDeferredPrecedent(root, deferred)
                Finally
                    _run.ResolvingRoot = False
                End Try
            End Function

            Private Function ReadAfterDeferredPrecedent(root As FormulaLocation, deferred As DeferredFormulaPrecedent) As Object
                Dim pending As New Stack(Of FormulaLocation)
                Dim scheduled As New HashSet(Of FormulaLocation)
                Dim paths As New Dictionary(Of FormulaLocation, List(Of FormulaLocation))
                pending.Push(root)
                scheduled.Add(root)
                While pending.Count > 0
                    If deferred IsNot Nothing Then
                        If Not scheduled.Add(deferred.Location) Then
                            Dim address As New ExcelCell(deferred.Location.Sheet, deferred.Location.Row, deferred.Location.Column, ExcelCell.ValueTypes.All)
                            If Not PreserveNonIterativeCircularResults Then Throw New CircularReferenceException(address, deferred.Formula)
                            Dim cycle As New HashSet(Of FormulaLocation)(deferred.Path) From {deferred.Location}
                            Do
                                Dim member = pending.Pop()
                                scheduled.Remove(member)
                                If member.Equals(deferred.Location) Then
                                    paths.Remove(member)
                                    Exit Do
                                End If
                                cycle.UnionWith(paths(member))
                                paths.Remove(member)
                            Loop
                            Dim preserved As Object = Nothing
                            For Each member In cycle
                                Dim source = ForWorkbook(member.Workbook)
                                Dim sheet = source._worksheets(member.Sheet)
                                Dim value = source.PreserveCircularFormula(sheet, member, sheet.Cells((member.Row, member.Column)))
                                If member.Equals(root) Then preserved = value
                            Next
                            If pending.Count = 0 Then Return preserved
                            deferred = Nothing
                            Continue While
                        End If
                        If PreserveNonIterativeCircularResults Then paths.Add(deferred.Location, deferred.Path)
                        pending.Push(deferred.Location)
                        deferred = Nothing
                    End If
                    Dim location = pending.Peek()
                    Try
                        _run.CalledUserCode = False
                        Dim result = ForWorkbook(location.Workbook).ReadCellCore(location.Sheet, location.Row, location.Column,
                                                                                 trackRead:=False, calculateIterationMember:=False)
                        pending.Pop()
                        scheduled.Remove(location)
                        paths.Remove(location)
                        If pending.Count = 0 Then Return result
                    Catch nextPrecedent As DeferredFormulaPrecedent
                        deferred = nextPrecedent
                    End Try
                End While
                Throw New InvalidOperationException("The deferred formula calculation did not return a result.")
            End Function

            Private Function CanDeferFormulaPrecedent() As Boolean
                ' Resuming an incomplete formula can repeat its early arguments. Application code must never be called twice.
                Return _run.ResolvingRoot AndAlso Not _run.CalledUserCode AndAlso _run.IterationWorkbook Is Nothing AndAlso
                    Not IterationSettings(_owner).Enabled AndAlso _run.Active.Count > 1
            End Function

            Private Function ReadCellCore(sheetName As String, rowIndex As Integer, columnIndex As Integer,
                                          trackRead As Boolean, calculateIterationMember As Boolean) As Object
                Dim worksheet As WorksheetSnapshot = Nothing
                If Not _worksheets.TryGetValue(sheetName, worksheet) Then Return New FormulaError("#REF!")
                Dim location As New FormulaLocation(_owner, worksheet.Name, rowIndex, columnIndex)
                Dim substitution As Object = Nothing
                If _run.DataTableInputs IsNot Nothing AndAlso _run.DataTableInputs.TryGetValue(location, substitution) Then Return substitution
                If trackRead AndAlso _run.TrackDependencies Then RecordPrecedent(New FormulaPrecedent(location, rowIndex, columnIndex))
                Dim cell As Cell = Nothing
                worksheet.Cells.TryGetValue((rowIndex, columnIndex), cell)
                Dim formulaDefinition = cell?.CellFormula
                Dim cached As (Part As WorksheetPart, Location As FormulaLocation, Result As Object) = Nothing
                If formulaDefinition IsNot Nothing AndAlso _results.TryGetValue(cell, cached) Then
                    If _run.IterationCells.Contains(cell) Then MarkIterationDependents()
                    Return cached.Result
                End If

                Dim hasSpills = worksheet.SpillAnchors.Count > 0
                If hasSpills AndAlso (formulaDefinition Is Nothing OrElse IsSpillPlaceholder(cell)) Then
                    Dim spillValue As Object = Nothing
                    If ReadSpillCell(worksheet, rowIndex, columnIndex, spillValue) Then Return spillValue
                End If
                Dim spill As SpillArea = Nothing
                If hasSpills Then worksheet.SpillAnchors.TryGetValue((rowIndex, columnIndex), spill)
                Dim singleCellArray = spill Is Nothing AndAlso IsSingleCellArray(formulaDefinition, rowIndex, columnIndex)
                If spill Is Nothing AndAlso Not singleCellArray AndAlso
                   _owner.IsGroupedFormulaCell(worksheet.Part, worksheet.Name, rowIndex, columnIndex, formulaDefinition, includeShared:=False) Then
                    Throw UnsupportedFormula(worksheet.Name, rowIndex, columnIndex, formulaDefinition?.Text, "Grouped, array and data-table formulas are outside the supported calculation scope.")
                End If
                If formulaDefinition Is Nothing OrElse (spill IsNot Nothing AndAlso spill.DataTable AndAlso UsesSavedDataTableResults) Then
                    Return ReadStoredCalculationValue(worksheet, rowIndex, columnIndex, cell)
                End If

                _owner.EnsureCalculationEnabled()
                Dim formula = formulaDefinition.Text
                Dim address As New ExcelCell(worksheet.Name, rowIndex, columnIndex, ExcelCell.ValueTypes.All)
                If _run.InOrderedIterationPass AndAlso Not calculateIterationMember Then
                    If _run.CircularCells.Contains(cell) Then
                        MarkIterationDependents()
                        Return IterationSeed(cell, address, formula)
                    End If
                    If _run.PendingIterationWorkbooks.Contains(_owner) AndAlso _run.IterationCells.Contains(cell) Then
                        MarkIterationDependents()
                        Return PreviousIterationValue(cell, address)
                    End If
                End If
                If _run.Active.Contains(cell) Then Return ReadCircularValue(cell, address, formula)
                ' Yield before the runtime stack guard so the deferred retry has room on smaller threads.
                If _run.Active.Count >= 16 AndAlso CanDeferFormulaPrecedent() Then
                    Throw New DeferredFormulaPrecedent(location, formula)
                End If
                If _run.Active.Count >= 256 OrElse Not HasFormulaStackSpace() Then
                    If CanDeferFormulaPrecedent() Then Throw New DeferredFormulaPrecedent(location, formula)
                    Throw UnsupportedFormula(worksheet.Name, rowIndex, columnIndex, formula, "The dependency chain exceeds the supported depth.")
                End If
                _run.Active.Push(cell)
                Dim previousLocation = _run.ActiveLocation
                Dim previousRootDepth = _run.CellExpressionDepth
                Dim previousTransitionEvaluation = _run.TransitionEvaluation
                Dim previousArrayEvaluation = _run.ArrayEvaluation
                Dim previousIntersectOperators = _run.IntersectOperators
                _run.ActiveLocation = location
                _run.ArrayEvaluation = spill IsNot Nothing OrElse singleCellArray
                _run.IntersectOperators = False
                _run.TransitionEvaluation = worksheet.TransitionEvaluation
                _run.CellExpressionDepth = _run.ExpressionDepth + 1
                If _run.TrackDependencies Then _run.Frames.Push(New FormulaDependencies(location))
                _run.OfflineCache?.Clear(location)
                Try
                    If If(formulaDefinition.FormulaType?.Value, CellFormulaValues.Normal) = CellFormulaValues.Shared Then
                        formula = _owner.ResolveSharedFormulaText(formulaDefinition, worksheet.SharedFormulas.Value, worksheet.Name,
                                                                  rowIndex, columnIndex, Nothing, allowSpillReferences:=True)
                    End If
                    Dim value = If(spill IsNot Nothing AndAlso spill.DataTable,
                        EvaluateDataTable(worksheet, spill, formulaDefinition),
                        EvaluateExpression(FormulaParser.Parse(formula), address))
                    If TypeOf value Is FormulaLambda Then value = New FormulaError(CalcErrorCode)
                    If value Is MissingLambdaArgument Then value = Nothing
                    Dim result As Object
                    If spill IsNot Nothing Then
                        result = StageSpill(worksheet, spill, value)
                    ElseIf singleCellArray OrElse
                        (TypeOf value Is FormulaMatrix AndAlso
                         If(_run.OfflineCache?.Compatibility.HasFlag(OpenXmlCalculationCompatibility.ExcelWorksheetErrors), False)) Then
                        result = If(FirstArrayResult(value), 0.0)
                    Else
                        ' Ordinary stored formulas use implicit intersection for a reference result.
                        If TypeOf value Is FormulaArea AndAlso IsMultiValue(value) Then value = ImplicitIntersection(value, address)
                        result = If(Scalar(value), 0.0)
                    End If
                    If spill Is Nothing Then result = ApplyDisplayedPrecision(result, worksheet, cell, columnIndex)
                    _results.Add(cell, (worksheet.Part, location, result))
                    If _run.TrackDependencies Then _run.Dependencies(location) = _run.Frames.Peek()
                    Return result
                Catch deferred As DeferredFormulaPrecedent
                    If PreserveNonIterativeCircularResults Then deferred.Path.Add(location)
                    Throw
                Catch ex As PreserveCircularFormulas
                    Dim preserved = PreserveCircularFormula(worksheet, location, cell)
                    If ex.First IsNot cell Then Throw
                    Return preserved
                Catch ex As UnavailableExternalWorkbookException When CanUseExternalReferenceError(ex)
                    Dim result = ExternalReferenceError(ex)
                    _results.Add(cell, (worksheet.Part, location, result))
                    If _run.TrackDependencies Then _run.Dependencies(location) = _run.Frames.Peek()
                    Return result
                Catch ex As UnavailableExternalWorkbookException When _run.OfflineCache IsNot Nothing AndAlso
                    _run.OfflineCache.AllowSavedFormulaResults AndAlso spill Is Nothing AndAlso Not IsMissingFormulaResult(cell)
                    Dim result = _owner.ReadCellValue(worksheet.Name, rowIndex, columnIndex, cell)
                    If cell.DataType?.Value = CellValues.Error Then result = New FormulaError(_owner.ReadStoredFormulaError(cell))
                    If TypeOf result Is DateTime Then result = ToExcelDateSerial(DirectCast(result, DateTime))
                    If TypeOf result Is Double Then result = FiniteNumber(DirectCast(result, Double))
                    _run.OfflineCache.Clear(location)
                    _run.OfflineCache.Add(location, OpenXmlExternalFormulaCacheSource.FormulaResult, ReferencePath(_owner),
                                          address.Address(True), ex.Index)
                    _results.Add(cell, (worksheet.Part, location, If(result, 0.0)))
                    If _run.TrackDependencies Then _run.Dependencies(location) = _run.Frames.Peek()
                    Return If(result, 0.0)
                Catch ex As NotSupportedException When Not TypeOf ex Is FormulaComplexityNotSupportedException
                    If TypeOf ex.InnerException Is InsufficientExecutionStackException AndAlso CanDeferFormulaPrecedent() Then
                        Throw New DeferredFormulaPrecedent(location, formula)
                    End If
                    Throw UnsupportedFormula(worksheet.Name, rowIndex, columnIndex, formula, ex.Message, ex)
                Catch ex As ArgumentOutOfRangeException
                    Throw UnsupportedFormula(worksheet.Name, rowIndex, columnIndex, formula, "The formula refers to a cell outside the XLSX grid.", ex)
                Finally
                    If _run.TrackDependencies Then _run.Frames.Pop()
                    _run.ActiveLocation = previousLocation
                    _run.TransitionEvaluation = previousTransitionEvaluation
                    _run.ArrayEvaluation = previousArrayEvaluation
                    _run.IntersectOperators = previousIntersectOperators
                    _run.CellExpressionDepth = previousRootDepth
                    _run.Active.Pop()
                End Try
            End Function

            Friend ReadOnly Property IsAtCellExpressionRoot As Boolean
                Get
                    Return _run.CellExpressionDepth > 0 AndAlso _run.ExpressionDepth = _run.CellExpressionDepth
                End Get
            End Property

            Friend Function EvaluateExpression(expression As FormulaExpression, formulaCell As ExcelCell) As Object
                If _run.ExpressionDepth >= 512 OrElse Not HasFormulaStackSpace() Then
                    If CanDeferFormulaPrecedent() Then
                        Throw New DeferredFormulaPrecedent(_run.ActiveLocation, _run.Active.Peek().CellFormula?.Text)
                    End If
                    Throw New NotSupportedException("The nested formula expression exceeds the supported evaluation depth.")
                End If
                _run.ExpressionDepth += 1
                Try
                    Return expression(Me, formulaCell)
                Catch ex As UnavailableExternalWorkbookException When CanUseExternalReferenceError(ex)
                    Return ExternalReferenceError(ex)
                Finally
                    _run.ExpressionDepth -= 1
                End Try
            End Function

            Friend Sub Commit()
                CompleteIterations()
                For Each evaluatedWorkbook In _run.Workbooks.Values
                    If _run.CopyWorkbook IsNot Nothing AndAlso evaluatedWorkbook._owner IsNot _run.CopyWorkbook Then Continue For
                    evaluatedWorkbook.CommitSpillResults()
                    For Each item In evaluatedWorkbook._results
                        If If(_run.OfflineCache?.ReusedFormulaResult(item.Value.Location), False) Then Continue For
                        WriteCachedResult(item.Key, item.Value.Result)
                        evaluatedWorkbook._owner._changedSheets.Add(item.Value.Part)
                    Next
                Next
                PublishDependencies()
            End Sub

            Private Shared Function UnsupportedFormula(sheetName As String, rowIndex As Integer, columnIndex As Integer, formula As String,
                                                       reason As String, Optional inner As Exception = Nothing) As FormulaComplexityNotSupportedException
                Dim address As New ExcelCell(sheetName, rowIndex, columnIndex, ExcelCell.ValueTypes.All)
                Return New FormulaComplexityNotSupportedException(address, formula, address.Address(True) & ": " & reason, inner)
            End Function

            Private Function ReadStoredCalculationValue(worksheet As WorksheetSnapshot, rowIndex As Integer, columnIndex As Integer, cell As Cell) As Object
                If cell?.DataType?.Value = CellValues.Error Then Return New FormulaError(_owner.ReadStoredFormulaError(cell))
                If _sharedStrings Is Nothing AndAlso cell?.DataType?.Value = CellValues.SharedString Then
                    _sharedStrings = If(_owner.WorkbookPart.SharedStringTablePart?.SharedStringTable?.Elements(Of SharedStringItem)().ToArray(),
                                        Array.Empty(Of SharedStringItem)())
                End If
                Dim value = _owner.ReadCellValue(worksheet.Name, rowIndex, columnIndex, cell, _sharedStrings)
                If TypeOf value Is Double Then Return ApplyDisplayedPrecision(FiniteNumber(DirectCast(value, Double)), worksheet, cell, columnIndex)
                If TypeOf value Is DateTime Then Return ToExcelDateSerial(DirectCast(value, DateTime))
                Return value
            End Function

            Private Shared Sub WriteCachedResult(cell As Cell, value As Object)
                cell.InlineString = Nothing
                cell.ValueMetaIndex = Nothing
                If TypeOf value Is FormulaError Then
                    cell.DataType = CellValues.Error
                    cell.CellValue = New CellValue(DirectCast(value, FormulaError).Code)
                ElseIf TypeOf value Is Boolean Then
                    cell.DataType = CellValues.Boolean
                    cell.CellValue = New CellValue(If(DirectCast(value, Boolean), "1", "0"))
                ElseIf TypeOf value Is String Then
                    cell.DataType = CellValues.String
                    Dim encoded = EncodeText(DirectCast(value, String))
                    cell.CellValue = New CellValue(encoded)
                Else
                    cell.DataType = CellValues.Number
                    cell.CellValue = New CellValue(DirectCast(value, Double).ToString("R", CultureInfo.InvariantCulture))
                End If
            End Sub

            Friend Function ImplicitIntersection(value As Object, formulaCell As ExcelCell) As Object
                Dim matrix = TryCast(value, FormulaMatrix)
                If matrix IsNot Nothing Then Return If(matrix.Values.Length = 0, New FormulaError(CalcErrorCode), matrix.Values(0))
                Dim area = TryCast(value, FormulaArea)
                If area Is Nothing Then Return Scalar(value)
                Dim row = If(area.FirstRow = area.LastRow, area.FirstRow, formulaCell.RowIndex)
                Dim column = If(area.FirstColumn = area.LastColumn, area.FirstColumn, formulaCell.ColumnIndex)
                If row < area.FirstRow OrElse row > area.LastRow OrElse column < area.FirstColumn OrElse column > area.LastColumn Then
                    Return New FormulaError("#VALUE!")
                End If
                Return Scalar(SliceArea(area, row - area.FirstRow, column - area.FirstColumn, row - area.FirstRow, column - area.FirstColumn))
            End Function

            Friend Function EvaluateOperatorOperand(operand As FormulaExpression, formulaCell As ExcelCell) As Object
                If _run.ArrayEvaluation OrElse (Not _run.IntersectOperators AndAlso Not IsAtCellExpressionRoot) Then
                    Return EvaluateExpression(operand, formulaCell)
                End If
                Dim value = EvaluateWithIntersectingOperators(operand, formulaCell)
                If TypeOf value Is FormulaArea AndAlso IsMultiValue(value) Then Return ImplicitIntersection(value, formulaCell)
                Return value
            End Function

            Private Function EvaluateArrayArgument(expression As FormulaExpression, formulaCell As ExcelCell) As Object
                Dim previous = _run.ArrayEvaluation
                _run.ArrayEvaluation = True
                Try
                    Return EvaluateExpression(expression, formulaCell)
                Finally
                    _run.ArrayEvaluation = previous
                End Try
            End Function

            Private Function EvaluateLiftableArgument(expression As FormulaExpression, formulaCell As ExcelCell) As Object
                If _run.ArrayEvaluation Then Return EvaluateExpression(expression, formulaCell)
                Dim value = EvaluateWithIntersectingOperators(expression, formulaCell)
                If TypeOf value Is FormulaArea Then Return ImplicitIntersection(value, formulaCell)
                Return value
            End Function

            Private Function EvaluateWithIntersectingOperators(expression As FormulaExpression, formulaCell As ExcelCell) As Object
                Dim previousIntersectOperators = _run.IntersectOperators
                _run.IntersectOperators = True
                Try
                    Return EvaluateExpression(expression, formulaCell)
                Finally
                    _run.IntersectOperators = previousIntersectOperators
                End Try
            End Function

            Private Function Scalar(value As Object) As Object
                If value Is MissingLambdaArgument Then Return Nothing
                If TypeOf value Is FormulaReferenceUnion Then Return New FormulaError("#VALUE!")
                Dim matrix = TryCast(value, FormulaMatrix)
                If matrix IsNot Nothing Then
                    If matrix.Rows <> 1 OrElse matrix.Columns <> 1 Then Throw New NotSupportedException("A multi-cell array result requires spill calculation.")
                    Dim first = matrix.At(0, 0)
                    Return If(TypeOf first Is FormulaArea, CObj(New FormulaError("#VALUE!")), first)
                End If
                Dim area = TryCast(value, FormulaArea)
                If area Is Nothing Then Return value
                If IsMultiValue(area) Then
                    If Not _run.ArrayEvaluation AndAlso _run.ActiveLocation.Sheet IsNot Nothing Then
                        Dim caller = _run.ActiveLocation
                        Return ImplicitIntersection(area, New ExcelCell(caller.Sheet, caller.Row, caller.Column, ExcelCell.ValueTypes.All))
                    End If
                    Throw New NotSupportedException("A multi-cell reference requires a function that supports ranges.")
                End If
                Return ReadReferencedFormulaCell(area)
            End Function

            Private Iterator Function RangeValues(area As FormulaArea,
                    Optional includeCell As Func(Of WorksheetSnapshot, Integer, Integer, Boolean) = Nothing) As IEnumerable(Of Object)
                Dim source = ResolveReference(area, allowOffline:=includeCell Is Nothing)
                If source Is Nothing Then
                    Dim size = CLng(area.LastRow - area.FirstRow + 1) * (area.LastColumn - area.FirstColumn + 1)
                    If size > MaxMaterializedReferenceCells AndAlso _run.ExternalScope IsNot Nothing Then
                        Dim reader = BindSparseRange(area)
                        Dim positions As New HashSet(Of Long)
                        Dim columns = area.LastColumn - area.FirstColumn + 1
                        reader.AddStoredPositions(positions, columns)
                        For Each offset In positions.OrderBy(Function(position) position)
                            Yield reader.Read(CInt(offset \ columns), CInt(offset Mod columns))
                        Next
                        Return
                    End If
                    ValidateOfflineLinkRange(area)
                    For row = area.FirstRow To area.LastRow
                        For column = area.FirstColumn To area.LastColumn
                            Yield ReadOfflineLinkCell(area, row, column)
                        Next
                    Next
                    Return
                End If
                RecordPrecedent(New FormulaPrecedent(New FormulaLocation(source._owner, area.Sheet, area.FirstRow, area.FirstColumn), area.LastRow, area.LastColumn))
                Dim worksheet As WorksheetSnapshot = Nothing
                If Not source._worksheets.TryGetValue(area.Sheet, worksheet) Then
                    Yield New FormulaError("#REF!")
                    Return
                End If
                RecalculateReferencedSpills(source, worksheet, area)
                For Each address In worksheet.AddressesInRange(area)
                    If includeCell Is Nothing OrElse includeCell(worksheet, address.RowIndex, address.ColumnIndex) Then
                        Yield source.ReadCell(area.Sheet, address.RowIndex, address.ColumnIndex, trackRead:=False)
                    End If
                Next
            End Function

            Private Shared Sub RecalculateReferencedSpills(source As FormulaCalculation, worksheet As WorksheetSnapshot, area As FormulaArea)
                For Each spill In worksheet.SpillAnchors.Values
                    If spill.First.Row <= area.LastRow AndAlso spill.Last.Row >= area.FirstRow AndAlso
                       spill.First.Column <= area.LastColumn AndAlso spill.Last.Column >= area.FirstColumn AndAlso
                       Not source._run.Active.Contains(worksheet.Cells((spill.First.Row, spill.First.Column))) Then
                        source.ReadCell(worksheet.Name, spill.First.Row, spill.First.Column, trackRead:=False)
                    End If
                Next
            End Sub

            Private Function ForWorkbook(workbook As OpenXmlExcelDataOperations) As FormulaCalculation
                Dim calculation As FormulaCalculation = Nothing
                If _run.Workbooks.TryGetValue(workbook, calculation) Then Return calculation
                Return New FormulaCalculation(workbook, _run)
            End Function

            Private NotInheritable Class CalculationRun
                Friend ReadOnly Workbooks As New Dictionary(Of OpenXmlExcelDataOperations, FormulaCalculation)
                Friend ReadOnly Active As New Stack(Of Cell)
                Friend ReadOnly IterationCells As New HashSet(Of Cell)
                Friend ReadOnly CircularCells As New HashSet(Of Cell)
                Friend HasMultipleCellCycle As Boolean
                Friend InOrderedIterationPass As Boolean
                Friend ReadOnly PendingIterationWorkbooks As New HashSet(Of OpenXmlExcelDataOperations)
                Friend ReadOnly IterationSeeds As New Dictionary(Of Cell, Object)
                Friend IterationWorkbook As OpenXmlExcelDataOperations
                Friend IterationsApplied As Boolean
                Friend ReadOnly TemporaryLinks As New Dictionary(Of OpenXmlWorkbookSession, IReadOnlyDictionary(Of String, Uri))
                Friend Session As ExcelFormulaSessionSnapshot
                Friend ReadOnly ExternalScope As ExternalCalculationScope
                Friend ReadOnly OfflineCache As OfflineFormulaCacheTrace
                Friend ReadOnly CopyWorkbook As OpenXmlExcelDataOperations
                Friend ReadOnly CopySourcePath As String
                Friend ExpressionDepth As Integer
                Friend CellExpressionDepth As Integer
                Friend CachedCriteriaValues As Integer
                Friend ReadOnly CriteriaRanges As New Dictionary(Of (Sheet As WorksheetSnapshot, FirstRow As Integer, FirstColumn As Integer,
                                                                         LastRow As Integer, LastColumn As Integer), Object())
                Friend ActiveLocation As FormulaLocation
                Friend TransitionEvaluation As Boolean
                Friend ArrayEvaluation As Boolean
                Friend IntersectOperators As Boolean
                Friend ResolvingRoot As Boolean
                Friend CalledUserCode As Boolean
                Friend ReadOnly LocalTime As Lazy(Of DateTime)
                Friend ReadOnly DataTableInputs As IReadOnlyDictionary(Of FormulaLocation, Object)
                Friend AutomaticAfterEdit As Boolean

                Friend ReadOnly TrackDependencies As Boolean
                Friend ReadOnly Frames As New Stack(Of FormulaDependencies)
                Friend ReadOnly Dependencies As New Dictionary(Of FormulaLocation, FormulaDependencies)
                Friend ReadOnly FullyCalculated As New HashSet(Of OpenXmlExcelDataOperations)

                Friend Sub New(owner As OpenXmlExcelDataOperations, session As ExcelFormulaSessionSnapshot,
                               Optional copyWorkbook As OpenXmlExcelDataOperations = Nothing, Optional copySourcePath As String = Nothing,
                               Optional offlineCache As OfflineFormulaCacheTrace = Nothing,
                               Optional externalScope As ExternalCalculationScope = Nothing)
                    Me.Session = session
                    Me.ExternalScope = externalScope
                    Me.OfflineCache = offlineCache
                    Me.CopyWorkbook = copyWorkbook
                    Me.CopySourcePath = copySourcePath
                    Dim clock = owner.LoadOptions.FormulaLocalClock
                    LocalTime = New Lazy(Of DateTime)(
                        Function() If(clock Is Nothing, DateTime.Now, WorkbookApplicationCallback.Invoke(clock)))
                    TrackDependencies = copyWorkbook Is Nothing AndAlso (owner.LoadOptions.CalculateOnCellEdit OrElse
                        (session IsNot Nothing AndAlso session.Workbooks.Values.OfType(Of OpenXmlExcelDataOperations)().
                            Any(Function(workbook) workbook.LoadOptions.CalculateOnCellEdit)))
                End Sub
                Friend Sub New(parent As CalculationRun, inputs As IReadOnlyDictionary(Of FormulaLocation, Object))
                    Session = parent.Session
                    ExternalScope = parent.ExternalScope
                    CopyWorkbook = parent.CopyWorkbook
                    CopySourcePath = parent.CopySourcePath
                    LocalTime = parent.LocalTime
                    DataTableInputs = inputs
                End Sub
            End Class

            Private NotInheritable Class WorksheetSnapshot
                Private ReadOnly _cells As Lazy(Of Dictionary(Of (RowIndex As Integer, ColumnIndex As Integer), Cell))
                Private _addresses As (RowIndex As Integer, ColumnIndex As Integer)()
                Private _addressesOrderedByRow As Boolean
                Friend ReadOnly Name As String
                Friend ReadOnly Part As WorksheetPart
                Friend ReadOnly TransitionEvaluation As Boolean
                Private ReadOnly _spillAnchors As Lazy(Of Dictionary(Of (RowIndex As Integer, ColumnIndex As Integer), SpillArea))
                Friend ReadOnly HasActiveRowFilter As Lazy(Of Boolean)
                Friend ReadOnly HiddenRows As Lazy(Of HashSet(Of Integer))
                Friend ReadOnly SharedFormulas As Lazy(Of Dictionary(Of UInteger, SharedFormulaGroup))
                Friend ReadOnly SpillResults As New Dictionary(Of SpillArea, FormulaMatrix)
                Friend ReadOnly SpillChildren As New Dictionary(Of (RowIndex As Integer, ColumnIndex As Integer), SpillArea)

                Friend Sub New(owner As OpenXmlExcelDataOperations, name As String, part As WorksheetPart)
                    Me.Name = name
                    Me.Part = part
                    TransitionEvaluation = If(part.Worksheet.SheetProperties?.TransitionEvaluation?.Value, False)
                    _cells = New Lazy(Of Dictionary(Of (RowIndex As Integer, ColumnIndex As Integer), Cell))(
                        Function() EnumerateWorksheetCells(GetSheetData(part)).ToDictionary(
                            Function(item) (item.RowIndex, item.ColumnIndex), Function(item) item.Value))
                    SharedFormulas = New Lazy(Of Dictionary(Of UInteger, SharedFormulaGroup))(Function() ReadSharedFormulaGroups(Cells.Values))
                    HiddenRows = New Lazy(Of HashSet(Of Integer))(
                        Function() New HashSet(Of Integer)(GetSheetData(part).Elements(Of Row)().
                            Where(Function(row) row.RowIndex IsNot Nothing AndAlso If(row.Hidden?.Value, False)).
                            Select(Function(row) CInt(row.RowIndex.Value) - 1)))
                    HasActiveRowFilter = New Lazy(Of Boolean)(
                        Function() If(part.Worksheet.SheetProperties?.FilterMode?.Value, False) OrElse
                            HasRowFilterCriteria(part.Worksheet.GetFirstChild(Of AutoFilter)()) OrElse
                            part.TableDefinitionParts.Any(Function(tablePart) HasRowFilterCriteria(owner.CurrentTable(tablePart).AutoFilter)))
                    _spillAnchors = New Lazy(Of Dictionary(Of (RowIndex As Integer, ColumnIndex As Integer), SpillArea))(
                        Function() ReadCalculatedArrayRanges(owner.FormulaCellMetadata, Cells.Values).ToDictionary(Function(item) (item.First.Row, item.First.Column)))
                End Sub

                Friend Sub New(source As WorksheetSnapshot)
                    Name = source.Name
                    Part = source.Part
                    TransitionEvaluation = source.TransitionEvaluation
                    _cells = source._cells
                    _addresses = source._addresses
                    _addressesOrderedByRow = source._addressesOrderedByRow
                    _spillAnchors = source._spillAnchors
                    HasActiveRowFilter = source.HasActiveRowFilter
                    HiddenRows = source.HiddenRows
                    SharedFormulas = source.SharedFormulas
                End Sub

                Friend Sub SetCell(address As (RowIndex As Integer, ColumnIndex As Integer), cell As Cell)
                    If Not Cells.ContainsKey(address) Then _addresses = Nothing
                    Cells(address) = cell
                End Sub

                Friend Iterator Function AddressesInRange(area As FormulaArea) As IEnumerable(Of (RowIndex As Integer, ColumnIndex As Integer))
                    If _addresses Is Nothing Then
                        _addresses = Cells.Keys.ToArray()
                        _addressesOrderedByRow = True
                        For index = 1 To _addresses.Length - 1
                            If _addresses(index - 1).RowIndex <= _addresses(index).RowIndex Then Continue For
                            _addressesOrderedByRow = False
                            Exit For
                        Next
                    End If

                    Dim first = 0
                    Dim afterLast = _addresses.Length
                    If _addressesOrderedByRow Then
                        first = FindFirstAddressInRow(area.FirstRow)
                        afterLast = FindFirstAddressInRow(area.LastRow + 1)
                    End If
                    Dim spillAddresses = SpillChildren.Keys.ToArray()
                    ' Keep the workbook's existing order for aggregates and append any spill-only positions.
                    For index = first To afterLast - 1
                        Dim address = _addresses(index)
                        If (_addressesOrderedByRow OrElse (address.RowIndex >= area.FirstRow AndAlso address.RowIndex <= area.LastRow)) AndAlso
                            address.ColumnIndex >= area.FirstColumn AndAlso address.ColumnIndex <= area.LastColumn Then Yield address
                    Next
                    For Each address In spillAddresses
                        If address.RowIndex >= area.FirstRow AndAlso address.RowIndex <= area.LastRow AndAlso
                            address.ColumnIndex >= area.FirstColumn AndAlso address.ColumnIndex <= area.LastColumn AndAlso
                            Not Cells.ContainsKey(address) Then Yield address
                    Next
                End Function

                Private Function FindFirstAddressInRow(rowIndex As Integer) As Integer
                    Dim first = 0
                    Dim afterLast = _addresses.Length
                    While first < afterLast
                        Dim middle = first + (afterLast - first) \ 2
                        If _addresses(middle).RowIndex < rowIndex Then
                            first = middle + 1
                        Else
                            afterLast = middle
                        End If
                    End While
                    Return first
                End Function

                Private Shared Function HasRowFilterCriteria(filter As AutoFilter) As Boolean
                    Return filter IsNot Nothing AndAlso filter.Elements(Of FilterColumn)().Any(Function(column) column.HasChildren)
                End Function

                Friend ReadOnly Property SpillAnchors As Dictionary(Of (RowIndex As Integer, ColumnIndex As Integer), SpillArea)
                    Get
                        Return _spillAnchors.Value
                    End Get
                End Property

                Friend ReadOnly Property Cells As Dictionary(Of (RowIndex As Integer, ColumnIndex As Integer), Cell)
                    Get
                        Return _cells.Value
                    End Get
                End Property
            End Class
        End Class

    End Class

End Namespace
