Imports System.Runtime.CompilerServices

Imports System.Threading
Imports System.Threading.Tasks

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations
        Private ReadOnly _formulaDependencies As New Dictionary(Of FormulaLocation, FormulaDependencies)
        Private ReadOnly _pendingCellEdits As New HashSet(Of FormulaLocation)
        Private _completeDependencyRevision As Long?
        Private _dependencyGraphVersion As Long
        Private _preparedReverseDependencies As PreparedDependencyIndex

        ''' <summary>Prepares the reverse formula dependency index on a background task.</summary>
        ''' <param name="cancellationToken">A token that cancels the preparation.</param>
        ''' <returns>True if the index is ready for the captured calculation state.</returns>
        ''' <remarks>Call after a full calculation with <see cref="ExcelDataOperationsOptions.CalculateOnCellEdit"/> enabled.
        ''' This method uses the recorded dependencies and does not evaluate formulas or change cached formula results.
        ''' It returns false when the required graph is unavailable or changes before the index is published.</remarks>
        Public Function PrepareReverseDependencyIndexAsync(Optional cancellationToken As CancellationToken = Nothing) As Task(Of Boolean)
            Return Task.Run(
                Function()
                    cancellationToken.ThrowIfCancellationRequested()
                    Dim preparation = CaptureDependencyIndexPreparation()
                    If preparation Is Nothing Then Return False
                    Dim index = preparation.BuildIndex(cancellationToken)
                    Return PublishPreparedDependencyIndex(preparation, index, cancellationToken)
                End Function, cancellationToken)
        End Function

        Private Function CaptureDependencyIndexPreparation() As DependencyIndexPreparation
            Using LockWorkbookOperation()
                If IsClosed OrElse Not UsesAutomaticValueCalculation() Then Return Nothing
                Dim session = _formulaSession?.Snapshot()
                Dim revision = If(session?.Revision, 0L)
                Dim available = OpenCalculationWorkbooks(Me, session)
                If available.Any(Function(workbook) workbook.UsesAutomaticValueCalculation() AndAlso
                    workbook._completeDependencyRevision.GetValueOrDefault(-1) <> revision) Then Return Nothing
                Dim graphs = available.Select(Function(workbook) (Workbook:=workbook, Version:=workbook._dependencyGraphVersion)).ToArray()
                ' Only the active evaluation frame mutates a dependency record. Published records are replaced, never edited.
                Dim dependencies = available.SelectMany(Function(workbook) workbook._formulaDependencies.Values).ToArray()
                Return New DependencyIndexPreparation(revision, graphs, dependencies)
            End Using
        End Function

        Private Function PublishPreparedDependencyIndex(preparation As DependencyIndexPreparation, index As ReverseFormulaDependencies,
                                                        cancellationToken As CancellationToken) As Boolean
            Using LockWorkbookOperation()
                cancellationToken.ThrowIfCancellationRequested()
                If IsClosed OrElse If(_formulaSession?.Snapshot().Revision, 0L) <> preparation.SessionRevision OrElse
                    preparation.Graphs.Any(Function(graph) graph.Workbook.IsClosed OrElse graph.Workbook._dependencyGraphVersion <> graph.Version OrElse
                        (graph.Workbook.UsesAutomaticValueCalculation() AndAlso
                         graph.Workbook._completeDependencyRevision.GetValueOrDefault(-1) <> preparation.SessionRevision)) Then Return False
                Dim prepared As New PreparedDependencyIndex With {.Index = index}
                For Each graph In preparation.Graphs
                    graph.Workbook._preparedReverseDependencies = prepared
                Next
                Return True
            End Using
        End Function

        Private Shared Function OpenCalculationWorkbooks(owner As OpenXmlExcelDataOperations, session As ExcelFormulaSessionSnapshot) As OpenXmlExcelDataOperations()
            Return If(session Is Nothing, {owner}, session.Workbooks.Values.OfType(Of OpenXmlExcelDataOperations)().
                Where(Function(workbook) Not workbook.IsClosed).ToArray())
        End Function

        Private NotInheritable Class DependencyIndexPreparation
            Friend ReadOnly SessionRevision As Long
            Friend ReadOnly Graphs As (Workbook As OpenXmlExcelDataOperations, Version As Long)()
            Private ReadOnly _dependencies As FormulaDependencies()

            Friend Sub New(sessionRevision As Long, graphs As (Workbook As OpenXmlExcelDataOperations, Version As Long)(),
                           dependencies As FormulaDependencies())
                Me.SessionRevision = sessionRevision
                Me.Graphs = graphs
                _dependencies = dependencies
            End Sub

            Friend Function BuildIndex(cancellationToken As CancellationToken) As ReverseFormulaDependencies
                Return New ReverseFormulaDependencies(_dependencies, cancellationToken)
            End Function
        End Class

        Private NotInheritable Class PreparedDependencyIndex
            ' All members of the calculation session see invalidation through the same object.
            Friend Index As ReverseFormulaDependencies
        End Class

        Private Sub RecordCellEdit(sheetName As String, rowIndex As Integer, columnIndex As Integer, calculateOnEdit As Boolean)
            Dim session = _formulaSession?.Snapshot()
            If Not LoadOptions.CalculateOnCellEdit AndAlso (session Is Nothing OrElse
                Not session.Workbooks.Values.OfType(Of OpenXmlExcelDataOperations)().Any(Function(workbook) workbook.LoadOptions.CalculateOnCellEdit)) Then Return

            Dim location As New FormulaLocation(Me, sheetName, rowIndex, columnIndex)
            If _formulaDependencies.Remove(location) Then InvalidatePreparedDependencyIndex()
            _pendingCellEdits.Add(location)
            If calculateOnEdit Then
                Dim calculation As New FormulaCalculation(Me)
                calculation.RecalculateAfterEdit()
            End If
        End Sub

        Private Sub ResetCalculationDependencies()
            _formulaDependencies.Clear()
            _pendingCellEdits.Clear()
            _completeDependencyRevision = Nothing
            InvalidatePreparedDependencyIndex()
            _formulaSession?.InvalidateWorkbookDependencies()
        End Sub

        Private Sub InvalidatePreparedDependencyIndex()
            _dependencyGraphVersion += 1
            If _preparedReverseDependencies IsNot Nothing Then _preparedReverseDependencies.Index = Nothing
            _preparedReverseDependencies = Nothing
        End Sub

        Private Function UsesAutomaticValueCalculation() As Boolean
            Return LoadOptions.CalculateOnCellEdit AndAlso Not CalculationModuleDisabled AndAlso AutoCalculationEnabledWorkbookSetting
        End Function

        Private Structure FormulaLocation
            Implements IEquatable(Of FormulaLocation)

            Friend ReadOnly Workbook As OpenXmlExcelDataOperations
            Friend ReadOnly Sheet As String
            Friend ReadOnly Row As Integer
            Friend ReadOnly Column As Integer

            Friend Sub New(workbook As OpenXmlExcelDataOperations, sheet As String, row As Integer, column As Integer)
                Me.Workbook = workbook
                Me.Sheet = sheet
                Me.Row = row
                Me.Column = column
            End Sub

            Friend Function WorksheetKey() As FormulaLocation
                Return New FormulaLocation(Workbook, Sheet, -1, -1)
            End Function

            ''' <inheritdoc/>
            Public Overloads Function Equals(other As FormulaLocation) As Boolean Implements IEquatable(Of FormulaLocation).Equals
                Return Workbook Is other.Workbook AndAlso Row = other.Row AndAlso Column = other.Column AndAlso
                    String.Equals(Sheet, other.Sheet, StringComparison.OrdinalIgnoreCase)
            End Function

            ''' <inheritdoc/>
            Public Overrides Function Equals(obj As Object) As Boolean
                Return TypeOf obj Is FormulaLocation AndAlso Equals(DirectCast(obj, FormulaLocation))
            End Function

            ''' <inheritdoc/>
            Public Overrides Function GetHashCode() As Integer
                Return RuntimeHelpers.GetHashCode(Workbook) Xor StringComparer.OrdinalIgnoreCase.GetHashCode(Sheet) Xor (Row << 16) Xor Column
            End Function
        End Structure

        Private Structure FormulaPrecedent
            Friend ReadOnly First As FormulaLocation
            Private ReadOnly _lastRow As Integer
            Private ReadOnly _lastColumn As Integer

            Friend Sub New(start As FormulaLocation, lastRow As Integer, lastColumn As Integer)
                First = start
                _lastRow = lastRow
                _lastColumn = lastColumn
            End Sub

            Friend ReadOnly Property IsSingleCell As Boolean
                Get
                    Return First.Row = _lastRow AndAlso First.Column = _lastColumn
                End Get
            End Property

            Friend Function Includes(cell As FormulaLocation) As Boolean
                Return First.Workbook Is cell.Workbook AndAlso String.Equals(First.Sheet, cell.Sheet, StringComparison.OrdinalIgnoreCase) AndAlso
                    First.Row <= cell.Row AndAlso cell.Row <= _lastRow AndAlso First.Column <= cell.Column AndAlso cell.Column <= _lastColumn
            End Function
        End Structure

        Private NotInheritable Class FormulaDependencies
            Friend ReadOnly Cell As FormulaLocation
            Friend ReadOnly Precedents As New HashSet(Of FormulaPrecedent)
            Friend IsVolatile As Boolean

            Friend Sub New(cell As FormulaLocation)
                Me.Cell = cell
            End Sub

        End Class

        Private NotInheritable Class ReverseFormulaDependencies
            Friend ReadOnly Dependencies As FormulaDependencies()
            Private ReadOnly _cells As New Dictionary(Of FormulaLocation, List(Of Integer))
            Private ReadOnly _ranges As New Dictionary(Of FormulaLocation, List(Of (Bounds As FormulaPrecedent, Index As Integer)))

            Friend Sub New(dependencies As FormulaDependencies(), Optional cancellationToken As CancellationToken = Nothing)
                Me.Dependencies = dependencies
                For index = 0 To dependencies.Length - 1
                    If (index Mod 256) = 0 Then cancellationToken.ThrowIfCancellationRequested()
                    For Each precedent In dependencies(index).Precedents
                        If precedent.IsSingleCell Then
                            AddDependent(_cells, precedent.First, index)
                        Else
                            AddDependent(_ranges, precedent.First.WorksheetKey(), (precedent, index))
                        End If
                    Next
                Next
            End Sub

            Private Shared Sub AddDependent(Of T)(index As Dictionary(Of FormulaLocation, List(Of T)), key As FormulaLocation, entry As T)
                Dim dependents As List(Of T) = Nothing
                If Not index.TryGetValue(key, dependents) Then
                    dependents = New List(Of T)
                    index.Add(key, dependents)
                End If
                dependents.Add(entry)
            End Sub

            Friend Sub IncludeDependents(changed As FormulaLocation, include As Action(Of FormulaLocation))
                Dim exact As List(Of Integer) = Nothing
                Dim ranges As List(Of (Bounds As FormulaPrecedent, Index As Integer)) = Nothing
                _cells.TryGetValue(changed, exact)
                Dim nextExact = 0
                Dim exactCount = If(exact?.Count, 0)
                If _ranges.TryGetValue(changed.WorksheetKey(), ranges) Then
                    For Each candidate In ranges
                        If Not candidate.Bounds.Includes(changed) Then Continue For
                        ' Match the order of the dependency snapshot, including custom formula callbacks.
                        While nextExact < exactCount AndAlso exact(nextExact) <= candidate.Index
                            include(Dependencies(exact(nextExact)).Cell)
                            nextExact += 1
                        End While
                        include(Dependencies(candidate.Index).Cell)
                    Next
                End If
                While nextExact < exactCount
                    include(Dependencies(exact(nextExact)).Cell)
                    nextExact += 1
                End While
            End Sub
        End Class

        Private NotInheritable Partial Class FormulaCalculation
            Private Sub RecordPrecedent(precedent As FormulaPrecedent)
                If _run.Frames.Count > 0 Then _run.Frames.Peek().Precedents.Add(precedent)
            End Sub

            Private Sub MarkVolatile()
                If _run.Frames.Count > 0 Then _run.Frames.Peek().IsVolatile = True
            End Sub

            Private Sub PublishDependencies()
                If Not _run.TrackDependencies Then Return
                For Each workbook In _run.FullyCalculated
                    workbook._formulaDependencies.Clear()
                    workbook.InvalidatePreparedDependencyIndex()
                    workbook._completeDependencyRevision = If(_run.Session?.Revision, 0L)
                Next
                For Each item In _run.Dependencies
                    Dim workbook = item.Key.Workbook
                    Dim previous As FormulaDependencies = Nothing
                    If workbook._preparedReverseDependencies?.Index IsNot Nothing AndAlso
                        workbook._formulaDependencies.TryGetValue(item.Key, previous) AndAlso
                        previous.IsVolatile = item.Value.IsVolatile AndAlso previous.Precedents.SetEquals(item.Value.Precedents) Then Continue For
                    workbook._formulaDependencies(item.Key) = item.Value
                    workbook.InvalidatePreparedDependencyIndex()
                Next
            End Sub

            Friend Sub RecalculateAfterEdit()
                _run.AutomaticAfterEdit = True
                Dim available = OpenCalculationWorkbooks(_owner, _run.Session)
                Dim automatic = New HashSet(Of OpenXmlExcelDataOperations)(available.Where(Function(workbook) workbook.UsesAutomaticValueCalculation()))
                If automatic.Count = 0 Then Return

                ' A resized spill can populate a cell that was blank when dependencies were recorded.
                Dim hasSpills = automatic.Select(Function(workbook) ForWorkbook(workbook)).
                    SelectMany(Function(calculator) calculator._worksheets.Values).
                    Any(Function(sheet) sheet.SpillAnchors.Count > 0)
                If hasSpills Then
                    For Each workbook In automatic
                        Dim calculator = ForWorkbook(workbook)
                        For Each sheet In calculator._worksheets.Values
                            calculator.RecalculateSpillAnchors(sheet)
                        Next
                    Next
                End If

                Dim revision = If(_run.Session?.Revision, 0L)
                For Each workbook In automatic
                    If hasSpills OrElse Not workbook._completeDependencyRevision.HasValue OrElse workbook._completeDependencyRevision.Value <> revision Then
                        ForWorkbook(workbook).RecalculateWorkbook()
                    End If
                Next

                Dim affected As New HashSet(Of FormulaLocation)
                Dim queue As New Queue(Of FormulaLocation)
                Dim include As Action(Of FormulaLocation) =
                    Sub(location)
                        If affected.Add(location) Then queue.Enqueue(location)
                    End Sub
                Dim prepared = _owner._preparedReverseDependencies
                Dim reverse As ReverseFormulaDependencies = Nothing
                If _run.FullyCalculated.Count = 0 AndAlso prepared?.Index IsNot Nothing AndAlso
                    available.All(Function(workbook) workbook._preparedReverseDependencies Is prepared) Then reverse = prepared.Index
                Dim dependencies = If(reverse?.Dependencies, available.SelectMany(Function(workbook) workbook._formulaDependencies.Values).ToArray())
                For Each workbook In available
                    For Each location In workbook._pendingCellEdits
                        include(location)
                    Next
                Next
                For Each formula In dependencies
                    If formula.IsVolatile Then include(formula.Cell)
                Next

                ' A small edit can finish before building an index pays for itself.
                Const UnindexedChanges As Integer = 4
                Dim visited = 0
                While queue.Count > 0
                    Dim changed = queue.Dequeue()
                    If reverse Is Nothing AndAlso visited = UnindexedChanges AndAlso dependencies.Length > UnindexedChanges Then
                        reverse = New ReverseFormulaDependencies(dependencies)
                    End If
                    visited += 1
                    If reverse IsNot Nothing Then
                        reverse.IncludeDependents(changed, include)
                    Else
                        For Each formula In dependencies
                            For Each precedent In formula.Precedents
                                If Not precedent.Includes(changed) Then Continue For
                                include(formula.Cell)
                                Exit For
                            Next
                        Next
                    End If
                End While

                For Each location In affected
                    If automatic.Contains(location.Workbook) AndAlso Not _run.FullyCalculated.Contains(location.Workbook) AndAlso
                       location.Workbook.GetCell(location.Sheet, location.Row, location.Column)?.CellFormula IsNot Nothing Then
                        ForWorkbook(location.Workbook).ReadCell(location.Sheet, location.Row, location.Column)
                    End If
                Next
                Commit()
                For Each workbook In available
                    workbook._pendingCellEdits.Clear()
                    If automatic.Contains(workbook) Then
                        workbook.RecalculationRequired = False
                    Else
                        workbook._completeDependencyRevision = Nothing
                    End If
                Next
            End Sub
        End Class
    End Class

End Namespace
