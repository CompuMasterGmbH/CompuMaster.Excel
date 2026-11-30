Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private NotInheritable Class FormulaMatrix
            Friend ReadOnly Rows As Integer
            Friend ReadOnly Columns As Integer
            Private ReadOnly _values As Object()
            Friend ReadOnly StoredRows As SortedDictionary(Of Integer, Object)
            Friend ReadOnly BlankRowValue As Object

            Friend Sub New(rows As Integer, columns As Integer, values As Object())
                Me.Rows = rows
                Me.Columns = columns
                _values = values
            End Sub

            Friend Sub New(rows As Integer, storedRows As SortedDictionary(Of Integer, Object), blankRowValue As Object)
                Me.Rows = rows
                Me.Columns = 1
                Me.StoredRows = storedRows
                Me.BlankRowValue = blankRowValue
            End Sub

            Friend ReadOnly Property Values As Object()
                Get
                    If _values Is Nothing Then Throw New NotSupportedException("This function requires a bounded array.")
                    Return _values
                End Get
            End Property

            Friend Function At(row As Integer, column As Integer) As Object
                If StoredRows Is Nothing Then Return _values(row * Columns + column)
                Dim value As Object = Nothing
                Return If(StoredRows.TryGetValue(row, value), value, BlankRowValue)
            End Function

            Friend Iterator Function StoredValuesAndBlankRuns() As IEnumerable(Of (Value As Object, Repetitions As Integer))
                Dim nextRow = 0
                For Each item In StoredRows
                    If item.Key > nextRow Then Yield (BlankRowValue, item.Key - nextRow)
                    Yield (item.Value, 1)
                    nextRow = item.Key + 1
                Next
                If nextRow < Rows Then Yield (BlankRowValue, Rows - nextRow)
            End Function

            Friend Function BroadcastAt(row As Integer, column As Integer) As Object
                If Rows = 1 Then row = 0
                If Columns = 1 Then column = 0
                If row >= Rows OrElse column >= Columns Then Return New FormulaError("#N/A")
                Return At(row, column)
            End Function
        End Class

        Private NotInheritable Partial Class FormulaCalculation

            Private Shared Function IsSingleCellArray(formula As CellFormula, row As Integer, column As Integer) As Boolean
                If If(formula?.FormulaType?.Value, CellFormulaValues.Normal) <> CellFormulaValues.Array OrElse
                    formula.Reference Is Nothing Then Return False
                Dim range = ReadStructuralRange(formula.Reference.Value)
                Return range.First.Row = row AndAlso range.Last.Row = row AndAlso
                    range.First.Column = column AndAlso range.Last.Column = column
            End Function

            Friend Function EvaluateArrayConstant(value As FormulaMatrix) As Object
                If Not _run.ArrayEvaluation AndAlso IsAtCellExpressionRoot Then Return FirstArrayResult(value)
                Return value
            End Function

            Private Function FirstArrayResult(value As Object) As Object
                Dim area = TryCast(value, FormulaArea)
                If area IsNot Nothing Then Return Scalar(SliceArea(area, 0, 0, 0, 0))
                Dim matrix = TryCast(value, FormulaMatrix)
                If matrix Is Nothing Then Return Scalar(value)
                If matrix.Rows = 0 OrElse matrix.Columns = 0 Then Return New FormulaError(CalcErrorCode)
                Dim first = matrix.At(0, 0)
                Return If(TypeOf first Is FormulaArea, CObj(New FormulaError("#VALUE!")), first)
            End Function

            Private Shared Function IsMultiValue(value As Object) As Boolean
                Dim area = TryCast(value, FormulaArea)
                If area IsNot Nothing Then Return area.FirstRow <> area.LastRow OrElse area.FirstColumn <> area.LastColumn
                Dim matrix = TryCast(value, FormulaMatrix)
                Return matrix IsNot Nothing AndAlso CLng(matrix.Rows) * matrix.Columns > 1
            End Function

            Private Function AsMatrix(value As Object) As FormulaMatrix
                Dim area = TryCast(value, FormulaArea)
                If area IsNot Nothing Then
                    If area.FirstRow = 0 AndAlso area.LastRow = RowCount - 1 AndAlso area.FirstColumn = area.LastColumn AndAlso
                        Not area.WorkbookIndex.HasValue Then
                        Dim vector = ReadSparseLookupVector(area, BindSparseRange(area), MaxMaterializedReferenceCells)
                        Dim entries As New SortedDictionary(Of Integer, Object)
                        For index = 0 To vector.Positions.Length - 1
                            entries.Add(vector.Positions(index), vector.Values(index))
                        Next
                        Return New FormulaMatrix(RowCount, entries, Nothing)
                    End If
                    Return New FormulaMatrix(area.LastRow - area.FirstRow + 1, area.LastColumn - area.FirstColumn + 1, MaterializeRange(area))
                End If
                Return If(TryCast(value, FormulaMatrix), New FormulaMatrix(1, 1, {value}))
            End Function

            Private Shared Function AllocateMatrixValues(rows As Integer, columns As Integer) As Object()
                If CLng(rows) * columns > MaxMaterializedReferenceCells Then
                    Throw New NotSupportedException("The array contains more cells than this function can materialize.")
                End If
                Return New Object(rows * columns - 1) {}
            End Function

            Private Shared Function BroadcastSparseColumn(matrices As FormulaMatrix(), calculate As Func(Of Object(), Object)) As FormulaMatrix
                Dim sparse = matrices.Where(Function(matrix) matrix.StoredRows IsNot Nothing).ToArray()
                If sparse.Length = 0 Then Return Nothing
                Dim rows = sparse(0).Rows
                If matrices.Any(Function(matrix) matrix.Columns <> 1 OrElse (matrix.Rows <> 1 AndAlso
                    (matrix.Rows <> rows OrElse matrix.StoredRows Is Nothing))) Then
                    Throw New NotSupportedException("A whole-column expression requires aligned columns or scalar operands.")
                End If
                Dim positions As New SortedSet(Of Integer)
                For Each matrix In sparse
                    positions.UnionWith(matrix.StoredRows.Keys)
                Next
                If positions.Count > MaxMaterializedReferenceCells Then
                    Throw New NotSupportedException("The column expression exceeds the limit for populated array positions.")
                End If
                Dim defaults = matrices.Select(Function(matrix) If(matrix.StoredRows Is Nothing, matrix.At(0, 0), matrix.BlankRowValue)).ToArray()
                Dim blank = calculate(defaults)
                Dim values(matrices.Length - 1) As Object
                Dim result As New SortedDictionary(Of Integer, Object)
                For Each row In positions
                    For index = 0 To matrices.Length - 1
                        values(index) = matrices(index).BroadcastAt(row, 0)
                    Next
                    Dim value = calculate(values)
                    Dim errorValue = TryCast(value, FormulaError)
                    Dim defaultError = TryCast(blank, FormulaError)
                    If Not Object.Equals(value, blank) AndAlso
                        (errorValue Is Nothing OrElse defaultError Is Nothing OrElse errorValue.Code <> defaultError.Code) Then
                        result.Add(row, value)
                    End If
                Next
                Return New FormulaMatrix(rows, result, blank)
            End Function

            Private Shared Function MapArrayValues(matrix As FormulaMatrix, evaluate As Func(Of Object, Object)) As FormulaMatrix
                Return If(BroadcastSparseColumn({matrix}, Function(values) evaluate(values(0))),
                          New FormulaMatrix(matrix.Rows, matrix.Columns, matrix.Values.Select(evaluate).ToArray()))
            End Function

            Private Function EvaluateArrayBinary(operation As String, first As FormulaMatrix, second As FormulaMatrix) As FormulaMatrix
                Dim sparse = BroadcastSparseColumn({first, second}, Function(operands) EvaluateBinary(operation, operands(0), operands(1)))
                If sparse IsNot Nothing Then Return sparse
                Dim rows = Math.Max(first.Rows, second.Rows)
                Dim columns = Math.Max(first.Columns, second.Columns)
                Dim values = AllocateMatrixValues(rows, columns)
                For row = 0 To rows - 1
                    For column = 0 To columns - 1
                        values(row * columns + column) = EvaluateBinary(operation, first.BroadcastAt(row, column), second.BroadcastAt(row, column))
                    Next
                Next
                Return New FormulaMatrix(rows, columns, values)
            End Function

            Private Function EvaluateScalarOrArrayArgument(expression As FormulaExpression, formulaCell As ExcelCell,
                                                           evaluate As Func(Of Object, Object)) As Object
                Dim input = EvaluateExpression(expression, formulaCell)
                If Not _run.ArrayEvaluation OrElse Not IsMultiValue(input) Then Return evaluate(Scalar(input))
                Dim matrix = AsMatrix(input)
                Return MapArrayValues(matrix, evaluate)
            End Function

            Private Function EvaluateSumProduct(arguments As IReadOnlyList(Of FormulaExpression), formulaCell As ExcelCell) As Object
                If arguments.Count = 0 Then Return New FormulaError("#VALUE!")
                Dim arrays As FormulaMatrix()
                Dim previousArrayEvaluation = _run.ArrayEvaluation
                _run.ArrayEvaluation = True
                Try
                    arrays = arguments.Select(Function(expression) AsMatrix(EvaluateExpression(expression, formulaCell))).ToArray()
                Finally
                    _run.ArrayEvaluation = previousArrayEvaluation
                End Try
                Dim first = arrays(0)
                If arrays.Any(Function(array) array.Rows <> first.Rows OrElse array.Columns <> first.Columns) Then
                    Return New FormulaError("#VALUE!")
                End If

                Dim result As Double
                Dim sparse = BroadcastSparseColumn(arrays, AddressOf SumProductCell)
                If sparse IsNot Nothing Then
                    For Each item In sparse.StoredValuesAndBlankRuns()
                        If TypeOf item.Value Is FormulaError Then Return item.Value
                        Dim number = DirectCast(item.Value, Double)
                        If item.Repetitions > 1 AndAlso number <> 0 Then
                            Throw New NotSupportedException("SUMPRODUCT over a whole column requires zero contributions from repeated blank positions.")
                        End If
                        result += number
                    Next
                    Return FiniteNumber(result)
                End If
                Dim values(arrays.Length - 1) As Object
                For index = 0 To first.Values.Length - 1
                    For operand = 0 To arrays.Length - 1
                        values(operand) = arrays(operand).Values(index)
                    Next
                    Dim product = SumProductCell(values)
                    If TypeOf product Is FormulaError Then Return product
                    result += DirectCast(product, Double)
                Next
                Return FiniteNumber(result)
            End Function

            Private Shared Function SumProductCell(values As Object()) As Object
                Dim product = 1.0
                For Each value In values
                    If TypeOf value Is FormulaError Then Return value
                    product *= If(TypeOf value Is Double, DirectCast(value, Double), 0.0)
                Next
                Return product
            End Function

            Private Function EvaluateArrayFunction(name As String, arguments As IReadOnlyList(Of FormulaExpression), formulaCell As ExcelCell) As Object
                Select Case name
                    Case "SEQUENCE"
                        Return EvaluateSequence(arguments, formulaCell)
                    Case "TRANSPOSE"
                        If arguments.Count <> 1 Then Return New FormulaError("#VALUE!")
                        Dim input = EvaluateExpression(arguments(0), formulaCell)
                        If TypeOf input Is FormulaError Then Return input
                        Dim matrix = AsMatrix(input)
                        Dim values(matrix.Values.Length - 1) As Object
                        For row = 0 To matrix.Rows - 1
                            For column = 0 To matrix.Columns - 1
                                values(column * matrix.Rows + row) = If(matrix.At(row, column), 0.0)
                            Next
                        Next
                        Return New FormulaMatrix(matrix.Columns, matrix.Rows, values)
                    Case "TAKE", "DROP"
                        Return EvaluateArrayWindow(arguments, formulaCell, drop:=name = "DROP")
                    Case "CHOOSEROWS", "CHOOSECOLS"
                        Return EvaluateArraySelection(arguments, formulaCell, byRow:=name = "CHOOSEROWS")
                    Case "HSTACK", "VSTACK"
                        Return EvaluateArrayStack(arguments, formulaCell, vertical:=name = "VSTACK")
                    Case Else
                        Return EvaluateFilter(arguments, formulaCell)
                End Select
            End Function

            Private Function EvaluateSequence(arguments As IReadOnlyList(Of FormulaExpression), formulaCell As ExcelCell) As Object
                If arguments.Count = 0 OrElse arguments.Count > 4 Then Return New FormulaError("#VALUE!")
                Dim parameters = {1.0, 1.0, 1.0, 1.0}
                For index = 0 To arguments.Count - 1
                    Dim argument = EvaluateExpression(arguments(index), formulaCell)
                    If argument Is Nothing Then Continue For
                    Dim number = NumberValue(Scalar(argument))
                    If TypeOf number Is FormulaError Then Return number
                    parameters(index) = DirectCast(number, Double)
                Next

                Dim rows = Math.Truncate(parameters(0))
                Dim columns = Math.Truncate(parameters(1))
                If rows < 0 OrElse columns < 0 Then Return New FormulaError("#VALUE!")
                If rows = 0 OrElse columns = 0 Then Return New FormulaError(CalcErrorCode)
                If rows > 1048576 OrElse columns > 16384 Then Return New FormulaError("#NUM!")
                Dim rowCount = CInt(rows)
                Dim columnCount = CInt(columns)
                Dim values = AllocateMatrixValues(rowCount, columnCount)
                For index = 0 To values.Length - 1
                    values(index) = FiniteNumber(parameters(2) + index * parameters(3))
                Next
                Return New FormulaMatrix(rowCount, columnCount, values)
            End Function

            Private Function EvaluateFilter(arguments As IReadOnlyList(Of FormulaExpression), formulaCell As ExcelCell) As Object
                If arguments.Count < 2 OrElse arguments.Count > 3 Then Return New FormulaError("#VALUE!")
                Dim input = EvaluateExpression(arguments(0), formulaCell)
                If TypeOf input Is FormulaError Then Return input
                Dim matrix = AsMatrix(input)
                Dim include = EvaluateExpression(arguments(1), formulaCell)
                If TypeOf include Is FormulaError Then Return include
                Dim mask = AsMatrix(include)
                Dim selectRows = mask.Columns = 1 AndAlso mask.Rows = matrix.Rows
                Dim selectColumns = mask.Rows = 1 AndAlso mask.Columns = matrix.Columns
                If Not selectRows AndAlso Not selectColumns Then Return New FormulaError("#VALUE!")

                Dim indexes As New List(Of Integer)
                For index = 0 To mask.Values.Length - 1
                    If TypeOf mask.Values(index) Is String Then Return New FormulaError("#VALUE!")
                    Dim truth = NumberValue(mask.Values(index))
                    If TypeOf truth Is FormulaError Then Return truth
                    If DirectCast(truth, Double) <> 0.0 Then indexes.Add(index)
                Next
                If indexes.Count = 0 Then
                    If arguments.Count = 3 Then Return If(EvaluateExpression(arguments(2), formulaCell), 0.0)
                    Return New FormulaError(CalcErrorCode)
                End If

                Dim rows = If(selectRows, indexes.Count, matrix.Rows)
                Dim columns = If(selectRows, matrix.Columns, indexes.Count)
                Dim values = AllocateMatrixValues(rows, columns)
                For row = 0 To rows - 1
                    For column = 0 To columns - 1
                        Dim sourceRow = If(selectRows, indexes(row), row)
                        Dim sourceColumn = If(selectRows, column, indexes(column))
                        values(row * columns + column) = If(matrix.At(sourceRow, sourceColumn), 0.0)
                    Next
                Next
                Return New FormulaMatrix(rows, columns, values)
            End Function

        End Class

    End Class

End Namespace
