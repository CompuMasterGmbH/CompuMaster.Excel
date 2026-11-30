Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private NotInheritable Partial Class FormulaCalculation

            Private Function EvaluateOrderStatistic(name As String, arguments As IReadOnlyList(Of FormulaExpression),
                                                    formulaCell As ExcelCell) As Object
                Dim values As New List(Of Double)
                If name = "MEDIAN" Then
                    If arguments.Count = 0 Then Return New FormulaError("#VALUE!")
                    For Each argument In arguments
                        Dim failure = AddStatisticValues(EvaluateExpression(argument, formulaCell), values)
                        If failure IsNot Nothing Then Return failure
                    Next
                    If values.Count = 0 Then Return New FormulaError("#NUM!")
                    values.Sort()
                    Return InterpolateOrderedValues(values, (values.Count - 1) * 0.5)
                End If

                Dim isRank = name.StartsWith("RANK", StringComparison.Ordinal)
                If arguments.Count < 2 OrElse arguments.Count > If(isRank, 3, 2) Then Return New FormulaError("#VALUE!")
                Dim data = EvaluateExpression(arguments(If(isRank, 1, 0)), formulaCell)
                If isRank AndAlso Not TypeOf data Is FormulaArea Then Return New FormulaError("#VALUE!")
                If TypeOf data Is String AndAlso (name = "LARGE" OrElse name = "SMALL") Then
                    data = NumberValue(data, coerceDateText:=True)
                End If
                Dim dataError = AddStatisticValues(data, values)
                If dataError IsNot Nothing Then Return dataError
                values.Sort()

                Dim parameter = AsMatrix(EvaluateExpression(arguments(If(isRank, 0, 1)), formulaCell))
                Dim order = AsMatrix(If(isRank AndAlso arguments.Count = 3, EvaluateExpression(arguments(2), formulaCell), Nothing))
                Dim rows = Math.Max(parameter.Rows, order.Rows)
                Dim columns = Math.Max(parameter.Columns, order.Columns)
                Dim results = AllocateMatrixValues(rows, columns)
                For row = 0 To rows - 1
                    For column = 0 To columns - 1
                        Dim number = NumberValue(parameter.BroadcastAt(row, column))
                        Dim result As Object
                        If TypeOf number Is FormulaError Then
                            result = number
                        ElseIf isRank Then
                            result = EvaluateRank(values, DirectCast(number, Double), order.BroadcastAt(row, column), name = "RANK.AVG")
                        Else
                            result = SelectOrderStatistic(name, values, DirectCast(number, Double))
                        End If
                        results(row * columns + column) = result
                    Next
                Next
                If results.Length = 1 Then Return results(0)
                Return New FormulaMatrix(rows, columns, results)
            End Function

            Private Function EvaluatePercentRank(exclusive As Boolean, arguments As IReadOnlyList(Of FormulaExpression),
                                                 formulaCell As ExcelCell) As Object
                If arguments.Count < 2 OrElse arguments.Count > 3 Then Return New FormulaError("#VALUE!")
                Dim values As New List(Of Double)
                Dim dataError = AddStatisticValues(EvaluateExpression(arguments(0), formulaCell), values)
                values.Sort()

                Dim targets = AsMatrix(EvaluateExpression(arguments(1), formulaCell))
                Dim digitsValue = If(arguments.Count = 3, EvaluateExpression(arguments(2), formulaCell), Nothing)
                Dim digits = AsMatrix(If(digitsValue, 3.0))
                Dim rows = Math.Max(targets.Rows, digits.Rows)
                Dim columns = Math.Max(targets.Columns, digits.Columns)
                Dim results = AllocateMatrixValues(rows, columns)
                For row = 0 To rows - 1
                    For column = 0 To columns - 1
                        Dim number = NumberValue(targets.BroadcastAt(row, column))
                        Dim precision = NumberValue(digits.BroadcastAt(row, column))
                        Dim result As Object
                        If TypeOf number Is FormulaError Then
                            result = number
                        ElseIf TypeOf precision Is FormulaError Then
                            result = precision
                        ElseIf dataError IsNot Nothing Then
                            result = dataError
                        Else
                            result = PercentRankValue(values, DirectCast(number, Double), DirectCast(precision, Double), exclusive)
                        End If
                        results(row * columns + column) = result
                    Next
                Next
                If results.Length = 1 Then Return results(0)
                Return New FormulaMatrix(rows, columns, results)
            End Function

            Private Shared Function PercentRankValue(values As List(Of Double), number As Double, precision As Double,
                                                     exclusive As Boolean) As Object
                If values.Count = 0 Then Return New FormulaError("#N/A")
                If values.Count = 1 Then
                    If number = values(0) Then Return 1.0
                    Return New FormulaError("#N/A")
                End If
                If number < values(0) OrElse number > values(values.Count - 1) Then Return New FormulaError("#N/A")
                If precision < 1.0 Then Return New FormulaError("#NUM!")
                Dim scale = Math.Pow(10.0, Math.Truncate(precision))
                If Double.IsInfinity(scale) Then Return New FormulaError("#DIV/0!")

                Dim upper = RankBoundary(values, number, upper:=False)
                Dim position = CDbl(upper)
                If values(upper) <> number Then
                    Dim low = values(upper - 1)
                    Dim high = values(upper)
                    Dim extent = high - low
                    Dim fraction = If(Double.IsInfinity(extent), (number * 0.5 - low * 0.5) / (high * 0.5 - low * 0.5),
                                      (number - low) / extent)
                    position = upper - 1.0 + fraction
                End If
                Dim ratio = If(exclusive, (position + 1.0) / (values.Count + 1.0), position / (values.Count - 1.0))
                Return Math.Truncate(ToWorksheetPrecision(ratio * scale)) / scale
            End Function

            Private Enum StatisticInput
                Numeric
                IncludeReferenceTextAndBooleans
                AverageWithText
                Mode
            End Enum

            Private Function AddStatisticValues(input As Object, target As List(Of Double),
                                               Optional policy As StatisticInput = StatisticInput.Numeric) As FormulaError
                Dim area = TryCast(input, FormulaArea)
                Dim matrix = TryCast(input, FormulaMatrix)
                Dim values As IEnumerable(Of Object)
                If area IsNot Nothing AndAlso (policy <> StatisticInput.Mode OrElse IsMultiValue(area)) Then
                    values = RangeValues(area)
                ElseIf matrix IsNot Nothing Then
                    values = If(matrix.StoredRows Is Nothing, matrix.Values.AsEnumerable(), SparseStatisticValues(matrix, policy))
                Else
                    Dim value = Scalar(input)
                    If policy = StatisticInput.Mode Then
                        If value Is Nothing Then Return New FormulaError("#VALUE!")
                    Else
                        value = NumberValue(value)
                    End If
                    values = {value}
                End If

                For Each value In values
                    If TypeOf value Is FormulaError Then Return DirectCast(value, FormulaError)
                    If TypeOf value Is Double Then
                        target.Add(DirectCast(value, Double))
                    ElseIf policy = StatisticInput.AverageWithText OrElse
                        (area IsNot Nothing AndAlso policy = StatisticInput.IncludeReferenceTextAndBooleans) Then
                        If area IsNot Nothing AndAlso TypeOf value Is Boolean Then target.Add(If(DirectCast(value, Boolean), 1.0, 0.0))
                        If TypeOf value Is String Then target.Add(0.0)
                    End If
                Next
                Return Nothing
            End Function

            Private Shared Iterator Function SparseStatisticValues(matrix As FormulaMatrix, policy As StatisticInput) As IEnumerable(Of Object)
                Dim numericCount = 0
                For Each run In matrix.StoredValuesAndBlankRuns()
                    If TypeOf run.Value Is FormulaError Then
                        Yield run.Value
                        Return
                    End If
                    If Not TypeOf run.Value Is Double AndAlso Not (policy = StatisticInput.AverageWithText AndAlso TypeOf run.Value Is String) Then Continue For
                    numericCount += run.Repetitions
                    If numericCount > MaxMaterializedReferenceCells Then
                        Throw New NotSupportedException("The statistic requires a bounded array for repeated numeric values.")
                    End If
                    For repeat = 1 To run.Repetitions
                        Yield run.Value
                    Next
                Next
            End Function

            Private Function EvaluateRank(values As List(Of Double), number As Double, order As Object, averageTies As Boolean) As Object
                Dim direction = LogicalOptionValue(order)
                If TypeOf direction Is FormulaError Then Return direction
                Dim before = RankBoundary(values, number, upper:=False)
                If before >= values.Count OrElse values(before) <> number Then Return New FormulaError("#N/A")
                If DirectCast(direction, Boolean) AndAlso Not averageTies Then Return CDbl(before + 1)
                Dim after = RankBoundary(values, number, upper:=True)
                Dim position = If(DirectCast(direction, Boolean), before + 1.0, values.Count - after + 1.0)
                If averageTies Then position += (after - before - 1) / 2.0
                Return position
            End Function

            Private Shared Function RankBoundary(values As List(Of Double), number As Double, upper As Boolean) As Integer
                Dim low = 0
                Dim high = values.Count
                While low < high
                    Dim middle = low + (high - low) \ 2
                    If values(middle) < number OrElse (upper AndAlso values(middle) = number) Then
                        low = middle + 1
                    Else
                        high = middle
                    End If
                End While
                Return low
            End Function

            Private Shared Function SelectOrderStatistic(name As String, values As List(Of Double), number As Double) As Object
                If name = "SMALL" OrElse name = "LARGE" Then
                    If number < 1 OrElse number > values.Count Then Return New FormulaError("#NUM!")
                    Dim index = If(name = "SMALL", Math.Floor(number) - 1, Math.Floor(values.Count - number))
                    Return values(CInt(index))
                End If

                If values.Count = 0 OrElse number < 0 Then Return New FormulaError("#NUM!")
                Dim percentile = If(name.StartsWith("QUARTILE", StringComparison.Ordinal), Math.Floor(number) / 4.0, number)
                Dim exclusive = name.EndsWith(".EXC", StringComparison.Ordinal)
                If percentile > 1.0 OrElse (exclusive AndAlso (percentile = 0.0 OrElse percentile = 1.0)) Then
                    Return New FormulaError("#NUM!")
                End If
                Dim position = If(exclusive, (values.Count + 1.0) * percentile - 1.0, (values.Count - 1.0) * percentile)
                If position < 0 OrElse position > values.Count - 1 Then Return New FormulaError("#NUM!")
                Return InterpolateOrderedValues(values, position)
            End Function

            Private Shared Function InterpolateOrderedValues(values As List(Of Double), position As Double) As Double
                Dim lower = CInt(Math.Floor(position))
                Dim fraction = position - lower
                If fraction = 0.0 OrElse values(lower) = values(lower + 1) Then Return values(lower)
                Return (1.0 - fraction) * values(lower) + fraction * values(lower + 1)
            End Function

        End Class

    End Class

End Namespace
