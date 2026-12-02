Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Function PreparePivotCalculatedFields(layout As ExcelPivotTableLayout, headerCount As Integer, dates As PivotDateGroups,
                                                       ByRef fields As String()) As Dictionary(Of Integer, PivotCalculatedField)
            Dim definitions = If(layout.CalculatedFields, Array.Empty(Of ExcelPivotCalculatedField)())
            Dim result As New Dictionary(Of Integer, PivotCalculatedField)
            If definitions.Count = 0 Then Return result
            Dim names As New HashSet(Of String)(fields, StringComparer.OrdinalIgnoreCase)
            Dim sourceFields = fields.Take(headerCount).ToArray()
            Dim earlier As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
            For index = 0 To definitions.Count - 1
                Dim definition = definitions(index)
                If definition Is Nothing OrElse String.IsNullOrWhiteSpace(definition.Formula) Then
                    Throw New ArgumentException("Expected a calculated PivotTable field and a formula.", NameOf(layout))
                End If
                ValidatePivotCaption(definition.Name, NameOf(definition.Name))
                If Not names.Add(definition.Name) Then Throw New ArgumentException("A calculated field name must be unique.", NameOf(layout))
                Dim calculated As New PivotCalculatedField With {.Formula = OptionalStoredRuleFormula(definition.Formula)}
                calculated.Expression = FormulaParser.ParsePivotArithmetic(calculated.Formula,
                    Function(token)
                        Dim field As Integer
                        If Not earlier.TryGetValue(token, field) Then
                            field = PivotFieldIndex(sourceFields, token)
                            If dates.Sources.ContainsKey(field) Then Throw UnsupportedOperation("Using a grouped date in a calculated PivotTable field")
                            calculated.Dependencies.Add(field)
                        End If
                        Return Function(evaluator, cell) calculated.ReadValue(field)
                    End Function)
                Dim calculatedIndex = fields.Length + index
                earlier.Add(definition.Name, calculatedIndex)
                result.Add(calculatedIndex, calculated)
            Next
            fields = fields.Concat(definitions.Select(Function(definition) definition.Name)).ToArray()
            Return result
        End Function

        Private Shared Function PivotMeasureValue(report As PivotReport, row As PivotBand, column As PivotBand,
                                                   measure As PivotMeasure, aggregate As PivotAggregate) As Object
            Dim calculated As PivotCalculatedField = Nothing
            If Not report.CalculatedFields.TryGetValue(measure.Field, calculated) Then Return If(aggregate?.Value(measure.Aggregation), 0.0)
            Return EvaluatePivotCalculatedField(report, row, column, calculated, New Dictionary(Of Integer, Object))
        End Function

        Private Shared Function EvaluatePivotCalculatedField(report As PivotReport, row As PivotBand, column As PivotBand,
                                                               calculated As PivotCalculatedField, evaluated As Dictionary(Of Integer, Object)) As Object
            If Not HasFormulaStackSpace() Then Throw New NotSupportedException("The chain of calculated PivotTable fields exceeds the supported depth.")
            calculated.ReadValue =
                Function(field)
                    Dim dependency As PivotCalculatedField = Nothing
                    If report.CalculatedFields.TryGetValue(field, dependency) Then
                        Dim result As Object = Nothing
                        If Not evaluated.TryGetValue(field, result) Then
                            result = EvaluatePivotCalculatedField(report, row, column, dependency, evaluated)
                            evaluated.Add(field, result)
                        End If
                        Return result
                    End If
                    Dim value As PivotAggregate = Nothing
                    report.RawTotals.TryGetValue((row, column, field), value)
                    Return If(value?.Value(ExcelPivotAggregation.Sum), 0.0)
                End Function
            Try
                Return report.Calculation.EvaluateExpression(calculated.Expression, report.Target)
            Finally
                calculated.ReadValue = Nothing
            End Try
        End Function

        Private NotInheritable Class PivotCalculatedField
            Friend Formula As String
            Friend Expression As FormulaExpression
            Friend ReadValue As Func(Of Integer, Object)
            Friend ReadOnly Dependencies As New HashSet(Of Integer)
        End Class

    End Class

End Namespace