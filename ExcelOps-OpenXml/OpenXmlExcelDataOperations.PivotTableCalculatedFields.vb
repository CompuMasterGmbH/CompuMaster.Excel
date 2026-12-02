Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Function PreparePivotCalculatedFields(layout As ExcelPivotTableLayout, headerCount As Integer, dates As PivotDateGroups,
                                                       ByRef fields As String()) As Dictionary(Of Integer, PivotCalculatedField)
            Dim definitions = If(layout.CalculatedFields, Array.Empty(Of ExcelPivotCalculatedField)())
            Dim result As New Dictionary(Of Integer, PivotCalculatedField)
            If definitions.Count = 0 Then Return result
            Dim names As New HashSet(Of String)(fields, StringComparer.OrdinalIgnoreCase)
            Dim sourceFields = fields.Take(headerCount).ToArray()
            For index = 0 To definitions.Count - 1
                Dim definition = definitions(index)
                If definition Is Nothing OrElse String.IsNullOrWhiteSpace(definition.Formula) Then
                    Throw New ArgumentException("Expected a calculated PivotTable field and a formula.", NameOf(layout))
                End If
                ValidatePivotCaption(definition.Name, NameOf(definition.Name))
                If Not names.Add(definition.Name) Then Throw New ArgumentException("A calculated field name must be unique.", NameOf(layout))
                Dim calculated As New PivotCalculatedField With {.Formula = OptionalStoredRuleFormula(definition.Formula)}
                calculated.Expression = FormulaParser.ParsePivotCalculatedField(calculated.Formula,
                    Function(token)
                        Dim field = PivotFieldIndex(sourceFields, token)
                        If dates.Sources.ContainsKey(field) Then Throw UnsupportedOperation("Using a grouped date in a calculated PivotTable field")
                        calculated.Dependencies.Add(field)
                        Return Function(evaluator, cell) calculated.ReadValue(field)
                    End Function)
                result.Add(fields.Length + index, calculated)
            Next
            fields = fields.Concat(definitions.Select(Function(definition) definition.Name)).ToArray()
            Return result
        End Function

        Private Shared Function PivotMeasureValue(report As PivotReport, row As PivotBand, column As PivotBand,
                                                   measure As PivotMeasure, aggregate As PivotAggregate) As Object
            Dim calculated As PivotCalculatedField = Nothing
            If Not report.CalculatedFields.TryGetValue(measure.Field, calculated) Then Return If(aggregate?.Value(measure.Aggregation), 0.0)
            calculated.ReadValue =
                Function(field)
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