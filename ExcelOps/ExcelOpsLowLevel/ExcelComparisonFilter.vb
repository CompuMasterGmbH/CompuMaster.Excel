Namespace ExcelOps

    ''' <summary>Describes one or two custom AutoFilter comparisons in a worksheet or table column.</summary>
    Public NotInheritable Class ExcelComparisonFilter
        ''' <summary>Creates a filter with one or two comparisons.</summary>
        ''' <param name="columnIndex">Zero-based field within the filter range.</param>
        ''' <param name="comparison">Comparison operator.</param>
        ''' <param name="value">Operand as text, a finite number, or a date and time.</param>
        ''' <param name="secondComparison">Second comparison, or null for a single condition.</param>
        ''' <param name="secondValue">Operand for the second comparison.</param>
        ''' <param name="requireBoth">Whether a row must satisfy both comparisons when a second condition is specified.</param>
        Public Sub New(columnIndex As Integer, comparison As ExcelRuleOperator, value As Object,
                       Optional secondComparison As ExcelRuleOperator? = Nothing, Optional secondValue As Object = Nothing,
                       Optional requireBoth As Boolean = True)
            If value Is Nothing Then Throw New ArgumentNullException(NameOf(value))
            If secondComparison.HasValue <> (secondValue IsNot Nothing) Then Throw New ArgumentException("Expected both a second operator and operand, or neither.")
            Me.ColumnIndex = columnIndex
            Me.Comparison = comparison
            Me.Value = value
            Me.SecondComparison = secondComparison
            Me.SecondValue = secondValue
            Me.RequireBoth = requireBoth
        End Sub

        ''' <summary>Gets the zero-based column index relative to the filter range.</summary>
        Public ReadOnly Property ColumnIndex As Integer
        ''' <summary>Gets the first comparison operator.</summary>
        Public ReadOnly Property Comparison As ExcelRuleOperator
        ''' <summary>Gets the first operand.</summary>
        Public ReadOnly Property Value As Object
        ''' <summary>Gets the optional second comparison operator.</summary>
        Public ReadOnly Property SecondComparison As ExcelRuleOperator?
        ''' <summary>Gets the optional second operand.</summary>
        Public ReadOnly Property SecondValue As Object
        ''' <summary>Gets whether both comparisons must match.</summary>
        Public ReadOnly Property RequireBoth As Boolean
    End Class

End Namespace
