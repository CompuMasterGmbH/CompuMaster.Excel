Namespace ExcelOps

    ''' <summary>Specifies the calculation used in an Excel table totals cell.</summary>
    Public Enum ExcelTableTotalFunction
        ''' <summary>Leaves the totals cell blank or displays a label.</summary>
        None
        ''' <summary>Adds visible numeric values.</summary>
        Sum
        ''' <summary>Returns the smallest visible numeric value.</summary>
        Minimum
        ''' <summary>Returns the largest visible numeric value.</summary>
        Maximum
        ''' <summary>Returns the arithmetic mean of visible numeric values.</summary>
        Average
        ''' <summary>Counts visible nonempty values.</summary>
        Count
        ''' <summary>Counts visible numeric values.</summary>
        CountNumbers
        ''' <summary>Returns the sample standard deviation of visible numeric values.</summary>
        StandardDeviation
        ''' <summary>Returns the sample variance of visible numeric values.</summary>
        Variance
        ''' <summary>Uses the supplied Excel formula.</summary>
        Custom
    End Enum

    ''' <summary>Describes one column's totals cell.</summary>
    Public NotInheritable Class ExcelTableTotal

        ''' <summary>Creates a built-in totals calculation.</summary>
        ''' <param name="columnIndex">Zero-based field position relative to the table.</param>
        ''' <param name="calculation">Built-in calculation to apply to visible data.</param>
        Public Sub New(columnIndex As Integer, calculation As ExcelTableTotalFunction)
            Me.New(columnIndex, calculation, Nothing, Nothing)
            If calculation = ExcelTableTotalFunction.Custom Then Throw New ArgumentException("Use ForFormula to supply a custom total.", NameOf(calculation))
        End Sub

        Private Sub New(columnIndex As Integer, calculation As ExcelTableTotalFunction, label As String, formula As String)
            If columnIndex < 0 Then Throw New ArgumentOutOfRangeException(NameOf(columnIndex))
            If Not [Enum].IsDefined(GetType(ExcelTableTotalFunction), calculation) Then Throw New ArgumentOutOfRangeException(NameOf(calculation))
            Me.ColumnIndex = columnIndex
            Me.Calculation = calculation
            Me.Label = label
            Me.Formula = formula
        End Sub

        ''' <summary>Creates a text label for a totals cell.</summary>
        ''' <param name="columnIndex">Zero-based field position relative to the table.</param>
        ''' <param name="label">Text to display.</param>
        ''' <returns>A totals label specification.</returns>
        Public Shared Function ForLabel(columnIndex As Integer, label As String) As ExcelTableTotal
            If String.IsNullOrEmpty(label) Then Throw New ArgumentException("A totals label must contain text.", NameOf(label))
            Return New ExcelTableTotal(columnIndex, ExcelTableTotalFunction.None, label, Nothing)
        End Function

        ''' <summary>Creates a custom calculation for a totals cell.</summary>
        ''' <param name="columnIndex">Zero-based field position relative to the table.</param>
        ''' <param name="formula">Excel formula, with or without the initial equals sign.</param>
        ''' <returns>A custom totals formula specification.</returns>
        Public Shared Function ForFormula(columnIndex As Integer, formula As String) As ExcelTableTotal
            If formula IsNot Nothing Then formula = formula.Trim()
            If Not String.IsNullOrEmpty(formula) AndAlso formula(0) = "="c Then formula = formula.Substring(1).TrimStart()
            If String.IsNullOrWhiteSpace(formula) Then Throw New ArgumentException("A custom total must contain a formula.", NameOf(formula))
            Return New ExcelTableTotal(columnIndex, ExcelTableTotalFunction.Custom, Nothing, formula)
        End Function

        ''' <summary>Gets the zero-based field position relative to the table.</summary>
        Public ReadOnly Property ColumnIndex As Integer

        ''' <summary>Gets the totals calculation.</summary>
        Public ReadOnly Property Calculation As ExcelTableTotalFunction

        ''' <summary>Gets the displayed label, when present.</summary>
        Public ReadOnly Property Label As String

        ''' <summary>Gets the custom formula, when present.</summary>
        Public ReadOnly Property Formula As String

    End Class

End Namespace
