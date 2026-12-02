Namespace ExcelOps

    ''' <summary>Defines an arithmetic field calculated from the source totals of a PivotTable group.</summary>
    Public NotInheritable Class ExcelPivotCalculatedField
        ''' <summary>Creates a classic calculated field.</summary>
        ''' <param name="name">Name used by the report's value fields.</param>
        ''' <param name="formula">Arithmetic expression using worksheet headers. Quote headers containing whitespace with apostrophes.</param>
        Public Sub New(name As String, formula As String)
            Me.Name = name
            Me.Formula = formula
        End Sub

        ''' <summary>Gets the name of the calculated field.</summary>
        Public ReadOnly Property Name As String
        ''' <summary>Gets the classic PivotTable formula for the field.</summary>
        Public ReadOnly Property Formula As String
    End Class

End Namespace