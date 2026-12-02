Namespace ExcelOps

    ''' <summary>Defines an arithmetic item on a classic PivotTable axis.</summary>
    Public NotInheritable Class ExcelPivotCalculatedItem

        ''' <summary>Creates a calculated PivotTable item.</summary>
        ''' <param name="field">Source field containing the referenced items.</param>
        ''' <param name="item">Caption of the new item.</param>
        ''' <param name="formula">Arithmetic formula with references such as Company[West].</param>
        Public Sub New(field As String, item As String, formula As String)
            Me.Field = field
            Me.Item = item
            Me.Formula = formula
        End Sub

        ''' <summary>Gets the name of the source field on the report axis.</summary>
        Public ReadOnly Property Field As String

        ''' <summary>Gets the caption of the calculated item.</summary>
        Public ReadOnly Property Item As String

        ''' <summary>Gets the formula expressed with field-qualified item names.</summary>
        Public ReadOnly Property Formula As String

    End Class

End Namespace