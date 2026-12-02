Namespace ExcelOps

    ''' <summary>Defines a numeric top or bottom AutoFilter criterion.</summary>
    Public NotInheritable Class ExcelTopFilter

        ''' <summary>Creates a numeric top or bottom AutoFilter criterion.</summary>
        ''' <param name="columnIndex">Zero-based field position relative to the filter range.</param>
        ''' <param name="limit">Positive item count or a whole percentage from 1 to 100.</param>
        ''' <param name="bottom">True to select the lowest values.</param>
        ''' <param name="percent">True to interpret the limit as a percentage of numeric entries.</param>
        Public Sub New(columnIndex As Integer, limit As Integer, Optional bottom As Boolean = False, Optional percent As Boolean = False)
            If columnIndex < 0 Then Throw New ArgumentOutOfRangeException(NameOf(columnIndex))
            If limit < 1 OrElse (percent AndAlso limit > 100) Then Throw New ArgumentOutOfRangeException(NameOf(limit))
            Me.ColumnIndex = columnIndex
            Me.Limit = limit
            Me.Bottom = bottom
            Me.Percent = percent
        End Sub

        ''' <summary>Gets the zero-based field position relative to the filter range.</summary>
        Public ReadOnly Property ColumnIndex As Integer

        ''' <summary>Gets the requested item count or percentage.</summary>
        Public ReadOnly Property Limit As Integer

        ''' <summary>Gets whether the filter selects the lowest values.</summary>
        Public ReadOnly Property Bottom As Boolean

        ''' <summary>Gets whether the limit is a percentage of numeric entries.</summary>
        Public ReadOnly Property Percent As Boolean

    End Class

End Namespace
