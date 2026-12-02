Namespace ExcelOps

    ''' <summary>Describes a value filter for one zero-based column within a filter range.</summary>
    Public NotInheritable Class ExcelValueFilter
        ''' <summary>Creates a filter that matches values displayed in one column.</summary>
        ''' <param name="columnIndex">Zero-based column index relative to the range.</param>
        ''' <param name="values">Accepted displayed values.</param>
        ''' <param name="includeBlanks">Whether empty cells pass the filter.</param>
        Public Sub New(columnIndex As Integer, values As IEnumerable(Of String), Optional includeBlanks As Boolean = False)
            If values Is Nothing Then Throw New ArgumentNullException(NameOf(values))
            Me.ColumnIndex = columnIndex
            Me.Values = Array.AsReadOnly(values.ToArray())
            Me.IncludeBlanks = includeBlanks
        End Sub

        ''' <summary>Gets the zero-based column index relative to the range.</summary>
        Public ReadOnly Property ColumnIndex As Integer
        ''' <summary>Gets the accepted displayed values.</summary>
        Public ReadOnly Property Values As IReadOnlyList(Of String)
        ''' <summary>Gets whether empty cells pass the filter.</summary>
        Public ReadOnly Property IncludeBlanks As Boolean
    End Class

    ''' <summary>Describes one field in a worksheet sort.</summary>
    Public NotInheritable Class ExcelSortKey
        ''' <summary>Creates a sort key for a column in a rectangular range.</summary>
        ''' <param name="columnIndex">Zero-based column index relative to the range.</param>
        ''' <param name="descending">Whether to put greater values first.</param>
        Public Sub New(columnIndex As Integer, Optional descending As Boolean = False)
            Me.ColumnIndex = columnIndex
            Me.Descending = descending
        End Sub

        ''' <summary>Gets the zero-based column index relative to the range.</summary>
        Public ReadOnly Property ColumnIndex As Integer
        ''' <summary>Gets whether greater values come first.</summary>
        Public ReadOnly Property Descending As Boolean
    End Class

End Namespace
