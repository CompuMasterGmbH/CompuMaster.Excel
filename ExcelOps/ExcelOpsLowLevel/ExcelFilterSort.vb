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

    ''' <summary>Specifies the worksheet property used by a sort key.</summary>
    Public Enum ExcelSortCriterion
        ''' <summary>Sorts by the cell value.</summary>
        Value
        ''' <summary>Groups cells with the selected fill color.</summary>
        CellColor
        ''' <summary>Groups cells with the selected font color.</summary>
        FontColor
        ''' <summary>Groups cells displaying the selected conditional formatting icon.</summary>
        Icon
    End Enum

    ''' <summary>Describes one field in a worksheet sort.</summary>
    Public NotInheritable Class ExcelSortKey
        ''' <summary>Creates a sort key for a column in a rectangular range.</summary>
        ''' <param name="columnIndex">Zero-based column index relative to the range.</param>
        ''' <param name="descending">Whether to put greater values first.</param>
        Public Sub New(columnIndex As Integer, Optional descending As Boolean = False)
            Me.ColumnIndex = columnIndex
            Me.Descending = descending
        End Sub

        ''' <summary>Creates a sort key for a named Excel table column.</summary>
        ''' <param name="columnName">Name of the table column, matched without regard to case.</param>
        ''' <param name="descending">Whether to put greater values first.</param>
        Public Sub New(columnName As String, Optional descending As Boolean = False)
            If String.IsNullOrWhiteSpace(columnName) Then Throw New ArgumentException("Expected a table column name.", NameOf(columnName))
            Me.ColumnIndex = -1
            Me.ColumnName = columnName
            Me.Descending = descending
        End Sub

        ''' <summary>Gets the zero-based field offset, or minus one for a named field.</summary>
        ''' <remarks>When sorting columns left to right, the offset identifies a row in the range.</remarks>
        Public ReadOnly Property ColumnIndex As Integer
        ''' <summary>Gets the table column name, or null for a positional field.</summary>
        Public ReadOnly Property ColumnName As String
        ''' <summary>Gets whether greater values come first.</summary>
        Public ReadOnly Property Descending As Boolean
        ''' <summary>Gets the worksheet property used by this key.</summary>
        Public ReadOnly Property Criterion As ExcelSortCriterion
        ''' <summary>Gets the preferred order for the listed text values, or null for ordinary value ordering.</summary>
        Public ReadOnly Property CustomOrder As IReadOnlyList(Of String)
        ''' <summary>Gets the color selected by a fill or font color key.</summary>
        Public ReadOnly Property SortColor As ExcelStyleColor
        ''' <summary>Gets the Excel icon set name selected by an icon key.</summary>
        Public ReadOnly Property IconSet As String
        ''' <summary>Gets the zero-based icon index selected by an icon key.</summary>
        Public ReadOnly Property IconIndex As Integer

        ''' <summary>Creates a value key with a preferred order for specific text values.</summary>
        ''' <param name="values">Text values in order. Each item must be nonempty and contain no comma.</param>
        ''' <returns>A new key with the same field and direction.</returns>
        Public Function WithCustomOrder(values As IEnumerable(Of String)) As ExcelSortKey
            If values Is Nothing Then Throw New ArgumentNullException(NameOf(values))
            Dim order = values.ToArray()
            If order.Length = 0 OrElse order.Any(Function(value) String.IsNullOrEmpty(value) OrElse value.Contains(","c)) Then
                Throw New ArgumentException("Expected a nonempty list without commas in its entries.", NameOf(values))
            End If
            Xml.XmlConvert.VerifyXmlChars(String.Join(",", order))
            Return New ExcelSortKey(Me, ExcelSortCriterion.Value, Array.AsReadOnly(order), Nothing, Nothing, 0)
        End Function

        ''' <summary>Creates a key that moves the selected cell fill to the front of an ascending sort.</summary>
        ''' <param name="color">Fill color to select.</param>
        ''' <returns>A new key with the same field and direction.</returns>
        Public Function WithCellColor(color As ExcelStyleColor) As ExcelSortKey
            If color Is Nothing Then Throw New ArgumentNullException(NameOf(color))
            Return New ExcelSortKey(Me, ExcelSortCriterion.CellColor, Nothing, color, Nothing, 0)
        End Function

        ''' <summary>Creates a key that moves the selected font color to the front of an ascending sort.</summary>
        ''' <param name="color">Font color to select.</param>
        ''' <returns>A new key with the same field and direction.</returns>
        Public Function WithFontColor(color As ExcelStyleColor) As ExcelSortKey
            If color Is Nothing Then Throw New ArgumentNullException(NameOf(color))
            Return New ExcelSortKey(Me, ExcelSortCriterion.FontColor, Nothing, color, Nothing, 0)
        End Function

        ''' <summary>Creates a key that moves the selected icon to the front of an ascending sort.</summary>
        ''' <param name="iconSet">Excel conditional formatting icon set name.</param>
        ''' <param name="iconIndex">Zero-based index in the icon set.</param>
        ''' <returns>A new key with the same field and direction.</returns>
        Public Function WithIcon(iconSet As String, iconIndex As Integer) As ExcelSortKey
            If String.IsNullOrWhiteSpace(iconSet) Then Throw New ArgumentException("Expected an icon set name.", NameOf(iconSet))
            If iconIndex < 0 Then Throw New ArgumentOutOfRangeException(NameOf(iconIndex))
            Return New ExcelSortKey(Me, ExcelSortCriterion.Icon, Nothing, Nothing, iconSet, iconIndex)
        End Function

        Private Sub New(source As ExcelSortKey, criterion As ExcelSortCriterion, customOrder As IReadOnlyList(Of String),
                        color As ExcelStyleColor, iconSet As String, iconIndex As Integer)
            Me.ColumnIndex = source.ColumnIndex
            Me.ColumnName = source.ColumnName
            Me.Descending = source.Descending
            Me.Criterion = criterion
            Me.CustomOrder = customOrder
            Me.SortColor = color
            Me.IconSet = iconSet
            Me.IconIndex = iconIndex
        End Sub
    End Class

End Namespace
