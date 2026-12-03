Namespace ExcelOps

    ''' <summary>Defines an AutoFilter criterion based on displayed cell appearance.</summary>
    Public NotInheritable Class ExcelVisualFilter

        Private Sub New(columnIndex As Integer, criterion As ExcelSortCriterion, color As ExcelStyleColor, iconSet As String, iconIndex As Integer?)
            If columnIndex < 0 Then Throw New ArgumentOutOfRangeException(NameOf(columnIndex))
            Me.ColumnIndex = columnIndex
            Me.Criterion = criterion
            Me.Color = color
            Me.IconSet = iconSet
            Me.IconIndex = iconIndex
        End Sub

        ''' <summary>Creates a filter for a displayed fill color or for cells without a fill.</summary>
        ''' <param name="columnIndex">Zero-based field position relative to the filter range.</param>
        ''' <param name="color">Required displayed fill color, or null to match cells with no fill.</param>
        ''' <returns>The fill color criterion.</returns>
        Public Shared Function CellColor(columnIndex As Integer, color As ExcelStyleColor) As ExcelVisualFilter
            If color Is ExcelStyleColor.Automatic Then Throw New ArgumentException("Expected a visible fill color or null.", NameOf(color))
            Return New ExcelVisualFilter(columnIndex, ExcelSortCriterion.CellColor, color, Nothing, Nothing)
        End Function

        ''' <summary>Creates a filter for a displayed font color or for automatic font color.</summary>
        ''' <param name="columnIndex">Zero-based field position relative to the filter range.</param>
        ''' <param name="color">Required font color. Use <see cref="ExcelStyleColor.Automatic"/> for automatic font color.</param>
        ''' <returns>The font color criterion.</returns>
        Public Shared Function FontColor(columnIndex As Integer, color As ExcelStyleColor) As ExcelVisualFilter
            If color Is Nothing Then Throw New ArgumentNullException(NameOf(color))
            Return New ExcelVisualFilter(columnIndex, ExcelSortCriterion.FontColor, color, Nothing, Nothing)
        End Function

        ''' <summary>Creates a filter for a displayed conditional-format icon.</summary>
        ''' <param name="columnIndex">Zero-based field position relative to the filter range.</param>
        ''' <param name="iconSet">Name of a classic Excel icon set.</param>
        ''' <param name="iconIndex">Zero-based icon position within the set.</param>
        ''' <returns>The icon criterion.</returns>
        Public Shared Function Icon(columnIndex As Integer, iconSet As String, iconIndex As Integer) As ExcelVisualFilter
            If String.IsNullOrWhiteSpace(iconSet) Then Throw New ArgumentException("Expected an icon set name.", NameOf(iconSet))
            If iconIndex < 0 Then Throw New ArgumentOutOfRangeException(NameOf(iconIndex))
            Return New ExcelVisualFilter(columnIndex, ExcelSortCriterion.Icon, Nothing, iconSet, iconIndex)
        End Function

        ''' <summary>Creates a filter for cells with no displayed conditional-format icon.</summary>
        ''' <param name="columnIndex">Zero-based field position relative to the filter range.</param>
        ''' <returns>The no-icon criterion.</returns>
        Public Shared Function NoIcon(columnIndex As Integer) As ExcelVisualFilter
            Return New ExcelVisualFilter(columnIndex, ExcelSortCriterion.Icon, Nothing, Nothing, Nothing)
        End Function

        ''' <summary>Gets the zero-based field position relative to the filter range.</summary>
        Public ReadOnly Property ColumnIndex As Integer

        ''' <summary>Gets the visible property matched by the filter.</summary>
        Public ReadOnly Property Criterion As ExcelSortCriterion

        ''' <summary>Gets the filter color, or null for a filter without a specified color.</summary>
        Public ReadOnly Property Color As ExcelStyleColor

        ''' <summary>Gets the classic icon set name when a particular icon is required.</summary>
        Public ReadOnly Property IconSet As String

        ''' <summary>Gets the zero-based position when a particular icon is required.</summary>
        Public ReadOnly Property IconIndex As Integer?

    End Class

End Namespace
