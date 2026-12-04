Namespace ExcelOps

    ''' <summary>Specifies the precision of a date group selected by an AutoFilter.</summary>
    Public Enum ExcelDateFilterPrecision
        ''' <summary>Matches the entire selected calendar year.</summary>
        Year
        ''' <summary>Matches the selected month of the selected year.</summary>
        Month
        ''' <summary>Matches the selected calendar day.</summary>
        Day
        ''' <summary>Matches the selected hour of the day.</summary>
        Hour
        ''' <summary>Matches the selected minute of the hour.</summary>
        Minute
        ''' <summary>Matches the selected second of the minute.</summary>
        Second
    End Enum

    ''' <summary>Identifies one date or time group to include in a filter.</summary>
    Public NotInheritable Class ExcelDateFilterSelection

        ''' <summary>Creates a date or time group selection.</summary>
        ''' <param name="value">Gregorian date and time. Components below the selected precision are discarded.</param>
        ''' <param name="precision">Smallest date or time component used for matching.</param>
        Public Sub New(value As DateTime, precision As ExcelDateFilterPrecision)
            If value.Year < 1900 Then Throw New ArgumentOutOfRangeException(NameOf(value))
            If Not [Enum].IsDefined(GetType(ExcelDateFilterPrecision), precision) Then Throw New ArgumentOutOfRangeException(NameOf(precision))
            Me.Precision = precision
            Me.Value = New DateTime(value.Year, If(precision >= ExcelDateFilterPrecision.Month, value.Month, 1),
                If(precision >= ExcelDateFilterPrecision.Day, value.Day, 1),
                If(precision >= ExcelDateFilterPrecision.Hour, value.Hour, 0),
                If(precision >= ExcelDateFilterPrecision.Minute, value.Minute, 0),
                If(precision >= ExcelDateFilterPrecision.Second, value.Second, 0))
        End Sub

        ''' <summary>Gets the beginning of the selected group.</summary>
        Public ReadOnly Property Value As DateTime

        ''' <summary>Gets the smallest date or time component used by the group.</summary>
        Public ReadOnly Property Precision As ExcelDateFilterPrecision

    End Class

    ''' <summary>Defines the selected date and time groups for one AutoFilter field.</summary>
    Public NotInheritable Class ExcelDateGroupFilter

        ''' <summary>Creates an AutoFilter criterion for selected date or time groups.</summary>
        ''' <param name="columnIndex">Zero-based field position relative to the filter range.</param>
        ''' <param name="groups">Date or time groups to include. At least one group is required.</param>
        ''' <param name="includeBlanks">Whether empty cells pass the filter.</param>
        Public Sub New(columnIndex As Integer, groups As IEnumerable(Of ExcelDateFilterSelection),
                       Optional includeBlanks As Boolean = False)
            If columnIndex < 0 Then Throw New ArgumentOutOfRangeException(NameOf(columnIndex))
            If groups Is Nothing Then Throw New ArgumentNullException(NameOf(groups))
            Dim selections = groups.ToArray()
            If selections.Length = 0 OrElse selections.Any(Function(item) item Is Nothing) Then
                Throw New ArgumentException("Expected at least one valid date or time group.", NameOf(groups))
            End If
            Me.ColumnIndex = columnIndex
            Me.Groups = Array.AsReadOnly(selections)
            Me.IncludeBlanks = includeBlanks
        End Sub

        ''' <summary>Gets the zero-based field position relative to the filter range.</summary>
        Public ReadOnly Property ColumnIndex As Integer

        ''' <summary>Gets the selected date or time groups.</summary>
        Public ReadOnly Property Groups As IReadOnlyList(Of ExcelDateFilterSelection)

        ''' <summary>Gets whether empty cells pass the filter.</summary>
        Public ReadOnly Property IncludeBlanks As Boolean

    End Class

End Namespace
