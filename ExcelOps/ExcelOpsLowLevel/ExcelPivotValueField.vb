Namespace ExcelOps

    ''' <summary>Defines one summarized value and how it is displayed in a PivotTable.</summary>
    Public NotInheritable Class ExcelPivotValueField
        ''' <summary>Creates a summary for a source field.</summary>
        ''' <param name="field">Source column header.</param>
        ''' <param name="aggregation">Aggregation applied to the source records.</param>
        ''' <param name="caption">Display caption. Null uses a caption generated from the aggregation and header.</param>
        Public Sub New(field As String, Optional aggregation As ExcelPivotAggregation = ExcelPivotAggregation.Sum,
                       Optional caption As String = Nothing)
            Me.Field = field
            Me.Aggregation = aggregation
            Me.Caption = caption
        End Sub

        ''' <summary>Gets the source column header.</summary>
        Public ReadOnly Property Field As String
        ''' <summary>Gets or sets the aggregation.</summary>
        Public Property Aggregation As ExcelPivotAggregation
        ''' <summary>Gets or sets the optional display caption.</summary>
        Public Property Caption As String
        ''' <summary>Gets or sets the calculation applied to the aggregated value.</summary>
        Public Property Display As ExcelPivotValueDisplay
        ''' <summary>Gets or sets the row or column field used for a running total or a comparison with the previous item.</summary>
        Public Property BaseField As String
    End Class

    ''' <summary>Specifies the calculation applied to an aggregated report value.</summary>
    Public Enum ExcelPivotValueDisplay
        ''' <summary>Displays the aggregate directly.</summary>
        Normal
        ''' <summary>Displays the aggregate as a fraction of the report grand total.</summary>
        PercentOfGrandTotal
        ''' <summary>Displays the aggregate as a fraction of its row total.</summary>
        PercentOfRowTotal
        ''' <summary>Displays the aggregate as a fraction of its column total.</summary>
        PercentOfColumnTotal
        ''' <summary>Accumulates values in the order of the base field.</summary>
        RunningTotal
        ''' <summary>Subtracts the value of the previous item in the base field.</summary>
        DifferenceFromPrevious
    End Enum

    ''' <summary>Defines a selection for a source field in the PivotTable report filters.</summary>
    Public NotInheritable Class ExcelPivotReportFilter
        ''' <summary>Creates a report filter with the specified source values selected.</summary>
        ''' <param name="field">Source column header.</param>
        ''' <param name="selectedValues">Selected cell values. An empty sequence includes all values. A null element selects blank values.</param>
        Public Sub New(field As String, selectedValues As IEnumerable(Of Object))
            If selectedValues Is Nothing Then Throw New ArgumentNullException(NameOf(selectedValues))
            Me.Field = field
            Me.SelectedValues = Array.AsReadOnly(selectedValues.ToArray())
        End Sub

        ''' <summary>Gets the source field for the filter.</summary>
        Public ReadOnly Property Field As String
        ''' <summary>Gets the selected source values.</summary>
        Public ReadOnly Property SelectedValues As IReadOnlyList(Of Object)
    End Class

    ''' <summary>Specifies the cumulative target used to rank PivotTable groups.</summary>
    Public Enum ExcelPivotRanking
        ''' <summary>Uses a percentage of the total of the group values.</summary>
        Percent
        ''' <summary>Uses an absolute sum of group values.</summary>
        Sum
    End Enum

    ''' <summary>Filters the groups of a PivotTable field by an aggregated value.</summary>
    Public NotInheritable Class ExcelPivotValueFilter
        ''' <summary>Creates a group-count filter.</summary>
        ''' <param name="field">Row or column field whose groups are ranked.</param>
        ''' <param name="valueCaption">Caption of the value field used for ranking.</param>
        ''' <param name="count">Number of groups included before ties.</param>
        ''' <param name="takeLowest">True to keep the lowest groups.</param>
        Public Sub New(field As String, valueCaption As String, count As Integer, Optional takeLowest As Boolean = False)
            If count < 1 Then Throw New ArgumentOutOfRangeException(NameOf(count))
            Me.Field = field
            Me.ValueCaption = valueCaption
            Me.Count = count
            Me.TakeLowest = takeLowest
        End Sub

        ''' <summary>Creates a filter that ranks groups until their cumulative value reaches a target.</summary>
        ''' <param name="field">Row or column field whose groups are ranked.</param>
        ''' <param name="valueCaption">Caption of the value field used for ranking.</param>
        ''' <param name="ranking">Whether the target is a percentage or a sum.</param>
        ''' <param name="value">A percentage from 0 to 100 or a finite nonnegative sum.</param>
        ''' <param name="takeLowest">True to start with the lowest group value.</param>
        Public Sub New(field As String, valueCaption As String, ranking As ExcelPivotRanking, value As Double,
                       Optional takeLowest As Boolean = False)
            If Not [Enum].IsDefined(GetType(ExcelPivotRanking), ranking) Then Throw New ArgumentOutOfRangeException(NameOf(ranking))
            If Double.IsNaN(value) OrElse Double.IsInfinity(value) OrElse value < 0 OrElse
                (ranking = ExcelPivotRanking.Percent AndAlso value > 100) Then Throw New ArgumentOutOfRangeException(NameOf(value))
            Me.Field = field
            Me.ValueCaption = valueCaption
            Me.Ranking = ranking
            Me.Value = value
            Me.TakeLowest = takeLowest
        End Sub

        ''' <summary>Creates a numeric comparison filter for a value field.</summary>
        ''' <param name="field">Row or column field whose groups are filtered.</param>
        ''' <param name="valueCaption">Caption of the value field used for comparison.</param>
        ''' <param name="comparison">Comparison applied to each group's aggregate.</param>
        ''' <param name="value">Finite comparison value or lower interval boundary.</param>
        ''' <param name="upperValue">Upper boundary for an interval comparison.</param>
        Public Sub New(field As String, valueCaption As String, comparison As ExcelRuleOperator, value As Double,
                       Optional upperValue As Double? = Nothing)
            If Not [Enum].IsDefined(GetType(ExcelRuleOperator), comparison) Then Throw New ArgumentOutOfRangeException(NameOf(comparison))
            If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then Throw New ArgumentOutOfRangeException(NameOf(value))
            Dim interval = comparison = ExcelRuleOperator.Between OrElse comparison = ExcelRuleOperator.NotBetween
            If interval <> upperValue.HasValue OrElse (upperValue.HasValue AndAlso
                (Double.IsNaN(upperValue.Value) OrElse Double.IsInfinity(upperValue.Value) OrElse upperValue.Value < value)) Then
                Throw New ArgumentException("Supply an ordered finite upper boundary only for an interval comparison.", NameOf(upperValue))
            End If
            Me.Field = field
            Me.ValueCaption = valueCaption
            Me.Comparison = comparison
            Me.Value = value
            Me.UpperValue = upperValue
        End Sub

        ''' <summary>Gets the field whose groups are filtered.</summary>
        Public ReadOnly Property Field As String
        ''' <summary>Gets the caption of the value field used for filtering.</summary>
        Public ReadOnly Property ValueCaption As String
        ''' <summary>Gets the requested number of groups before ties.</summary>
        Public ReadOnly Property Count As Integer
        ''' <summary>Gets whether the lowest groups are kept.</summary>
        Public ReadOnly Property TakeLowest As Boolean
        ''' <summary>Gets the comparison operator, or null for ranking filters.</summary>
        Public ReadOnly Property Comparison As ExcelRuleOperator?
        ''' <summary>Gets the cumulative ranking mode, or null for count and comparison filters.</summary>
        Public ReadOnly Property Ranking As ExcelPivotRanking?
        ''' <summary>Gets the comparison value, lower interval boundary or cumulative ranking target.</summary>
        Public ReadOnly Property Value As Double
        ''' <summary>Gets the upper boundary for an interval comparison.</summary>
        Public ReadOnly Property UpperValue As Double?
    End Class

End Namespace