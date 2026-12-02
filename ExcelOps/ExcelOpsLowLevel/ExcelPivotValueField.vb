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

    ''' <summary>Limits a PivotTable field to the highest or lowest groups for a value field.</summary>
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

        ''' <summary>Gets the field whose groups are ranked.</summary>
        Public ReadOnly Property Field As String
        ''' <summary>Gets the caption of the value field used for ranking.</summary>
        Public ReadOnly Property ValueCaption As String
        ''' <summary>Gets the requested number of groups before ties.</summary>
        Public ReadOnly Property Count As Integer
        ''' <summary>Gets whether the lowest groups are kept.</summary>
        Public ReadOnly Property TakeLowest As Boolean
    End Class

End Namespace