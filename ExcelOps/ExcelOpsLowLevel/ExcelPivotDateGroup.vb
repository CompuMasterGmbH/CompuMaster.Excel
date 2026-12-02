Namespace ExcelOps

    ''' <summary>Defines a derived calendar field in a worksheet PivotTable.</summary>
    Public NotInheritable Class ExcelPivotDateGroup
        ''' <summary>Creates a calendar grouping for an existing date column.</summary>
        ''' <param name="sourceField">Header of the source date column.</param>
        ''' <param name="field">Name used to place the grouped field on a report axis.</param>
        ''' <param name="period">The calendar unit used to group dates.</param>
        Public Sub New(sourceField As String, field As String, period As ExcelPivotDatePeriod)
            Me.SourceField = sourceField
            Me.Field = field
            Me.Period = period
        End Sub

        ''' <summary>Gets the header of the source date column.</summary>
        Public ReadOnly Property SourceField As String
        ''' <summary>Gets the name of the grouped field.</summary>
        Public ReadOnly Property Field As String
        ''' <summary>Gets the calendar unit used for grouping.</summary>
        Public ReadOnly Property Period As ExcelPivotDatePeriod
    End Class

    ''' <summary>Specifies the calendar unit used by a PivotTable date field.</summary>
    Public Enum ExcelPivotDatePeriod
        ''' <summary>Groups matching years.</summary>
        Year
        ''' <summary>Groups matching quarters of a year.</summary>
        Quarter
        ''' <summary>Groups matching calendar months.</summary>
        Month
    End Enum

End Namespace