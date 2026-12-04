Namespace ExcelOps

    ''' <summary>Defines a derived calendar field in a worksheet PivotTable.</summary>
    Public NotInheritable Class ExcelPivotDateGroup
        ''' <summary>Creates a calendar grouping for an existing date column.</summary>
        ''' <param name="sourceField">Header of the source date column.</param>
        ''' <param name="field">Name used to place the grouped field on a report axis.</param>
        ''' <param name="period">The calendar unit used to group dates.</param>
        Public Sub New(sourceField As String, field As String, period As ExcelPivotDatePeriod)
            Me.New(sourceField, field, period, Nothing, Nothing)
        End Sub

        ''' <summary>Creates a calendar grouping with optional fixed date boundaries.</summary>
        ''' <param name="sourceField">Header of the source date column.</param>
        ''' <param name="field">Name used to place the grouped field on a report axis.</param>
        ''' <param name="period">The calendar unit used to group dates.</param>
        ''' <param name="startDate">First included calendar date, or null to derive the lower boundary from the source.</param>
        ''' <param name="endDate">Upper boundary at the start of the supplied date, or null to derive it from the source.</param>
        ''' <remarks>All groupings of one date column must use the same boundaries.</remarks>
        Public Sub New(sourceField As String, field As String, period As ExcelPivotDatePeriod,
                       startDate As DateTime?, endDate As DateTime?)
            Me.New(sourceField, field, period, startDate?.Date, endDate?.Date, 1)
        End Sub

        ''' <summary>Creates a calendar grouping with optional timestamp boundaries and a daily interval.</summary>
        ''' <param name="sourceField">Header of the source date or time column.</param>
        ''' <param name="field">Name used to place the grouped field on a report axis.</param>
        ''' <param name="period">The calendar unit used to group dates and times.</param>
        ''' <param name="startDate">First included timestamp, or null to derive the lower boundary from the source.</param>
        ''' <param name="endDate">Last included timestamp, or null to derive the upper boundary from the source.</param>
        ''' <param name="dayInterval">Number of days per interval. Values above one require day as the sole period for the source field.</param>
        Public Sub New(sourceField As String, field As String, period As ExcelPivotDatePeriod,
                       startDate As DateTime?, endDate As DateTime?, dayInterval As Integer)
            If dayInterval < 1 OrElse (dayInterval <> 1 AndAlso period <> ExcelPivotDatePeriod.Day) Then
                Throw New ArgumentOutOfRangeException(NameOf(dayInterval))
            End If
            If startDate.HasValue AndAlso endDate.HasValue AndAlso startDate.Value > endDate.Value Then
                Throw New ArgumentOutOfRangeException(NameOf(endDate), "The last grouping date must be on or after the first.")
            End If
            Me.SourceField = sourceField
            Me.Field = field
            Me.Period = period
            Me.StartDate = startDate
            Me.EndDate = endDate
            Me.DayInterval = dayInterval
        End Sub

        ''' <summary>Gets the header of the source date column.</summary>
        Public ReadOnly Property SourceField As String
        ''' <summary>Gets the name of the grouped field.</summary>
        Public ReadOnly Property Field As String
        ''' <summary>Gets the calendar unit used for grouping.</summary>
        Public ReadOnly Property Period As ExcelPivotDatePeriod
        ''' <summary>Gets the fixed lower boundary, or null for automatic grouping.</summary>
        Public ReadOnly Property StartDate As DateTime?
        ''' <summary>Gets the fixed upper boundary, or null for automatic grouping.</summary>
        Public ReadOnly Property EndDate As DateTime?
        ''' <summary>Gets the number of days in each interval for a day grouping.</summary>
        Public ReadOnly Property DayInterval As Integer
    End Class

    ''' <summary>Specifies the calendar unit used by a PivotTable date field.</summary>
    Public Enum ExcelPivotDatePeriod
        ''' <summary>Groups matching years.</summary>
        Year
        ''' <summary>Groups matching quarters of a year.</summary>
        Quarter
        ''' <summary>Groups matching calendar months.</summary>
        Month
        ''' <summary>Groups matching calendar days or consecutive intervals of days.</summary>
        Day
        ''' <summary>Groups matching hours of the day.</summary>
        Hour
        ''' <summary>Groups matching minutes of the hour.</summary>
        Minute
        ''' <summary>Groups matching seconds of the minute.</summary>
        Second
    End Enum

End Namespace