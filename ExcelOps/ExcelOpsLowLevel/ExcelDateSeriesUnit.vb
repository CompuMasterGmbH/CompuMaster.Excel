Namespace ExcelOps

    ''' <summary>Specifies the unit of a worksheet calendar series.</summary>
    Public Enum ExcelDateSeriesUnit
        ''' <summary>Advances by calendar days.</summary>
        Day
        ''' <summary>Advances by weekdays, skipping Saturday and Sunday.</summary>
        Weekday
        ''' <summary>Advances by months from the start date.</summary>
        Month
        ''' <summary>Advances by years from the start date.</summary>
        Year
    End Enum

End Namespace
