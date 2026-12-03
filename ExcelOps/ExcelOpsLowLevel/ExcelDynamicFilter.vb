Namespace ExcelOps

    ''' <summary>Identifies a dynamic worksheet or table AutoFilter criterion.</summary>
    Public Enum ExcelDynamicFilterKind
        ''' <summary>Matches numbers strictly above the column average.</summary>
        AboveAverage
        ''' <summary>Matches numbers strictly below the column average.</summary>
        BelowAverage
        ''' <summary>Matches dates on the reference day.</summary>
        Today
        ''' <summary>Matches dates on the preceding day.</summary>
        Yesterday
        ''' <summary>Matches dates on the following day.</summary>
        Tomorrow
        ''' <summary>Matches dates in the current week, starting Sunday.</summary>
        ThisWeek
        ''' <summary>Matches dates in the previous week, starting Sunday.</summary>
        LastWeek
        ''' <summary>Matches dates in the next week, starting Sunday.</summary>
        NextWeek
        ''' <summary>Matches dates in the current calendar month.</summary>
        ThisMonth
        ''' <summary>Matches dates in the previous calendar month.</summary>
        LastMonth
        ''' <summary>Matches dates in the next calendar month.</summary>
        NextMonth
        ''' <summary>Matches dates in the current calendar quarter.</summary>
        ThisQuarter
        ''' <summary>Matches dates in the previous calendar quarter.</summary>
        LastQuarter
        ''' <summary>Matches dates in the next calendar quarter.</summary>
        NextQuarter
        ''' <summary>Matches dates in the current calendar year.</summary>
        ThisYear
        ''' <summary>Matches dates in the previous calendar year.</summary>
        LastYear
        ''' <summary>Matches dates in the next calendar year.</summary>
        NextYear
        ''' <summary>Matches dates from January 1 through the reference day.</summary>
        YearToDate
        ''' <summary>Matches dates in January through March in any year.</summary>
        Quarter1
        ''' <summary>Matches dates in April through June in any year.</summary>
        Quarter2
        ''' <summary>Matches dates in July through September in any year.</summary>
        Quarter3
        ''' <summary>Matches dates in October through December in any year.</summary>
        Quarter4
        ''' <summary>Matches January dates in any year.</summary>
        January
        ''' <summary>Matches February dates in any year.</summary>
        February
        ''' <summary>Matches March dates in any year.</summary>
        March
        ''' <summary>Matches April dates in any year.</summary>
        April
        ''' <summary>Matches May dates in any year.</summary>
        May
        ''' <summary>Matches June dates in any year.</summary>
        June
        ''' <summary>Matches July dates in any year.</summary>
        July
        ''' <summary>Matches August dates in any year.</summary>
        August
        ''' <summary>Matches September dates in any year.</summary>
        September
        ''' <summary>Matches October dates in any year.</summary>
        October
        ''' <summary>Matches November dates in any year.</summary>
        November
        ''' <summary>Matches December dates in any year.</summary>
        December
    End Enum

    ''' <summary>Defines a date period or numeric average filter for one field.</summary>
    Public NotInheritable Class ExcelDynamicFilter

        ''' <summary>Creates a dynamic AutoFilter criterion.</summary>
        ''' <param name="columnIndex">Zero-based field position relative to the filter range.</param>
        ''' <param name="kind">Date period or comparison with the average.</param>
        Public Sub New(columnIndex As Integer, kind As ExcelDynamicFilterKind)
            If columnIndex < 0 Then Throw New ArgumentOutOfRangeException(NameOf(columnIndex))
            If Not [Enum].IsDefined(GetType(ExcelDynamicFilterKind), kind) Then Throw New ArgumentOutOfRangeException(NameOf(kind))
            Me.ColumnIndex = columnIndex
            Me.Kind = kind
        End Sub

        ''' <summary>Gets the zero-based field position relative to the filter range.</summary>
        Public ReadOnly Property ColumnIndex As Integer

        ''' <summary>Gets the date period or average comparison.</summary>
        Public ReadOnly Property Kind As ExcelDynamicFilterKind

    End Class

End Namespace
