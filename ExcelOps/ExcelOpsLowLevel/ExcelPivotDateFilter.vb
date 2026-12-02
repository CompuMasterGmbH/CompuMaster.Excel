Namespace ExcelOps

    ''' <summary>Defines an inclusive date interval for a worksheet PivotTable.</summary>
    Public NotInheritable Class ExcelPivotDateFilter
        ''' <summary>Creates a filter that includes both end dates.</summary>
        ''' <param name="field">Header of the source date field.</param>
        ''' <param name="startDate">First included calendar day.</param>
        ''' <param name="endDate">Last included calendar day.</param>
        Public Sub New(field As String, startDate As DateTime, endDate As DateTime)
            If endDate.Date < startDate.Date Then Throw New ArgumentException("Expected an ascending date interval.", NameOf(endDate))
            Me.Field = field
            Me.StartDate = startDate.Date
            Me.EndDate = endDate.Date
        End Sub

        ''' <summary>Gets the source date field.</summary>
        Public ReadOnly Property Field As String
        ''' <summary>Gets the first included calendar day.</summary>
        Public ReadOnly Property StartDate As DateTime
        ''' <summary>Gets the last included calendar day.</summary>
        Public ReadOnly Property EndDate As DateTime
    End Class

End Namespace