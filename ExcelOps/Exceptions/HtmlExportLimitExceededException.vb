Namespace ExcelOps

    ''' <summary>Indicates that an HTML export would exceed a resource limit.</summary>
    Public NotInheritable Class HtmlExportLimitExceededException
        Inherits InvalidOperationException

        Friend Sub New(limitName As String, limit As Long, requested As Long)
            MyBase.New($"The HTML export exceeds {limitName} ({requested} requested, {limit} allowed).")
            Me.LimitName = limitName
            Me.Limit = limit
            Me.Requested = requested
        End Sub

        ''' <summary>Gets the name of the exceeded limit.</summary>
        Public ReadOnly Property LimitName As String

        ''' <summary>Gets the maximum number of units allowed by the limit.</summary>
        Public ReadOnly Property Limit As Long

        ''' <summary>Gets the number of units needed by the failed operation.</summary>
        Public ReadOnly Property Requested As Long

    End Class

End Namespace
