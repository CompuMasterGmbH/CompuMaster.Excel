Namespace ExcelOps

    ''' <summary>Describes a stored PivotTable slicer or timeline cache.</summary>
    Public NotInheritable Class ExcelPivotControlInfo
        Friend Sub New(name As String, sourceField As String, timeline As Boolean, reports As String())
            Me.Name = name
            Me.SourceField = sourceField
            Me.IsTimeline = timeline
            Me.PivotTables = Array.AsReadOnly(reports)
        End Sub

        ''' <summary>Gets the workbook-unique control cache name.</summary>
        Public ReadOnly Property Name As String
        ''' <summary>Gets the source field controlled by the cache.</summary>
        Public ReadOnly Property SourceField As String
        ''' <summary>Gets whether the control is a timeline.</summary>
        Public ReadOnly Property IsTimeline As Boolean
        ''' <summary>Gets the names of the connected PivotTables.</summary>
        Public ReadOnly Property PivotTables As IReadOnlyList(Of String)
    End Class

End Namespace