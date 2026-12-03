Namespace ExcelOps

    ''' <summary>Describes a workbook connection without provider credentials or command text.</summary>
    Public NotInheritable Class ExcelExternalConnectionInfo

        Friend Sub New(id As UInteger, name As String, type As UInteger?, refreshOnLoad As Boolean, refreshIntervalMinutes As UInteger,
                       backgroundRefresh As Boolean, isOlap As Boolean, isPowerQuery As Boolean, connectsToDataModel As Boolean)
            Me.Id = id
            Me.Name = name
            Me.Type = type
            Me.RefreshOnLoad = refreshOnLoad
            Me.RefreshIntervalMinutes = refreshIntervalMinutes
            Me.BackgroundRefresh = backgroundRefresh
            Me.IsOlap = isOlap
            Me.IsPowerQuery = isPowerQuery
            Me.ConnectsToDataModel = connectsToDataModel
        End Sub

        ''' <summary>Gets the workbook connection identifier.</summary>
        Public ReadOnly Property Id As UInteger
        ''' <summary>Gets the stored connection name.</summary>
        Public ReadOnly Property Name As String
        ''' <summary>Gets Excel's connection-type code, when stored.</summary>
        Public ReadOnly Property Type As UInteger?
        ''' <summary>Gets whether Excel is told to refresh on load.</summary>
        Public ReadOnly Property RefreshOnLoad As Boolean
        ''' <summary>Gets the saved refresh interval in minutes, or zero when disabled.</summary>
        Public ReadOnly Property RefreshIntervalMinutes As UInteger
        ''' <summary>Gets whether the workbook requests a background refresh.</summary>
        Public ReadOnly Property BackgroundRefresh As Boolean
        ''' <summary>Gets whether the connection stores an OLAP provider configuration.</summary>
        Public ReadOnly Property IsOlap As Boolean
        ''' <summary>Gets whether the connection names the Power Query mashup provider.</summary>
        Public ReadOnly Property IsPowerQuery As Boolean
        ''' <summary>Gets whether the connection carries Excel's Data Model flag.</summary>
        Public ReadOnly Property ConnectsToDataModel As Boolean

    End Class

    ''' <summary>Describes a saved worksheet query table and its connection binding.</summary>
    Public NotInheritable Class ExcelQueryTableInfo

        Friend Sub New(sheetName As String, name As String, connectionId As UInteger?, tableName As String, refreshOnLoad As Boolean, disableRefresh As Boolean)
            Me.SheetName = sheetName
            Me.Name = name
            Me.ConnectionId = connectionId
            Me.TableName = tableName
            Me.RefreshOnLoad = refreshOnLoad
            Me.DisableRefresh = disableRefresh
        End Sub

        ''' <summary>Gets the worksheet containing the query table.</summary>
        Public ReadOnly Property SheetName As String
        ''' <summary>Gets the saved query-table name.</summary>
        Public ReadOnly Property Name As String
        ''' <summary>Gets the bound workbook connection identifier, when stored.</summary>
        Public ReadOnly Property ConnectionId As UInteger?
        ''' <summary>Gets the Excel table name when the query table belongs to a table definition.</summary>
        Public ReadOnly Property TableName As String
        ''' <summary>Gets whether this query table requests refresh on load.</summary>
        Public ReadOnly Property RefreshOnLoad As Boolean
        ''' <summary>Gets whether refresh is disabled for this query table.</summary>
        Public ReadOnly Property DisableRefresh As Boolean

    End Class

    ''' <summary>Describes external-data records and preserved workbook parts.</summary>
    Public NotInheritable Class ExcelWorkbookExternalDataInfo

        Friend Sub New(connections As IEnumerable(Of ExcelExternalConnectionInfo), queryTables As IEnumerable(Of ExcelQueryTableInfo),
                       hasPowerQuery As Boolean, hasDataModel As Boolean, hasEmbeddedObjects As Boolean)
            Me.Connections = Array.AsReadOnly(connections.ToArray())
            Me.QueryTables = Array.AsReadOnly(queryTables.ToArray())
            Me.HasPowerQuery = hasPowerQuery
            Me.HasDataModel = hasDataModel
            Me.HasEmbeddedObjects = hasEmbeddedObjects
        End Sub

        ''' <summary>Gets the workbook's saved connection metadata.</summary>
        Public ReadOnly Property Connections As IReadOnlyList(Of ExcelExternalConnectionInfo)
        ''' <summary>Gets worksheet query table metadata.</summary>
        Public ReadOnly Property QueryTables As IReadOnlyList(Of ExcelQueryTableInfo)
        ''' <summary>Gets whether the workbook contains Power Query connection or package metadata.</summary>
        Public ReadOnly Property HasPowerQuery As Boolean
        ''' <summary>Gets whether an embedded Excel Data Model part is present.</summary>
        Public ReadOnly Property HasDataModel As Boolean
        ''' <summary>Gets whether a worksheet contains an embedded object, package or OLE placeholder.</summary>
        Public ReadOnly Property HasEmbeddedObjects As Boolean

    End Class

End Namespace
