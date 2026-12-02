Namespace ExcelOps

    ''' <summary>Defines the worksheet fields and appearance of a classic PivotTable.</summary>
    Public NotInheritable Class ExcelPivotTableLayout

        ''' <summary>Creates a layout with one row field and one value field.</summary>
        ''' <param name="rowField">Header of the source field grouped into rows.</param>
        ''' <param name="valueField">Header of the source field to summarize.</param>
        Public Sub New(rowField As String, valueField As String)
            Me.RowField = rowField
            Me.ValueField = valueField
        End Sub

        ''' <summary>Gets the source field grouped into rows.</summary>
        Public ReadOnly Property RowField As String
        ''' <summary>Gets the source field to summarize.</summary>
        Public ReadOnly Property ValueField As String
        ''' <summary>Gets or sets the optional source field grouped into columns.</summary>
        Public Property ColumnField As String
        ''' <summary>Gets or sets how values are summarized.</summary>
        Public Property Aggregation As ExcelPivotAggregation
        ''' <summary>Gets or sets the value caption. Null uses an aggregation label followed by the field name.</summary>
        Public Property ValueCaption As String
        ''' <summary>Gets or sets the row header caption.</summary>
        Public Property RowCaption As String = "Row Labels"
        ''' <summary>Gets or sets the header caption for an optional column field.</summary>
        Public Property ColumnCaption As String = "Column Labels"
        ''' <summary>Gets or sets the grand total caption.</summary>
        Public Property TotalCaption As String = "Grand Total"
        ''' <summary>Gets or sets the name of the stored Excel PivotTable style.</summary>
        Public Property StyleName As String = "PivotStyleLight16"

    End Class

    ''' <summary>Specifies the aggregation of a worksheet PivotTable value field.</summary>
    Public Enum ExcelPivotAggregation
        ''' <summary>Summarizes numeric values by their sum.</summary>
        Sum
        ''' <summary>Counts nonempty values.</summary>
        Count
        ''' <summary>Counts numeric values.</summary>
        CountNumbers
        ''' <summary>Summarizes numeric values by their arithmetic mean.</summary>
        Average
        ''' <summary>Finds the lowest numeric value.</summary>
        Minimum
        ''' <summary>Finds the highest numeric value.</summary>
        Maximum
    End Enum

    ''' <summary>Describes a stored PivotTable and its cache source.</summary>
    Public NotInheritable Class ExcelPivotTableInfo

        Friend Sub New(name As String, sheetName As String, address As String, sourceKind As String, sourceSheet As String,
                       sourceAddress As String, sourceName As String, fields As String(), refreshOnOpen As Boolean)
            Me.Name = name
            Me.SheetName = sheetName
            Me.Address = address
            Me.SourceKind = sourceKind
            Me.SourceSheet = sourceSheet
            Me.SourceAddress = sourceAddress
            Me.SourceName = sourceName
            Me.Fields = Array.AsReadOnly(fields)
            Me.RefreshOnOpen = refreshOnOpen
        End Sub

        ''' <summary>Gets the PivotTable name.</summary>
        Public ReadOnly Property Name As String
        ''' <summary>Gets the worksheet containing the report.</summary>
        Public ReadOnly Property SheetName As String
        ''' <summary>Gets the report's local A1 range.</summary>
        Public ReadOnly Property Address As String
        ''' <summary>Gets the SpreadsheetML cache source type.</summary>
        Public ReadOnly Property SourceKind As String
        ''' <summary>Gets the source worksheet name when stored by the workbook.</summary>
        Public ReadOnly Property SourceSheet As String
        ''' <summary>Gets the local A1 address for a range source.</summary>
        Public ReadOnly Property SourceAddress As String
        ''' <summary>Gets the stored table name or named range for a named source.</summary>
        Public ReadOnly Property SourceName As String
        ''' <summary>Gets the cached field captions in source order.</summary>
        Public ReadOnly Property Fields As IReadOnlyList(Of String)
        ''' <summary>Gets whether Excel is asked to refresh the cache on open.</summary>
        Public ReadOnly Property RefreshOnOpen As Boolean

    End Class

End Namespace