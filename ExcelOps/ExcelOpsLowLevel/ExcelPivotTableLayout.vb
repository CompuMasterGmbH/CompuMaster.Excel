Namespace ExcelOps

    ''' <summary>Defines a named group of source values in a classic PivotTable.</summary>
    Public NotInheritable Class ExcelPivotItemGroup
        ''' <summary>Creates a group in a derived PivotTable field.</summary>
        ''' <param name="sourceField">Header of the original source column or name of the immediately lower grouped field.</param>
        ''' <param name="field">Name of the derived field to use in a report layout.</param>
        ''' <param name="caption">Label shown for the grouped values.</param>
        ''' <param name="members">The source values or lower-level labels that belong to the group.</param>
        Public Sub New(sourceField As String, field As String, caption As String, members As IEnumerable(Of Object))
            If members Is Nothing Then Throw New ArgumentNullException(NameOf(members))
            Me.SourceField = sourceField
            Me.Field = field
            Me.Caption = caption
            Me.Members = Array.AsReadOnly(members.ToArray())
            If Me.Members.Count = 0 Then Throw New ArgumentException("Expected at least one group member.", NameOf(members))
        End Sub

        ''' <summary>Gets the name of the field whose items are grouped.</summary>
        Public ReadOnly Property SourceField As String
        ''' <summary>Gets the name of the derived field.</summary>
        Public ReadOnly Property Field As String
        ''' <summary>Gets the label assigned to the grouped values.</summary>
        Public ReadOnly Property Caption As String
        ''' <summary>Gets the source values or lower-level labels assigned to the group.</summary>
        Public ReadOnly Property Members As IReadOnlyList(Of Object)
    End Class

    ''' <summary>Defines equally sized numeric groups in a PivotTable source field.</summary>
    Public NotInheritable Class ExcelPivotNumberGroup
        ''' <summary>Creates a numeric grouping rule for a source field.</summary>
        ''' <param name="field">Header of the source field to group in place.</param>
        ''' <param name="interval">Finite positive interval width.</param>
        ''' <param name="startValue">Optional lower boundary. Null uses the smallest source value.</param>
        ''' <param name="endValue">Optional upper boundary. Null uses the largest source value.</param>
        Public Sub New(field As String, interval As Double, Optional startValue As Double? = Nothing, Optional endValue As Double? = Nothing)
            If Double.IsNaN(interval) OrElse Double.IsInfinity(interval) OrElse interval <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(interval))
            If startValue.HasValue AndAlso (Double.IsNaN(startValue.Value) OrElse Double.IsInfinity(startValue.Value)) Then
                Throw New ArgumentOutOfRangeException(NameOf(startValue))
            End If
            If endValue.HasValue AndAlso (Double.IsNaN(endValue.Value) OrElse Double.IsInfinity(endValue.Value) OrElse
                (startValue.HasValue AndAlso endValue.Value < startValue.Value)) Then Throw New ArgumentOutOfRangeException(NameOf(endValue))
            Me.Field = field
            Me.Interval = interval
            Me.StartValue = startValue
            Me.EndValue = endValue
        End Sub

        ''' <summary>Gets the source field to group.</summary>
        Public ReadOnly Property Field As String
        ''' <summary>Gets the grouping interval width.</summary>
        Public ReadOnly Property Interval As Double
        ''' <summary>Gets the fixed starting value, or null for automatic bounds.</summary>
        Public ReadOnly Property StartValue As Double?
        ''' <summary>Gets the fixed ending value, or null for automatic bounds.</summary>
        Public ReadOnly Property EndValue As Double?
    End Class

    ''' <summary>Defines the worksheet fields and appearance of a classic PivotTable.</summary>
    Public NotInheritable Class ExcelPivotTableLayout

        Private _columns As IReadOnlyList(Of String) = Array.Empty(Of String)()

        ''' <summary>Creates a layout with one row field and one value field.</summary>
        ''' <param name="rowField">Header of the source field grouped into rows.</param>
        ''' <param name="valueField">Header of the source field to summarize.</param>
        Public Sub New(rowField As String, valueField As String)
            Me.New({rowField}, {New ExcelPivotValueField(valueField)})
        End Sub

        ''' <summary>Creates a layout with ordered row fields and value fields.</summary>
        ''' <param name="rowFields">Source headers ordered from the outer to the inner row field.</param>
        ''' <param name="valueFields">The values displayed in report order.</param>
        Public Sub New(rowFields As IEnumerable(Of String), valueFields As IEnumerable(Of ExcelPivotValueField))
            If rowFields Is Nothing Then Throw New ArgumentNullException(NameOf(rowFields))
            If valueFields Is Nothing Then Throw New ArgumentNullException(NameOf(valueFields))
            Me.RowFields = Array.AsReadOnly(rowFields.ToArray())
            Me.ValueFields = Array.AsReadOnly(valueFields.ToArray())
            ReportFilters = Array.Empty(Of ExcelPivotReportFilter)()
            AxisFilters = Array.Empty(Of ExcelPivotReportFilter)()
            DescendingFields = Array.Empty(Of String)()
            ValueFilters = Array.Empty(Of ExcelPivotValueFilter)()
            DateGroups = Array.Empty(Of ExcelPivotDateGroup)()
            ItemGroups = Array.Empty(Of ExcelPivotItemGroup)()
            NumberGroups = Array.Empty(Of ExcelPivotNumberGroup)()
            DateFilters = Array.Empty(Of ExcelPivotDateFilter)()
            CalculatedFields = Array.Empty(Of ExcelPivotCalculatedField)()
            CalculatedItems = Array.Empty(Of ExcelPivotCalculatedItem)()
            If Me.RowFields.Count = 0 OrElse Me.ValueFields.Count = 0 OrElse Me.ValueFields.Any(Function(item) item Is Nothing) Then
                Throw New ArgumentException("Expected at least one row field and one value field.")
            End If
        End Sub

        ''' <summary>Gets the outermost source field grouped into rows.</summary>
        Public ReadOnly Property RowField As String
            Get
                Return RowFields(0)
            End Get
        End Property

        ''' <summary>Gets the ordered source fields grouped into rows.</summary>
        Public ReadOnly Property RowFields As IReadOnlyList(Of String)

        ''' <summary>Gets the first source field to summarize.</summary>
        Public ReadOnly Property ValueField As String
            Get
                Return ValueFields(0).Field
            End Get
        End Property

        ''' <summary>Gets the ordered summaries displayed in the report.</summary>
        Public ReadOnly Property ValueFields As IReadOnlyList(Of ExcelPivotValueField)

        ''' <summary>Gets the outermost column field or replaces the column fields with one field.</summary>
        Public Property ColumnField As String
            Get
                Return _columns.FirstOrDefault()
            End Get
            Set(value As String)
                _columns = Array.AsReadOnly(If(value Is Nothing, Array.Empty(Of String)(), {value}))
            End Set
        End Property

        ''' <summary>Gets or sets the source fields grouped into columns, from outermost to innermost.</summary>
        Public Property ColumnFields As IReadOnlyList(Of String)
            Get
                Return _columns
            End Get
            Set(value As IReadOnlyList(Of String))
                _columns = Array.AsReadOnly(If(value?.ToArray(), Array.Empty(Of String)()))
            End Set
        End Property

        ''' <summary>Gets or sets how the first value field is summarized.</summary>
        Public Property Aggregation As ExcelPivotAggregation
            Get
                Return ValueFields(0).Aggregation
            End Get
            Set(value As ExcelPivotAggregation)
                ValueFields(0).Aggregation = value
            End Set
        End Property

        ''' <summary>Gets or sets the caption of the first value field.</summary>
        Public Property ValueCaption As String
            Get
                Return ValueFields(0).Caption
            End Get
            Set(value As String)
                ValueFields(0).Caption = value
            End Set
        End Property

        ''' <summary>Gets or sets the selections applied in the report filter area above the PivotTable.</summary>
        Public Property ReportFilters As IReadOnlyList(Of ExcelPivotReportFilter)

        ''' <summary>Gets or sets the visible item selections for row and column fields.</summary>
        Public Property AxisFilters As IReadOnlyList(Of ExcelPivotReportFilter)

        ''' <summary>Gets or sets the row or column fields ordered by decreasing labels.</summary>
        Public Property DescendingFields As IReadOnlyList(Of String)

        ''' <summary>Gets or sets the filters on aggregated group values, in application order.</summary>
        Public Property ValueFilters As IReadOnlyList(Of ExcelPivotValueFilter)

        ''' <summary>Gets or sets the derived calendar fields available to the report.</summary>
        Public Property DateGroups As IReadOnlyList(Of ExcelPivotDateGroup)

        ''' <summary>Gets or sets the named groups of source or grouped items available to the report.</summary>
        Public Property ItemGroups As IReadOnlyList(Of ExcelPivotItemGroup)

        ''' <summary>Gets or sets the numerical intervals applied to original source fields.</summary>
        Public Property NumberGroups As IReadOnlyList(Of ExcelPivotNumberGroup)

        ''' <summary>Gets or sets inclusive calendar date filters applied to the source records.</summary>
        Public Property DateFilters As IReadOnlyList(Of ExcelPivotDateFilter)

        ''' <summary>Gets or sets the arithmetic fields available in the values area.</summary>
        Public Property CalculatedFields As IReadOnlyList(Of ExcelPivotCalculatedField)

        ''' <summary>Gets or sets the arithmetic items available on a classic report axis.</summary>
        Public Property CalculatedItems As IReadOnlyList(Of ExcelPivotCalculatedItem)

        ''' <summary>Gets or sets whether to show intermediate row groups with their subtotals.</summary>
        Public Property ShowRowSubtotals As Boolean = True

        ''' <summary>Gets or sets whether to show intermediate column groups with their subtotals.</summary>
        Public Property ShowColumnSubtotals As Boolean = True

        ''' <summary>Gets or sets whether to show the bottom grand total row.</summary>
        Public Property ShowGrandTotalRow As Boolean = True

        ''' <summary>Gets or sets whether to show grand totals after the grouped columns.</summary>
        Public Property ShowGrandTotalColumns As Boolean = True

        ''' <summary>Gets or sets how row fields and subtotals are displayed.</summary>
        Public Property RowLayout As ExcelPivotRowLayout

        ''' <summary>Gets or sets whether the report uses tabular rows.</summary>
        ''' <remarks>Setting this property to false selects compact rows. Use <see cref="RowLayout"/> to select outline rows.</remarks>
        Public Property TabularRows As Boolean
            Get
                Return RowLayout = ExcelPivotRowLayout.Tabular
            End Get
            Set(value As Boolean)
                RowLayout = If(value, ExcelPivotRowLayout.Tabular, ExcelPivotRowLayout.Compact)
            End Set
        End Property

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
                       sourceAddress As String, sourceName As String, fields As String(), refreshOnOpen As Boolean,
                       Optional sourceConnectionId As UInteger? = Nothing, Optional sourceConnectionName As String = Nothing)
            Me.Name = name
            Me.SheetName = sheetName
            Me.Address = address
            Me.SourceKind = sourceKind
            Me.SourceSheet = sourceSheet
            Me.SourceAddress = sourceAddress
            Me.SourceName = sourceName
            Me.SourceConnectionId = sourceConnectionId
            Me.SourceConnectionName = sourceConnectionName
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
        ''' <summary>Gets the workbook connection ID for an external cache, or null when no connection is stored.</summary>
        Public ReadOnly Property SourceConnectionId As UInteger?
        ''' <summary>Gets the display name of the workbook connection when available.</summary>
        Public ReadOnly Property SourceConnectionName As String
        ''' <summary>Gets the cached field captions in source order.</summary>
        Public ReadOnly Property Fields As IReadOnlyList(Of String)
        ''' <summary>Gets whether Excel is asked to refresh the cache on open.</summary>
        Public ReadOnly Property RefreshOnOpen As Boolean

    End Class

End Namespace