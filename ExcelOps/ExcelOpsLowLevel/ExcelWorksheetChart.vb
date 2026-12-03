Namespace ExcelOps

    ''' <summary>Specifies the type of a classic worksheet chart.</summary>
    Public Enum ExcelWorksheetChartType
        ''' <summary>Displays each series as vertical columns.</summary>
        Column
        ''' <summary>Displays each series as horizontal bars.</summary>
        Bar
        ''' <summary>Displays each series as a line.</summary>
        Line
        ''' <summary>Displays each series as a filled area.</summary>
        Area
        ''' <summary>Displays one series as pie slices.</summary>
        Pie
        ''' <summary>Displays one series as a doughnut.</summary>
        Doughnut
        ''' <summary>Stacks series values in each vertical category.</summary>
        StackedColumn
        ''' <summary>Stacks series values in each horizontal category.</summary>
        StackedBar
        ''' <summary>Stacks filled series areas.</summary>
        StackedArea
        ''' <summary>Displays each vertical series as a share of the category total.</summary>
        PercentStackedColumn
        ''' <summary>Displays each horizontal series as a share of the category total.</summary>
        PercentStackedBar
        ''' <summary>Fills each series with its share of the category total.</summary>
        PercentStackedArea
    End Enum

    ''' <summary>Describes a worksheet-linked data series.</summary>
    Public NotInheritable Class ExcelWorksheetChartSeries
        ''' <summary>Creates a series from a row or column of worksheet values.</summary>
        ''' <param name="values">Range containing the numeric points.</param>
        ''' <param name="categories">Optional range containing one category for each point.</param>
        ''' <param name="name">Optional series name displayed in the legend.</param>
        Public Sub New(values As ExcelRange, Optional categories As ExcelRange = Nothing, Optional name As String = Nothing)
            If values Is Nothing Then Throw New ArgumentNullException(NameOf(values))
            Me.Values = values
            Me.Categories = categories
            Me.Name = name
        End Sub

        ''' <summary>Gets the range containing the numeric points.</summary>
        Public ReadOnly Property Values As ExcelRange
        ''' <summary>Gets the optional range supplying the categories.</summary>
        Public ReadOnly Property Categories As ExcelRange
        ''' <summary>Gets the optional legend name.</summary>
        Public ReadOnly Property Name As String
    End Class

End Namespace
