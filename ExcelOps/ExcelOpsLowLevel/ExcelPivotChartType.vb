Namespace ExcelOps

    ''' <summary>Specifies the type of a classic worksheet PivotChart.</summary>
    Public Enum ExcelPivotChartType
        ''' <summary>Displays each series as vertical columns.</summary>
        Column
        ''' <summary>Displays each series as horizontal bars.</summary>
        Bar
        ''' <summary>Displays each series as a line.</summary>
        Line
        ''' <summary>Displays each series as a filled area.</summary>
        Area
        ''' <summary>Displays the first series as pie slices.</summary>
        Pie
        ''' <summary>Displays the first series as a doughnut.</summary>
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

End Namespace