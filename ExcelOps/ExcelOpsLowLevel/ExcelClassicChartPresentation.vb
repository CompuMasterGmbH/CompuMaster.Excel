Imports System.Drawing

Namespace ExcelOps

    ''' <summary>Identifies the kind of scale on a classic chart axis.</summary>
    Public Enum ExcelChartAxisKind
        ''' <summary>Represents a category axis.</summary>
        Category
        ''' <summary>Represents a numerical value axis.</summary>
        Value
        ''' <summary>Represents a calendar date axis.</summary>
        [Date]
        ''' <summary>Represents a depth or series axis.</summary>
        Series
    End Enum

    ''' <summary>Describes title, visibility and scale settings for a classic chart axis.</summary>
    Public NotInheritable Class ExcelChartAxisOptions
        ''' <summary>Gets or sets the title. Null retains it when editing and an empty string removes it.</summary>
        Public Property Title As String
        ''' <summary>Gets or sets axis visibility. Null retains it when editing.</summary>
        Public Property Visible As Boolean?
        ''' <summary>Gets or sets a fixed minimum for a numerical or date axis.</summary>
        Public Property Minimum As Double?
        ''' <summary>Gets or sets a fixed maximum for a numerical or date axis.</summary>
        Public Property Maximum As Double?
        ''' <summary>Gets or sets the distance between major divisions for a numerical or date axis.</summary>
        Public Property MajorUnit As Double?
        ''' <summary>Gets or sets the number format. An empty string restores the default format.</summary>
        Public Property NumberFormat As String
        ''' <summary>Gets or sets whether to clear fixed scale bounds and units before applying new values.</summary>
        Public Property UseAutomaticScale As Boolean
    End Class

    ''' <summary>Positions the legend in a classic chart.</summary>
    Public Enum ExcelChartLegendPosition
        ''' <summary>Removes the legend.</summary>
        Hidden
        ''' <summary>Positions the legend below the plot.</summary>
        Bottom
        ''' <summary>Positions the legend at the upper-right of the plot.</summary>
        TopRight
        ''' <summary>Positions the legend to the left of the plot.</summary>
        Left
        ''' <summary>Positions the legend to the right of the plot.</summary>
        Right
        ''' <summary>Positions the legend above the plot.</summary>
        Top
    End Enum

    ''' <summary>Describes the text included in classic chart data labels.</summary>
    Public NotInheritable Class ExcelChartDataLabels
        ''' <summary>Gets or sets whether to display point values.</summary>
        Public Property ShowValue As Boolean?
        ''' <summary>Gets or sets whether to display category names.</summary>
        Public Property ShowCategoryName As Boolean?
        ''' <summary>Gets or sets whether to display series names.</summary>
        Public Property ShowSeriesName As Boolean?
        ''' <summary>Gets or sets whether to display the percentage of the total in a pie or doughnut chart.</summary>
        Public Property ShowPercentage As Boolean?
        ''' <summary>Gets or sets the explicit label number format. An empty string restores inherited formatting.</summary>
        Public Property NumberFormat As String
    End Class

    ''' <summary>Describes a classic chart series' solid fill and line.</summary>
    Public NotInheritable Class ExcelChartSeriesStyle
        ''' <summary>Gets or sets the solid fill color. Null retains the fill when editing.</summary>
        Public Property FillColor As Color?
        ''' <summary>Gets or sets the line color. Null retains the line color when editing.</summary>
        Public Property LineColor As Color?
        ''' <summary>Gets or sets the line width in points. Null retains the width when editing.</summary>
        Public Property LineWidth As Double?
    End Class

End Namespace
