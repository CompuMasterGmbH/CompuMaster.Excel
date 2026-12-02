Namespace ExcelOps

    ''' <summary>Specifies the value used as a conditional formatting threshold.</summary>
    Public Enum ExcelConditionalThresholdKind
        ''' <summary>Uses the smallest numeric value in the rule range.</summary>
        Min
        ''' <summary>Uses a fixed numeric threshold.</summary>
        Num
        ''' <summary>Uses a percentage of the interval from minimum to maximum.</summary>
        Percent
        ''' <summary>Uses a percentile of the numeric values in the range.</summary>
        Percentile
        ''' <summary>Uses a worksheet formula.</summary>
        Formula
        ''' <summary>Uses the largest numeric value in the rule range.</summary>
        Max
    End Enum

    ''' <summary>Describes a threshold for a color scale, data bar or icon set.</summary>
    Public NotInheritable Class ExcelConditionalThreshold
        ''' <summary>Creates a detached conditional formatting threshold.</summary>
        ''' <param name="kind">How Excel interprets the threshold.</param>
        ''' <param name="value">Numeric value or stored Excel formula, where applicable.</param>
        ''' <param name="includeEqual">Whether an equal value meets this icon threshold.</param>
        Public Sub New(kind As ExcelConditionalThresholdKind, Optional value As String = Nothing, Optional includeEqual As Boolean = True)
            Me.Kind = kind
            Me.Value = value
            Me.IncludeEqual = includeEqual
        End Sub

        ''' <summary>Gets how the threshold is calculated.</summary>
        Public ReadOnly Property Kind As ExcelConditionalThresholdKind
        ''' <summary>Gets the numeric value or formula.</summary>
        Public ReadOnly Property Value As String
        ''' <summary>Gets whether equality meets this icon threshold.</summary>
        Public ReadOnly Property IncludeEqual As Boolean
    End Class

    ''' <summary>Describes the classic Excel visual properties of a conditional formatting rule.</summary>
    Public NotInheritable Class ExcelConditionalVisual
        ''' <summary>Gets or sets the ordered rule thresholds.</summary>
        Public Property Thresholds As IReadOnlyList(Of ExcelConditionalThreshold)
        ''' <summary>Gets or sets the two or three scale colors, or the single data bar color.</summary>
        Public Property Colors As IReadOnlyList(Of ExcelStyleColor)
        ''' <summary>Gets or sets the classic Excel icon set token, such as 3TrafficLights1.</summary>
        Public Property IconSet As String
        ''' <summary>Gets or sets whether to invert the order of the icons.</summary>
        Public Property ReverseIcons As Boolean
        ''' <summary>Gets or sets whether to show the cell value with the bar or icon.</summary>
        Public Property ShowValue As Boolean = True
        ''' <summary>Gets or sets the minimum width of a data bar in percent.</summary>
        Public Property MinimumBarLength As Integer = 10
        ''' <summary>Gets or sets the maximum width of a data bar in percent.</summary>
        Public Property MaximumBarLength As Integer = 90
    End Class

End Namespace
