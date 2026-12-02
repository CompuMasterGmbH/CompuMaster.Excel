Namespace ExcelOps

    ''' <summary>Describes a classic worksheet conditional-formatting rule.</summary>
    Public NotInheritable Class ExcelConditionalRule

        ''' <summary>Gets or sets the Excel rule type, such as expression, cellIs, colorScale, dataBar or iconSet.</summary>
        Public Property Type As String = "expression"

        ''' <summary>Gets or sets the Excel rule priority. Smaller numbers take precedence.</summary>
        ''' <remarks>Use zero to append a new rule after all existing rules.</remarks>
        Public Property Priority As Integer

        ''' <summary>Gets or sets the saved space-separated local ranges.</summary>
        ''' <remarks>The setter operation takes its target from the range argument.</remarks>
        Public Property AppliesTo As String

        ''' <summary>Gets or sets the comparison used by a cellIs rule.</summary>
        Public Property Comparison As ExcelRuleOperator = ExcelRuleOperator.Equal

        ''' <summary>Gets or sets the comparison operand or the Excel expression evaluated for the first cell in the range.</summary>
        Public Property Formula1 As String

        ''' <summary>Gets or sets the second operand for interval comparisons.</summary>
        Public Property Formula2 As String

        ''' <summary>Gets or sets whether to stop applying lower-priority rules after a match.</summary>
        Public Property StopIfTrue As Boolean

        ''' <summary>Gets or sets the style properties applied by the rule.</summary>
        Public Property Formatting As ExcelCellFormatting

        ''' <summary>Gets or sets the thresholds and visual settings for a color scale, data bar or icon set.</summary>
        Public Property Visual As ExcelConditionalVisual

    End Class

End Namespace
