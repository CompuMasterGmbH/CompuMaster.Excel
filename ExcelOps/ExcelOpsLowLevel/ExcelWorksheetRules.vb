Namespace ExcelOps

    ''' <summary>Specifies the type of value accepted by a validation rule.</summary>
    Public Enum ExcelValidationType
        ''' <summary>Allows any value.</summary>
        None
        ''' <summary>Allows whole numbers that satisfy a comparison.</summary>
        Whole
        ''' <summary>Allows numbers that satisfy a comparison.</summary>
        [Decimal]
        ''' <summary>Allows a value in a fixed list or a referenced range.</summary>
        List
        ''' <summary>Allows dates that satisfy a comparison.</summary>
        [Date]
        ''' <summary>Allows times that satisfy a comparison.</summary>
        Time
        ''' <summary>Allows text whose length satisfies a comparison.</summary>
        TextLength
        ''' <summary>Allows values when an Excel formula returns true.</summary>
        Custom
    End Enum

    ''' <summary>Specifies a comparison for a worksheet rule.</summary>
    Public Enum ExcelRuleOperator
        ''' <summary>Tests the inclusive interval between two values.</summary>
        Between
        ''' <summary>Tests values outside an inclusive interval.</summary>
        NotBetween
        ''' <summary>Tests equality.</summary>
        Equal
        ''' <summary>Tests inequality.</summary>
        NotEqual
        ''' <summary>Tests whether a value is less than the operand.</summary>
        LessThan
        ''' <summary>Tests whether a value is less than or equal to the operand.</summary>
        LessThanOrEqual
        ''' <summary>Tests whether a value is greater than the operand.</summary>
        GreaterThan
        ''' <summary>Tests whether a value is greater than or equal to the operand.</summary>
        GreaterThanOrEqual
    End Enum

    ''' <summary>Describes a worksheet data validation rule in Excel formula syntax.</summary>
    Public NotInheritable Class ExcelDataValidationRule
        ''' <summary>Gets or sets the space-separated worksheet ranges for the saved rule.</summary>
        ''' <remarks>SetDataValidation takes its destination range from the method argument.</remarks>
        Public Property AppliesTo As String

        ''' <summary>Gets or sets the validation type.</summary>
        Public Property Type As ExcelValidationType

        ''' <summary>Gets or sets the comparison used for numeric, date, time and text length rules.</summary>
        Public Property Comparison As ExcelRuleOperator = ExcelRuleOperator.Between

        ''' <summary>Gets or sets the first operand, list source, or custom formula without a leading equals sign.</summary>
        Public Property Formula1 As String

        ''' <summary>Gets or sets the second operand for interval comparisons.</summary>
        Public Property Formula2 As String

        ''' <summary>Gets or sets whether to permit blanks.</summary>
        Public Property AllowBlank As Boolean

        ''' <summary>Gets or sets whether Excel displays an in-cell dropdown for a list rule.</summary>
        Public Property ShowDropdown As Boolean = True

        ''' <summary>Gets or sets whether to display the input prompt when the cell is selected.</summary>
        Public Property ShowPrompt As Boolean

        ''' <summary>Gets or sets the input prompt title.</summary>
        Public Property PromptTitle As String

        ''' <summary>Gets or sets the input prompt text.</summary>
        Public Property Prompt As String

        ''' <summary>Gets or sets whether to show an error for an invalid entry.</summary>
        Public Property ShowError As Boolean = True

        ''' <summary>Gets or sets the invalid-entry message title.</summary>
        Public Property ErrorTitle As String

        ''' <summary>Gets or sets the invalid-entry message text.</summary>
        Public Property ErrorMessage As String
    End Class

    ''' <summary>Identifies a named formula or range in a workbook.</summary>
    Public NotInheritable Class ExcelDefinedName
        ''' <summary>Creates a detached workbook name definition.</summary>
        ''' <param name="name">Name used in Excel formulas.</param>
        ''' <param name="formula">Stored Excel formula or range reference without a leading equals sign.</param>
        ''' <param name="scopeSheet">Worksheet name for local scope, or null for workbook scope.</param>
        ''' <param name="hidden">Whether Excel hides the name in its name manager.</param>
        Public Sub New(name As String, formula As String, Optional scopeSheet As String = Nothing, Optional hidden As Boolean = False)
            Me.Name = name
            Me.Formula = formula
            Me.ScopeSheet = scopeSheet
            Me.Hidden = hidden
        End Sub

        ''' <summary>Gets the name used in formulas.</summary>
        Public ReadOnly Property Name As String

        ''' <summary>Gets the stored formula or range reference.</summary>
        Public ReadOnly Property Formula As String

        ''' <summary>Gets the worksheet scope, or null for workbook scope.</summary>
        Public ReadOnly Property ScopeSheet As String

        ''' <summary>Gets whether Excel hides the name in its name manager.</summary>
        Public ReadOnly Property Hidden As Boolean
    End Class

End Namespace
