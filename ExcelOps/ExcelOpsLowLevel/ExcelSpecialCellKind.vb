Namespace ExcelOps

    ''' <summary>Specifies the type of cells to select from a worksheet range.</summary>
    Public Enum ExcelSpecialCellKind
        ''' <summary>Selects cells without stored content or a formula.</summary>
        Blanks
        ''' <summary>Selects stored constant values.</summary>
        Constants
        ''' <summary>Selects stored formulas, including shared and fixed array formula cells.</summary>
        Formulas
        ''' <summary>Selects cells in visible rows and columns.</summary>
        Visible
        ''' <summary>Selects the last cell in the worksheet's used range.</summary>
        LastUsedCell
        ''' <summary>Selects cells with a worksheet note.</summary>
        Notes
        ''' <summary>Selects cells covered by a data-validation rule.</summary>
        DataValidation
        ''' <summary>Selects cells covered by a conditional-formatting rule.</summary>
        ConditionalFormatting
        ''' <summary>Selects cells with the same validation settings as the first cell of the selection.</summary>
        SameDataValidation
        ''' <summary>Selects cells sharing a conditional-formatting rule with the first cell of the selection.</summary>
        SameConditionalFormatting
    End Enum

    ''' <summary>Specifies value types to select among constants or formula results.</summary>
    <Flags>
    Public Enum ExcelSpecialCellValueTypes
        ''' <summary>Selects numerical values, including Excel dates and times.</summary>
        Numbers = 1
        ''' <summary>Selects text values.</summary>
        Text = 2
        ''' <summary>Selects logical values.</summary>
        Logical = 4
        ''' <summary>Selects worksheet error values.</summary>
        Errors = 8
        ''' <summary>Selects all value types.</summary>
        All = Numbers Or Text Or Logical Or Errors
    End Enum

End Namespace
