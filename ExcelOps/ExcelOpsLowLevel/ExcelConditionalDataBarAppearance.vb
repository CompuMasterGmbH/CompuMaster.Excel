Namespace ExcelOps

    ''' <summary>Specifies the axis placement for a conditional formatting data bar.</summary>
    Public Enum ExcelDataBarAxis
        ''' <summary>Positions the zero axis according to the values in the range.</summary>
        Automatic
        ''' <summary>Positions the zero axis at the center of the cell.</summary>
        Middle
        ''' <summary>Omits the zero axis.</summary>
        None
    End Enum

    ''' <summary>Describes the Excel 2010 or later appearance of a conditional formatting data bar.</summary>
    Public NotInheritable Class ExcelConditionalDataBarAppearance
        ''' <summary>Gets or sets whether to draw a gradient instead of a solid fill.</summary>
        Public Property Gradient As Boolean = True
        ''' <summary>Gets or sets the position of the zero axis.</summary>
        Public Property Axis As ExcelDataBarAxis = ExcelDataBarAxis.Automatic
    End Class

End Namespace
