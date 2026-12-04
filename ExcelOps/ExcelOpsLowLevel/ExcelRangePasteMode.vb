Namespace ExcelOps

    ''' <summary>Specifies which worksheet cell properties to paste.</summary>
    Public Enum ExcelRangePasteMode
        ''' <summary>Pastes constants and formula results.</summary>
        Values
        ''' <summary>Pastes constants and formula results with their number formats.</summary>
        ValuesAndNumberFormats
        ''' <summary>Pastes constants and recalculable formulas.</summary>
        Formulas
        ''' <summary>Pastes constants and formulas with their number formats.</summary>
        FormulasAndNumberFormats
        ''' <summary>Pastes cell styles and retains the destination content.</summary>
        Formats
    End Enum

End Namespace
