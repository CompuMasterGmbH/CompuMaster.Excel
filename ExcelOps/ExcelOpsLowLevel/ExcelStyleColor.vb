Imports System.Drawing

Namespace ExcelOps

    ''' <summary>Represents a stored Excel color without flattening design or indexed colors to RGB.</summary>
    Public NotInheritable Class ExcelStyleColor

        ''' <summary>Creates a fixed RGB style color.</summary>
        ''' <param name="rgb">A nonempty color.</param>
        ''' <param name="tint">The Excel tint from -1 through 1.</param>
        Public Sub New(rgb As Color, Optional tint As Double = 0)
            Me.New(rgb, Nothing, Nothing, tint)
            If rgb.IsEmpty Then Throw New ArgumentException("Expected a nonempty RGB color.", NameOf(rgb))
        End Sub

        ''' <summary>Creates a reference to a workbook design color.</summary>
        ''' <param name="slot">Workbook palette slot.</param>
        ''' <param name="tint">The Excel tint from -1 through 1.</param>
        Public Sub New(slot As ExcelThemeColorSlot, Optional tint As Double = 0)
            Me.New(Nothing, slot, Nothing, tint)
            If Not [Enum].IsDefined(GetType(ExcelThemeColorSlot), slot) Then Throw New ArgumentOutOfRangeException(NameOf(slot))
        End Sub

        Private Sub New(rgb As Color?, theme As ExcelThemeColorSlot?, index As Integer?, tint As Double)
            If Double.IsNaN(tint) OrElse tint < -1 OrElse tint > 1 Then Throw New ArgumentOutOfRangeException(NameOf(tint))
            Me.Rgb = rgb
            Me.Theme = theme
            Me.Index = index
            Me.Tint = tint
        End Sub

        ''' <summary>Creates a reference to the workbook's indexed color palette.</summary>
        ''' <param name="index">Indexed color slot from 0 through 65.</param>
        ''' <param name="tint">The Excel tint from -1 through 1.</param>
        ''' <returns>The indexed color reference.</returns>
        Public Shared Function FromIndex(index As Integer, Optional tint As Double = 0) As ExcelStyleColor
            If index < 0 OrElse index > 65 Then Throw New ArgumentOutOfRangeException(NameOf(index))
            Return New ExcelStyleColor(Nothing, Nothing, index, tint)
        End Function

        Private Shared ReadOnly AutomaticColor As New ExcelStyleColor(Nothing, Nothing, Nothing, 0)

        ''' <summary>Gets the automatic color reference.</summary>
        Public Shared ReadOnly Property Automatic As ExcelStyleColor
            Get
                Return AutomaticColor
            End Get
        End Property

        ''' <summary>Gets the fixed RGB color, if present.</summary>
        Public ReadOnly Property Rgb As Color?

        ''' <summary>Gets the workbook palette slot, if present.</summary>
        Public ReadOnly Property Theme As ExcelThemeColorSlot?

        ''' <summary>Gets the indexed color slot, if present.</summary>
        Public ReadOnly Property Index As Integer?

        ''' <summary>Gets the Excel tint adjustment.</summary>
        Public ReadOnly Property Tint As Double

    End Class

    ''' <summary>Specifies the underline style for a worksheet font.</summary>
    Public Enum ExcelFontUnderline
        ''' <summary>Clears the underline.</summary>
        None
        ''' <summary>Uses a single underline.</summary>
        [Single]
        ''' <summary>Uses a double underline.</summary>
        [Double]
        ''' <summary>Uses a single accounting underline.</summary>
        SingleAccounting
        ''' <summary>Uses a double accounting underline.</summary>
        DoubleAccounting
    End Enum

End Namespace
