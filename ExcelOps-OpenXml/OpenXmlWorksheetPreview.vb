Imports System.Drawing

Namespace ExcelOps

    ''' <summary>Describes the used area and view settings of a worksheet preview.</summary>
    Public NotInheritable Class OpenXmlWorksheetPreviewInfo

        Friend Sub New(rowCount As Integer, columnCount As Integer, frozenRows As Integer, frozenColumns As Integer, showGridLines As Boolean)
            Me.RowCount = rowCount
            Me.ColumnCount = columnCount
            Me.FrozenRows = frozenRows
            Me.FrozenColumns = frozenColumns
            Me.ShowGridLines = showGridLines
        End Sub

        ''' <summary>Gets the number of rows from the first row to the last used row, with a minimum of one.</summary>
        Public ReadOnly Property RowCount As Integer

        ''' <summary>Gets the number of columns from the first column to the last used column, with a minimum of one.</summary>
        Public ReadOnly Property ColumnCount As Integer

        ''' <summary>Gets the number of rows frozen at the top of the first workbook view.</summary>
        Public ReadOnly Property FrozenRows As Integer

        ''' <summary>Gets the number of columns frozen at the left of the first workbook view.</summary>
        Public ReadOnly Property FrozenColumns As Integer

        ''' <summary>Gets whether the first workbook view displays gridlines.</summary>
        Public ReadOnly Property ShowGridLines As Boolean

    End Class

    ''' <summary>Contains the data and geometry for a rectangular worksheet preview.</summary>
    Public NotInheritable Class OpenXmlWorksheetPreview

        Friend Sub New(cells As OpenXmlWorksheetPreviewCell(), mergedRanges As ExcelRange(), rowHeights As Double(), columnWidths As Double())
            Me.Cells = Array.AsReadOnly(cells)
            Me.MergedRanges = Array.AsReadOnly(mergedRanges)
            Me.RowHeights = Array.AsReadOnly(rowHeights)
            Me.ColumnWidths = Array.AsReadOnly(columnWidths)
        End Sub

        ''' <summary>Gets the nonempty and styled cells, in row and column order.</summary>
        ''' <remarks>Includes anchors for merged ranges that intersect the preview, even if an anchor is outside the rectangle.</remarks>
        Public ReadOnly Property Cells As IReadOnlyList(Of OpenXmlWorksheetPreviewCell)

        ''' <summary>Gets the full extents of the merged ranges that intersect the preview.</summary>
        Public ReadOnly Property MergedRanges As IReadOnlyList(Of ExcelRange)

        ''' <summary>Gets the row heights in logical pixels at 96 DPI, starting at the requested row.</summary>
        ''' <remarks>A hidden row has height zero.</remarks>
        Public ReadOnly Property RowHeights As IReadOnlyList(Of Double)

        ''' <summary>Gets the approximate column widths in logical pixels at 96 DPI, starting at the requested column.</summary>
        ''' <remarks>A hidden column has width zero. Conversion estimates the width of the workbook's normal font.</remarks>
        Public ReadOnly Property ColumnWidths As IReadOnlyList(Of Double)

    End Class

    ''' <summary>Describes a stored value, formula, or style in a worksheet preview.</summary>
    Public NotInheritable Class OpenXmlWorksheetPreviewCell

        Friend Sub New(rowIndex As Integer, columnIndex As Integer, text As String, formula As String, isFormulaResultMissing As Boolean,
                       formatting As ExcelCellFormatting, foregroundColor As Color?, backgroundColor As Color?)
            Me.RowIndex = rowIndex
            Me.ColumnIndex = columnIndex
            Me.Text = text
            Me.Formula = formula
            Me.IsFormulaResultMissing = isFormulaResultMissing
            Me.Formatting = formatting
            Me.ForegroundColor = foregroundColor
            Me.BackgroundColor = backgroundColor
        End Sub

        ''' <summary>Gets the zero-based worksheet row index.</summary>
        Public ReadOnly Property RowIndex As Integer

        ''' <summary>Gets the zero-based worksheet column index.</summary>
        Public ReadOnly Property ColumnIndex As Integer

        ''' <summary>Gets the formatted stored value or Excel error text.</summary>
        ''' <remarks>Empty for blank cells and for formulas without stored results.</remarks>
        Public ReadOnly Property Text As String

        ''' <summary>Gets the stored formula text, or null when the cell has no formula.</summary>
        ''' <remarks>Returns an empty string for a shared formula follower without individually stored text.</remarks>
        Public ReadOnly Property Formula As String

        ''' <summary>Gets whether a stored formula has no saved result.</summary>
        Public ReadOnly Property IsFormulaResultMissing As Boolean

        ''' <summary>Gets the displayed formatting, including inherited formatting and any requested conditional formatting.</summary>
        ''' <remarks>Cells with the same style may share this detached description. Treat it as read-only.</remarks>
        Public ReadOnly Property Formatting As ExcelCellFormatting

        ''' <summary>Gets the resolved font RGB color, or null for automatic coloring.</summary>
        Public ReadOnly Property ForegroundColor As Color?

        ''' <summary>Gets the resolved solid background RGB color, or null if none is set.</summary>
        Public ReadOnly Property BackgroundColor As Color?

    End Class

End Namespace
