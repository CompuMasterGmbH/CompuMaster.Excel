namespace CompuMaster.Excel.Avalonia;

/// <summary>Identifies keyboard shortcuts available while the worksheet grid has focus.</summary>
[Flags]
public enum WorksheetKeyboardShortcut
{
    /// <summary>Identifies an empty shortcut set.</summary>
    None = 0,
    /// <summary>Moves between cells with the arrow keys.</summary>
    ArrowKeys = 1 << 0,
    /// <summary>Moves to the next or previous cell with Tab or Shift+Tab.</summary>
    Tab = 1 << 1,
    /// <summary>Switches worksheets with Ctrl+Page Up or Ctrl+Page Down.</summary>
    WorksheetSwitch = 1 << 2,
    /// <summary>Moves to the beginning or end of the used sheet with Ctrl+Home or Ctrl+End.</summary>
    WorksheetBounds = 1 << 3,
    /// <summary>Extends a selection with Shift and an enabled navigation key.</summary>
    ExtendSelection = 1 << 4,
    /// <summary>Selects the current row with Shift+Space.</summary>
    SelectRow = 1 << 5,
    /// <summary>Selects the current column with Ctrl+Space.</summary>
    SelectColumn = 1 << 6,
    /// <summary>Moves one page up or down within the worksheet.</summary>
    PageNavigation = 1 << 7,
    /// <summary>Moves to the beginning or end of the current row with Home or End.</summary>
    RowBounds = 1 << 8,
    /// <summary>Selects the worksheet with Ctrl+Shift+Space.</summary>
    SelectWorksheet = 1 << 9,
    /// <summary>Moves down or up with Enter or Shift+Enter while the worksheet grid has focus.</summary>
    Enter = 1 << 10,
    /// <summary>Identifies every supported worksheet shortcut.</summary>
    All = ArrowKeys | Tab | WorksheetSwitch | WorksheetBounds | ExtendSelection | SelectRow |
          SelectColumn | PageNavigation | RowBounds | SelectWorksheet | Enter,
}

/// <summary>Identifies optional mouse gestures for selecting worksheet cells.</summary>
[Flags]
public enum WorksheetMouseSelectionGesture
{
    /// <summary>Identifies an empty selection gesture set.</summary>
    None = 0,
    /// <summary>Selects a rectangular range by dragging the left mouse button across the grid.</summary>
    DragRange = 1 << 0,
    /// <summary>Adds cells or ranges to the selection while Ctrl is held.</summary>
    AddWithControl = 1 << 1,
    /// <summary>Identifies every supported worksheet selection gesture.</summary>
    All = DragRange | AddWithControl,
}
