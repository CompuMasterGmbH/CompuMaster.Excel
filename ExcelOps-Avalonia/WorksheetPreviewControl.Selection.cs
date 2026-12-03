using Avalonia;
using CompuMaster.Excel.ExcelOps;

namespace CompuMaster.Excel.Avalonia;

/// <summary>Identifies the scope of the worksheet preview's selection.</summary>
public enum WorksheetSelectionKind
{
    /// <summary>No worksheet cells are selected.</summary>
    None,

    /// <summary>A cell or a merged cell is selected.</summary>
    Cell,

    /// <summary>One or more entire worksheet rows are selected.</summary>
    Row,

    /// <summary>One or more entire worksheet columns are selected.</summary>
    Column,

    /// <summary>The entire active worksheet is selected.</summary>
    Worksheet,

    /// <summary>A rectangle of worksheet cells is selected.</summary>
    Range,

    /// <summary>Multiple, possibly overlapping, rectangles of worksheet cells are selected.</summary>
    MultipleRanges,
}

/// <summary>Represents an inclusive rectangle of zero-based worksheet coordinates.</summary>
public readonly record struct WorksheetSelectionRange
{
    internal const int MaximumRowCount = 1_048_576;
    internal const int MaximumColumnCount = 16_384;

    /// <summary>Initializes a rectangle from its first and last row and column.</summary>
    /// <param name="firstRow">The inclusive, zero-based first row.</param>
    /// <param name="lastRow">The inclusive, zero-based last row.</param>
    /// <param name="firstColumn">The inclusive, zero-based first column.</param>
    /// <param name="lastColumn">The inclusive, zero-based last column.</param>
    /// <exception cref="ArgumentOutOfRangeException">A coordinate is outside the worksheet grid or the last coordinate precedes the first.</exception>
    public WorksheetSelectionRange(int firstRow, int lastRow, int firstColumn, int lastColumn)
    {
        if (firstRow < 0 || firstRow >= MaximumRowCount)
            throw new ArgumentOutOfRangeException(nameof(firstRow));
        if (lastRow < firstRow || lastRow >= MaximumRowCount)
            throw new ArgumentOutOfRangeException(nameof(lastRow));
        if (firstColumn < 0 || firstColumn >= MaximumColumnCount)
            throw new ArgumentOutOfRangeException(nameof(firstColumn));
        if (lastColumn < firstColumn || lastColumn >= MaximumColumnCount)
            throw new ArgumentOutOfRangeException(nameof(lastColumn));

        FirstRow = firstRow;
        LastRow = lastRow;
        FirstColumn = firstColumn;
        LastColumn = lastColumn;
    }

    /// <summary>Gets the inclusive, zero-based first row.</summary>
    public int FirstRow { get; }

    /// <summary>Gets the inclusive, zero-based last row.</summary>
    public int LastRow { get; }

    /// <summary>Gets the inclusive, zero-based first column.</summary>
    public int FirstColumn { get; }

    /// <summary>Gets the inclusive, zero-based last column.</summary>
    public int LastColumn { get; }

    internal bool Contains(PreviewCellAddress cell) => cell.Row >= FirstRow && cell.Row <= LastRow &&
        cell.Column >= FirstColumn && cell.Column <= LastColumn;
}

/// <summary>Describes a request for a worksheet selection context menu.</summary>
public sealed class WorksheetContextRequestedEventArgs : EventArgs
{
    internal WorksheetContextRequestedEventArgs(string worksheetName, WorksheetSelectionKind kind, int rowIndex, int columnIndex,
        IReadOnlyList<WorksheetSelectionRange> selectedRanges, Point? position)
    {
        WorksheetName = worksheetName;
        Kind = kind;
        RowIndex = rowIndex;
        ColumnIndex = columnIndex;
        SelectedRanges = selectedRanges;
        Position = position;
    }

    /// <summary>Gets the name of the worksheet containing the selection.</summary>
    public string WorksheetName { get; }

    /// <summary>Gets the scope of the selection.</summary>
    public WorksheetSelectionKind Kind { get; }

    /// <summary>Gets the zero-based row of the selection's active cell.</summary>
    public int RowIndex { get; }

    /// <summary>Gets the zero-based column of the selection's active cell.</summary>
    public int ColumnIndex { get; }

    /// <summary>Gets the immutable selection snapshot captured when the menu was requested.</summary>
    public IReadOnlyList<WorksheetSelectionRange> SelectedRanges { get; }

    /// <summary>Gets the pointer position relative to the preview, or null for a keyboard request.</summary>
    public Point? Position { get; }
}

public sealed partial class WorksheetPreviewControl
{
    /// <summary>Identifies the <see cref="SelectionKind"/> direct property.</summary>
    public static readonly DirectProperty<WorksheetPreviewControl, WorksheetSelectionKind> SelectionKindProperty =
        AvaloniaProperty.RegisterDirect<WorksheetPreviewControl, WorksheetSelectionKind>(nameof(SelectionKind),
            control => control.SelectionKind);

    /// <summary>Identifies the <see cref="SelectedRanges"/> direct property.</summary>
    public static readonly DirectProperty<WorksheetPreviewControl, IReadOnlyList<WorksheetSelectionRange>> SelectedRangesProperty =
        AvaloniaProperty.RegisterDirect<WorksheetPreviewControl, IReadOnlyList<WorksheetSelectionRange>>(nameof(SelectedRanges),
            control => control.SelectedRanges);

    private WorksheetSelectionKind _selectionKind;
    private ExcelWorksheetAllowedActions? _selectionPermissions;
    private IReadOnlyList<WorksheetSelectionRange> _selectedRanges = Array.Empty<WorksheetSelectionRange>();
    private PreviewCellAddress? _selectionAnchor;
    private PreviewCellAddress? _selectionFocus;

    /// <summary>Gets the scope of the current selection.</summary>
    /// <remarks><see cref="ActiveCellAddress"/> gives the active cell within this selection.</remarks>
    public WorksheetSelectionKind SelectionKind => _selectionKind;

    /// <summary>Gets the immutable rectangles that represent the current worksheet selection.</summary>
    /// <remarks>Whole row and column selections span the full worksheet grid. Rectangles can overlap.</remarks>
    public IReadOnlyList<WorksheetSelectionRange> SelectedRanges => _selectedRanges;

    /// <summary>Occurs when a user requests a context menu for the current worksheet selection.</summary>
    /// <remarks>Register a handler to display a menu supplied by the host. A pointer request over an already selected cell retains the selection.</remarks>
    public event EventHandler<WorksheetContextRequestedEventArgs>? WorksheetContextRequested;

    internal PreviewCellAddress? SelectionFocus => _selectionFocus;

    internal bool TryActivateSelection(WorksheetSelectionKind kind, PreviewCellAddress address)
    {
        if (kind == WorksheetSelectionKind.Cell)
            return TrySelectRange(address, address);

        if (kind is not (WorksheetSelectionKind.Row or WorksheetSelectionKind.Column or WorksheetSelectionKind.Worksheet) ||
            _reader is not { } reader || !IsWithinPreview(reader, address) || !CanSelect(kind, address))
            return false;

        var range = FullSelectionRange(kind, address, address);
        SetSelection(kind, address, address, address, Array.AsReadOnly(new[] { range }));
        return true;
    }

    internal bool TrySelectRange(PreviewCellAddress origin, PreviewCellAddress end,
        IReadOnlyList<WorksheetSelectionRange>? precedingRanges = null)
    {
        if (_reader is not { } reader || !IsWithinPreview(reader, origin) || !IsWithinPreview(reader, end))
            return false;

        var precedingCount = precedingRanges?.Count ?? 0;
        if ((precedingCount > 0 || origin != end) && !CanSelect(WorksheetSelectionKind.Range, origin))
            return false;

        try
        {
            var originRange = ReadSelectedCellRange(reader, origin);
            var endRange = origin == end ? originRange : ReadSelectedCellRange(reader, end);
            var active = new PreviewCellAddress(originRange.FirstRow, originRange.FirstColumn);
            var kind = precedingCount > 0 ? WorksheetSelectionKind.MultipleRanges :
                originRange == endRange ? WorksheetSelectionKind.Cell : WorksheetSelectionKind.Range;
            if (!CanSelect(kind, active))
                return false;

            var ranges = new WorksheetSelectionRange[precedingCount + 1];
            for (var index = 0; index < precedingCount; index++)
                ranges[index] = precedingRanges![index];
            ranges[^1] = new WorksheetSelectionRange(
                Math.Min(originRange.FirstRow, endRange.FirstRow), Math.Max(originRange.LastRow, endRange.LastRow),
                Math.Min(originRange.FirstColumn, endRange.FirstColumn), Math.Max(originRange.LastColumn, endRange.LastColumn));
            var focus = kind == WorksheetSelectionKind.Cell ? active : end;
            SetSelection(kind, active, origin, focus, Array.AsReadOnly(ranges));
            return true;
        }
        catch (Exception ex) when (IsPreviewException(ex))
        {
            _previewMessageKey = "WorksheetAreaUnreadable";
            UpdateStatus();
            return false;
        }
    }

    internal bool IsSelected(PreviewCellAddress cell) => _selectedRanges.Any(range => range.Contains(cell));

    private bool TryExtendSelection(PreviewCellAddress end)
    {
        if (_selectionAnchor is not { } origin || _activeCell is not { } active)
            return TryActivateSelection(WorksheetSelectionKind.Cell, end);

        if (SelectionKind == WorksheetSelectionKind.Worksheet)
            return false;

        if (SelectionKind is WorksheetSelectionKind.Row or WorksheetSelectionKind.Column)
        {
            if (!CanSelect(SelectionKind, origin))
                return false;

            var range = FullSelectionRange(SelectionKind, origin, end);
            SetSelection(SelectionKind, active, origin, end, Array.AsReadOnly(new[] { range }));
            return true;
        }

        var preceding = SelectionKind == WorksheetSelectionKind.MultipleRanges
            ? _selectedRanges.Take(_selectedRanges.Count - 1).ToArray()
            : null;
        return TrySelectRange(origin, end, preceding);
    }

    private static WorksheetSelectionRange FullSelectionRange(WorksheetSelectionKind kind, PreviewCellAddress origin, PreviewCellAddress end) =>
        kind switch
        {
            WorksheetSelectionKind.Row => new WorksheetSelectionRange(Math.Min(origin.Row, end.Row), Math.Max(origin.Row, end.Row),
                0, FullGridColumns - 1),
            WorksheetSelectionKind.Column => new WorksheetSelectionRange(0, FullGridRows - 1,
                Math.Min(origin.Column, end.Column), Math.Max(origin.Column, end.Column)),
            WorksheetSelectionKind.Worksheet => new WorksheetSelectionRange(0, FullGridRows - 1, 0, FullGridColumns - 1),
            _ => throw new ArgumentOutOfRangeException(nameof(kind)),
        };

    private WorksheetSelectionRange ReadSelectedCellRange(WorksheetPreviewReader reader, PreviewCellAddress cell)
    {
        if (_surface.GetMerge(cell) is { } merge)
            return new WorksheetSelectionRange(merge.Anchor.Row, merge.End.Row, merge.Anchor.Column, merge.End.Column);

        if (!_surface.HasRow(cell.Row) || !_surface.HasColumn(cell.Column))
        {
            foreach (var mergeRange in reader.GetBlock(cell.Row, cell.Column).MergedRanges)
            {
                var start = mergeRange.AddressStart;
                var end = mergeRange.AddressEnd;
                if (cell.Row >= start.RowIndex && cell.Row <= end.RowIndex &&
                    cell.Column >= start.ColumnIndex && cell.Column <= end.ColumnIndex)
                    return new WorksheetSelectionRange(start.RowIndex, end.RowIndex, start.ColumnIndex, end.ColumnIndex);
            }
        }

        return new WorksheetSelectionRange(cell.Row, cell.Row, cell.Column, cell.Column);
    }

    private static bool IsWithinPreview(WorksheetPreviewReader reader, PreviewCellAddress address) =>
        address.Row >= 0 && address.Row < reader.RowCount && address.Column >= 0 && address.Column < reader.ColumnCount;

    internal bool RaiseWorksheetContext(Point? position)
    {
        if (WorksheetContextRequested is not { } handler || SelectedWorksheet is not { } sheet ||
            _activeCell is not { } address || SelectionKind == WorksheetSelectionKind.None)
            return false;

        handler(this, new WorksheetContextRequestedEventArgs(sheet, SelectionKind, address.Row, address.Column, _selectedRanges, position));
        return true;
    }

    private bool CanSelect(WorksheetSelectionKind kind, PreviewCellAddress address)
    {
        if (_selectionPermissions is not { } permissions)
            return true;

        var locked = permissions.HasFlag(ExcelWorksheetAllowedActions.SelectLockedCells);
        var unlocked = permissions.HasFlag(ExcelWorksheetAllowedActions.SelectUnlockedCells);
        if (kind != WorksheetSelectionKind.Cell)
            return locked && unlocked;
        if (locked == unlocked)
            return locked;

        try
        {
            return Workbook!.LookupCellIsLocked(SelectedWorksheet!, address.Row, address.Column) ? locked : unlocked;
        }
        catch (Exception ex) when (IsPreviewException(ex))
        {
            return false;
        }
    }

    private bool CanRetainSelection(WorksheetPreviewReader reader)
    {
        if (_activeCell is not { } active || _selectionAnchor is not { } anchor || _selectionFocus is not { } focus ||
            !IsWithinPreview(reader, active) || !IsWithinPreview(reader, anchor) || !IsWithinPreview(reader, focus) ||
            !CanSelect(SelectionKind, active))
            return false;

        if (SelectionKind == WorksheetSelectionKind.Cell)
        {
            try
            {
                return _selectedRanges.Count == 1 && _selectedRanges[0] == ReadSelectedCellRange(reader, active);
            }
            catch (Exception ex) when (IsPreviewException(ex))
            {
                return false;
            }
        }

        return _selectedRanges.All(range =>
            (range.LastRow < reader.RowCount || (range.FirstRow == 0 && range.LastRow == FullGridRows - 1)) &&
            (range.LastColumn < reader.ColumnCount || (range.FirstColumn == 0 && range.LastColumn == FullGridColumns - 1)));
    }

    private void SetSelection(WorksheetSelectionKind kind, PreviewCellAddress? active, PreviewCellAddress? anchor,
        PreviewCellAddress? focus, IReadOnlyList<WorksheetSelectionRange> ranges)
    {
        var oldKind = _selectionKind;
        var oldAddress = _activeCellAddress;
        var oldRanges = _selectedRanges;
        _pickInitialCell = false;
        _activeCell = active;
        _selectionAnchor = anchor;
        _selectionFocus = focus;
        _selectionKind = kind;
        _activeCellAddress = active is { } cell ? ExcelCell.LocalCellAddress(cell.Row, cell.Column) : null;
        if (!oldRanges.SequenceEqual(ranges))
            _selectedRanges = ranges;

        if (oldKind != kind)
            RaisePropertyChanged(SelectionKindProperty, oldKind, kind);
        if (oldAddress != _activeCellAddress)
            RaisePropertyChanged(ActiveCellAddressProperty, oldAddress, _activeCellAddress);
        if (!ReferenceEquals(oldRanges, _selectedRanges))
            RaisePropertyChanged(SelectedRangesProperty, oldRanges, _selectedRanges);

        _surface.InvalidateVisual();
        UpdateStatus();
    }

    private void ClearSelection() => SetSelection(WorksheetSelectionKind.None, null, null, null,
        Array.Empty<WorksheetSelectionRange>());
}
