using System.Globalization;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Media;
using Avalonia.Media.TextFormatting;
using CompuMaster.Excel.ExcelOps;

namespace CompuMaster.Excel.Avalonia;

internal sealed class WorksheetPreviewGrid : Control
{
    internal const double ColumnHeaderHeight = 24;
    internal const double RowHeaderWidth = 56;

    private const int MaxDrawnTextLength = 4096;
    private static readonly IBrush DarkBackground = Brush.Parse("#1E2229");
    private static readonly IBrush DarkHeader = Brush.Parse("#2B313A");
    private static readonly IBrush DarkGridLine = Brush.Parse("#414953");
    private static readonly IBrush DarkSelection = Brush.Parse("#74AAFF");
    private static readonly IBrush LightHeader = Brush.Parse("#F2F4F7");
    private static readonly IBrush LightGridLine = Brush.Parse("#D8DDE5");
    private static readonly IBrush LightSelection = Brush.Parse("#1467BF");
    private static readonly Vector CellOrigin = new(RowHeaderWidth, ColumnHeaderHeight);
    private static readonly Geometry SelectAllMarker = Geometry.Parse("M40,18 L50,8 L50,18 Z");

    private readonly WorksheetPreviewControl _owner;
    private WorksheetPreviewViewport? _viewport;
    private SelectionDrag? _drag;

    private sealed class SelectionDrag(IPointer pointer, PreviewCellAddress origin, IReadOnlyList<WorksheetSelectionRange> preceding)
    {
        internal IPointer Pointer { get; } = pointer;
        internal PreviewCellAddress Origin { get; } = origin;
        internal PreviewCellAddress End { get; set; } = origin;
        internal IReadOnlyList<WorksheetSelectionRange> Preceding { get; } = preceding;
    }

    internal WorksheetPreviewGrid(WorksheetPreviewControl owner)
    {
        _owner = owner;
        Focusable = true;
        ClipToBounds = true;
        ContextRequested += HandleContextRequested;
    }

    internal void SetViewport(WorksheetPreviewViewport? viewport)
    {
        if (viewport is null && _drag is { } drag)
            EndDrag(drag);
        _viewport = viewport;
        InvalidateVisual();
    }

    internal bool HasRow(int row) => _viewport?.HasRow(row) == true;
    internal bool HasColumn(int column) => _viewport?.HasColumn(column) == true;
    internal PreviewMerge? GetMerge(PreviewCellAddress address) => _viewport?.GetMerge(address);
    internal OpenXmlWorksheetPreviewCell? GetCell(PreviewCellAddress address) =>
        _viewport?.GetCell(_viewport.GetMerge(address)?.Anchor ?? address);

    /// <inheritdoc/>
    public override void Render(DrawingContext context)
    {
        base.Render(context);
        var client = new Rect(Bounds.Size);
        var dark = _owner.IsDarkTheme;
        var background = _owner.Background ?? (dark ? DarkBackground : Brushes.White);
        var foreground = _owner.Foreground ?? (dark ? Brushes.White : Brushes.Black);
        var gridBrush = _owner.GridLineBrush ?? (dark ? DarkGridLine : LightGridLine);
        var gridPen = new Pen(gridBrush, 1);
        var selectionPen = new Pen(_owner.SelectionBrush ?? AccentBrush(dark), 2);
        context.DrawRectangle(background, null, client);
        if (_viewport is not { } viewport || _owner.Worksheet is not { } sheet ||
            client.Width <= RowHeaderWidth || client.Height <= ColumnHeaderHeight)
            return;

        var body = new Rect(RowHeaderWidth, ColumnHeaderHeight,
            client.Width - RowHeaderWidth, client.Height - ColumnHeaderHeight);
        using (context.PushClip(body))
        {
            var cellGridPen = sheet.ShowGridLines ? gridPen : null;
            if (cellGridPen is not null)
                DrawGridLines(context, viewport, body, cellGridPen);

            foreach (var (position, cell) in viewport.Cells)
            {
                if (viewport.GetMerge(position) is null && viewport.GetCellBounds(position) is { } bounds)
                    DrawCell(context, bounds.Translate(CellOrigin), cell, foreground, null, cellGridPen);
            }

            foreach (var merge in viewport.Merges)
                DrawCell(context, merge.Bounds.Translate(CellOrigin), viewport.GetCell(merge.Anchor),
                    foreground, background, cellGridPen);

            DrawFreezeLines(context, viewport, body, sheet, gridBrush);
            DrawActiveSelection(context, viewport, selectionPen);
        }

        DrawHeaders(context, viewport, client, dark ? DarkHeader : LightHeader, foreground, gridPen, selectionPen.Brush);
    }

    private void DrawActiveSelection(DrawingContext context, WorksheetPreviewViewport viewport, Pen pen)
    {
        if (_owner.SelectionKind == WorksheetSelectionKind.Cell)
        {
            if (_owner.ActiveCell is { } active && viewport.GetCellBounds(active) is { } cell)
                DrawSelectionOutline(context, cell.Translate(CellOrigin), pen);
            return;
        }

        foreach (var range in _owner.SelectedRanges)
        {
            if (VisibleExtent(viewport.Rows, range.FirstRow, range.LastRow) is not { } rows ||
                VisibleExtent(viewport.Columns, range.FirstColumn, range.LastColumn) is not { } columns)
                continue;

            var bounds = new Rect(columns.Start, rows.Start, columns.End - columns.Start, rows.End - rows.Start)
                .Translate(CellOrigin);
            TintSelection(context, bounds, pen.Brush);
            DrawSelectionOutline(context, bounds, pen);
        }
    }

    private static (double Start, double End)? VisibleExtent(IReadOnlyList<PreviewAxisCell> axis, int first, int last)
    {
        (double Start, double End)? extent = null;
        foreach (var cell in axis)
        {
            if (cell.Index >= first && cell.Index <= last)
                extent = (extent?.Start ?? cell.Offset, cell.End);
        }
        return extent;
    }

    private static void DrawSelectionOutline(DrawingContext context, Rect bounds, Pen pen) =>
        context.DrawRectangle(null, pen, bounds.Deflate(1));

    private static void TintSelection(DrawingContext context, Rect bounds, IBrush? brush)
    {
        using (context.PushOpacity(0.16))
            context.DrawRectangle(brush, null, bounds);
    }

    private IBrush AccentBrush(bool dark) =>
        _owner.TryFindResource("SystemAccentColor", _owner.ActualThemeVariant, out var value) && value is Color color
            ? new SolidColorBrush(color)
            : dark ? DarkSelection : LightSelection;

    private static void DrawGridLines(DrawingContext context, WorksheetPreviewViewport viewport, Rect body, Pen pen)
    {
        if (viewport.Rows.Count == 0 || viewport.Columns.Count == 0)
            return;

        double right = Math.Min(body.Right, CellOrigin.X + viewport.Columns[^1].End);
        double bottom = Math.Min(body.Bottom, CellOrigin.Y + viewport.Rows[^1].End);
        foreach (var row in viewport.Rows)
            context.DrawLine(pen, new Point(body.Left, row.End + CellOrigin.Y), new Point(right, row.End + CellOrigin.Y));
        foreach (var column in viewport.Columns)
            context.DrawLine(pen, new Point(column.End + CellOrigin.X, body.Top), new Point(column.End + CellOrigin.X, bottom));
    }

    private static void DrawFreezeLines(DrawingContext context, WorksheetPreviewViewport viewport, Rect body,
        OpenXmlWorksheetPreviewInfo sheet, IBrush brush)
    {
        var pen = new Pen(brush, 2);
        var frozenRow = viewport.Rows.LastOrDefault(row => row.Index < sheet.FrozenRows);
        var frozenColumn = viewport.Columns.LastOrDefault(column => column.Index < sheet.FrozenColumns);
        if (frozenRow.Length > 0 && viewport.Rows[^1].Index >= sheet.FrozenRows)
            context.DrawLine(pen, new Point(body.Left, CellOrigin.Y + frozenRow.End),
                new Point(body.Right, CellOrigin.Y + frozenRow.End));
        if (frozenColumn.Length > 0 && viewport.Columns[^1].Index >= sheet.FrozenColumns)
            context.DrawLine(pen, new Point(CellOrigin.X + frozenColumn.End, body.Top),
                new Point(CellOrigin.X + frozenColumn.End, body.Bottom));
    }

    private void DrawCell(DrawingContext context, Rect bounds, OpenXmlWorksheetPreviewCell? cell,
        IBrush defaultForeground, IBrush? defaultBackground, Pen? gridPen)
    {
        var fill = ToBrush(cell?.BackgroundColor) ?? defaultBackground;
        if (fill is not null)
            context.DrawRectangle(fill, gridPen, bounds);
        if (cell is null)
            return;

        var formatting = cell.Formatting;
        if (formatting is not null)
        {
            DrawBorder(context, formatting.LeftBorder, bounds.TopLeft, bounds.BottomLeft, defaultForeground);
            DrawBorder(context, formatting.TopBorder, bounds.TopLeft, bounds.TopRight, defaultForeground);
            DrawBorder(context, formatting.RightBorder, bounds.TopRight, bounds.BottomRight, defaultForeground);
            DrawBorder(context, formatting.BottomBorder, bounds.BottomLeft, bounds.BottomRight, defaultForeground);
        }

        var foreground = ToBrush(cell.ForegroundColor) ?? defaultForeground;
        if (cell.IsFormulaResultMissing)
            DrawText(context, "…", bounds, foreground, formatting);
        else if (!string.IsNullOrEmpty(cell.Text))
            DrawText(context, cell.Text, bounds, foreground, formatting);
    }

    private static void DrawBorder(DrawingContext context, ExcelCellBorder? border, Point start, Point end, IBrush fallback)
    {
        if (border is null || border.Style == ExcelBorderLineStyle.None)
            return;

        var (thickness, dash) = border.Style switch
        {
            ExcelBorderLineStyle.Hair => (0.5, (IDashStyle?)null),
            ExcelBorderLineStyle.Medium or ExcelBorderLineStyle.Double => (2, null),
            ExcelBorderLineStyle.Thick => (3, null),
            ExcelBorderLineStyle.Dashed => (1, DashStyle.Dash),
            ExcelBorderLineStyle.MediumDashed => (2, DashStyle.Dash),
            ExcelBorderLineStyle.Dotted => (1, DashStyle.Dot),
            ExcelBorderLineStyle.DashDot => (1, DashStyle.DashDot),
            _ => (1, null),
        };
        context.DrawLine(new Pen(ToBrush(border.Color) ?? fallback, thickness, dash), start, end);
    }

    private void DrawHeaders(DrawingContext context, WorksheetPreviewViewport viewport, Rect client,
        IBrush background, IBrush foreground, Pen pen, IBrush? selectionBrush)
    {
        var columns = new Rect(RowHeaderWidth, 0, client.Width - RowHeaderWidth, ColumnHeaderHeight);
        var rows = new Rect(0, ColumnHeaderHeight, RowHeaderWidth, client.Height - ColumnHeaderHeight);
        var corner = new Rect(0, 0, RowHeaderWidth, ColumnHeaderHeight);
        var kind = _owner.SelectionKind;
        var ranges = _owner.SelectedRanges;
        context.DrawRectangle(background, pen, corner);
        if (kind == WorksheetSelectionKind.Worksheet)
            TintSelection(context, corner, selectionBrush);
        using (context.PushOpacity(0.52))
            context.DrawGeometry(foreground, null, SelectAllMarker);
        context.DrawRectangle(background, pen, columns);
        context.DrawRectangle(background, pen, rows);
        using (context.PushClip(columns))
        {
            foreach (var column in viewport.Columns)
            {
                var header = new Rect(column.Offset + CellOrigin.X, 0, column.Length, ColumnHeaderHeight);
                if (kind is not (WorksheetSelectionKind.Cell or WorksheetSelectionKind.Row) &&
                    ranges.Any(range => range.FirstColumn <= column.Index && column.Index <= range.LastColumn))
                    TintSelection(context, header, selectionBrush);
                context.DrawRectangle(null, pen, header);
                DrawText(context, ExcelCell.LocalCellAddress(0, column.Index)[..^1], header, foreground, centered: true);
            }
        }

        using (context.PushClip(rows))
        {
            foreach (var row in viewport.Rows)
            {
                var header = new Rect(0, row.Offset + CellOrigin.Y, RowHeaderWidth, row.Length);
                if (kind is not (WorksheetSelectionKind.Cell or WorksheetSelectionKind.Column) &&
                    ranges.Any(range => range.FirstRow <= row.Index && row.Index <= range.LastRow))
                    TintSelection(context, header, selectionBrush);
                context.DrawRectangle(null, pen, header);
                DrawText(context, (row.Index + 1).ToString(CultureInfo.CurrentCulture), header, foreground, centered: true);
            }
        }
    }

    private void DrawText(DrawingContext context, string value, Rect bounds, IBrush brush,
        ExcelCellFormatting? formatting = null, bool centered = false)
    {
        var textBounds = bounds.Deflate(new Thickness(3, 1));
        if (textBounds.Width <= 0 || textBounds.Height <= 0)
            return;

        if (value.Length > MaxDrawnTextLength)
        {
            var count = char.IsHighSurrogate(value[MaxDrawnTextLength - 1]) ? MaxDrawnTextLength - 1 : MaxDrawnTextLength;
            value = value[..count] + "…";
        }

        var fontName = formatting?.FontName;
        var fontFamily = !string.IsNullOrWhiteSpace(fontName) && !fontName.Contains('#')
            ? new FontFamily(fontName)
            : _owner.FontFamily;
        var typeface = new Typeface(fontFamily, formatting?.Italic == true ? FontStyle.Italic : FontStyle.Normal,
            formatting?.Bold == true ? FontWeight.Bold : FontWeight.Normal);
        var fontSize = formatting?.FontSize is { } points && double.IsFinite(points)
            ? Math.Clamp(points * 4 / 3, 1, 400)
            : _owner.FontSize;
        var alignment = (centered, formatting?.HorizontalAlignment) switch
        {
            (true, _) or (_, ExcelHorizontalAlignment.Center) => TextAlignment.Center,
            (_, ExcelHorizontalAlignment.Right) => TextAlignment.Right,
            (_, ExcelHorizontalAlignment.Justify) => TextAlignment.Justify,
            _ => TextAlignment.Left,
        };
        var wraps = formatting?.WrapText == true;
        // TextLayout keeps the first line when the font line is taller than the cell's text area.
        using var text = new TextLayout(value, typeface, fontSize, brush, textAlignment: alignment,
            textWrapping: wraps ? TextWrapping.WrapWithOverflow : TextWrapping.NoWrap,
            textTrimming: TextTrimming.CharacterEllipsis, maxWidth: textBounds.Width,
            maxHeight: textBounds.Height, maxLines: wraps ? 0 : 1);

        var freeHeight = Math.Max(0, textBounds.Height - text.Height);
        var y = textBounds.Y + ((centered, formatting?.VerticalAlignment) switch
        {
            (true, _) or (_, ExcelVerticalAlignment.Center) => freeHeight / 2,
            (_, ExcelVerticalAlignment.Top or ExcelVerticalAlignment.Justify) => 0,
            _ => freeHeight,
        });
        using (context.PushClip(textBounds))
            text.Draw(context, new Point(textBounds.X, y));
    }

    private static IBrush? ToBrush(System.Drawing.Color? color) => color is { IsEmpty: false } value
        ? new SolidColorBrush(Color.FromArgb(value.A, value.R, value.G, value.B))
        : null;

    /// <inheritdoc/>
    protected override void OnPointerPressed(PointerPressedEventArgs e)
    {
        base.OnPointerPressed(e);
        if (e.Handled || _drag is not null ||
            e.GetCurrentPoint(this).Properties.PointerUpdateKind != PointerUpdateKind.LeftButtonPressed ||
            HitTestSelection(e.GetPosition(this)) is not { } target)
            return;

        var gestures = _owner.CommandOptions.WorksheetMouseSelectionGestures;
        IReadOnlyList<WorksheetSelectionRange> preceding = Array.Empty<WorksheetSelectionRange>();
        if (e.KeyModifiers == KeyModifiers.Control && target.Kind == WorksheetSelectionKind.Cell &&
            gestures.HasFlag(WorksheetMouseSelectionGesture.AddWithControl))
        {
            preceding = _owner.SelectedRanges;
            if (!_owner.TrySelectRange(target.Address, target.Address, preceding))
                return;
        }
        else if (e.KeyModifiers != KeyModifiers.None || !_owner.TryActivateSelection(target.Kind, target.Address))
        {
            return;
        }

        if (target.Kind == WorksheetSelectionKind.Cell && gestures.HasFlag(WorksheetMouseSelectionGesture.DragRange))
        {
            _drag = new SelectionDrag(e.Pointer, target.Address, preceding);
            e.Pointer.Capture(this);
        }
        Focus();
        e.Handled = true;
    }

    /// <inheritdoc/>
    protected override void OnPointerMoved(PointerEventArgs e)
    {
        base.OnPointerMoved(e);
        if (!e.Handled && _drag is { } drag && drag.Pointer == e.Pointer)
        {
            UpdateDrag(drag, e.GetPosition(this));
            e.Handled = true;
        }
    }

    /// <inheritdoc/>
    protected override void OnPointerReleased(PointerReleasedEventArgs e)
    {
        base.OnPointerReleased(e);
        if (_drag is not { } drag || drag.Pointer != e.Pointer || e.InitialPressMouseButton != MouseButton.Left)
            return;

        UpdateDrag(drag, e.GetPosition(this));
        EndDrag(drag);
        e.Handled = true;
    }

    /// <inheritdoc/>
    protected override void OnPointerCaptureLost(PointerCaptureLostEventArgs e)
    {
        if (_drag?.Pointer == e.Pointer)
            _drag = null;
        base.OnPointerCaptureLost(e);
    }

    private void UpdateDrag(SelectionDrag drag, Point point)
    {
        if (HitTestSelection(point) is { Kind: WorksheetSelectionKind.Cell, Address: var end } &&
            end != drag.End && _owner.TrySelectRange(drag.Origin, end, drag.Preceding))
            drag.End = end;
    }

    private void EndDrag(SelectionDrag drag)
    {
        _drag = null;
        if (drag.Pointer.Captured == this)
            drag.Pointer.Capture(null);
    }

    private void HandleContextRequested(object? sender, ContextRequestedEventArgs e)
    {
        if (e.Handled)
            return;

        Point? position = null;
        if (e.TryGetPosition(this, out var point))
        {
            if (HitTestSelection(point) is not { } target)
                return;

            var alreadySelected = target.Kind == WorksheetSelectionKind.Cell && _owner.IsSelected(target.Address);
            if (!alreadySelected && !_owner.TryActivateSelection(target.Kind, target.Address))
                return;

            Focus();
            position = this.TranslatePoint(point, _owner);
        }

        e.Handled = _owner.RaiseWorksheetContext(position);
    }

    private (WorksheetSelectionKind Kind, PreviewCellAddress Address)? HitTestSelection(Point point)
    {
        if (_viewport is not { } viewport || !new Rect(Bounds.Size).Contains(point) ||
            viewport.Rows.Count == 0 || viewport.Columns.Count == 0)
            return null;

        var rowHeader = point.X < RowHeaderWidth;
        var columnHeader = point.Y < ColumnHeaderHeight;
        if (rowHeader && columnHeader)
            return (WorksheetSelectionKind.Worksheet, new PreviewCellAddress(viewport.Rows[0].Index, viewport.Columns[0].Index));
        if (rowHeader)
        {
            foreach (var row in viewport.Rows)
                if (point.Y - ColumnHeaderHeight >= row.Offset && point.Y - ColumnHeaderHeight < row.End)
                    return (WorksheetSelectionKind.Row, new PreviewCellAddress(row.Index, viewport.Columns[0].Index));
            return null;
        }
        if (columnHeader)
        {
            foreach (var column in viewport.Columns)
                if (point.X - RowHeaderWidth >= column.Offset && point.X - RowHeaderWidth < column.End)
                    return (WorksheetSelectionKind.Column, new PreviewCellAddress(viewport.Rows[0].Index, column.Index));
            return null;
        }

        return viewport.HitTest(point - CellOrigin) is { } cell ? (WorksheetSelectionKind.Cell, cell) : null;
    }

    /// <inheritdoc/>
    protected override void OnPointerWheelChanged(PointerWheelEventArgs e)
    {
        base.OnPointerWheelChanged(e);
        if (_owner.ScrollBy(e.Delta, e.KeyModifiers.HasFlag(KeyModifiers.Shift)))
            e.Handled = true;
    }

    /// <inheritdoc/>
    protected override void OnKeyUp(KeyEventArgs e)
    {
        // Handle the common menu gestures on platforms whose default keymap omits them.
        if (!e.Handled && ReferenceEquals(e.Source, this) &&
            ((e.Key == Key.F10 && e.KeyModifiers == KeyModifiers.Shift) ||
             (e.Key == Key.Apps && e.KeyModifiers == KeyModifiers.None)))
            e.Handled = _owner.RaiseWorksheetContext(null);
        base.OnKeyUp(e);
    }

    /// <inheritdoc/>
    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (e.Handled)
            return;

        var shortcuts = _owner.CommandOptions.WorksheetKeyboardShortcuts;
        var shortcut = GetShortcut(e.Key, e.KeyModifiers);
        if (shortcut == WorksheetKeyboardShortcut.None || !shortcuts.HasFlag(shortcut))
            return;

        if (shortcut == WorksheetKeyboardShortcut.WorksheetSwitch)
        {
            e.Handled = _owner.TryMoveWorksheet(e.Key == Key.PageDown ? 1 : -1);
            return;
        }

        if (_owner.ActiveCell is not { } active || _owner.Worksheet is not { } sheet)
            return;

        var kind = shortcut switch
        {
            WorksheetKeyboardShortcut.SelectRow => WorksheetSelectionKind.Row,
            WorksheetKeyboardShortcut.SelectColumn => WorksheetSelectionKind.Column,
            WorksheetKeyboardShortcut.SelectWorksheet => WorksheetSelectionKind.Worksheet,
            _ => WorksheetSelectionKind.None,
        };
        if (kind != WorksheetSelectionKind.None)
        {
            e.Handled = _owner.TryActivateSelection(kind, active);
            return;
        }

        var reverse = e.KeyModifiers.HasFlag(KeyModifiers.Shift);
        var extend = reverse && shortcut is not (WorksheetKeyboardShortcut.Tab or WorksheetKeyboardShortcut.Enter);
        if (extend && !shortcuts.HasFlag(WorksheetKeyboardShortcut.ExtendSelection))
            return;

        var start = _owner.SelectionFocus ?? active;
        var pageRows = Math.Max(1, (_viewport?.Rows.Count ?? 0) - 1);
        var mergeEnd = GetMerge(start)?.End ?? start;
        PreviewCellAddress? target = e.Key switch
        {
            Key.Up => start with { Row = start.Row - 1 },
            Key.Down => start with { Row = mergeEnd.Row + 1 },
            Key.Left => start with { Column = start.Column - 1 },
            Key.Right => start with { Column = mergeEnd.Column + 1 },
            Key.Enter => start with { Row = reverse ? start.Row - 1 : mergeEnd.Row + 1 },
            Key.Tab => start with { Column = reverse ? start.Column - 1 : mergeEnd.Column + 1 },
            Key.PageUp => start with { Row = start.Row - pageRows },
            Key.PageDown => start with { Row = start.Row + pageRows },
            Key.Home when shortcut == WorksheetKeyboardShortcut.WorksheetBounds => new PreviewCellAddress(0, 0),
            Key.Home => start with { Column = 0 },
            Key.End when shortcut == WorksheetKeyboardShortcut.WorksheetBounds =>
                new PreviewCellAddress(sheet.RowCount - 1, sheet.ColumnCount - 1),
            Key.End => start with { Column = sheet.ColumnCount - 1 },
            _ => null,
        };

        if (target is not { } address)
            return;

        _owner.Navigate(address, extend);
        e.Handled = true;
    }

    private static WorksheetKeyboardShortcut GetShortcut(Key key, KeyModifiers modifiers) => (key, modifiers) switch
    {
        (Key.Up or Key.Down or Key.Left or Key.Right, KeyModifiers.None or KeyModifiers.Shift) =>
            WorksheetKeyboardShortcut.ArrowKeys,
        (Key.Tab, KeyModifiers.None or KeyModifiers.Shift) => WorksheetKeyboardShortcut.Tab,
        (Key.Enter, KeyModifiers.None or KeyModifiers.Shift) => WorksheetKeyboardShortcut.Enter,
        (Key.PageUp or Key.PageDown, KeyModifiers.Control) => WorksheetKeyboardShortcut.WorksheetSwitch,
        (Key.PageUp or Key.PageDown, KeyModifiers.None or KeyModifiers.Shift) => WorksheetKeyboardShortcut.PageNavigation,
        (Key.Home or Key.End, KeyModifiers.Control or (KeyModifiers.Control | KeyModifiers.Shift)) =>
            WorksheetKeyboardShortcut.WorksheetBounds,
        (Key.Home or Key.End, KeyModifiers.None or KeyModifiers.Shift) => WorksheetKeyboardShortcut.RowBounds,
        (Key.Space, KeyModifiers.Shift) => WorksheetKeyboardShortcut.SelectRow,
        (Key.Space, KeyModifiers.Control) => WorksheetKeyboardShortcut.SelectColumn,
        (Key.Space, KeyModifiers.Control | KeyModifiers.Shift) => WorksheetKeyboardShortcut.SelectWorksheet,
        _ => WorksheetKeyboardShortcut.None,
    };
}
