using System.Globalization;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Input.Platform;
using CompuMaster.Excel.Avalonia;
using CompuMaster.Excel.ExcelOps;
using static SpreadsheetPreviewSample.DemoText;

namespace SpreadsheetPreviewSample;

internal sealed partial class WorkbookWindow
{
    private const int ExcelRowCount = 1_048_576;
    private const int ExcelColumnCount = 16_384;

    private void OnWorksheetContextRequested(object? sender, WorksheetContextRequestedEventArgs request)
    {
        if (_busy || _document is not { } document) return;
        var sheet = request.WorksheetName;
        var menu = new ContextMenu { Placement = request.Position is null ? PlacementMode.Center : PlacementMode.Pointer };
        switch (request.Kind)
        {
            case WorksheetSelectionKind.Cell:
                var address = ExcelCell.LocalCellAddress(request.RowIndex, request.ColumnIndex);
                var editable = document.CanEditCell(sheet, address);
                var formatAllowed = document.AllowsFormatting(sheet, ExcelWorksheetAllowedActions.FormatCells);
                AddContextGroup(menu,
                    ContextAction(WorkbookCommand.CopyCell, "CopyCell", () => CopyCellAsync(sheet, address)),
                    ContextAction(WorkbookCommand.PasteCell, "PasteCell", () => PasteCellAsync(sheet, address), editable),
                    ContextAction(WorkbookCommand.ClearCell, "ClearCell", () => WriteContextCell(sheet, address, ""), editable));
                AddContextGroup(menu,
                    ContextAction(WorkbookCommand.FormatCell, "FormatCellsMenu", () => FormatCellAsync(sheet, address), formatAllowed));
                break;
            case WorksheetSelectionKind.Row or WorksheetSelectionKind.Column:
                AddDimensionActions(menu, document, request);
                break;
            case WorksheetSelectionKind.Range or WorksheetSelectionKind.MultipleRanges:
                AddContextGroup(menu, ContextAction(WorkbookCommand.FormatCell, "FormatCellsMenu",
                    () => FormatRangeAsync(sheet, request.SelectedRanges), document.CanFormatSelection(sheet, request.SelectedRanges)));
                break;
            case WorksheetSelectionKind.Worksheet:
                AddContextGroup(menu,
                    ContextAction(WorkbookCommand.ProtectWorksheet, "WorksheetProtectionMenu", () => EditWorksheetProtectionAsync(sheet)));
                break;
            default:
                return;
        }

        if (menu.Items.Count == 0) return;
        _preview.ContextMenu = menu;
        menu.Closed += (_, _) =>
        {
            if (ReferenceEquals(_preview.ContextMenu, menu)) _preview.ContextMenu = null;
        };
        menu.Open(_preview);
    }

    private void AddDimensionActions(ContextMenu menu, DemoWorkbook document, WorksheetContextRequestedEventArgs request)
    {
        var isRow = request.Kind == WorksheetSelectionKind.Row;
        var sheet = request.WorksheetName;
        var index = isRow ? request.RowIndex : request.ColumnIndex;
        var allowed = document.AllowsFormatting(sheet, isRow ? ExcelWorksheetAllowedActions.FormatRows : ExcelWorksheetAllowedActions.FormatColumns);
        AddContextGroup(menu, ContextAction(
            isRow ? WorkbookCommand.ResizeRows : WorkbookCommand.ResizeColumns,
            isRow ? "RowHeightMenu" : "ColumnWidthMenu", () => ResizeDimensionAsync(sheet, index, isRow), allowed));
        AddContextGroup(menu,
            ContextAction(isRow ? WorkbookCommand.HideRows : WorkbookCommand.HideColumns, isRow ? "HideRow" : "HideColumn", () =>
            {
                if (!TryCommitEdit()) return;
                SetDimensionHidden(document, sheet, index, isRow, hidden: true);
            }, allowed),
            ContextAction(isRow ? WorkbookCommand.ShowRows : WorkbookCommand.ShowColumns,
                isRow ? "UnhideRowMenu" : "UnhideColumnMenu", () => UnhideDimensionAsync(sheet, index, isRow), allowed));
    }

    private static void AddContextGroup(ContextMenu menu, params MenuItem?[] items)
    {
        var needsSeparator = menu.Items.Count > 0;
        foreach (var item in items)
        {
            if (item is null) continue;
            if (needsSeparator)
            {
                menu.Items.Add(new Separator());
                needsSeparator = false;
            }
            menu.Items.Add(item);
        }
    }

    private MenuItem? ContextAction(WorkbookCommand id, string caption, System.Action action, bool enabled)
    {
        return ContextAction(id, caption, () =>
        {
            action();
            return Task.CompletedTask;
        }, enabled);
    }

    private async Task CopyCellAsync(string sheet, string address)
    {
        if (_document is not { } document || Clipboard is not { } clipboard || !TryCommitEdit()) return;
        await clipboard.SetTextAsync(document.GetCellInput(sheet, address));
    }

    private MenuItem? ContextAction(WorkbookCommand id, string caption, Func<Task> command, bool enabled = true)
    {
        if (!_commandOptions.IsVisible(id, WorkbookCommandSurface.ContextMenu)) return null;

        var item = Action(id, Get(caption), command, WorkbookCommandSurface.ContextMenu);
        if (!enabled) item.IsEnabled = false;
        return item;
    }

    private async Task PasteCellAsync(string sheet, string address)
    {
        if (Clipboard is not { } clipboard) return;
        var input = await clipboard.TryGetTextAsync();
        if (string.IsNullOrEmpty(input)) return;
        var value = input.EndsWith("\r\n", StringComparison.Ordinal) ? input[..^2] :
            input.EndsWith('\r') || input.EndsWith('\n') ? input[..^1] : input;
        if (value.Length > 32_767 || value.AsSpan().IndexOfAny('\t', '\r', '\n') >= 0)
            throw new InvalidOperationException(Get("PasteSingleCellOnly"));
        WriteContextCell(sheet, address, value);
    }

    private void WriteContextCell(string sheet, string address, string input)
    {
        if (_document is not { } document || !TryCommitEdit()) return;
        var calculationError = document.SetCellInput(sheet, address, input);
        RefreshSheetEditor();
        if (calculationError is not null)
            SetMessage(string.Format(Get("FormulaCalculationFailed"), calculationError));
    }

    private async Task ResizeDimensionAsync(string sheet, int index, bool isRow)
    {
        if (_document is not { } document || !TryCommitEdit()) return;
        var value = isRow ? document.GetRowHeight(sheet, index) ?? 15 : document.GetColumnWidth(sheet, index) ?? 8.43;
        var culture = CultureInfo.CurrentCulture;
        var input = await WorkbookDialogs.TextAsync(this, Get(isRow ? "RowHeight" : "ColumnWidth"),
            Get(isRow ? "RowHeightLabel" : "ColumnWidthLabel"), value.ToString(culture));
        if (input is null) return;
        var max = isRow ? 409 : 255;
        if (!double.TryParse(input, NumberStyles.Float, culture, out var size) || !double.IsFinite(size) || size < 0 || size > max)
            throw new ArgumentException(string.Format(culture, Get("InvalidDimensionSize"), max));
        if (isRow) document.SetRowHeight(sheet, index, size);
        else document.SetColumnWidth(sheet, index, size);
        RefreshSheetEditor();
    }

    private async Task UnhideDimensionAsync(string sheet, int index, bool isRow)
    {
        if (_document is not { } document || !TryCommitEdit()) return;
        var nearby = index == 0 ? 1 : index - 1;
        var input = await WorkbookDialogs.TextAsync(this, Get(isRow ? "UnhideRow" : "UnhideColumn"),
            Get(isRow ? "RowToUnhide" : "ColumnToUnhide"), DimensionLabel(nearby, isRow));
        if (input is null) return;
        var requested = ParseDimension(input, isRow);
        if (requested < 0) throw new ArgumentException(Get(isRow ? "InvalidRowNumber" : "InvalidColumnName"));
        SetDimensionHidden(document, sheet, requested, isRow, hidden: false);
    }

    private static int ParseDimension(string value, bool isRow)
    {
        if (isRow)
            return int.TryParse(value, NumberStyles.None, CultureInfo.CurrentCulture, out var row) && row is >= 1 and <= ExcelRowCount
                ? row - 1 : -1;

        var upper = value.ToUpperInvariant();
        if (upper.Length is < 1 or > 3 || upper.Any(character => character is < 'A' or > 'Z')) return -1;
        var column = ExcelCell.CalculateColumnIndex(upper);
        return column < ExcelColumnCount ? column : -1;
    }

    private void SetDimensionHidden(DemoWorkbook document, string sheet, int index, bool isRow, bool hidden)
    {
        if (isRow) document.SetRowHidden(sheet, index, hidden);
        else document.SetColumnHidden(sheet, index, hidden);
        RefreshSheetEditor();
    }

    private async Task FormatCellAsync(string sheet, string address)
    {
        if (_document is not { } document || !TryCommitEdit()) return;
        var protection = document.GetWorksheetProtectionOptions(sheet);
        var previous = document.GetCellFormatting(sheet, address);
        var current = new CellFormatOptions(previous.NumberFormat ?? "General", previous.Bold == true,
            previous.Italic == true, previous.WrapText == true, document.IsCellLocked(sheet, address));
        var edited = await WorkbookDialogs.EditFormatAsync(this, address, current, allowLockChanges: !protection.Protected);
        if (edited is null || edited == current) return;

        try
        {
            if (edited.NumberFormat != current.NumberFormat || edited.Bold != current.Bold ||
                edited.Italic != current.Italic || edited.WrapText != current.WrapText)
            {
                document.SetCellFormatting(sheet, address, new ExcelCellFormatting
                {
                    NumberFormat = edited.NumberFormat != current.NumberFormat ? edited.NumberFormat : null,
                    Bold = edited.Bold != current.Bold ? edited.Bold : null,
                    Italic = edited.Italic != current.Italic ? edited.Italic : null,
                    WrapText = edited.WrapText != current.WrapText ? edited.WrapText : null,
                });
            }
            if (edited.Locked != current.Locked) document.SetCellLocked(sheet, address, edited.Locked);
        }
        finally
        {
            RefreshSheetEditor();
        }
    }

    private bool IsCellRangeSelected => _preview.SelectionKind is WorksheetSelectionKind.Range or WorksheetSelectionKind.MultipleRanges;

    private Task FormatActiveSelectionAsync()
    {
        if (!_commandOptions.IsAllowed(WorkbookCommand.FormatCell)) return Task.CompletedTask;
        if (SelectedCell is { } cell) return FormatCellAsync(cell.Sheet, cell.Address);
        return IsCellRangeSelected && _preview.SelectedWorksheet is { } sheet
            ? FormatRangeAsync(sheet, _preview.SelectedRanges)
            : Task.CompletedTask;
    }

    private async Task FormatRangeAsync(string sheet, IReadOnlyList<WorksheetSelectionRange> ranges)
    {
        if (_document is not { } document || !document.CanFormatSelection(sheet, ranges) || !TryCommitEdit()) return;
        var formatting = await WorkbookDialogs.EditRangeFormatAsync(this);
        if (formatting is null) return;
        document.SetSelectionFormatting(sheet, ranges, formatting);
        RefreshSheetEditor();
    }

    private async Task EditWorksheetProtectionAsync(string sheet)
    {
        if (_document is not { } document || !TryCommitEdit()) return;
        var (enabled, selectLocked, selectUnlocked) = document.GetWorksheetProtectionOptions(sheet);
        var current = new WorksheetProtectionOptions(enabled, selectLocked, selectUnlocked);
        var edited = await WorkbookDialogs.EditProtectionAsync(this, sheet, current);
        if (edited is null || edited == current) return;
        document.SetWorksheetProtection(sheet, edited.Protected, edited.SelectLocked, edited.SelectUnlocked);
        RefreshSheetEditor();
    }

    private async Task EditWorkbookProtectionAsync()
    {
        if (_document is not { } document || !TryCommitEdit()) return;
        var locked = document.WorkbookStructureLocked;
        var prompt = Get(locked ? "RemoveWorkbookProtectionQuestion" : "ProtectWorkbookStructureQuestion");
        var action = Get(locked ? "RemoveWorkbookProtection" : "ProtectWorkbookStructure");
        var choice = await WorkbookDialogs.ConfirmAsync(this, Get("WorkbookProtection"), prompt,
            (action, DocumentChoice.Apply));
        if (choice == DocumentChoice.Apply) document.SetWorkbookStructureLocked(!locked);
    }

    private async Task EditWorksheetTabColorAsync(string sheet)
    {
        if (_document is not { } document || !TryCommitEdit()) return;
        var current = document.GetWorksheetTabDisplayColor(sheet);
        var selected = await WorkbookDialogs.EditTabColorAsync(this, sheet, current);
        if (selected is null) return;
        document.ChangeWorksheetTabColor(sheet, selected.Color);
        _preview.Refresh();
    }

    private void RefreshSheetEditor()
    {
        _preview.Refresh();
        LoadSelection(force: true);
    }

    private void UpdateStatus()
    {
        _status.Text = Get(WorkbookStatusKey());
        var label = SelectionLabel();
        _selectionStatus.Text = _preview.SelectionKind switch
        {
            WorksheetSelectionKind.Row => string.Format(Get("SelectedRowStatus"), label),
            WorksheetSelectionKind.Column => string.Format(Get("SelectedColumnStatus"), label),
            WorksheetSelectionKind.Worksheet => Get("SelectedSheetStatus"),
            WorksheetSelectionKind.Range => string.Format(Get("SelectedRangeStatus"), label),
            WorksheetSelectionKind.MultipleRanges => string.Format(Get("SelectedMultipleRangesStatus"), _preview.SelectedRanges.Count),
            _ => "",
        };
        if (!HasPendingEdit && _preview.SelectionKind != WorksheetSelectionKind.Cell && !_address.IsFocused)
            _address.Text = label;
    }

    private string WorkbookStatusKey()
    {
        if (_document is not { } document) return "NoWorkbookStatus";
        if (HasPendingEdit) return "EditingStatus";
        if (document.IsReadOnly) return "ReadOnlyStatus";
        var sheetProtected = _preview.SelectedWorksheet is { } sheet && document.Workbook.IsProtectedSheet(sheet);
        return (document.WorkbookStructureLocked, sheetProtected) switch
        {
            (true, true) => "ProtectedWorkbookAndSheetStatus",
            (true, false) => "ProtectedWorkbookStatus",
            (false, true) => "ProtectedSheetStatus",
            _ => "ReadyStatus",
        };
    }

    private string SelectionLabel()
    {
        if (_preview.SelectedWorksheet is not { } sheet || _preview.ActiveCellAddress is not { } address)
            return "";
        if (_preview.SelectionKind == WorksheetSelectionKind.Cell) return address;
        if (_preview.SelectionKind == WorksheetSelectionKind.Worksheet) return Get("WorksheetSelectionName");
        if (IsCellRangeSelected && _preview.SelectedRanges.Count > 0) return RangeLabel(_preview.SelectedRanges[0]);
        var cell = new ExcelCell(sheet, address, ExcelCell.ValueTypes.All);
        return _preview.SelectionKind switch
        {
            WorksheetSelectionKind.Row => DimensionLabel(cell.RowIndex, isRow: true),
            WorksheetSelectionKind.Column => DimensionLabel(cell.ColumnIndex, isRow: false),
            _ => "",
        };
    }

    private static string DimensionLabel(int index, bool isRow) => isRow
        ? (index + 1).ToString(CultureInfo.CurrentCulture)
        : ExcelCell.LocalCellAddress(0, index)[..^1];

    private static string RangeLabel(WorksheetSelectionRange range)
    {
        var first = ExcelCell.LocalCellAddress(range.FirstRow, range.FirstColumn);
        var last = ExcelCell.LocalCellAddress(range.LastRow, range.LastColumn);
        return first == last ? first : $"{first}:{last}";
    }
}
