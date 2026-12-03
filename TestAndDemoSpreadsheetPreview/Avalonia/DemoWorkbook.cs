using System.Globalization;
using CompuMaster.Excel.Avalonia;
using CompuMaster.Excel.ExcelOps;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DrawingColor = System.Drawing.Color;
using static SpreadsheetPreviewSample.DemoText;

namespace SpreadsheetPreviewSample;

internal sealed class DemoWorkbook : IDisposable
{
    private const int MaximumSelectionFormatCells = 10_000;

    private readonly OpenXmlWorkbookFileFormats _fileFormats;
    private (long Length, DateTime LastWriteUtc)? _savedFile;

    private DemoWorkbook(OpenXmlExcelDataOperations workbook, OpenXmlWorkbookFileFormats fileFormats,
        OpenXmlWorkbookFileKind fileKind, string? filePath, (long, DateTime)? savedFile = null)
    {
        Workbook = workbook;
        _fileFormats = fileFormats;
        FileKind = fileKind;
        FilePath = filePath;
        _savedFile = savedFile;
    }

    internal OpenXmlExcelDataOperations Workbook { get; }
    internal OpenXmlWorkbookFileKind FileKind { get; }
    internal string? FilePath { get; private set; }
    internal bool IsDirty => Workbook.HasUnsavedChanges == true;
    internal bool IsReadOnly => FilePath is not null && Workbook.ReadOnly;
    internal bool WorkbookStructureLocked => Workbook.GetWorkbookProtection().StructureLocked;

    internal static DemoWorkbook Create(OpenXmlWorkbookFileFormats? fileFormats = null)
    {
        fileFormats ??= OpenXmlWorkbookFileFormats.OfficeAndCompuMaster;
        var kind = GetFileKind(fileFormats.DefaultExtension, fileFormats);
        var workbook = new OpenXmlExcelDataOperations(file: null, ExcelDataOperationsBase.OpenMode.CreateFile,
            EditingOptions(ExcelDataOperationsOptions.WriteProtectionMode.DefaultBehaviourOnCreateFile, fileFormats));
        return new DemoWorkbook(workbook, fileFormats, kind, filePath: null);
    }

    internal static DemoWorkbook Open(string path, OpenXmlWorkbookFileFormats? fileFormats = null)
    {
        fileFormats ??= OpenXmlWorkbookFileFormats.OfficeAndCompuMaster;
        var fullPath = Path.GetFullPath(path);
        var kind = GetFileKind(Path.GetExtension(fullPath), fileFormats);
        using var source = File.OpenRead(fullPath);
        var protection = new FileInfo(fullPath).IsReadOnly
            ? ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly
            : ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite;
        var workbook = new OpenXmlExcelDataOperations(fullPath, ExcelDataOperationsBase.OpenMode.OpenExistingFile,
            EditingOptions(protection, fileFormats));
        try
        {
            using var package = SpreadsheetDocument.Open(source, isEditable: false);
            if (package.DocumentType != GetDocumentType(kind) || workbook.HasVbaProject &&
                kind is OpenXmlWorkbookFileKind.Workbook or OpenXmlWorkbookFileKind.Template)
                throw new NotSupportedException(Get("WorkbookExtensionMismatch"));
            return new DemoWorkbook(workbook, fileFormats, kind, fullPath, ReadFileStamp(fullPath));
        }
        catch
        {
            workbook.Dispose();
            throw;
        }
    }

    internal string GetCellInput(string sheet, string address)
    {
        var cell = new ExcelCell(sheet, address, ExcelCell.ValueTypes.All);
        var formula = Workbook.LookupCellFormula(cell);
        if (formula is not null)
            return "=" + formula;

        object? value;
        try
        {
            value = Workbook.LookupCellValueAsObject(cell, FormulaCalculationMode.UseCachedValueOnly);
        }
        catch (MissingCalculatedCellValueException)
        {
            return string.Empty;
        }

        return value switch
        {
            null => string.Empty,
            string text when NeedsTextPrefix(text) => "'" + text,
            string text => text,
            bool boolean => boolean ? "TRUE" : "FALSE",
            IFormattable formattable => formattable.ToString(null, CultureInfo.CurrentCulture),
            _ => Convert.ToString(value, CultureInfo.CurrentCulture) ?? string.Empty,
        };
    }

    internal string? SetCellInput(string sheet, string address, string input)
    {
        ArgumentNullException.ThrowIfNull(input);
        var cell = new ExcelCell(sheet, address, ExcelCell.ValueTypes.All);
        var isUnchanged = input.Length == 0
            ? Workbook.IsEmptyCell(sheet, cell.RowIndex, cell.ColumnIndex)
            : string.Equals(input, GetCellInput(sheet, address), StringComparison.Ordinal);
        if (isUnchanged)
            return null;
        if (Workbook.IsProtectedSheet(sheet) && Workbook.LookupCellIsLocked(cell))
            throw new InvalidOperationException(Get("LockedCell"));

        var isFormula = input.StartsWith('=');
        if (isFormula)
            Workbook.WriteCellFormula(sheet, cell.RowIndex, cell.ColumnIndex, input, immediatelyCalculateCellValue: false);
        else if (input.Length == 0)
            Workbook.ClearCellContent(cell);
        else if (input.StartsWith('\''))
            Workbook.WriteCellValue(cell, input[1..]);
        else if (bool.TryParse(input, out var boolean))
            Workbook.WriteCellValue(cell, boolean);
        else if (TryReadNumber(input, out var number))
            Workbook.WriteCellValue(cell, number);
        else
            Workbook.WriteCellValue(cell, input);

        MarkChanged();
        if (isFormula && Workbook.AutoCalculationEnabledWorkbookSetting && !Workbook.CalculationModuleDisabled)
        {
            try
            {
                Workbook.RecalculateCell(sheet, cell.RowIndex, cell.ColumnIndex, throwExceptionOnCalculationError: false);
            }
            catch (Exception ex) when (ex is InvalidOperationException or NotSupportedException)
            {
                // The input has already been committed. The UI can keep the edit and report the calculation failure.
                return ex.Message;
            }
        }
        return null;
    }

    internal void SetWorkbookStructureLocked(bool locked)
    {
        if (WorkbookStructureLocked == locked)
            return;

        try
        {
            Workbook.SetWorkbookProtection(structureLocked: locked);
        }
        catch (NotSupportedException ex)
        {
            throw new NotSupportedException(Get("PasswordProtectedWorkbookStructure"), ex);
        }
    }

    internal void AddWorksheet(string name)
    {
        Workbook.AddSheet(name);
        MarkChanged();
    }

    internal void RenameWorksheet(string oldName, string newName)
    {
        Workbook.RenameWorksheet(oldName, newName, updateFormulasAndReferences: true);
        MarkChanged();
    }

    internal void DeleteWorksheet(string name)
    {
        var visible = Workbook.GetWorksheetPreviewNames();
        if (visible.Count == 1 && string.Equals(visible[0], name, StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException(Get("LastVisibleSheet"));
        Workbook.RemoveSheet(name);
        MarkChanged();
    }

    internal DrawingColor? GetWorksheetTabDisplayColor(string sheet) =>
        Workbook.GetWorksheetPreviewTabColors().TryGetValue(sheet, out var color) ? color : null;

    internal bool CanChangeWorksheetTabColor(string sheet) => !WorkbookStructureLocked && IsVisibleWorksheet(sheet);

    internal void ChangeWorksheetTabColor(string sheet, DrawingColor? color)
    {
        if (WorkbookStructureLocked)
            throw new InvalidOperationException(Get("TabColorProtected"));
        if (!IsVisibleWorksheet(sheet))
            throw new ArgumentException("Expected a visible worksheet.", nameof(sheet));

        ExcelStyleColor? updatedColor = null;
        if (color is { } selected)
        {
            if (selected.IsEmpty)
                throw new ArgumentException("Expected an RGB color.", nameof(color));

            var rgb = DrawingColor.FromArgb(selected.R, selected.G, selected.B);
            if (GetWorksheetTabDisplayColor(sheet)?.ToArgb() == rgb.ToArgb())
                return;

            updatedColor = new ExcelStyleColor(rgb);
        }
        else if (Workbook.GetWorksheetTabColor(sheet) is null)
        {
            return;
        }

        Workbook.SetWorksheetTabColor(sheet, updatedColor);
    }

    private bool IsVisibleWorksheet(string sheet) =>
        Workbook.GetWorksheetPreviewNames().Contains(sheet, StringComparer.OrdinalIgnoreCase);

    internal double? GetRowHeight(string sheet, int rowIndex) => Workbook.GetRowHeight(sheet, rowIndex);

    internal double? GetColumnWidth(string sheet, int columnIndex) => Workbook.GetColumnWidth(sheet, columnIndex);

    internal void SetRowHeight(string sheet, int rowIndex, double points)
    {
        if (points == 0)
        {
            SetRowHidden(sheet, rowIndex, hidden: true);
            return;
        }

        RequireFormatting(sheet, ExcelWorksheetAllowedActions.FormatRows);
        Workbook.SetRowHeight(sheet, rowIndex, points);
        MarkChanged();
    }

    internal void SetColumnWidth(string sheet, int columnIndex, double width)
    {
        if (width == 0)
        {
            SetColumnHidden(sheet, columnIndex, hidden: true);
            return;
        }

        RequireFormatting(sheet, ExcelWorksheetAllowedActions.FormatColumns);
        Workbook.SetColumnWidth(sheet, columnIndex, width);
        MarkChanged();
    }

    internal void SetRowHidden(string sheet, int rowIndex, bool hidden)
    {
        RequireFormatting(sheet, ExcelWorksheetAllowedActions.FormatRows);
        Workbook.SetRowHidden(sheet, rowIndex, hidden);
        MarkChanged();
    }

    internal void SetColumnHidden(string sheet, int columnIndex, bool hidden)
    {
        RequireFormatting(sheet, ExcelWorksheetAllowedActions.FormatColumns);
        Workbook.SetColumnHidden(sheet, columnIndex, hidden);
        MarkChanged();
    }

    internal ExcelCellFormatting GetCellFormatting(string sheet, string address) =>
        Workbook.GetCellFormatting(new ExcelCell(sheet, address, ExcelCell.ValueTypes.All));

    internal void SetCellFormatting(string sheet, string address, ExcelCellFormatting formatting)
    {
        RequireFormatting(sheet, ExcelWorksheetAllowedActions.FormatCells);
        var cell = new ExcelCell(sheet, address, ExcelCell.ValueTypes.All);
        Workbook.ApplyCellFormatting(new ExcelRange(cell), formatting);
        MarkChanged();
    }

    internal bool CanFormatSelection(string sheet, IReadOnlyList<WorksheetSelectionRange> ranges) =>
        ranges.Count > 0 && FitsSelectionFormatLimit(ranges) && AllowsFormatting(sheet, ExcelWorksheetAllowedActions.FormatCells);

    internal void SetSelectionFormatting(string sheet, IReadOnlyList<WorksheetSelectionRange> ranges, ExcelCellFormatting formatting)
    {
        ArgumentNullException.ThrowIfNull(ranges);
        ArgumentNullException.ThrowIfNull(formatting);
        if (ranges.Count == 0) return;

        RequireFormatting(sheet, ExcelWorksheetAllowedActions.FormatCells);
        if (!FitsSelectionFormatLimit(ranges))
            throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Get("FormatSelectionTooLarge"), MaximumSelectionFormatCells));

        var selected = ranges.Select(range => new ExcelRange(
            new ExcelCell(sheet, range.FirstRow, range.FirstColumn, ExcelCell.ValueTypes.All),
            new ExcelCell(sheet, range.LastRow, range.LastColumn, ExcelCell.ValueTypes.All))).ToArray();
        var editableFormatting = new ExcelCellFormatting
        {
            NumberFormat = formatting.NumberFormat,
            Bold = formatting.Bold,
            Italic = formatting.Italic,
            WrapText = formatting.WrapText,
        };
        Workbook.ApplyCellFormattingToRanges(selected, editableFormatting);
    }

    private static bool FitsSelectionFormatLimit(IReadOnlyList<WorksheetSelectionRange> ranges)
    {
        long combinedArea = 0;
        foreach (var range in ranges)
        {
            var area = (range.LastRow - range.FirstRow + 1L) * (range.LastColumn - range.FirstColumn + 1);
            if (area > MaximumSelectionFormatCells) return false;
            combinedArea += area;
        }
        if (combinedArea <= MaximumSelectionFormatCells) return true;

        var cells = new HashSet<(int Row, int Column)>();
        foreach (var range in ranges.Distinct())
        {
            for (var row = range.FirstRow; row <= range.LastRow; row++)
            {
                for (var column = range.FirstColumn; column <= range.LastColumn; column++)
                {
                    if (cells.Add((row, column)) && cells.Count > MaximumSelectionFormatCells) return false;
                }
            }
        }
        return true;
    }

    internal bool IsCellLocked(string sheet, string address) =>
        Workbook.LookupCellIsLocked(new ExcelCell(sheet, address, ExcelCell.ValueTypes.All));

    internal void SetCellLocked(string sheet, string address, bool locked)
    {
        if (Workbook.IsProtectedSheet(sheet))
            throw new InvalidOperationException(Get("CellLockOnProtectedSheet"));
        var cell = new ExcelCell(sheet, address, ExcelCell.ValueTypes.All);
        if (Workbook.LookupCellIsLocked(cell) == locked)
            return;
        Workbook.SetCellLocked(cell, locked);
    }

    internal bool CanSelectCell(string sheet, string address)
    {
        if (Workbook.GetWorksheetAllowedActions(sheet) is not { } allowed)
            return true;
        var action = IsCellLocked(sheet, address)
            ? ExcelWorksheetAllowedActions.SelectLockedCells
            : ExcelWorksheetAllowedActions.SelectUnlockedCells;
        return allowed.HasFlag(action);
    }

    internal bool CanEditCell(string sheet, string address) =>
        !Workbook.IsProtectedSheet(sheet) || !IsCellLocked(sheet, address);

    internal bool AllowsFormatting(string sheet, ExcelWorksheetAllowedActions formatAction) =>
        Workbook.GetWorksheetAllowedActions(sheet)?.HasFlag(formatAction) ?? true;

    internal (bool Protected, bool SelectLockedCells, bool SelectUnlockedCells) GetWorksheetProtectionOptions(string sheet)
    {
        if (Workbook.GetWorksheetAllowedActions(sheet) is not { } allowed)
            return (false, true, true);
        return (true, allowed.HasFlag(ExcelWorksheetAllowedActions.SelectLockedCells),
            allowed.HasFlag(ExcelWorksheetAllowedActions.SelectUnlockedCells));
    }

    internal void SetWorksheetProtection(string sheet, bool isProtected, bool selectLockedCells, bool selectUnlockedCells)
    {
        var existing = Workbook.GetWorksheetAllowedActions(sheet);
        if (!isProtected)
        {
            if (!existing.HasValue)
                return;
            Workbook.UnprotectSheet(sheet);
        }
        else
        {
            var updated = existing.GetValueOrDefault() &
                ~(ExcelWorksheetAllowedActions.SelectLockedCells | ExcelWorksheetAllowedActions.SelectUnlockedCells);
            if (selectLockedCells)
                updated |= ExcelWorksheetAllowedActions.SelectLockedCells;
            if (selectUnlockedCells)
                updated |= ExcelWorksheetAllowedActions.SelectUnlockedCells;
            if (existing == updated)
                return;
            Workbook.SetWorksheetAllowedActions(sheet, updated);
        }
    }

    internal void Recalculate()
    {
        Workbook.RecalculateAll();
    }

    internal void Save(string path)
    {
        var fullPath = Path.GetFullPath(path);
        if (GetFileKind(Path.GetExtension(fullPath), _fileFormats) != FileKind)
            throw new NotSupportedException(Get("WorkbookExtensionMismatch"));
        var pathComparison = OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        if (string.Equals(FilePath, fullPath, pathComparison) && _savedFile != ReadFileStamp(fullPath))
            throw new IOException(Get("FileChangedOnDisk"));
        Workbook.SaveAs(fullPath, recalculateWorkbook: false, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset);
        FilePath = fullPath;
        _savedFile = ReadFileStamp(fullPath);
    }

    /// <inheritdoc/>
    public void Dispose() => Workbook.Dispose();

    private void MarkChanged()
    {
        if (Workbook.AutoCalculationEnabledWorkbookSetting)
            Workbook.RequestRecalculationOnOpen();
    }

    private void RequireFormatting(string sheet, ExcelWorksheetAllowedActions action)
    {
        if (!AllowsFormatting(sheet, action))
            throw new InvalidOperationException(Get("FormattingNotAllowed"));
    }

    private static ExcelDataOperationsOptions EditingOptions(ExcelDataOperationsOptions.WriteProtectionMode mode,
        OpenXmlWorkbookFileFormats fileFormats) => new(mode)
    {
        DisableCalculationEngine = false,
        DisableInitialCalculation = true,
        OpenXmlWorkbookFileFormats = fileFormats,
    };

    private static OpenXmlWorkbookFileKind GetFileKind(string extension, OpenXmlWorkbookFileFormats formats)
    {
        if (!formats.TryGetKind(extension, out var kind))
            throw new NotSupportedException(Get("FileTypeNotSupported"));
        return kind;
    }

    private static SpreadsheetDocumentType GetDocumentType(OpenXmlWorkbookFileKind kind) => kind switch
    {
        OpenXmlWorkbookFileKind.Workbook => SpreadsheetDocumentType.Workbook,
        OpenXmlWorkbookFileKind.MacroEnabledWorkbook => SpreadsheetDocumentType.MacroEnabledWorkbook,
        OpenXmlWorkbookFileKind.Template => SpreadsheetDocumentType.Template,
        OpenXmlWorkbookFileKind.MacroEnabledTemplate => SpreadsheetDocumentType.MacroEnabledTemplate,
        OpenXmlWorkbookFileKind.AddIn => SpreadsheetDocumentType.AddIn,
        _ => throw new ArgumentOutOfRangeException(nameof(kind)),
    };

    private static (long Length, DateTime LastWriteUtc)? ReadFileStamp(string path)
    {
        var file = new FileInfo(path);
        return file.Exists ? (file.Length, file.LastWriteTimeUtc) : null;
    }

    private static bool NeedsTextPrefix(string input) =>
        input.Length == 0 || input.StartsWith('=') || input.StartsWith('\'') || bool.TryParse(input, out _) || TryReadNumber(input, out _);

    private static bool TryReadNumber(string input, out double result) =>
        double.TryParse(input, NumberStyles.Float, CultureInfo.CurrentCulture, out result) && double.IsFinite(result);
}
