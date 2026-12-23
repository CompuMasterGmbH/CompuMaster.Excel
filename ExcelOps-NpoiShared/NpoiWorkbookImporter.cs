using System.Globalization;
using System.Text;
using DocumentFormat.OpenXml.Spreadsheet;
using NPOI.HSSF.Record;
using NPOI.HSSF.Record.Crypto;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using CellType = NPOI.SS.UserModel.CellType;

namespace CompuMaster.Excel.ExcelOps;

/// <summary>Configures XLS opening and formula import.</summary>
public sealed class NpoiImportOptions
{
    /// <summary>Gets or sets the password used to open the source workbook.</summary>
    /// <remarks>Null or empty means no password. The imported workbook does not inherit encryption.</remarks>
    public string? PasswordForOpening { get; set; }

    /// <summary>Gets or sets the resource limits applied during import.</summary>
    public WorkbookImportLimits Limits { get; set; } = new();

    /// <summary>Gets or sets the cancellation token checked during copying and cell mapping.</summary>
    /// <remarks>The synchronous NPOI parser cannot be interrupted by this token.</remarks>
    public CancellationToken CancellationToken { get; set; }

    /// <summary>Gets or sets whether to translate recognized German and Italian add-in names to invariant names.</summary>
    /// <remarks>The default is false. The importer examines BIFF references, never the application's current culture.</remarks>
    public bool TranslateKnownFunctionNames { get; set; }

    /// <summary>Gets or sets the source language override for named functions.</summary>
    /// <remarks>By default the importer uses the workbook's country records. Only selected German and Italian names are supported.
    /// Any other explicit language suppresses translation.</remarks>
    public CultureInfo? SourceFormulaCulture { get; set; }

    /// <summary>Gets or sets whether a formula that cannot be rendered may be replaced by its stored result.</summary>
    /// <remarks>The default is false. Enabling this fallback records the source address in the report.</remarks>
    public bool AllowCachedValueFallback { get; set; }
}

/// <summary>Imports binary Excel 97–2003 workbooks into an editable Open XML workbook.</summary>
/// <remarks>Review the report before saving. Only the supported cell and layout features are mapped.
/// See the <see href="https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md">XLS comparison</see>.
/// References are imported without structural changes or recalculation. Subsequent structural edits
/// follow the Open XML engine's reference update rules.</remarks>
public static class NpoiWorkbookImporter
{
    /// <summary>Imports an XLS workbook from a file.</summary>
    /// <param name="path">Path of a BIFF8 workbook.</param>
    /// <param name="options">Optional opening and conversion settings.</param>
    /// <returns>A disposable result that owns the target workbook.</returns>
    /// <exception cref="FilePasswordProtectedMismatchException">The opening password is missing or incorrect.</exception>
    /// <exception cref="WorkbookImportLimitExceededException">The conversion exceeded an import limit.</exception>
    /// <exception cref="OperationCanceledException">Cancellation was requested.</exception>
    public static WorkbookImportResult ImportWorkbook(string path, NpoiImportOptions? options = null)
    {
        options?.CancellationToken.ThrowIfCancellationRequested();
        using var input = File.OpenRead(path);
        return ImportCore(input, options, path);
    }

    /// <summary>Imports an XLS workbook from the stream's current position.</summary>
    /// <param name="input">A readable stream containing a BIFF8 workbook. The caller retains ownership.</param>
    /// <param name="options">Optional opening and conversion settings.</param>
    /// <returns>A disposable result that owns an independent workbook.</returns>
    /// <exception cref="NotSupportedException">A formula could not be rendered and fallback is disabled, or no visible worksheet is available.</exception>
    /// <exception cref="FilePasswordProtectedMismatchException">The opening password is missing or incorrect.</exception>
    /// <exception cref="WorkbookImportLimitExceededException">The conversion exceeded an import limit.</exception>
    /// <exception cref="OperationCanceledException">Cancellation was requested.</exception>
    public static WorkbookImportResult ImportWorkbook(Stream input, NpoiImportOptions? options = null)
        => ImportCore(input, options, null);

    private static WorkbookImportResult ImportCore(Stream input, NpoiImportOptions? options, string? path)
    {
        ArgumentNullException.ThrowIfNull(input);
        options ??= new NpoiImportOptions();
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        using var snapshot = new MemoryStream();
        var budget = new ImportBudget(options.Limits, options.CancellationToken);
        var password = options.PasswordForOpening;
        budget.CopyInput(input, snapshot);
        using var book = OpenWorkbook(snapshot, password, path);
        budget.Sheets(book.NumberOfSheets);
        using var target = new WorkbookWriter(book.IsDate1904(), budget);
        // BIFF sheet references use indexes. Rename invalid sheet titles before rendering any formula.
        for (int i = 0; i < book.NumberOfSheets; i++)
        {
            budget.Token.ThrowIfCancellationRequested();
            string original = book.GetSheetName(i);
            string safe = target.SafeName(original, candidate =>
            {
                int existing = book.GetSheetIndex(candidate);
                return existing >= 0 && existing != i;
            });
            if (safe != original) book.SetSheetName(i, safe);
        }
        var formulas = new FormulaImport(book, options, target.Report);
        if (book.NumberOfNames > 0 || book.Workbook.Records.OfType<SupBookRecord>().Any(s => s.IsExternalReferences))
            target.Report.Add(new(WorkbookImportIssueKind.OmittedReferences,
                "Defined names and external links are not copied. Check formulas that depend on them."));

        for (int i = 0; i < book.NumberOfSheets; i++)
        {
            budget.Token.ThrowIfCancellationRequested();
            var sheet = (HSSFSheet)book.GetSheetAt(i);
            // The first BOF describes the sheet itself. Embedded charts can introduce later BOFs.
            if (sheet.Sheet.Records.FirstOrDefault() is not BOFRecord bof || (int)bof.Type != 0x10)
            {
                target.Report.Add(new(WorkbookImportIssueKind.SkippedSheet,
                    "Only worksheets are imported.", sheet.SheetName));
                continue;
            }

            target.AddSheet(sheet.SheetName, book.IsSheetVeryHidden(i) ? SheetStateValues.VeryHidden
                : book.IsSheetHidden(i) ? SheetStateValues.Hidden : SheetStateValues.Visible);
            foreach (IRow row in sheet)
            {
                budget.Token.ThrowIfCancellationRequested();
                foreach (var cell in row.Cells)
                {
                    budget.Visit();
                    ImportCell(cell, target, formulas);
                }
            }

            for (int j = 0; j < sheet.NumMergedRegions; j++)
            {
                var range = sheet.GetMergedRegion(j);
                target.Merge(range.FirstRow, range.FirstColumn, range.LastRow, range.LastColumn);
            }
        }
        return target.Finish();
    }

    private static HSSFWorkbook OpenWorkbook(Stream snapshot, string? password, string? path)
    {
        // NPOI 2.7.7 uses thread-local state. Scope it to the synchronous constructor,
        // even for calls without a password on a reused worker thread.
        var previous = Biff8EncryptionKey.CurrentUserPassword;
        try
        {
            Biff8EncryptionKey.CurrentUserPassword = string.IsNullOrEmpty(password) ? null : password;
            return new HSSFWorkbook(snapshot, false);
        }
        // The same exception also describes a packaged workbook passed to the BIFF reader.
        catch (NPOI.EncryptedDocumentException ex) when (ex.Message is
            "Default password is invalid for salt/verifier/verifierHash" or
            "Supplied password is invalid for salt/verifier/verifierHash")
        {
            throw new FilePasswordProtectedMismatchException(path, ex);
        }
        finally
        {
            Biff8EncryptionKey.CurrentUserPassword = previous;
        }
    }

    private static void ImportCell(ICell cell, WorkbookWriter target, FormulaImport formulas)
    {
        var type = cell.CellType;
        string? expression = null;
        string? array = null;
        if (type == CellType.Formula)
        {
            type = cell.CachedFormulaResultType;
            if (cell.IsPartOfArrayFormulaGroup)
            {
                var range = cell.ArrayFormulaRange;
                if (range.FirstRow == cell.RowIndex && range.FirstColumn == cell.ColumnIndex)
                {
                    array = range.FormatAsString();
                    expression = formulas.Render(cell);
                }
            }
            else
            {
                expression = formulas.Render(cell);
            }
        }

        // Copy numeric date serials with the original epoch, including Excel's serial 60.
        object? value = type switch
        {
            CellType.Boolean => cell.BooleanCellValue,
            CellType.Numeric => cell.NumericCellValue,
            CellType.String => cell.StringCellValue,
            CellType.Blank or CellType.Error => null,
            _ => throw new NotSupportedException($"Unsupported XLS cell type {type}.")
        };
        target.Write(cell.RowIndex, cell.ColumnIndex, value, cell.CellStyle?.GetDataFormatString(),
            type == CellType.Error ? cell.ErrorCellValue : null, expression, array);
    }
}
