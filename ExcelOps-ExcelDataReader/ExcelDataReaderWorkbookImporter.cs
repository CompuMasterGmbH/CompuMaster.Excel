using System.Text;
using DocumentFormat.OpenXml.Spreadsheet;
using ExcelDataReader;
using ExcelDataReader.Exceptions;

namespace CompuMaster.Excel.ExcelOps;

/// <summary>Imports stored values from Excel workbooks without importing formulas.</summary>
/// <remarks>ExcelDataReader cannot distinguish every missing formula result from an empty cell.
/// Results can be stale. Review the <see href="https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md">XLS comparison</see>
/// before using this reader for conversion. Subsequent structural edits follow the Open XML engine's reference update rules.</remarks>
public static class ExcelDataReaderWorkbookImporter
{
    /// <summary>Imports worksheet values from an XLS, XLSB or XLSX file.</summary>
    /// <param name="path">Path of a workbook.</param>
    /// <returns>A disposable result that owns an independent workbook.</returns>
    /// <exception cref="FilePasswordProtectedMismatchException">The opening password is missing or incorrect.</exception>
    /// <exception cref="WorkbookImportLimitExceededException">The conversion exceeded an import limit.</exception>
    public static WorkbookImportResult ImportValues(string path) => ImportValues(path, new WorkbookImportLimits());

    /// <inheritdoc cref="ImportValues(string)"/>
    /// <param name="path">Path of a workbook.</param>
    /// <param name="limits">Resource limits applied during import.</param>
    /// <param name="cancellationToken">Requests cancellation between reads and during mapping.</param>
    /// <exception cref="FilePasswordProtectedMismatchException">The opening password is missing or incorrect.</exception>
    /// <exception cref="WorkbookImportLimitExceededException">The conversion exceeded an import limit.</exception>
    /// <exception cref="OperationCanceledException">Cancellation was requested.</exception>
    public static WorkbookImportResult ImportValues(string path, WorkbookImportLimits limits,
        CancellationToken cancellationToken = default)
        => ImportFile(path, null, limits, cancellationToken);

    /// <inheritdoc cref="ImportValues(string, WorkbookImportLimits, CancellationToken)"/>
    /// <summary>Imports stored values using an opening password for the source file.</summary>
    /// <param name="path">Path of the source workbook.</param>
    /// <param name="passwordForOpening">The source password. Null or empty means no password.</param>
    /// <param name="limits">Optional resource limits applied during import.</param>
    /// <param name="cancellationToken">Requests cancellation between reads and during mapping.</param>
    /// <remarks>The imported workbook does not inherit encryption.</remarks>
    public static WorkbookImportResult ImportValuesWithPassword(string path, string? passwordForOpening,
        WorkbookImportLimits? limits = null, CancellationToken cancellationToken = default)
        => ImportFile(path, passwordForOpening, limits ?? new WorkbookImportLimits(), cancellationToken);

    private static WorkbookImportResult ImportFile(string path, string? password, WorkbookImportLimits limits,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        using var input = File.OpenRead(path);
        return ImportCore(input, path, password, limits, cancellationToken);
    }

    /// <summary>Imports worksheet values from the stream's current position.</summary>
    /// <param name="input">A readable workbook stream. The caller retains ownership.</param>
    /// <returns>A disposable result with a values-only warning and no formulas.</returns>
    /// <exception cref="FilePasswordProtectedMismatchException">The opening password is missing or incorrect.</exception>
    /// <exception cref="WorkbookImportLimitExceededException">The conversion exceeded an import limit.</exception>
    public static WorkbookImportResult ImportValues(Stream input) => ImportValues(input, new WorkbookImportLimits());

    /// <inheritdoc cref="ImportValues(Stream)"/>
    /// <param name="input">A readable stream. The caller retains ownership.</param>
    /// <param name="limits">Resource limits applied during import.</param>
    /// <param name="cancellationToken">Requests cancellation between reads and during mapping.</param>
    /// <exception cref="FilePasswordProtectedMismatchException">The opening password is missing or incorrect.</exception>
    /// <exception cref="WorkbookImportLimitExceededException">The conversion exceeded an import limit.</exception>
    /// <exception cref="OperationCanceledException">Cancellation was requested.</exception>
    public static WorkbookImportResult ImportValues(Stream input, WorkbookImportLimits limits,
        CancellationToken cancellationToken = default)
        => ImportCore(input, null, null, limits, cancellationToken);

    /// <inheritdoc cref="ImportValues(Stream, WorkbookImportLimits, CancellationToken)"/>
    /// <summary>Imports stored values using an opening password from the current stream position.</summary>
    /// <param name="input">A readable workbook stream.</param>
    /// <param name="passwordForOpening">The source password. Null or empty means no password.</param>
    /// <param name="limits">Optional resource limits applied during import.</param>
    /// <param name="cancellationToken">Requests cancellation between reads and during mapping.</param>
    /// <remarks>The caller retains the stream. The imported workbook does not inherit encryption.</remarks>
    public static WorkbookImportResult ImportValuesWithPassword(Stream input, string? passwordForOpening,
        WorkbookImportLimits? limits = null, CancellationToken cancellationToken = default)
        => ImportCore(input, null, passwordForOpening, limits ?? new WorkbookImportLimits(), cancellationToken);

    private static WorkbookImportResult ImportCore(Stream input, string? path, string? password,
        WorkbookImportLimits limits, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(input);
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        using var snapshot = new MemoryStream();
        var budget = new ImportBudget(limits, cancellationToken);
        budget.CopyInput(input, snapshot);
        using var package = budget.OpenEncryptedPackage(snapshot, password, path);
        try
        {
            var source = package ?? snapshot;
            if (package != null || (source.Length >= 2 && source.GetBuffer().AsSpan(0, 2).SequenceEqual("PK"u8)))
                budget.ValidatePackage(source);
            var configuration = new ExcelReaderConfiguration
            {
                Password = package == null && !string.IsNullOrEmpty(password) ? password : null
            };
            using var reader = ExcelReaderFactory.CreateReader(source, configuration);
            return MapValues(reader, budget, cancellationToken);
        }
        catch (InvalidPasswordException ex)
        {
            throw new FilePasswordProtectedMismatchException(path, ex);
        }
        finally
        {
            if (package != null) System.Security.Cryptography.CryptographicOperations.ZeroMemory(package.GetBuffer());
        }
    }

    private static WorkbookImportResult MapValues(IExcelDataReader reader, ImportBudget budget,
        CancellationToken cancellationToken)
    {
        using var target = new WorkbookWriter(date1904: false, budget);
        target.Report.Add(new(WorkbookImportIssueKind.ValuesOnly,
            "Only stored values are available. Formula text, missing results and stale results cannot be identified. " +
            "Calendar dates are converted to the 1900 system through .NET dates."));
        do
        {
            cancellationToken.ThrowIfCancellationRequested();
            target.AddSheet(reader.Name, reader.VisibleState?.ToLowerInvariant() switch
            {
                "hidden" => SheetStateValues.Hidden,
                "veryhidden" => SheetStateValues.VeryHidden,
                _ => SheetStateValues.Visible
            });
            int row = 0;
            while (reader.Read())
            {
                budget.Visit(reader.FieldCount);
                for (int col = 0; col < reader.FieldCount; col++)
                {
                    if ((col & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
                    var error = reader.GetCellError(col);
                    object? value = reader.GetValue(col);
                    if (value == null && !error.HasValue) continue;
                    value = value switch
                    {
                        DateTime date => ExcelSerial(date),
                        TimeSpan time => time.TotalDays,
                        _ => value
                    };
                    target.Write(row, col, value, reader.GetNumberFormatString(col), (int?)error);
                }
                row++;
            }
            foreach (var range in reader.MergeCells ?? Array.Empty<CellRange>())
                target.Merge(range.FromRow, range.FromColumn, range.ToRow, range.ToColumn);
        } while (reader.NextResult());
        return target.Finish();
    }

    private static double ExcelSerial(DateTime value)
    {
        // ExcelDataReader maps 1900 serials in [0, 60) one day ahead of the OLE epoch.
        // Earlier dates represent negative OLE serials, whose fractional part is unsigned
        // time of day. DateTime.ToOADate also truncates submillisecond precision.
        int days = (value.Date - new DateTime(1899, 12, 30)).Days;
        double fraction = value.TimeOfDay.TotalDays;
        if (days <= 0) return days - fraction;
        // The nonexistent 1900-02-29 and 1900-02-28 are indistinguishable as DateTime.
        return (days <= 60 ? days - 1 : days) + fraction;
    }
}
