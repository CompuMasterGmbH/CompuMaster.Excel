using System.Text;
using DocumentFormat.OpenXml.Spreadsheet;
using ExcelDataReader;

namespace CompuMaster.Excel.ExcelOps;

/// <summary>Imports stored values from Excel workbooks without importing formulas.</summary>
/// <remarks>ExcelDataReader cannot distinguish every missing formula result from an empty cell.
/// Results can be stale. Review the <see href="https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md">XLS comparison</see>
/// before using this reader for conversion. Subsequent structural edits follow the Open XML engine's reference update rules.</remarks>
public static class ExcelDataReaderWorkbookImporter
{
    /// <summary>Imports worksheet values from an XLS, XLSB or XLSX file.</summary>
    /// <param name="path">Path of an unencrypted workbook.</param>
    /// <returns>A disposable result that owns an independent workbook.</returns>
    /// <exception cref="WorkbookImportLimitExceededException">The conversion exceeded an import limit.</exception>
    public static WorkbookImportResult ImportValues(string path) => ImportValues(path, new WorkbookImportLimits());

    /// <inheritdoc cref="ImportValues(string)"/>
    /// <param name="path">Path of an unencrypted workbook.</param>
    /// <param name="limits">Resource limits applied during import.</param>
    /// <param name="cancellationToken">Requests cancellation between reads and during mapping.</param>
    /// <exception cref="WorkbookImportLimitExceededException">The conversion exceeded an import limit.</exception>
    /// <exception cref="OperationCanceledException">Cancellation was requested.</exception>
    public static WorkbookImportResult ImportValues(string path, WorkbookImportLimits limits,
        CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        using var input = File.OpenRead(path);
        return ImportValues(input, limits, cancellationToken);
    }

    /// <summary>Imports worksheet values from the stream's current position.</summary>
    /// <param name="input">A readable workbook stream. The caller retains ownership.</param>
    /// <returns>A disposable result with a values-only warning and no formulas.</returns>
    /// <exception cref="WorkbookImportLimitExceededException">The conversion exceeded an import limit.</exception>
    public static WorkbookImportResult ImportValues(Stream input) => ImportValues(input, new WorkbookImportLimits());

    /// <inheritdoc cref="ImportValues(Stream)"/>
    /// <param name="input">A readable stream. The caller retains ownership.</param>
    /// <param name="limits">Resource limits applied during import.</param>
    /// <param name="cancellationToken">Requests cancellation between reads and during mapping.</param>
    /// <exception cref="WorkbookImportLimitExceededException">The conversion exceeded an import limit.</exception>
    /// <exception cref="OperationCanceledException">Cancellation was requested.</exception>
    public static WorkbookImportResult ImportValues(Stream input, WorkbookImportLimits limits,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(input);
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        using var snapshot = new MemoryStream();
        var budget = new ImportBudget(limits, cancellationToken);
        budget.CopyInput(input, snapshot);
        // Detect a ZIP container by its bytes, including when a caller supplies a stream or a renamed file.
        if (snapshot.Length >= 2 && snapshot.GetBuffer().AsSpan(0, 2).SequenceEqual("PK"u8))
            budget.ValidatePackage(snapshot);
        using var reader = ExcelReaderFactory.CreateReader(snapshot);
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
