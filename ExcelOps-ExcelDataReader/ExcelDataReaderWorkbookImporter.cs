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
    public static WorkbookImportResult ImportValues(string path)
    {
        using var input = File.OpenRead(path);
        return ImportValues(input);
    }

    /// <summary>Imports worksheet values from the stream's current position.</summary>
    /// <param name="input">A readable workbook stream. The caller retains ownership.</param>
    /// <returns>A disposable result with a values-only warning and no formulas.</returns>
    public static WorkbookImportResult ImportValues(Stream input)
    {
        ArgumentNullException.ThrowIfNull(input);
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        using var snapshot = new MemoryStream();
        input.CopyTo(snapshot);
        snapshot.Position = 0;
        using var reader = ExcelReaderFactory.CreateReader(snapshot);
        using var target = new WorkbookWriter(date1904: false);
        target.Report.Add(new(WorkbookImportIssueKind.ValuesOnly,
            "Only stored values are available. Formula text, missing results and stale results cannot be identified. " +
            "Calendar dates are converted to the 1900 system through .NET dates."));
        do
        {
            target.AddSheet(reader.Name, reader.VisibleState?.ToLowerInvariant() switch
            {
                "hidden" => SheetStateValues.Hidden,
                "veryhidden" => SheetStateValues.VeryHidden,
                _ => SheetStateValues.Visible
            });
            int row = 0;
            while (reader.Read())
            {
                for (int col = 0; col < reader.FieldCount; col++)
                {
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
