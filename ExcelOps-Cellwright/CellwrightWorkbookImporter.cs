using Cellwright;
using Cellwright.Xls;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Cell = DocumentFormat.OpenXml.Spreadsheet.Cell;

namespace CompuMaster.Excel.ExcelOps;

/// <summary>Converts legacy XLS files through Cellwright into editable Open XML workbooks.</summary>
/// <remarks>Cellwright supplies the XLSX mapping. Localized function names can survive unchanged.
/// Review warnings and verify formulas before recalculating. Structural edits after import follow
/// the Open XML engine's reference update rules. See the
/// <see href="https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md">XLS comparison</see>.</remarks>
public static class CellwrightWorkbookImporter
{
    /// <summary>Imports an XLS workbook from a file.</summary>
    /// <param name="path">Path of an unencrypted XLS workbook.</param>
    /// <param name="cancellationToken">Requests cancellation during conversion.</param>
    /// <returns>A disposable result that owns the target workbook.</returns>
    public static async Task<WorkbookImportResult> ImportWorkbookAsync(string path, CancellationToken cancellationToken = default)
    {
        using var input = File.OpenRead(path);
        return await ImportWorkbookAsync(input, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Imports an XLS workbook from the stream's current position.</summary>
    /// <param name="input">A readable XLS stream. The caller retains ownership.</param>
    /// <param name="cancellationToken">Requests cancellation during conversion.</param>
    /// <returns>A disposable result with Cellwright warnings and the first schema error, if any.</returns>
    /// <remarks>Counts describe the generated XLSX, including any styled empty cells. No recalculation is requested.</remarks>
    public static async Task<WorkbookImportResult> ImportWorkbookAsync(Stream input, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(input);
        cancellationToken.ThrowIfCancellationRequested();
        var report = new WorkbookImportReport("Cellwright maps the XLS workbook to XLSX. Check layout, objects and unsupported features.");
        void Warn(WorkbookWarning warning) => report.Add(new(WorkbookImportIssueKind.ConverterWarning,
            $"{warning.Code}: {warning.Message}", Address: warning.Cell?.ToString()));

        using var snapshot = new MemoryStream();
        await input.CopyToAsync(snapshot, cancellationToken).ConfigureAwait(false);
        snapshot.Position = 0;
        var book = await XlsWorkbook.LoadAsync(snapshot, new XlsLoadOptions { OnWarning = Warn }, cancellationToken)
            .ConfigureAwait(false);
        using var buffer = new MemoryStream();
        await book.SaveAsync(buffer, new SaveOptions { LeaveOpen = true, OnWarning = Warn }, cancellationToken)
            .ConfigureAwait(false);

        buffer.Position = 0;
        using (var document = SpreadsheetDocument.Open(buffer, false))
        {
            foreach (var sheet in document.WorkbookPart!.WorksheetParts)
            {
                cancellationToken.ThrowIfCancellationRequested();
                report.WorksheetCount++;
                foreach (var cell in sheet.Worksheet!.Descendants<Cell>())
                {
                    report.CellCount++;
                    if (cell.CellFormula != null) report.FormulaCount++;
                }
            }
            if (report.FormulaCount > 0)
                report.Add(new(WorkbookImportIssueKind.UnverifiedFormulas,
                    "Localized names and formula completeness have not been verified. Check them before recalculating."));
            var error = new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2019)
                .Validate(document, cancellationToken).FirstOrDefault();
            if (error != null)
                report.Add(new(WorkbookImportIssueKind.InvalidOutput,
                    $"First XLSX schema error at {error.Path?.XPath}: {error.Description}"));
        }
        cancellationToken.ThrowIfCancellationRequested();
        return WorkbookImportResult.Open(buffer, report);
    }
}
