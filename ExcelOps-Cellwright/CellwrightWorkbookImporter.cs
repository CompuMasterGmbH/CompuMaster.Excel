using Cellwright;
using Cellwright.Xls;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Spreadsheet;
using Cell = DocumentFormat.OpenXml.Spreadsheet.Cell;

namespace CompuMaster.Excel.ExcelOps;

/// <summary>Configures XLS opening and formula fallback.</summary>
public sealed class CellwrightImportOptions
{
    /// <summary>Gets or sets the password used to open the source workbook.</summary>
    /// <remarks>Null or empty means no password. The imported workbook does not inherit encryption.</remarks>
    public string? PasswordForOpening { get; set; }

    /// <summary>Gets or sets the import limits, subject to Cellwright's own parser ceilings.</summary>
    public WorkbookImportLimits Limits { get; set; } = new();

    /// <summary>Gets or sets whether to retain a cached value for invalid array constants and external references.</summary>
    /// <remarks>The default is false. Affected expressions are reported by sheet and address.</remarks>
    public bool AllowCachedValueFallback { get; set; }
}

/// <summary>Converts legacy XLS files through Cellwright into editable Open XML workbooks.</summary>
/// <remarks>Cellwright supplies the XLSX mapping. Localized function names can survive unchanged.
/// Review warnings and verify formulas before recalculating. Structural edits after import follow
/// the Open XML engine's reference update rules. See the
/// <see href="https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md">XLS comparison</see>.</remarks>
public static class CellwrightWorkbookImporter
{
    /// <summary>Imports an XLS workbook from a file.</summary>
    /// <param name="path">Path of an XLS workbook.</param>
    /// <param name="cancellationToken">Requests cancellation during conversion.</param>
    /// <returns>A disposable result that owns the target workbook.</returns>
    /// <exception cref="NotSupportedException">An expression requires unsupported array data or external links.</exception>
    /// <exception cref="FilePasswordProtectedMismatchException">The opening password is missing or incorrect.</exception>
    /// <exception cref="WorkbookImportLimitExceededException">The conversion exceeded an import limit.</exception>
    /// <exception cref="OperationCanceledException">Cancellation was requested.</exception>
    public static Task<WorkbookImportResult> ImportWorkbookAsync(string path, CancellationToken cancellationToken = default)
        => ImportWorkbookAsync(path, new CellwrightImportOptions(), cancellationToken);

    /// <inheritdoc cref="ImportWorkbookAsync(string, CancellationToken)"/>
    /// <param name="path">Path of an XLS workbook.</param>
    /// <param name="options">Controls opening, resource limits and formula fallback.</param>
    /// <param name="cancellationToken">Requests cancellation during conversion.</param>
    /// <exception cref="NotSupportedException">An unsupported expression cannot be retained safely.</exception>
    public static async Task<WorkbookImportResult> ImportWorkbookAsync(string path, CellwrightImportOptions options,
        CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        using var input = File.OpenRead(path);
        return await ImportCoreAsync(input, options, path, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Imports an XLS workbook from the stream's current position.</summary>
    /// <param name="input">A readable XLS stream. The caller retains ownership.</param>
    /// <param name="cancellationToken">Requests cancellation during conversion.</param>
    /// <returns>A disposable result with Cellwright warnings and the first schema error, if any.</returns>
    /// <remarks>Counts describe the generated XLSX, including any styled empty cells. No recalculation is requested.</remarks>
    /// <exception cref="NotSupportedException">An expression requires unsupported array data or external links.</exception>
    /// <exception cref="FilePasswordProtectedMismatchException">The opening password is missing or incorrect.</exception>
    /// <exception cref="WorkbookImportLimitExceededException">The conversion exceeded an import limit.</exception>
    /// <exception cref="OperationCanceledException">Cancellation was requested.</exception>
    public static Task<WorkbookImportResult> ImportWorkbookAsync(Stream input, CancellationToken cancellationToken = default)
        => ImportWorkbookAsync(input, new CellwrightImportOptions(), cancellationToken);

    /// <inheritdoc cref="ImportWorkbookAsync(Stream, CancellationToken)"/>
    /// <param name="input">A readable XLS stream. The caller retains ownership.</param>
    /// <param name="options">Controls opening, resource limits and formula fallback.</param>
    /// <param name="cancellationToken">Requests cancellation during conversion.</param>
    /// <exception cref="NotSupportedException">An unsupported expression cannot be retained safely.</exception>
    public static Task<WorkbookImportResult> ImportWorkbookAsync(Stream input, CellwrightImportOptions options,
        CancellationToken cancellationToken = default)
        => ImportCoreAsync(input, options, null, cancellationToken);

    private static async Task<WorkbookImportResult> ImportCoreAsync(Stream input, CellwrightImportOptions options,
        string? path, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(input);
        ArgumentNullException.ThrowIfNull(options);
        var password = options.PasswordForOpening;
        bool allowFallback = options.AllowCachedValueFallback;
        cancellationToken.ThrowIfCancellationRequested();
        var budget = new ImportBudget(options.Limits, cancellationToken);
        var report = new WorkbookImportReport(budget, "Cellwright maps the XLS workbook to XLSX. Check layout, objects and unsupported features.");
        void Warn(WorkbookWarning warning) => report.Add(new(WorkbookImportIssueKind.ConverterWarning,
            $"{warning.Code}: {warning.Message}", Address: warning.Cell?.ToString()));

        using var snapshot = new MemoryStream();
        await budget.CopyInputAsync(input, snapshot).ConfigureAwait(false);
        var defaults = DocumentLoadBudget.Default;
        var parserLimits = defaults with
        {
            MaxInputBytes = Math.Min(defaults.MaxInputBytes, budget.Limits.MaxInputBytes),
            MaxCells = Math.Min(defaults.MaxCells, budget.Limits.MaxCells),
            MaxTotalCellTextCharacters = Math.Min(defaults.MaxTotalCellTextCharacters, budget.Limits.MaxTextCharacters)
        };
        using var buffer = budget.CreateOutput();
        try
        {
            var settingsForLoad = new XlsLoadOptions
            {
                Password = string.IsNullOrEmpty(password) ? null : password,
                OnWarning = Warn,
                Budget = parserLimits
            };
            var book = await XlsWorkbook.LoadAsync(snapshot, settingsForLoad, cancellationToken).ConfigureAwait(false);
            await book.SaveAsync(buffer, new SaveOptions { LeaveOpen = true, OnWarning = Warn }, cancellationToken)
                .ConfigureAwait(false);
        }
        // XlsFormatException also covers malformed data and unsupported package formats.
        catch (XlsFormatException ex) when (ex.Message is
            "The workbook is encrypted and needs a password." or
            "The password does not open this workbook.")
        {
            throw new FilePasswordProtectedMismatchException(path, ex);
        }
        catch (DocumentLoadLimitException ex)
        {
            string name = ex.LimitName == nameof(DocumentLoadBudget.MaxTotalCellTextCharacters)
                ? nameof(WorkbookImportLimits.MaxTextCharacters) : ex.LimitName;
            throw new WorkbookImportLimitExceededException(name, ex.Limit, ex);
        }
        catch (Exception ex) when (budget.Failure is { } failure && !ReferenceEquals(ex, failure))
        {
            throw new WorkbookImportLimitExceededException(failure.LimitName, failure.Maximum, ex);
        }

        budget.ValidatePackage(buffer);
        var settings = new OpenSettings { AutoSave = false, MaxCharactersInPart = budget.Limits.PackageLimits.MaxXmlPartCharacters };
        using (var document = SpreadsheetDocument.Open(buffer, true, settings))
        {
            var part = document.WorkbookPart!;
            budget.Styles(part.WorkbookStylesPart?.Stylesheet?.CellFormats?.ChildElements.Count ?? 0);
            if (part.SharedStringTablePart?.SharedStringTable is { } strings)
                foreach (var value in strings.Elements<SharedStringItem>()) budget.Text(value.InnerText.Length);
            var names = part.Workbook!.DefinedNames;
            if (names != null)
            {
                bool removed = false;
                foreach (var name in names.Elements<DocumentFormat.OpenXml.Spreadsheet.DefinedName>().ToList())
                {
                    budget.Text(name.Text.Length);
                    var problem = UnsupportedExpression(name.Text);
                    if (problem == null) continue;
                    if (!allowFallback)
                        throw new NotSupportedException($"Defined name '{name.Name}' contains {problem}.");
                    report.Add(new(WorkbookImportIssueKind.OmittedReferences,
                        $"Omitted defined name '{name.Name}' because it contains {problem}.", OriginalFormula: name.Text));
                    name.Remove();
                    removed = true;
                }
                if (!names.HasChildren) names.Remove();
                if (removed) part.Workbook.Save();
            }
            var titles = part.Workbook.Sheets!.Elements<Sheet>()
                .ToDictionary(s => s.Id!.Value!, s => s.Name!.Value!);
            foreach (var sheet in part.WorksheetParts)
            {
                cancellationToken.ThrowIfCancellationRequested();
                budget.Sheets(++report.WorksheetCount);
                foreach (var merge in sheet.Worksheet!.Descendants<MergeCell>()) budget.Merge();
                bool changed = false;
                foreach (var cell in sheet.Worksheet!.Descendants<Cell>())
                {
                    budget.Visit();
                    budget.Cells(++report.CellCount);
                    if (cell.InlineString is { } inline) budget.Text(inline.InnerText.Length);
                    if (cell.DataType?.Value == CellValues.String) budget.Text(cell.CellValue?.Text.Length ?? 0);
                    if (cell.CellFormula is not { } formula) continue;
                    budget.Text(formula.Text.Length);
                    var problem = UnsupportedExpression(formula.Text);
                    if (problem == null)
                    {
                        report.FormulaCount++;
                        continue;
                    }

                    // Excel can discard every formula on a sheet when one contains an empty array.
                    string title = titles[part.GetIdOfPart(sheet)];
                    string? address = cell.CellReference?.Value;
                    if (!allowFallback || cell.CellValue == null || formula.FormulaType?.Value == CellFormulaValues.Shared)
                        throw new NotSupportedException($"Cellwright emitted {problem} at {title}!{address}. " +
                            "Use another importer or enable cached fallback when a stored result is available.");
                    report.Add(new(WorkbookImportIssueKind.MissingFormula,
                        $"Retained the stored result because Cellwright emitted {problem}.",
                        title, address, formula.Text));
                    cell.CellFormula = null;
                    changed = true;
                }
                if (changed) sheet.Worksheet.Save();
            }
            if (report.FormulaCount > 0)
                report.Add(new(WorkbookImportIssueKind.UnverifiedFormulas,
                    "Localized names and formula completeness have not been verified. Check them before recalculating."));
            var styles = part.WorkbookStylesPart?.Stylesheet;
            if (styles != null && NormalizeFonts(styles, report)) styles.Save();
            var error = new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2019)
                .Validate(document, cancellationToken).FirstOrDefault();
            if (error != null)
                report.Add(new(WorkbookImportIssueKind.InvalidOutput,
                    $"First XLSX schema error at {error.Path?.XPath}: {error.Description}"));
        }
        cancellationToken.ThrowIfCancellationRequested();
        return WorkbookImportResult.Open(buffer, report);
    }

    // Skip literals. A quoted sheet title can include an external [workbook] qualifier.
    private static string? UnsupportedExpression(string text)
    {
        if (!text.Contains("{}", StringComparison.Ordinal) && !text.Contains('[')) return null;
        char quote = '\0';
        for (int i = 0; i + 1 < text.Length; i++)
        {
            // Cellwright 0.2.0 writes external BIFF references without an externalLink part.
            if (quote != '"' && text[i] == '[')
            {
                int end = text.IndexOf(']', i + 1);
                if (end > i && text.AsSpan(i + 1, end - i - 1).ContainsAny('/', '\\', '.')
                    && text.IndexOf('!', end + 1) >= 0)
                    return "an external workbook reference";
            }
            if (quote != '\0')
            {
                if (text[i] != quote) continue;
                if (text[i + 1] == quote) i++;
                else quote = '\0';
            }
            else if (text[i] is '"' or '\'') quote = text[i];
            else if (text[i] == '{' && text[i + 1] == '}') return "an empty array constant";
        }
        return null;
    }

    // Cellwright 0.2.0 can emit BIFF font values that have no valid numeric XLSX representation.
    private static bool NormalizeFonts(Stylesheet styles, WorkbookImportReport report)
    {
        int sizes = 0, underlines = 0;
        foreach (var font in styles.Descendants<Font>())
        {
            if (font.FontSize?.Val?.InnerText == "0")
            {
                font.FontSize.Remove();
                sizes++;
            }
            if (font.Underline?.Val?.InnerText == "0")
            {
                font.Underline.Val = UnderlineValues.None;
                underlines++;
            }
        }
        if (sizes == 0 && underlines == 0) return false;
        report.Add(new(WorkbookImportIssueKind.RepairedFormatting,
            $"Omitted {sizes} invalid zero font sizes and mapped {underlines} zero underline values to none."));
        return true;
    }
}
