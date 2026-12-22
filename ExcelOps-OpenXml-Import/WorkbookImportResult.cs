namespace CompuMaster.Excel.ExcelOps;

/// <summary>Identifies a conversion decision or limitation reported by a workbook importer.</summary>
public enum WorkbookImportIssueKind
{
    /// <summary>The conversion has limitations that can affect layout or workbook features.</summary>
    LimitedLayout,
    /// <summary>The reader returns stored results without formula text or freshness information.</summary>
    ValuesOnly,
    /// <summary>A known localized function name was translated.</summary>
    TranslatedFunction,
    /// <summary>A named function or reference could not be resolved safely.</summary>
    UnresolvedReference,
    /// <summary>A formula could not be imported safely and only its stored result was retained.</summary>
    MissingFormula,
    /// <summary>A non-worksheet sheet was skipped.</summary>
    SkippedSheet,
    /// <summary>Workbook names or external links were not copied.</summary>
    OmittedReferences,
    /// <summary>A worksheet received a valid, unique target name.</summary>
    RenamedSheet,
    /// <summary>The underlying converter reported a recoverable issue.</summary>
    ConverterWarning,
    /// <summary>The conversion may have changed formulas or kept localized names.</summary>
    UnverifiedFormulas,
    /// <summary>The generated package failed schema validation.</summary>
    InvalidOutput,
    /// <summary>The importer corrected invalid formatting in the generated workbook.</summary>
    RepairedFormatting
}

/// <summary>Describes a workbook, worksheet or cell affected by an import decision.</summary>
/// <param name="Kind">The type of conversion decision.</param>
/// <param name="Message">An English explanation of the decision.</param>
/// <param name="SheetName">The source sheet name, if applicable.</param>
/// <param name="Address">The A1 cell address, if applicable.</param>
/// <param name="OriginalFormula">The source expression, if available.</param>
/// <param name="ImportedFormula">The expression written to the target, if applicable.</param>
public sealed record WorkbookImportIssue(WorkbookImportIssueKind Kind, string Message,
    string? SheetName = null, string? Address = null, string? OriginalFormula = null, string? ImportedFormula = null);

/// <summary>Summarizes the conversion of a workbook into SpreadsheetML.</summary>
public sealed class WorkbookImportReport
{
    private readonly List<WorkbookImportIssue> issues = new();

    internal ImportBudget Budget { get; }

    internal WorkbookImportReport(ImportBudget budget, string? scope = null)
    {
        Budget = budget;
        Issues = issues.AsReadOnly();
        Add(new(WorkbookImportIssueKind.LimitedLayout,
            scope ?? "The import covers cells, number formats, sheet visibility and merged ranges. " +
            "Full styles, drawings, macros, links, protections, names, tables, pivots and rules are outside this mapping."));
    }

    /// <summary>Gets the number of worksheets written.</summary>
    public int WorksheetCount { get; internal set; }

    /// <summary>Gets the number of cells written, including cells with formulas.</summary>
    public int CellCount { get; internal set; }

    /// <summary>Gets the number of formula expressions written, counting each array only at its anchor.</summary>
    public int FormulaCount { get; internal set; }

    /// <summary>Gets the number of translated formula cells.</summary>
    public int TranslatedFormulaCount { get; private set; }

    /// <summary>Gets whether formula preservation was incomplete or could not be verified.</summary>
    /// <remarks>A false value does not guarantee that the target can recalculate every formula.</remarks>
    public bool HasFormulaWarnings { get; private set; }

    /// <summary>Gets the recorded decisions and limitations, including workbook-wide scope warnings.</summary>
    public IReadOnlyList<WorkbookImportIssue> Issues { get; }

    internal void Add(WorkbookImportIssue issue)
    {
        if (issue.Kind == WorkbookImportIssueKind.TranslatedFunction) TranslatedFormulaCount++;
        else if (issue.Kind is not (WorkbookImportIssueKind.LimitedLayout or WorkbookImportIssueKind.RepairedFormatting)) HasFormulaWarnings = true;
        Budget.Issue(issues.Count + 1, issue);
        issues.Add(issue);
    }
}

/// <summary>Owns the editable in-memory workbook and its import report.</summary>
/// <remarks>Inspect the report before saving. Dispose the result when finished with the workbook.</remarks>
public sealed class WorkbookImportResult : IDisposable
{
    internal static WorkbookImportResult Open(MemoryStream buffer, WorkbookImportReport report)
    {
        report.Budget.Token.ThrowIfCancellationRequested();
        buffer.Position = 0;
        var options = new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
        {
            DisableCalculationEngine = true, DisableInitialCalculation = true,
            OpenXmlPackageLoadLimits = report.Budget.Limits.PackageLimits
        };
        return new WorkbookImportResult(new OpenXmlExcelDataOperations(buffer, options), report);
    }

    private WorkbookImportResult(OpenXmlExcelDataOperations workbook, WorkbookImportReport report)
    {
        Workbook = workbook;
        Report = report;
    }

    /// <summary>Gets the imported workbook with automatic formula calculation disabled.</summary>
    public OpenXmlExcelDataOperations Workbook { get; }

    /// <summary>Gets the import counts and limitations.</summary>
    public WorkbookImportReport Report { get; }

    /// <inheritdoc/>
    public void Dispose() => Workbook.Dispose();
}
