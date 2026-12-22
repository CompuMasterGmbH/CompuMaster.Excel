namespace CompuMaster.Excel.ExcelOps;

/// <summary>Defines per-workbook resource limits for conversion to Open XML.</summary>
/// <remarks>Each importer snapshots the settings before reading. All numeric limits must be positive.
/// The package limits also apply when the target workbook opens. Third-party parsers can allocate
/// memory before mapping starts. Isolate untrusted conversions in a resource-limited process.</remarks>
public sealed class WorkbookImportLimits
{
    /// <summary>Gets or sets the maximum source bytes read from the current stream position.</summary>
    public long MaxInputBytes { get; set; } = 128L * 1024 * 1024;

    /// <summary>Gets or sets the maximum bytes in the generated XLSX package.</summary>
    public long MaxOutputBytes { get; set; } = 128L * 1024 * 1024;

    /// <summary>Gets or sets the maximum number of worksheets.</summary>
    public int MaxWorksheets { get; set; } = 1_000;

    /// <summary>Gets or sets the maximum number of cells materialized by the adapter.</summary>
    public int MaxCells { get; set; } = 10_000_000;

    /// <summary>Gets or sets the maximum number of cell positions scanned, including empty positions.</summary>
    public long MaxCellVisits { get; set; } = 50_000_000;

    /// <summary>Gets or sets the maximum cumulative cell text, formula and format characters.</summary>
    public long MaxTextCharacters { get; set; } = 128L * 1024 * 1024;

    /// <summary>Gets or sets the maximum total number of merged ranges.</summary>
    public int MaxMergedRanges { get; set; } = 100_000;

    /// <summary>Gets or sets the maximum distinct cell styles including the default style.</summary>
    public int MaxStyles { get; set; } = 64_000;

    /// <summary>Gets or sets the maximum number of reported issues, including scope notices.</summary>
    public int MaxReportIssues { get; set; } = 10_000;

    /// <summary>Gets or sets the maximum total characters in issue messages, addresses, sheet names and formulas.</summary>
    public long MaxReportCharacters { get; set; } = 4L * 1024 * 1024;

    /// <summary>Gets or sets the ZIP limits for packaged sources and the generated Open XML workbook.</summary>
    public OpenXmlPackageLoadLimits PackageLimits { get; set; } = OpenXmlPackageLoadLimits.Default;

    internal WorkbookImportLimits Snapshot()
    {
        var copy = (WorkbookImportLimits)MemberwiseClone();
        ArgumentNullException.ThrowIfNull(copy.PackageLimits);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxInputBytes, nameof(MaxInputBytes));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxOutputBytes, nameof(MaxOutputBytes));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxWorksheets, nameof(MaxWorksheets));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxCells, nameof(MaxCells));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxCellVisits, nameof(MaxCellVisits));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxTextCharacters, nameof(MaxTextCharacters));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxMergedRanges, nameof(MaxMergedRanges));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxStyles, nameof(MaxStyles));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxReportIssues, nameof(MaxReportIssues));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxReportCharacters, nameof(MaxReportCharacters));
        return copy;
    }
}

/// <summary>Indicates that a workbook conversion exceeded a configured import limit.</summary>
public sealed class WorkbookImportLimitExceededException : IOException
{
    internal WorkbookImportLimitExceededException(string limitName, long maximum, Exception? inner = null)
        : base($"Workbook import exceeded {limitName} ({maximum}).", inner)
    {
        LimitName = limitName;
        Maximum = maximum;
    }

    /// <summary>Gets the name of the exceeded limit.</summary>
    public string LimitName { get; }

    /// <summary>Gets the configured maximum.</summary>
    public long Maximum { get; }
}
