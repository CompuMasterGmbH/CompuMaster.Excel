using NPOI.HSSF.Record;
using NPOI.HSSF.UserModel;
using NPOI.SS.Formula;
using NPOI.SS.Formula.PTG;
using NPOI.SS.UserModel;

namespace CompuMaster.Excel.ExcelOps;

// Let NPOI render tokens. Overriding only ResolveNameXText keeps quoted text, local names,
// built-in function IDs and normal sheet references out of the translation path.
internal sealed class FormulaImport : IFormulaRenderingWorkbook
{
    private static readonly Lazy<Dictionary<string, Dictionary<string, string>>> Names = new(LoadNames);
    private readonly HSSFEvaluationWorkbook renderer;
    private readonly HashSet<int> addInSheets = new();
    private readonly WorkbookImportReport report;
    private readonly Dictionary<string, string>? aliases;
    private readonly bool allowFallback;
    private bool unresolved;
    private bool translated;

    internal FormulaImport(HSSFWorkbook source, NpoiImportOptions options, WorkbookImportReport report)
    {
        this.report = report;
        renderer = HSSFEvaluationWorkbook.Create(source);
        allowFallback = options.AllowCachedValueFallback;
        var records = source.Workbook.Records;
        var country = records.OfType<CountryRecord>().FirstOrDefault();
        if (options.TranslateKnownFunctionNames)
        {
            string? language = options.SourceFormulaCulture?.TwoLetterISOLanguageName ?? country switch
            {
                { DefaultCountry: 49 or 43, CurrentCountry: 49 or 43 } => "de",
                { DefaultCountry: 39, CurrentCountry: 39 } => "it",
                _ => null
            };
            if (language != null) Names.Value.TryGetValue(language, out aliases);
        }

        var books = records.OfType<SupBookRecord>().ToArray();
        int index = 0;
        foreach (var sheets in records.OfType<ExternSheetRecord>())
        {
            for (int i = 0; i < sheets.NumOfRefs; i++, index++)
            {
                int book = sheets.GetExtbookIndexFromRefIndex(i);
                if (book >= 0 && book < books.Length && books[book].IsAddInFunctions)
                    addInSheets.Add(index);
            }
        }
    }

    // Only verified BIFF add-in names belong here. Excel's display dictionary includes
    // built-in functions and cannot establish how an XLS expression was stored.
    private static Dictionary<string, Dictionary<string, string>> LoadNames()
    {
        using var stream = typeof(FormulaImport).Assembly.GetManifestResourceStream("BiffAddInNames.tsv")!;
        using var reader = new StreamReader(stream);
        var names = new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);
        while (reader.ReadLine() is { } line)
        {
            var fields = line.Split('\t');
            if (fields.Length != 3 || fields.Any(string.IsNullOrWhiteSpace) || fields[1] == fields[2])
                throw new InvalidDataException("Invalid BIFF add-in translation.");
            if (!names.TryGetValue(fields[0], out var language))
                names.Add(fields[0], language = new(StringComparer.OrdinalIgnoreCase));
            language.Add(fields[2], fields[1]);
        }
        return names;
    }

    internal string? Render(ICell cell)
    {
        string? original = null;
        try
        {
            original = cell.CellFormula;
            var tokens = renderer.GetFormulaTokens(new HSSFEvaluationCell(cell));
            // Work on a private copy. Shared formulas may reuse the same token objects.
            var renderTokens = tokens.ToArray();
            bool needsRendering = false;
            for (int i = 0; i < renderTokens.Length; i++)
            {
                switch (renderTokens[i])
                {
                    case Ref3DPtg reference:
                        CheckWorkbook(reference.ExternSheetIndex);
                        break;
                    case Area3DPtg area:
                        CheckWorkbook(area.ExternSheetIndex);
                        break;
                    case NameXPtg:
                        needsRendering = true;
                        break;
                    case ArrayPtg array:
                        // HSSF 2.7.7 surrounds array strings with quotes but leaves embedded quotes single.
                        var values = array.GetTokenArrayValues();
                        if (!values.Any(row => row.OfType<string>().Any(text => text.Contains('"')))) break;
                        renderTokens[i] = new ArrayPtg(values.Select(row => row.Select(value =>
                            value is string text ? text.Replace("\"", "\"\"") : value).ToArray()).ToArray());
                        needsRendering = true;
                        break;
                }
            }
            if (!needsRendering) return original;
            unresolved = translated = false;
            var converted = FormulaRenderer.ToFormulaString(this, renderTokens);
            if (unresolved)
                report.Add(new(WorkbookImportIssueKind.UnresolvedReference,
                    "Check the external or add-in name before recalculation.", cell.Sheet.SheetName,
                    WorkbookWriter.Address(cell.RowIndex, cell.ColumnIndex), original, converted));
            if (translated)
                report.Add(new(WorkbookImportIssueKind.TranslatedFunction,
                    "Translated a known add-in name.", cell.Sheet.SheetName,
                    WorkbookWriter.Address(cell.RowIndex, cell.ColumnIndex), original, converted));
            return converted;
        }
        catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or NotSupportedException
            or IndexOutOfRangeException or NotImplementedException)
        {
            var address = WorkbookWriter.Address(cell.RowIndex, cell.ColumnIndex);
            if (!allowFallback)
                throw new NotSupportedException($"Cannot import formula at {cell.Sheet.SheetName}!{address}.", ex);
            report.Add(new(WorkbookImportIssueKind.MissingFormula,
                "Used the cached result because the formula could not be rendered. " + ex.Message,
                cell.Sheet.SheetName, address, original));
            return null;
        }
    }

    private void CheckWorkbook(int index)
    {
        if (!string.IsNullOrEmpty(renderer.GetExternalSheet(index)?.WorkbookName))
            throw new NotSupportedException("An external workbook reference requires a link part that is not imported.");
    }

    string IFormulaRenderingWorkbook.ResolveNameXText(NameXPtg name)
    {
        var text = renderer.ResolveNameXText(name);
        if (aliases != null && addInSheets.Contains(name.SheetRefIndex) && aliases.TryGetValue(text, out var function))
        {
            translated = true;
            return function;
        }
        unresolved = true;
        return text;
    }

    ExternalSheet IFormulaRenderingWorkbook.GetExternalSheet(int index) => renderer.GetExternalSheet(index);
    string IFormulaRenderingWorkbook.GetSheetFirstNameByExternSheet(int index) => renderer.GetSheetFirstNameByExternSheet(index);
    string IFormulaRenderingWorkbook.GetSheetLastNameByExternSheet(int index) => renderer.GetSheetLastNameByExternSheet(index);
    string IFormulaRenderingWorkbook.GetNameText(NamePtg name) => renderer.GetNameText(name);
}
